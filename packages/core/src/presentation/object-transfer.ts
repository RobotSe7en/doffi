import { DocumentError } from "../errors.js";
import { decodeChunkManifest, encodeChunkManifest } from "../chunk-package/codec.js";
import { normalizeCss } from "../document/css.js";
import { SourceStyleResolver, type SourceStyleNode } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import {
  PresentationObjectSchema,
  PresentationChartSchema,
  PresentationDataSetSchema,
  PresentationGeometrySchema,
  type PresentationGeometry,
  type PresentationChart,
  type PresentationMetadata,
} from "../contracts/presentation.js";
import type { KernelValue } from "../kernel/types.js";
import { slideMarkStyle } from "./slide-projection.js";
import {
  presentationValue,
  type PresentationCasReference,
  type PresentationPackageStore,
  type SlideChunkView,
  type SlideNodeView,
} from "./types.js";

interface Capture {
  readonly owner: symbol;
  readonly view: SlideChunkView;
  readonly geometries: ReadonlyMap<string, PresentationGeometry>;
  readonly source: PresentationPackageStore;
  readonly themeCss: string;
  readonly themeClass: string;
}

// A clipboard reference is never serialized. A DataTransfer marker alone
// cannot manufacture a source store, a scene tree, an identifier or a path.
export const objectCaptures = new WeakMap<object, Capture>();
const tags = new Set([
  "div",
  "span",
  "p",
  "section",
  "img",
  "br",
  "strong",
  "b",
  "em",
  "i",
  "u",
  "s",
  "sup",
  "sub",
  "small",
  "a",
  "table",
  "colgroup",
  "col",
  "tbody",
  "thead",
  "tfoot",
  "tr",
  "td",
  "th",
  "ol",
  "ul",
  "li",
  "#text",
]);
const allowedAttributes =
  /^(?:data-office-[a-z0-9-]+|data-node-id|class|alt|title|lang|dir|role|aria-label|style|src|colspan|rowspan|span|width|height|start|value|type|scope)$/;
function invalid(): never {
  throw new DocumentError("InvalidDocument", "Invalid presentation clipboard content or media reference.");
}
function limit(): never {
  throw new DocumentError("ResourceLimitExceeded", "Presentation clipboard selection exceeds its budget.");
}
function validateReference(value: KernelValue): PresentationCasReference {
  const ref = value as unknown as PresentationCasReference;
  if (
    !ref ||
    typeof ref.sha256 !== "string" ||
    typeof ref.path !== "string" ||
    typeof ref.mimeType !== "string" ||
    !/^[0-9a-f]{64}$/.test(ref.sha256) ||
    !Number.isSafeInteger(ref.byteLength) ||
    ref.byteLength <= 0 ||
    !/^assets\/[A-Za-z0-9._/-]+$/.test(ref.path) ||
    ref.path.includes("..") ||
    !/^(?:image\/(?:png|webp|jpeg)|audio\/(?:wav|mp4|webm)|video\/(?:mp4|webm))$/.test(ref.mimeType) ||
    (ref.posterSha256 !== undefined && !/^[0-9a-f]{64}$/.test(ref.posterSha256))
  )
    invalid();
  for (const size of [ref.naturalWidth, ref.naturalHeight])
    if (size !== undefined && (!Number.isSafeInteger(size) || size <= 0)) invalid();
  if ((ref.naturalWidth ?? 0) * (ref.naturalHeight ?? 0) * 4 > 150_000_000) limit();
  return ref;
}

/** Validate the selected forest and materialize its authored styles before any
 * destination edit. Transfer each missing CAS object once through putAsset.
 * No source chunks, native residuals, proposals or comments are imported. */
export async function prepareObjectTransfer(
  capture: Capture,
  roots: readonly SlideNodeView[],
  target: PresentationPackageStore,
  validateMedia: (bytes: Uint8Array, mimeType: string) => void,
  nextClass: () => string,
): Promise<{
  properties: ReadonlyMap<string, Readonly<Record<string, KernelValue>>>;
  charts: ReadonlyMap<string, PresentationChart>;
}> {
  const { view } = capture;
  const prepared = new Map<string, Record<string, KernelValue>>();
  const paths = new Map<string, string>(),
    media = new Map<string, PresentationCasReference>();
  const styles = new SourceStyleResolver([capture.themeCss, view.chartCss ?? ""], DEFAULT_DOCUMENT_READ_LIMITS);
  const transferredCharts = new Map<string, PresentationChart>();
  const result = { properties: prepared, charts: transferredCharts };
  function declarations(source: SourceStyleNode): string {
    const specified = styles.specified(source),
      computed = styles.get(source);
    const inline = Object.entries(specified)
      .filter(([key]) => !key.startsWith("--office-theme-") && !key.startsWith("--office-palette-"))
      .map(([key, value]) => key + ":" + (value.includes("var(") ? (computed[key] ?? value) : value))
      .join(";");
    return inline ? normalizeCss(inline, "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 }) : "";
  }
  // Chart series and point formatting is referenced by metadata, not attached
  // to HTML elements. Give every captured class a new destination-local name.
  function captureChart(
    chart: PresentationChart,
    source: SourceStyleNode,
    out: Record<string, KernelValue>,
  ): void {
    const names = new Map<string, string>(),
      rules: Record<string, string> = {};
    const remap = (value: KernelValue, key: string): KernelValue => {
      if (typeof value === "string" && (key === "cssClass" || key.endsWith("CssClass"))) {
        let name = names.get(value);
        if (!name) {
          if (names.size >= 4096) limit();
          name = nextClass();
          names.set(value, name);
          rules[name] = declarations({ tag: "span", attrs: { class: value }, parent: source });
        }
        return name;
      }
      if (Array.isArray(value)) return value.map((item) => remap(item, key));
      if (value && typeof value === "object")
        return Object.fromEntries(Object.entries(value).map(([child, raw]) => [child, remap(raw, child)]));
      return value;
    };
    const translated = remap(presentationValue(chart), "");
    transferredCharts.set(chart.chartId, translated as unknown as PresentationChart);
    if (names.size) out.chartStyles = rules;
  }
  const parent: SourceStyleNode = { tag: "section", attrs: { class: capture.themeClass }, parent: undefined };
  const charts = new Map(
    ((view.records.charts ?? []) as unknown as PresentationMetadata["charts"]).map((c) => [c.chartId, c]),
  );
  const datasets = new Map(
    ((view.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"]).map((d) => [d.dataSetId, d]),
  );
  let bytes = 0,
    text = 0;
  function collect(node: SlideNodeView, ancestor: SourceStyleNode, depth: number): void {
    if (depth > 80 || prepared.size >= 50000) limit();
    if (prepared.has(node.nodeId) || !tags.has(node.tagName) || view.nodes.get(node.nodeId) !== node) invalid();
    const out: Record<string, KernelValue> = {};
    prepared.set(node.nodeId, out);
    if (node.tagName === "#text") {
      if ((text += (node.text ?? "").length) > 1_000_000) limit();
      return;
    }
    const source: SourceStyleNode = { tag: node.tagName, attrs: node.attributes, parent: ancestor };
    for (const [field, value] of Object.entries(node.properties)) {
      if (field === "object") {
        const result = PresentationObjectSchema.safeParse(value);
        if (!result.success || result.data.nodeId !== node.nodeId) invalid();
        const { creationId, nativeId, placeholder, ...object } = result.data;
        if (object.kind === "chart") {
          const c = charts.get(object.chartId);
          if (!c || c.nodeId !== node.nodeId || !PresentationChartSchema.safeParse(c).success) invalid();
          const d = datasets.get(c.dataSetId);
          if (
            !d ||
            !PresentationDataSetSchema.safeParse(d).success ||
            d.series.some((s) => s.values.length !== d.categories.length)
          )
            invalid();
          captureChart(c, source, out);
        }
        out.object = presentationValue(object);
      } else if (field === "media" || field === "asset") {
        const ref = validateReference(value);
        const previous = media.get(ref.sha256);
        if (previous && (previous.byteLength !== ref.byteLength || previous.mimeType !== ref.mimeType)) invalid();
        if (!previous && (media.size >= 512 || (bytes += ref.byteLength) > 128 * 1024 * 1024)) limit();
        const ext = ref.mimeType === "image/jpeg" ? "jpg" : ref.mimeType.split("/")[1];
        const path = "assets/" + ref.sha256 + "." + ext;
        if (paths.has(ref.path) && paths.get(ref.path) !== path) invalid();
        paths.set(ref.path, path);
        if (!previous || ref.posterSha256) media.set(ref.sha256, ref);
        out[field] = presentationValue({ ...ref, path });
      } else if (field.startsWith("attr:")) {
        const key = field.slice(5);
        if (!allowedAttributes.test(key) || typeof value !== "string" || value.length > 1_000_000) invalid();
        if (!["style", "class", "data-node-id"].includes(key)) out[field] = value;
      } else if (["x", "y", "width", "height", "rotation", "flipH", "flipV"].includes(field)) {
        if (
          field.startsWith("flip")
            ? typeof value !== "boolean"
            : typeof value !== "number" || !Number.isFinite(value)
        )
          invalid();
        out[field] = value;
      }
    }
    // Flatten class rules and source theme variables onto the selected nodes.
    // Importing stylesheet selectors would also affect unrelated destination objects.
    const inline = declarations(source);
    if (inline) out["attr:style"] = inline;
    for (const child of node.children) {
      if (child.parentId !== node.nodeId) invalid();
      collect(child, source, depth + 1);
    }
  }
  for (const root of roots) {
    if (!PresentationGeometrySchema.safeParse(capture.geometries.get(root.nodeId)).success) invalid();
    collect(root, parent, 0);
  }
  for (const mark of view.projection.marks) slideMarkStyle(mark.key, mark.value);
  for (const ref of media.values())
    if (ref.posterSha256 && !media.get(ref.posterSha256)?.mimeType.startsWith("image/")) invalid();
  for (const [id, props] of prepared) {
    if (view.nodes.get(id)!.tagName === "img" && !props["attr:src"]) invalid();
    for (const key of ["attr:src", "attr:data-office-media-src"])
      if (props[key] !== undefined) props[key] = paths.get(String(props[key])) ?? invalid();
  }
  if (!media.size) return result;
  const destination = decodeChunkManifest(await target.readManifest());
  const origin = decodeChunkManifest(await capture.source.readManifest());
  const missing = new Map<string, Uint8Array>();
  for (const ref of media.values()) {
    const existing = destination.assetIndex[ref.sha256],
      original = origin.assetIndex[ref.sha256];
    if (!original || original.byteLength !== ref.byteLength || original.mimeType !== ref.mimeType) invalid();
    if (existing) {
      if (existing.mimeType !== ref.mimeType || existing.byteLength !== ref.byteLength) invalid();
      continue;
    }
    const data = await capture.source.readRange(ref.sha256, 0, ref.byteLength);
    if (data.length !== ref.byteLength)
      throw new DocumentError("AssetUnavailable", "Presentation clipboard media is incomplete.");
    validateMedia(data, ref.mimeType);
    missing.set(ref.sha256, data);
  }
  for (const [sha, data] of missing) {
    const stored = await target.putAsset(data, media.get(sha)!.mimeType);
    if (stored.sha256 !== sha || stored.byteLength !== data.length) invalid();
  }
  if (missing.size && !target.managesAssetIndex) {
    const current = decodeChunkManifest(await target.readManifest());
    const assetIndex = { ...current.assetIndex };
    for (const [sha, data] of missing)
      assetIndex[sha] = { mimeType: media.get(sha)!.mimeType, byteLength: data.length };
    await target.writeManifest(encodeChunkManifest({ ...current, assetIndex }));
  }
  return result;
}
