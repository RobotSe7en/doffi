import { parseContract } from "../schema-registry.js";
import type { DocumentPackage, DocumentReadLimits, ContentDocumentSnapshot } from "../runtime.js";
import { normalizeCss } from "./css.js";
import { parseHtml } from "./html.js";
import type { ParsedHtml } from "./html.js";
import { validateAssets } from "./assets.js";
import { validateWord } from "./word.js";
import { validatePresentation } from "./presentation.js";
import type { ContentDocumentMetadata } from "../contracts/document.js";
import { validateAnnotations } from "./annotations.js";
import { readManifest } from "./manifest.js";
import { encode, readJson, readText } from "./package.js";
import { sameBytes } from "../internal/plain.js";
import { checkLimit, freeze, invalid, unsupported } from "./validation.js";
import { applyByteDelta } from "./history-delta.js";
import type { EntrypointByteDelta } from "./history-delta.js";

/** Private bytes are never exposed; unchanged assets may be shared across states. */
export interface DocumentState {
  readonly limits: DocumentReadLimits;
  /** Overlays and history deltas keep their shared keyframe entrypoint here. */
  readonly files: DocumentPackage;
  readonly textEntry?: { readonly byteLength: number; readonly patches: readonly Uint8Array[] };
  readonly htmlDelta?: EntrypointByteDelta | undefined;
  readonly snapshot: ContentDocumentSnapshot;
  readonly html: ReturnType<typeof parseHtml>;
  readonly stylesheetNodes: ReadonlyMap<string, number>;
  readonly inlineCssNodes: number;
  readonly inlineCssStyles: ReadonlyMap<string, { readonly nodes: number; readonly uses: number }>;
}

export function materializeDocumentFiles(state: DocumentState): Map<string, Uint8Array> {
  const files = new Map(state.files);
  if (state.textEntry) files.set(state.snapshot.manifest.entrypoint, encode(state.snapshot.html));
  else if (state.htmlDelta) files.set(state.snapshot.manifest.entrypoint, applyByteDelta(state.htmlDelta));
  return files;
}

export function snapshotWithText(
  { manifest, styles, metadata, annotations }: Omit<ContentDocumentSnapshot, "html">,
  html: ReturnType<typeof parseHtml>,
): ContentDocumentSnapshot {
  // Keep the immutable base and its replacement runs in history. Joining a
  // whole HTML file is an on-demand projection, like serializing the package.
  return Object.freeze({ manifest, get html() { return html.html; }, styles, metadata, annotations });
}

export interface PreParsedHtml {
  readonly html: ParsedHtml;
  readonly cssNodes: number;
}

function sameLimits(left: DocumentReadLimits, right: DocumentReadLimits): boolean {
  return (
    left === right ||
    (left.maxFiles === right.maxFiles &&
      left.maxPackageBytes === right.maxPackageBytes &&
      left.maxFileBytes === right.maxFileBytes &&
      left.maxNodes === right.maxNodes &&
      left.maxDepth === right.maxDepth &&
      left.maxCssNodes === right.maxCssNodes)
  );
}

export function buildDocumentState(
  input: DocumentPackage,
  limits: DocumentReadLimits,
  previous?: DocumentState,
  preParsed?: PreParsedHtml,
): DocumentState {
  const files = new Map(input);
  const reuseManifest =
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    files.get("manifest.json") === previous.files.get("manifest.json");
  const manifest = reuseManifest
    ? (previous.snapshot.manifest as ReturnType<typeof readManifest>)
    : readManifest(files);
  if (manifest.kind !== "document" && manifest.kind !== "presentation")
    unsupported("This document kind is not implemented.");

  const previousAssets = new Map(previous?.snapshot.manifest.assets.map(asset => [asset.path, asset]));
  validateAssets(manifest.assets.filter(asset => {
    const old = previousAssets.get(asset.path);
    return !old || old.sha256 !== asset.sha256 || old.mimeType !== asset.mimeType ||
      files.get(asset.path) !== previous!.files.get(asset.path);
  }), files);
  const reuseMetadata =
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    manifest.metadata === previous.snapshot.manifest.metadata &&
    files.get(manifest.metadata) === previous.files.get(manifest.metadata);
  const parsedMetadata = reuseMetadata
    ? previous.snapshot.metadata
    : parseContract("document-metadata", readJson(files, manifest.metadata));
  if ("workbook" in parsedMetadata) invalid("Manifest kind and metadata kind must match.");
  const metadata = parsedMetadata as ContentDocumentMetadata;
  if ((manifest.kind === "presentation") !== (metadata.presentation !== undefined))
    invalid("Manifest kind and metadata kind must match.");
  const reuseAnnotations =
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    manifest.annotations === previous.snapshot.manifest.annotations &&
    files.get(manifest.annotations) === previous.files.get(manifest.annotations);
  const annotations = reuseAnnotations
    ? (previous.snapshot.annotations as ReturnType<typeof parseContract<"annotations">>)
    : parseContract("annotations", readJson(files, manifest.annotations));
  const cssBudget = { nodes: 0 };
  const oldStyles = new Map(previous?.snapshot.styles.map(style => [style.path, style]));
  const stylesheetNodes = new Map<string, number>();
  const reusedStyles = new Set<string>();
  const mappedStyles = manifest.styles.map(path => {
    const old = oldStyles.get(path);
    // Only the owner can supply the identical private stylesheet bytes and limits.
    if (old && sameLimits(previous!.limits, limits) && files.get(path) === previous!.files.get(path)) {
      const nodes = previous!.stylesheetNodes.get(path)!;
      stylesheetNodes.set(path, nodes);
      checkLimit(cssBudget.nodes += nodes, limits.maxCssNodes, "maxCssNodes", "CSS");
      reusedStyles.add(path);
      return old;
    }
    const before = cssBudget.nodes;
    const css = normalizeCss(readText(files, path), "stylesheet", limits, cssBudget);
    stylesheetNodes.set(path, cssBudget.nodes - before);
    return { path, css };
  });
  const styles =
    previous &&
    reusedStyles.size === manifest.styles.length &&
    mappedStyles.length === previous.snapshot.styles.length &&
    mappedStyles.every((style, index) => style === previous.snapshot.styles[index])
      ? previous.snapshot.styles
      : mappedStyles;
  const reuseEntryUnchanged =
    preParsed !== undefined &&
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    files.size === previous.files.size &&
    reuseManifest &&
    preParsed.html === previous.html &&
    files.get(manifest.entrypoint) === previous.files.get(manifest.entrypoint);
  const entrypointSource = reuseEntryUnchanged
    ? preParsed.html.html
    : readText(files, manifest.entrypoint);
  let html: ParsedHtml;
  let inlineCssNodes: number;
  if (
    reuseEntryUnchanged ||
    (preParsed &&
      previous &&
      sameLimits(previous.limits, limits) &&
      files.size === previous.files.size &&
      reuseManifest &&
      preParsed.html.html === entrypointSource)
  ) {
    checkLimit(cssBudget.nodes += preParsed.cssNodes, limits.maxCssNodes, "maxCssNodes", "inline CSS");
    html = preParsed.html;
    inlineCssNodes = preParsed.cssNodes;
  } else {
    const beforeInline = cssBudget.nodes;
    html = parseHtml(entrypointSource, manifest, files, limits, cssBudget);
    inlineCssNodes = cssBudget.nodes - beforeInline;
  }

  if (metadata.presentation === undefined) {
    const sectionIds = new Set<string>();
    const sectionRoots = new Set<string>();
    for (const section of metadata.sections) {
      if (
        sectionIds.has(section.sectionId) ||
        sectionRoots.has(section.rootNodeId) ||
        !html.isContainer(section.rootNodeId)
      ) {
        invalid("Document sections require unique identities and existing root containers.");
      }
      sectionIds.add(section.sectionId);
      sectionRoots.add(section.rootNodeId);
    }
    validateWord(metadata, annotations, html, manifest.assets);
  } else validatePresentation(metadata.presentation, annotations, html, styles, limits, manifest.assets);
  validateAnnotations(annotations, manifest, html);
  const snapshot: ContentDocumentSnapshot = freeze({
    manifest,
    html: html.html,
    styles,
    metadata,
    annotations,
  });
  const reuseEncoded = (path: string, encoded: Uint8Array): Uint8Array => {
    const prev = previous?.files.get(path);
    return sameBytes(prev, encoded) ? prev! : encoded;
  };
  if (!reuseManifest)
    files.set("manifest.json", reuseEncoded("manifest.json", encode(JSON.stringify(manifest, null, 2) + "\n")));
  if (!reuseEntryUnchanged) {
    const existingEntry = files.get(manifest.entrypoint);
    const canReuseEntry =
      existingEntry !== undefined &&
      snapshot.html === entrypointSource &&
      !(existingEntry[0] === 0xef && existingEntry[1] === 0xbb && existingEntry[2] === 0xbf);
    files.set(
      manifest.entrypoint,
      reuseEncoded(manifest.entrypoint, canReuseEntry ? existingEntry : encode(snapshot.html)),
    );
  }
  if (!reuseMetadata)
    files.set(manifest.metadata, reuseEncoded(manifest.metadata, encode(JSON.stringify(metadata, null, 2) + "\n")));
  if (!reuseAnnotations)
    files.set(
      manifest.annotations,
      reuseEncoded(manifest.annotations, encode(JSON.stringify(annotations, null, 2) + "\n")),
    );
  for (const style of styles) if (!reusedStyles.has(style.path)) files.set(style.path, encode(style.css));
  let total = 0;
  for (const [path, bytes] of files) {
    checkLimit(bytes.byteLength, limits.maxFileBytes, "maxFileBytes", `normalized ${path}`);
    total += bytes.byteLength;
  }
  checkLimit(total, limits.maxPackageBytes, "maxPackageBytes", "the normalized package");

  return { limits, files, snapshot, html, stylesheetNodes, inlineCssNodes, inlineCssStyles: html.inlineCssStyles! };
}
