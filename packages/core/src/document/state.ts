import { parseContract } from "../schema-registry.js";
import type { DocumentPackage, DocumentReadLimits, ContentDocumentSnapshot } from "../runtime.js";
import { normalizeCss } from "./css.js";
import { buildParsedHtmlFromTree, parseHtml } from "./html.js";
import { validateAsset, validateAssetFormat } from "./assets.js";
import { validateWord } from "./word.js";
import { validatePresentation } from "./presentation.js";
import type { ContentDocumentManifest, ContentDocumentMetadata } from "../contracts/document.js";
import { validateAnnotations } from "./annotations.js";
import { readManifest, validateManifest } from "./manifest.js";
import { copyPackage, encode, readJson, readText, validatePackage } from "./package.js";
import { sameBytes } from "../internal/plain.js";
import { byteSize, normalizeJsonSizes, originalTreeAsset, nativeTree } from "./tree-input.js";
import type { ContentTreeInput } from "./tree-input.js";
import type { AssetStreamProvider } from "../kernel/types.js";
import type { ContentDocumentModel, OpenDocumentOptions } from "../runtime.js";
import { DocumentError } from "../errors.js";
import { contentModel } from "./model-source.js";
import { checkLimit, freeze, invalid, unsupported, readLimits } from "./validation.js";

/** Private bytes are never exposed; unchanged assets may be shared across states. */
export interface DocumentState {
  readonly limits: DocumentReadLimits;
  readonly files: DocumentPackage;
  readonly snapshot: ContentDocumentSnapshot;
  readonly html: ReturnType<typeof parseHtml>;
  readonly stylesheetNodes: ReadonlyMap<string, number>;
  readonly inlineCssNodes: number;
  readonly inlineCssStyles: ReadonlyMap<string, { readonly nodes: number; readonly uses: number }>;
}

export function materializeDocumentFiles(state: DocumentState): Map<string, Uint8Array> {
  const files = new Map(state.files), { manifest, metadata, annotations } = state.snapshot;
  if (!files.has(manifest.entrypoint)) {
    files.set(manifest.entrypoint, encode(state.snapshot.html));
    files.set("manifest.json", encode(JSON.stringify(manifest, null, 2) + "\n"));
    files.set(manifest.metadata, encode(JSON.stringify(metadata, null, 2) + "\n"));
    files.set(manifest.annotations, encode(JSON.stringify(annotations, null, 2) + "\n"));
    for (const style of state.snapshot.styles) files.set(style.path, encode(style.css));
  }
  return files;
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
  native?: {
    manifest: ContentDocumentManifest;
    direct?: ContentTreeInput;
    verified?: ReadonlyMap<string, string>;
  },
): DocumentState {
  const direct = native?.direct;
  const files = new Map(input);
  const reuseManifest =
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    files.get("manifest.json") === previous.files.get("manifest.json");
  const manifest = reuseManifest
    ? (previous.snapshot.manifest as ReturnType<typeof readManifest>)
    : native?.manifest ?? readManifest(files);
  if (manifest.kind !== "document" && manifest.kind !== "presentation")
    unsupported("This document kind is not implemented.");

  let rawTotal = 0, normalizedTotal = 0;
  const charge = (path: string, [raw, normalized]: [number, number]) => {
    checkLimit(Math.max(raw, normalized), limits.maxFileBytes, "maxFileBytes", path);
    rawTotal += raw;
    normalizedTotal += normalized;
  };
  if (direct) charge("manifest.json", normalizeJsonSizes(manifest));
  const previousAssets = new Map(previous?.snapshot.manifest.assets.map(asset => [asset.path, asset]));
  for (const asset of manifest.assets) {
    const old = previousAssets.get(asset.path), bytes = files.get(asset.path);
    if (!bytes) throw new DocumentError("AssetUnavailable", "A declared resource is not supplied in the package.");
    if (old && old.sha256 === asset.sha256 && old.mimeType === asset.mimeType && bytes === previous!.files.get(asset.path)) continue;
    if (native?.verified?.get(asset.path) === asset.sha256)
      validateAssetFormat(asset, bytes);
    else validateAsset(asset, bytes);
  }
  const reuseMetadata =
    previous !== undefined &&
    sameLimits(previous.limits, limits) &&
    manifest.metadata === previous.snapshot.manifest.metadata &&
    files.get(manifest.metadata) === previous.files.get(manifest.metadata);
  const parsedMetadata = reuseMetadata
    ? previous.snapshot.metadata
    : parseContract("document-metadata", direct ? direct.metadata : readJson(files, manifest.metadata));
  if (direct) charge(manifest.metadata, normalizeJsonSizes(parsedMetadata));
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
    : parseContract("annotations", direct ? direct.annotations : readJson(files, manifest.annotations));
  if (direct) charge(manifest.annotations, normalizeJsonSizes(annotations));
  const cssBudget = { nodes: 0 };
  const oldStyles = new Map(previous?.snapshot.styles.map(style => [style.path, style]));
  const stylesheetNodes = new Map<string, number>();
  const reusedStyles = new Set<string>();
  const mappedStyles = manifest.styles.map((path, index) => {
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
    const css = normalizeCss(direct ? direct.styles[index]! : readText(files, path), "stylesheet", limits, cssBudget);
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
  const entrypointSource = direct ? "" : readText(files, manifest.entrypoint);
  const beforeInline = cssBudget.nodes;
  const source = direct && { ...nativeTree({ ...direct, manifest, metadata }, limits),
    attributeBytes: (value: string) => byteSize(value, "attribute") };
  const html = source
    ? buildParsedHtmlFromTree(source.tree, manifest, files, limits, cssBudget, undefined, undefined, source)
    : parseHtml(entrypointSource, manifest, files, limits, cssBudget);
  const inlineCssNodes = cssBudget.nodes - beforeInline;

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
  if (direct && source) {
    for (const [path, bytes] of files) charge(path, [bytes.length, bytes.length]);
    charge(manifest.entrypoint, [source.raw, source.normalized]);
    styles.forEach(({ path, css }, i) => charge(path, [byteSize(direct.styles[i]!), byteSize(css)]));
    checkLimit(Math.max(rawTotal, normalizedTotal), limits.maxPackageBytes, "maxPackageBytes", "the package");
    // Avoid walking the getter during deep freeze. Only serialize for explicit readers.
    const snapshot = Object.freeze({ ...freeze({ manifest, metadata, annotations, styles }),
      get html() { return html.html; } });
    return { limits, files, snapshot, html, stylesheetNodes, inlineCssNodes, inlineCssStyles: html.inlineCssStyles! };
  }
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
  {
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

function checkKind(expected: OpenDocumentOptions["kind"], actual: string): void {
  if (expected !== undefined && expected !== actual)
    throw new DocumentError("UnsupportedFormat", "Document kind does not match the expected format.");
}

/** Native mappers supply structural data, never a validation exemption. */
export function openContentModelFromTree(input: ContentTreeInput, options: OpenDocumentOptions = {}): ContentDocumentModel {
  const limits = readLimits(options.limits), manifest = validateManifest(input.manifest);
  checkKind(options.kind, manifest.kind);
  if (manifest.kind === "workbook" || input.styles.length !== manifest.styles.length)
    invalid("The native content tree does not match the manifest.");
  const files = validatePackage(input.assets, limits);
  if (files.size !== manifest.assets.length) invalid("The asset map does not match the manifest.");
  const paths = new Map(files);
  for (const path of ["manifest.json", manifest.entrypoint, manifest.metadata, manifest.annotations, ...manifest.styles])
    paths.set(path, new Uint8Array());
  validatePackage(paths, limits);
  const verified = new Map<string, string>();
  for (const [index, asset] of manifest.assets.entries()) {
    const bytes = files.get(asset.path);
    if (!bytes) throw new DocumentError("AssetUnavailable", "A native resource is missing.");
    const descriptor = input.manifest.assets[index]!;
    const owned = originalTreeAsset(descriptor, bytes);
    if (owned) verified.set(asset.path, descriptor.sha256);
    files.set(asset.path, owned ?? new Uint8Array(bytes));
  }
  return contentModel(buildDocumentState(files, limits, undefined, { manifest, direct: input, verified }));
}

/** The authorized CAS supplies complete ranges by digest. Bind each range to
 * its manifest descriptor and copy immediately, before the next host call. */
export async function openContentModelFromCas(input: DocumentPackage, store: AssetStreamProvider,
  refs: Readonly<Record<string, { readonly sha256: string; readonly byteLength: number }>>,
  options: OpenDocumentOptions): Promise<ContentDocumentModel> {
  const limits = readLimits(options.limits), files = copyPackage(input, limits), manifest = readManifest(files);
  checkKind(options.kind, manifest.kind);
  if (manifest.kind === "workbook") unsupported("Expected a content document.");
  const cas = new Map<string, string>(), cache = new Map<string, Uint8Array>();
  let total = 0;
  for (const data of files.values()) total += data.length;
  for (const { path, sha256 } of manifest.assets) {
    const ref = Object.prototype.hasOwnProperty.call(refs, path) ? refs[path] : undefined;
    if (!ref || ref.sha256 !== sha256 || !Number.isSafeInteger(ref.byteLength) || ref.byteLength < 0)
      invalid("Invalid CAS asset reference.");
    const length = ref.byteLength;
    checkLimit(length, limits.maxFileBytes, "maxFileBytes", path);
    checkLimit(total += length, limits.maxPackageBytes, "maxPackageBytes", "the package");
    let bytes = cache.get(sha256);
    if (!bytes) {
      bytes = new Uint8Array(await store.readRange(sha256, 0, length));
      cache.set(sha256, bytes);
    }
    if (bytes.length !== length) throw new DocumentError("AssetUnavailable", "A CAS resource range is incomplete.");
    files.set(path, bytes);
    cas.set(path, sha256);
  }
  validatePackage(files, limits);
  return contentModel(buildDocumentState(files, limits, undefined, { manifest, verified: cas }));
}
