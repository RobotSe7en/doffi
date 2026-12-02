import { ident, parse, walk } from "css-tree";
import type { WorkbookManifest } from "../contracts/document.js";
import type { DocumentReadLimits, WorkbookReadLimits, WorkbookModel, WorkbookCell, WorkbookWindow, WorkbookSnapshot } from "../runtime.js";
import { parseContract } from "../schema-registry.js";
import { normalizeCss } from "../document/css.js";
import { assetDigest, validateAssets } from "../document/assets.js";
import { readJson, readText, encode } from "../document/package.js";
import { sameBytes, samePlainValue } from "../internal/plain.js";
import { checkLimit, freeze, invalid } from "../document/validation.js";
import { parseHtml } from "../document/html.js";
import type { ParsedHtml } from "../document/html.js";
import { validateWorkbookMetadata } from "./metadata.js";
import { validateWorkbookContent } from "./content.js";
import { createFormulaTemplatePool } from "./formula.js";
import { CHUNK_ROWS, CHUNK_COLUMNS, MAX_SHEET_COLUMNS, MAX_SHEET_ROWS, indexWorkbookChunk } from "./chunk-index.js";
import type { ChunkIndex } from "./chunk-index.js";
import { workbookReferences } from "./reference.js";
import { WorkbookCellReadCache } from "./cell-read-cache.js";
import { WorkbookChunkTextCache } from "./chunk-text-cache.js";
import { registerSerializedWorkbook, registerWorkbookSource, workbookSource } from "./source.js";

export const DEFAULT_WORKBOOK_READ_LIMITS: WorkbookReadLimits = Object.freeze({
  maxCells: 250_000, maxFormulas: 25_000, maxWindowCells: 5000, maxFormulaTemplates: 25_000, maxFormulaKeyCodeUnits: 4 * 1024 * 1024,
});
function readLimits(input: Partial<WorkbookReadLimits> = {}): WorkbookReadLimits {
  for (const [key, value] of Object.entries(input)) if (!Object.hasOwn(DEFAULT_WORKBOOK_READ_LIMITS, key) || !Number.isSafeInteger(value) || value <= 0) invalid("Workbook limits must be positive safe integers with supported names.");
  return Object.freeze({ ...DEFAULT_WORKBOOK_READ_LIMITS, ...input });
}

interface WorkbookModelInternals {
  readonly sheets: ReadonlyMap<string, ReadonlyMap<number, ChunkIndex>>;
  readonly chunks: readonly { path: string; index: ChunkIndex }[];
  readonly chunkPaths: ReadonlyMap<string, ChunkIndex>;
  readonly assetPaths: ReadonlySet<string>;
  readonly references: ReturnType<typeof workbookReferences>;
  readonly classes: ReadonlySet<string>;
  readonly bindingKey: string;
  readonly stylesheetNodes?: number;
  readonly contentCssNodes?: number;
  readonly content?: ParsedHtml;
  readonly limits: DocumentReadLimits;
  readonly workbookLimits: WorkbookReadLimits;
}

const modelInternals = new WeakMap<WorkbookModel, WorkbookModelInternals>();

function assembleWorkbookModel(
  snapshot: WorkbookSnapshot,
  files: Map<string, Uint8Array>,
  internals: WorkbookModelInternals,
): WorkbookModel {
  const { sheets, chunks, chunkPaths, assetPaths, references, classes, bindingKey, stylesheetNodes, contentCssNodes, content, limits: documentLimits, workbookLimits: limits } = internals;
  // Foreground values/rules and one authorized read-ahead window coexist.
  // Keep the same 8-Mi-code-unit byte protection while bounding both windows.
  const decodedCells = new WorkbookCellReadCache(Math.min(10000, limits.maxWindowCells * 2));
  function readWindow(window: WorkbookWindow): readonly WorkbookCell[] {
    if (Object.keys(window).some(key => !["sheetId", "row", "column", "rows", "columns"].includes(key))
      || ![window.row, window.column, window.rows, window.columns].every(Number.isSafeInteger)
      || window.row < 0 || window.column < 0 || window.rows <= 0 || window.columns <= 0
      || window.row + window.rows > MAX_SHEET_ROWS || window.column + window.columns > MAX_SHEET_COLUMNS) invalid("Invalid workbook window.");
    checkLimit(window.rows * window.columns, limits.maxWindowCells);
    const sheet = sheets.get(window.sheetId); if (!sheet) invalid("A workbook query references an unknown worksheet.");
    const cells: WorkbookCell[] = [];
    for (let row = Math.floor(window.row / CHUNK_ROWS); row <= Math.floor((window.row + window.rows - 1) / CHUNK_ROWS); row++) {
      for (let column = Math.floor(window.column / CHUNK_COLUMNS); column <= Math.floor((window.column + window.columns - 1) / CHUNK_COLUMNS); column++) {
        const chunk = sheet.get(row * (MAX_SHEET_COLUMNS / CHUNK_COLUMNS) + column);
        for (const source of chunk?.readWindow(window) ?? []) cells.push(decodedCells.read(window.sheetId, source));
      }
    }
    cells.sort((a, b) => a.row - b.row || a.column - b.column);
    return Object.freeze(cells);
  }
  function getCell(sheetId: string, row: number, column: number): WorkbookCell | undefined {
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || row < 0 || column < 0 || row >= MAX_SHEET_ROWS || column >= MAX_SHEET_COLUMNS) invalid("Invalid workbook window.");
    const sheet = sheets.get(sheetId); if (!sheet) invalid("A workbook query references an unknown worksheet.");
    const known = decodedCells.get(sheetId, row, column); if (known) return known;
    const chunk = sheet.get(Math.floor(row / CHUNK_ROWS) * (MAX_SHEET_COLUMNS / CHUNK_COLUMNS) + Math.floor(column / CHUNK_COLUMNS));
    const cell = chunk?.getCell(row, column);
    return cell ? decodedCells.read(sheetId, cell) : undefined;
  }
  const model: WorkbookModel = Object.freeze({
    kind: "workbook", snapshot: () => snapshot, getNode: (nodeId: string) => content?.getNode(nodeId),
    readWindow,
    getAsset(path: string, maxBytes = documentLimits.maxFileBytes): Uint8Array | undefined {
      if (!Number.isSafeInteger(maxBytes) || maxBytes < 1) invalid("Workbook asset byte limits must be positive safe integers.");
      if (!assetPaths.has(path)) return undefined;
      const bytes = files.get(path)!; checkLimit(bytes.byteLength, maxBytes); return new Uint8Array(bytes);
    },
    resolveReference: references.resolve.bind(references),
    getCell,
    serialize: () => { const result = new Map(Array.from(files, ([path, bytes]) => [path, new Uint8Array(bytes)] as const)); registerSerializedWorkbook(result, model); return result; },
  });
  registerWorkbookSource(model, { files, chunks: chunkPaths, classes, bindingKey,
    ...(stylesheetNodes === undefined ? {} : { stylesheetNodes }),
    ...(contentCssNodes === undefined ? {} : { contentCssNodes }),
    releaseReads() { decodedCells.clear(); for (const chunk of chunks) chunk.index.releaseText(); },
    limits: documentLimits, workbookLimits: limits, ...(content ? { content } : {}) });
  modelInternals.set(model, internals);
  return model;
}

/** Advance only the revision and live annotation bindings of an already validated workbook model. */
export function rebaseWorkbookModel(previous: WorkbookModel, revision: number): WorkbookModel {
  const internals = modelInternals.get(previous);
  const source = workbookSource(previous);
  if (!internals || !source) invalid("Rebasing requires an owned workbook model.");
  const prevSnapshot = previous.snapshot();
  const manifest = freeze({ ...prevSnapshot.manifest, revision });
  const annotationsChanged = prevSnapshot.annotations.some(
    (annotation) => annotation.status !== "needs_reanchor" && annotation.baseRevision !== revision,
  );
  const annotations = freeze(
    annotationsChanged
      ? prevSnapshot.annotations.map((annotation) =>
          annotation.status === "needs_reanchor" ? annotation : { ...annotation, baseRevision: revision },
        )
      : prevSnapshot.annotations,
  );
  const files = new Map(source.files);
  files.set("manifest.json", encode(JSON.stringify(manifest)));
  if (annotationsChanged) files.set(manifest.annotations, encode(JSON.stringify(annotations)));
  let total = 0;
  for (const bytes of files.values()) {
    checkLimit(bytes.byteLength, internals.limits.maxFileBytes);
    total += bytes.byteLength;
  }
  checkLimit(total, internals.limits.maxPackageBytes);
  const snapshot: WorkbookSnapshot = freeze({
    manifest,
    metadata: prevSnapshot.metadata,
    annotations,
    styles: prevSnapshot.styles,
    ...(prevSnapshot.content ? { content: prevSnapshot.content } : {}),
  });
  return assembleWorkbookModel(snapshot, files, internals);
}

/** Receives an isolated package copy. Indexed chunks take sole ownership of their
 * stored bytes; the remaining map retains only non-chunk package files. */
export function openWorkbookModel(files: Map<string, Uint8Array>, manifest: WorkbookManifest, documentLimits: DocumentReadLimits, inputLimits?: Partial<WorkbookReadLimits>, previous?: WorkbookModel): WorkbookModel {
  const steps = openWorkbookModelSteps(files, manifest, documentLimits, inputLimits, previous);
  for (;;) { const next = steps.next(); if (next.done) return next.value ?? invalid("Workbook model loading did not complete."); }
}

/** Chunk checkpoints keep candidate validation private until the final model is
 * registered. The synchronous reader consumes these exact same steps. The
 * optional digest memo belongs solely to the current transaction serializer;
 * public opens never supply it or borrow its private byte identities. */
export function* openWorkbookModelSteps(files: Map<string, Uint8Array>, manifest: WorkbookManifest, documentLimits: DocumentReadLimits, inputLimits?: Partial<WorkbookReadLimits>, previous?: WorkbookModel, ownedChunkDigests?: WeakMap<Uint8Array, string>): Generator<{ completed: number; total: number }, WorkbookModel | undefined> {
  const limits = readLimits(inputLimits);
  const prior = previous ? workbookSource(previous) : undefined, priorSnapshot = previous?.snapshot(), priorStyles = priorSnapshot?.styles;
  const reuseMetadata =
    previous !== undefined &&
    prior !== undefined &&
    manifest.metadata === priorSnapshot!.manifest.metadata &&
    files.get(manifest.metadata) === prior.files.get(manifest.metadata);
  const metadata = (reuseMetadata
    ? priorSnapshot!.metadata
    : parseContract("document-metadata", readJson(files, manifest.metadata))) as ReturnType<
    typeof parseContract<"document-metadata">
  >;
  if (!("workbook" in metadata)) invalid("Manifest kind and workbook metadata must match.");
  const reuseAnnotations =
    previous !== undefined &&
    prior !== undefined &&
    manifest.annotations === priorSnapshot!.manifest.annotations &&
    files.get(manifest.annotations) === prior.files.get(manifest.annotations);
  const annotations = (reuseAnnotations
    ? priorSnapshot!.annotations
    : parseContract("annotations", readJson(files, manifest.annotations))) as ReturnType<
    typeof parseContract<"annotations">
  >;
  const priorAssets = prior ? new Map(priorSnapshot!.manifest.assets.map(asset => [asset.path, asset])) : undefined;
  validateAssets(
    prior && priorAssets
      ? manifest.assets.filter(asset => {
          const old = priorAssets.get(asset.path);
          return (
            !old ||
            old.sha256 !== asset.sha256 ||
            old.mimeType !== asset.mimeType ||
            !files.has(asset.path) ||
            files.get(asset.path) !== prior.files.get(asset.path)
          );
        })
      : manifest.assets,
    files,
  );
  const sameStylePaths =
    priorStyles !== undefined &&
    manifest.styles.length === priorStyles.length &&
    manifest.styles.every((path, index) => path === priorStyles[index]!.path);
  const reuseStyles =
    prior?.stylesheetNodes !== undefined &&
    prior.limits.maxDepth <= documentLimits.maxDepth &&
    sameStylePaths &&
    manifest.styles.every((path) => files.get(path) === prior.files.get(path));
  const cssBudget = { nodes: reuseStyles ? prior!.stylesheetNodes! : 0 }, classes = new Set<string>(reuseStyles ? prior!.classes : []);
  checkLimit(cssBudget.nodes, documentLimits.maxCssNodes);
  let canonicalStyles = true;
  const styles = reuseStyles ? priorStyles! : manifest.styles.map(path => {
    const input = readText(files, path), css = normalizeCss(input, "stylesheet", documentLimits, cssBudget);
    canonicalStyles &&= input === css;
    if (input !== css) files.set(path, encode(css));
    return { path, css };
  });
  if (!reuseStyles) {
    for (const style of styles) walk(parse(style.css), node => { if (node.type === "ClassSelector") classes.add(ident.decode(node.name)); });
  }
  const stylesheetNodes = canonicalStyles ? cssBudget.nodes : undefined;
  const { formats, cellStyleClasses, items } = validateWorkbookMetadata(metadata.workbook, classes, documentLimits.maxNodes);
  const bindingKey = JSON.stringify([[...classes].sort(), [...cellStyleClasses].sort(), [...formats].sort()]);
  const priorDescriptors = new Map(priorSnapshot?.manifest.chunks.map(chunk => [chunk.path, chunk]) ?? []);
  const canReuse = prior?.bindingKey === bindingKey && prior.limits.maxNodes <= documentLimits.maxNodes
    && prior.limits.maxDepth <= documentLimits.maxDepth;
  const reuseContent =
    manifest.content !== undefined &&
    prior?.content !== undefined &&
    prior.contentCssNodes !== undefined &&
    prior.limits.maxNodes <= documentLimits.maxNodes &&
    prior.limits.maxDepth <= documentLimits.maxDepth &&
    prior.limits.maxCssNodes <= documentLimits.maxCssNodes &&
    manifest.content === priorSnapshot!.manifest.content &&
    files.get(manifest.content) === prior.files.get(manifest.content) &&
    sameStylePaths &&
    samePlainValue(manifest.assets, priorSnapshot!.manifest.assets) &&
    manifest.assets.every((asset) => files.get(asset.path) === prior.files.get(asset.path));
  let content: ParsedHtml | undefined;
  let contentCssNodes: number | undefined;
  if (manifest.content !== undefined) {
    if (reuseContent) {
      checkLimit(cssBudget.nodes += prior!.contentCssNodes!, documentLimits.maxCssNodes, "maxCssNodes", "inline CSS");
      content = prior!.content!;
      contentCssNodes = prior!.contentCssNodes!;
    } else {
      const beforeContent = cssBudget.nodes;
      content = parseHtml(readText(files, manifest.content), { kind: "workbook-content", entrypoint: manifest.content, styles: manifest.styles, assets: manifest.assets }, files, documentLimits, cssBudget);
      contentCssNodes = cssBudget.nodes - beforeContent;
    }
  }
  validateWorkbookContent(metadata.workbook, manifest, annotations, content, classes, documentLimits.maxNodes, items);
  const sheets = new Map(metadata.workbook.sheets.map(sheet => [sheet.sheetId, new Map<number, ChunkIndex>()]));
  const chunks: { path: string; index: ChunkIndex }[] = [], formulas = createFormulaTemplatePool(limits.maxFormulaTemplates, limits.maxFormulaKeyCodeUnits);
  const textCache = new WorkbookChunkTextCache();
  let cellCount = 0, formulaCount = 0;
  for (const chunk of manifest.chunks) {
    const sheet = sheets.get(chunk.sheetId), key = chunk.row / CHUNK_ROWS * (MAX_SHEET_COLUMNS / CHUNK_COLUMNS) + chunk.column / CHUNK_COLUMNS;
    if (!sheet || sheet.has(key)) invalid("Workbook chunks must have unique positions on existing worksheets.");
    const bytes = files.get(chunk.path);
    if (!bytes) invalid("Workbook chunk bytes do not match their digest.");
    checkLimit(bytes.byteLength, documentLimits.maxFileBytes);
    // Public buffers always hash. A transaction-owned immutable buffer can
    // reuse its serializer's digest, still checked against the descriptor.
    // A matching prior digest can then retain private bytes/index; mutable
    // public input never becomes its own identity proof.
    const sameDigest = priorDescriptors.get(chunk.path)?.sha256 === chunk.sha256;
    const unchanged = prior?.files.get(chunk.path) === bytes && sameDigest;
    if (!unchanged && (ownedChunkDigests?.get(bytes) ?? assetDigest(bytes)) !== chunk.sha256) invalid("Workbook chunk bytes do not match their digest.");
    const ownedBytes = sameDigest ? prior!.files.get(chunk.path)! : bytes;
    if (sameDigest) files.set(chunk.path, ownedBytes);
    const known = canReuse && sameDigest ? prior.chunks.get(chunk.path) : undefined;
    const samePosition = known && known.position.sheetId === chunk.sheetId && known.position.row === chunk.row && known.position.column === chunk.column;
    const index = samePosition ? known : indexWorkbookChunk(ownedBytes, chunk, documentLimits.maxFileBytes, { takeOwnership: true, formulas, textCache, cssClasses: classes, cellStyleClasses, numberFormats: formats, maxNodes: documentLimits.maxNodes, maxDepth: documentLimits.maxDepth });
    if (samePosition) for (const expression of index.formulaTemplates) formulas.include(expression);
    cellCount += index.cellCount; formulaCount += index.formulaCount;
    checkLimit(cellCount, limits.maxCells); checkLimit(formulaCount, limits.maxFormulas);
    sheet.set(key, index); chunks.push({ path: chunk.path, index });
    yield { completed: chunks.length, total: manifest.chunks.length };
  }
  const chunkPaths = new Map(chunks.map(chunk => [chunk.path, chunk.index]));
  const assetPaths = new Set(manifest.assets.map(asset => asset.path));
  const references = workbookReferences(metadata.workbook);
  const snapshot: WorkbookSnapshot = freeze({ manifest, metadata, annotations, styles, ...(content ? { content: { path: manifest.content!, html: content.html } } : {}) });
  const internals: WorkbookModelInternals = {
    sheets,
    chunks,
    chunkPaths,
    assetPaths,
    references,
    classes,
    bindingKey,
    ...(stylesheetNodes === undefined ? {} : { stylesheetNodes }),
    ...(contentCssNodes === undefined ? {} : { contentCssNodes }),
    ...(content ? { content } : {}),
    limits: documentLimits,
    workbookLimits: limits,
  };
  const model = assembleWorkbookModel(snapshot, files, internals);
  for (const sheet of metadata.workbook.sheets) for (const table of sheet.tables ?? []) if (table.header) {
    for (const [index, column] of table.columns.entries()) {
      const cell = model.readWindow({ sheetId: sheet.sheetId, row: table.range.from.row, column: table.range.from.column + index, rows: 1, columns: 1 })[0];
      if (cell?.formula || cell?.value.type !== "text" || cell.value.value !== column.name) invalid("A table column name must match its constant text header cell.");
    }
  }
  const reuseEncoded = (path: string, encoded: Uint8Array): Uint8Array => {
    const prev = prior?.files.get(path);
    return sameBytes(prev, encoded) ? prev! : encoded;
  };
  if (content && !(reuseContent && files.get(manifest.content!) === prior!.files.get(manifest.content!)))
    files.set(manifest.content!, reuseEncoded(manifest.content!, encode(content.html)));
  if (!(prior && files.get("manifest.json") === prior.files.get("manifest.json") && samePlainValue(manifest, priorSnapshot!.manifest)))
    files.set("manifest.json", reuseEncoded("manifest.json", encode(JSON.stringify(manifest))));
  if (!reuseMetadata)
    files.set(manifest.metadata, reuseEncoded(manifest.metadata, encode(JSON.stringify(metadata))));
  if (!reuseAnnotations)
    files.set(manifest.annotations, reuseEncoded(manifest.annotations, encode(JSON.stringify(annotations))));
  let total = 0;
  for (const bytes of files.values()) { checkLimit(bytes.byteLength, documentLimits.maxFileBytes); total += bytes.byteLength; }
  checkLimit(total, documentLimits.maxPackageBytes);
  return model;
}
