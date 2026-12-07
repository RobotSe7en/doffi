import { DocumentEdit } from "../document/edit.js";
import { parseHtml } from "../document/html.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { removeWordCells, rejectWordGridInsertion } from "../session/word-cell-revisions.js";
import { removeWordRows } from "../session/word-row-revisions.js";
import type { WordMetadata } from "../contracts/word.js";
import type { WordRevision } from "../contracts/word-revision.js";
import { wordNodeHtml } from "./block-projection.js";
import type { WordChunkView, WordNodeView, WordStyles } from "./types.js";
export interface WordTableReviewResult {
  readonly tableId: string;
  readonly removed: readonly string[];
  readonly nodes: readonly {
    nodeId: string;
    parentId: string | null;
    position: string;
    tagName: string;
    attributes: Readonly<Record<string, string>>;
  }[];
  readonly table: WordMetadata["tables"][number];
}
/** Reuse the existing grid/revision editor on only affected tables. This does
* not open a V1 model, fetch resources, hash assets or parse the whole book. */
export function reviewWordTableStructures(view: WordChunkView, styles: WordStyles, revisions: readonly WordRevision[], selected: readonly WordRevision[], decision: "accept" | "reject", allocate: () => string): readonly WordTableReviewResult[] {
  const remove = (revision: WordRevision): boolean => decision === "accept" ? ["rowDelete", "cellDelete"].includes(revision.kind) : ["rowInsert", "cellInsert"].includes(revision.kind), rowIds = new Set(selected.filter(r => r.kind.startsWith("row") && remove(r)).map(r => r.nodeId)), cellIds = new Set(selected.filter(r => r.kind.startsWith("cell") && remove(r)).map(r => r.nodeId)), grids = selected.filter(r => decision === "reject" && r.kind === "format" && r.property === "tableGrid"), results: WordTableReviewResult[] = [];
  const descendants = (node: WordNodeView): WordNodeView[] => [node, ...node.children.flatMap(descendants)];
  for (const table of view.nodes.values())
    if (table.kind === "table") {
      const before = descendants(table), ids = new Set(before.map(n => n.nodeId));
      if (![...rowIds, ...cellIds, ...grids.map(r => r.nodeId)].some(id => ids.has(id)))
        continue;
      const record = view.records.find(r => r.field === "tables" && (r.value as {
        nodeId?: string;
      }).nodeId === table.nodeId), source = (record?.value ?? { nodeId: table.nodeId, grid: table.properties.grid }) as unknown as WordMetadata["tables"][number], info = { ...source, grid: [...(table.properties.grid as number[] ?? source.grid)], ...(source.continuationFormats ? { continuationFormats: source.continuationFormats.map(value => ({ ...value })) } : {}) }, word = { ...styles.word.metadata.word, tables: [info], revisions: [...revisions] } as WordMetadata;
      const html = `<!doctype html><html><head><meta charset="utf-8"></head><body><article data-node-id="word-review-root" data-office-kind="document">${wordNodeHtml(table)}</article></body></html>`, manifest = { kind: "document" as const, entrypoint: "content.html", styles: [], assets: Object.values(styles.word.assets).map(({ path, mimeType, sha256 }) => ({ path, mimeType, sha256 })) };
      // The HTML parser checks declared references, without reading asset bytes.
      const files = new Map(manifest.assets.map(asset => [asset.path, new Uint8Array(0)])), limits = DEFAULT_DOCUMENT_READ_LIMITS, parsed = parseHtml(html, manifest, files, limits, { nodes: 0 }), created = new Set<string>(), edit = new DocumentEdit({ files, snapshot: { html: parsed.html, manifest, metadata: {} }, html: parsed }, limits, () => {
        const id = allocate();
        created.add(id);
        return id;
      }), current = () => edit.parseCurrent(files).parsed;
      removeWordRows(word, edit, current, rowIds, limits);
      for (const revision of grids)
        if (revision.nodeId === table.nodeId)
          rejectWordGridInsertion(word, edit, current, revision, limits);
      removeWordCells(word, edit, current, cellIds, limits);
      const after = current(), structural = new Set(["table", "thead", "tbody", "tfoot", "tr", "td", "th", "p", "h1", "h2", "h3", "h4", "h5", "h6"]), nodes = after.nodeIds().flatMap(nodeId => {
        const node = after.peekNode(nodeId)!;
        if (!structural.has(node.tagName) || !ids.has(nodeId) && !created.has(nodeId))
          return [];
        const parent = node.parentNodeId === "word-review-root" ? null : node.parentNodeId, siblings = parent ? after.peekNode(parent)!.childNodeIds : [];
        return [{ nodeId, parentId: parent, position: String(siblings.indexOf(nodeId)).padStart(8, "0"), tagName: node.tagName, attributes: node.attributes }];
      });
      results.push({ tableId: table.nodeId, removed: before.filter(node => !after.hasNode(node.nodeId)).map(node => node.nodeId), nodes, table: info });
    }
  return results;
}
