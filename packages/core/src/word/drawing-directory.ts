import type { WordDrawing } from "../contracts/word-drawing.js";
import type { WordChunkView, WordNodeView, WordSourceNode } from "./types.js";
import type { DeepReadonly } from "../runtime.js";

/** Only selection-pane fields. Geometry, chart data, image bytes and stories stay cold. */
export interface DrawingEntry {
  readonly chunkId: string;
  readonly nodeId: string;
  readonly kind: WordDrawing["kind"];
  readonly name?: string;
  readonly parentId?: string;
  readonly storyRootId?: string;
  readonly layout: { readonly hidden?: boolean; readonly zOrder?: number };
}

export function drawingEntry(
  drawing: DeepReadonly<WordDrawing>,
  chunkId: string,
  parentId?: string,
  storyRootId?: string,
): DrawingEntry {
  const {
    nodeId,
    kind,
    name,
    layout: { hidden, zOrder },
  } = drawing;
  return {
    chunkId,
    nodeId,
    kind,
    ...(name !== undefined ? { name } : {}),
    ...(parentId ? { parentId } : {}),
    ...(storyRootId ? { storyRootId } : {}),
    layout: { ...(hidden !== undefined ? { hidden } : {}), ...(zOrder !== undefined ? { zOrder } : {}) },
  };
}

const summaries = new WeakMap<WordChunkView, readonly DrawingEntry[]>();
export function drawingEntries(view: WordChunkView): readonly DrawingEntry[] {
  const cached = summaries.get(view);
  if (cached) return cached;
  const definitions = new Map<string, WordDrawing>();
  for (const record of view.records)
    if (record.field === "drawings") {
      const value = record.value as unknown as WordDrawing;
      definitions.set(value.nodeId, value);
    }
  const entries: DrawingEntry[] = [];
  const source = (node: WordSourceNode, storyRootId?: string, parentId?: string): void => {
    if (node.kind !== "element") return;
    const id = node.attributes["data-node-id"],
      drawing = id && definitions.get(id);
    if (drawing) entries.push(drawingEntry(drawing, view.chunkId, parentId, storyRootId));
    for (const child of node.children) source(child, storyRootId, drawing ? drawing.nodeId : parentId);
  };
  const visit = (node: WordNodeView, root?: string): void => {
    const storyRootId = node.kind === "story" ? node.nodeId : root;
    if (node.properties.opaque) source(node.properties.opaque as unknown as WordSourceNode, storyRootId);
    for (const run of node.runs ?? []) if (run.embed) source(run.embed.source, storyRootId);
    for (const child of node.children) visit(child, storyRootId);
  };
  if (definitions.size) {
    for (const block of view.blocks) visit(block);
    for (const node of view.nodes.values()) if (node.kind === "story" && !view.blocks.includes(node)) visit(node);
  }
  summaries.set(view, entries);
  return entries;
}
