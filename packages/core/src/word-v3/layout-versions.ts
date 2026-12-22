import type { ItemId, OpEnvelope } from "../kernel/types.js";
import type { WordTextIndex } from "./block-projection.js";
import type { WordChunkView, WordNodeView } from "./types.js";

interface Source {
  readonly view: WordChunkView;
  readonly index: WordTextIndex;
}

/** Only measured views need identities. No history of views enters the package. */
export class WordLayoutVersions {
  private readonly cache = new WeakMap<WordChunkView, readonly symbol[]>();

  forView(view: WordChunkView): readonly symbol[] {
    let versions = this.cache.get(view);
    if (!versions) {
      versions = Object.freeze(view.blocks.map(() => Symbol()));
      this.cache.set(view, versions);
    }
    return versions;
  }

  /** Carry unchanged ends through unpainted edits. Read deletions in the old
   * projection and insertions in the new one, including paragraph delimiters. */
  advance(before: Source, after: Source, ops: readonly OpEnvelope[]): void {
    const previous = this.cache.get(before.view);
    if (!previous || !ops.length) return;
    const dirty = new Set<string>(), nodes = new Set<string>(), revisions = new Set<string>();
    let length = before.index.length;
    const touch = (source: Source, start: ItemId, end: ItemId, count?: number): boolean => {
      const first = source.index.locate(start), last = source.index.locate(end);
      if (!first || first.deleted || !last || last.deleted || last.offset < first.offset ||
          count !== undefined && last.offset !== first.offset + count - 1) return false;
      const intersects = (node: WordNodeView): boolean =>
        node.from !== undefined && node.from - 1 <= last.offset && first.offset <= node.to! ||
        node.children.some(intersects);
      for (const block of source.view.blocks) if (intersects(block)) dirty.add(block.nodeId);
      return true;
    };
    const span = (source: Source, start: ItemId, count: number) =>
      touch(source, start, { actor: start.actor, seq: start.seq + count - 1 }, count);
    for (const op of ops) {
      if (op.branchId !== "main") continue;
      const payload = op.payload;
      switch (payload.kind) {
        case "text-insert":
          if (!span(after, op.opId, payload.text.length)) return;
          length += payload.text.length;
          break;
        case "text-delete":
        case "text-restore":
          for (const part of payload.spans) {
            const removing = payload.kind === "text-delete";
            if (!span(removing ? before : after, part.start, part.length)) return;
            length += removing ? -part.length : part.length;
          }
          break;
        case "mark":
          if (!touch(after, payload.start, payload.end)) return;
          break;
        case "suggestion-status":
          break;
        case "map-set":
        case "map-delete": {
          const { key, nodeId } = payload;
          if (key === "annotation" || key === "record:documentOptions:trackChanges" || key.startsWith("word-item-alias:") || key.startsWith("word-command:")) break;
          if (key.startsWith("record:revisions:") || key.startsWith("record:review:")) {
            for (const source of [before, after]) {
              const record = source.view.nodes.get(nodeId)?.properties[key] as { value: { nodeId: string; revision?: { nodeId: string } } } | undefined;
              if (record) revisions.add(record.value.revision?.nodeId ?? record.value.nodeId);
            }
            break;
          }
          // Root registers can affect any block (fields, styles, stories).
          if (key.startsWith("record:") || before.view.nodes.get(nodeId)?.kind === "section-slice") return;
          nodes.add(nodeId);
          break;
        }
        case "tree-create":
        case "tree-delete":
        case "tree-move":
          nodes.add(payload.nodeId);
          break;
      }
    }
    if (length !== after.index.length) return;
    if (nodes.size || revisions.size) {
      // A move may invalidate two different table owners. Inline revisions
      // are owned by the paragraph containing their wrapper in either view.
      const affected = (node: WordNodeView): boolean =>
        nodes.has(node.nodeId) || revisions.has(node.nodeId) ||
        !!(revisions.size && node.runs?.some(run => run.path.some(p => revisions.has(p.attributes["data-node-id"]!)))) ||
        node.children.some(affected);
      for (const source of [before, after])
        for (const block of source.view.blocks) if (affected(block)) dirty.add(block.nodeId);
    }
    const old = before.view.blocks, blocks = after.view.blocks;
    let prefix = 0, suffix = 0;
    while (prefix < old.length && old[prefix]!.nodeId === blocks[prefix]?.nodeId) prefix++;
    while (suffix < Math.min(old.length, blocks.length) - prefix &&
      old[old.length - 1 - suffix]!.nodeId === blocks[blocks.length - 1 - suffix]!.nodeId) suffix++;
    const next = blocks.map((block, i) => {
      if (!dirty.has(block.nodeId)) {
        if (i < prefix) return previous[i]!;
        if (i >= blocks.length - suffix) return previous[old.length - blocks.length + i]!;
      }
      return Symbol();
    });
    this.cache.set(after.view, Object.freeze(next));
  }
  invalidate(view: WordChunkView): void {
    this.cache.delete(view);
  }
}
