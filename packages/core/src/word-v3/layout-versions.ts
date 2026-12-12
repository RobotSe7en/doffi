import type { ItemId, OpEnvelope } from "../kernel/types.js";
import type { WordTextIndex } from "./block-projection.js";
import type { WordChunkView } from "./types.js";

interface Source {
  readonly view: WordChunkView;
  readonly index: WordTextIndex;
}

/** The immutable view is rebuilt on every worker projection. Only a renderer
 * that actually measures the source asks for identities. A new baseline,
 * unknown operation or structural change starts a fresh set of identities.
 * Neither these identities nor any history of views enter the package. */
export class WordLayoutVersions {
  private readonly cache = new WeakMap<WordChunkView, readonly symbol[]>();

  forView(view: WordChunkView): readonly symbol[] {
    let versions = this.cache.get(view);
    if (!versions) {
      versions = Object.freeze(new Array<symbol>(view.blocks.length).fill(Symbol()));
      this.cache.set(view, versions);
    }
    return versions;
  }

  /** Carry safe top-level identities across any number of unpainted
   * transactions. Locate new items after insertion, old items before
   * deletion. Nested table paragraphs and ambiguous spans are conservative. */
  advance(before: Source, after: Source, ops: readonly OpEnvelope[]): void {
    const previous = this.cache.get(before.view);
    if (!previous || !ops.length || previous.length !== after.view.blocks.length) return;
    let next: symbol[] | undefined;
    let length = before.index.length;
    const touch = (source: Source, item: ItemId, count: number): boolean => {
      const first = source.index.locate(item);
      const last = count === 1 ? first : source.index.locate({ actor: item.actor, seq: item.seq + count - 1 });
      if (!first || first.deleted || !last || last.deleted || last.offset !== first.offset + count - 1) return false;
      const index = source.view.blocks.findIndex(
        (block) =>
          block.from !== undefined && block.to !== undefined && block.from <= first.offset && last.offset < block.to,
      );
      if (index < 0 || before.view.blocks[index]!.nodeId !== after.view.blocks[index]!.nodeId) return false;
      next ??= previous.slice();
      next[index] = Symbol();
      return true;
    };
    for (const op of ops) {
      if (op.branchId !== "main") continue;
      const payload = op.payload;
      switch (payload.kind) {
        case "text-insert":
          if (!touch(after, op.opId, payload.text.length)) return;
          length += payload.text.length;
          break;
        case "text-delete":
        case "text-restore":
          for (const span of payload.spans) {
            const removing = payload.kind === "text-delete";
            if (!touch(removing ? before : after, span.start, span.length)) return;
            length += removing ? -span.length : span.length;
          }
          break;
        // Local decisions include the actual accepted main operations.
        // The companion decision/alias metadata does not change block style.
        case "suggestion-status":
          break;
        case "map-set":
          if (!payload.key.startsWith("word-item-alias:") && !payload.key.startsWith("word-command:")) return;
          break;
        default:
          return;
      }
    }
    if (length === after.index.length) this.cache.set(after.view, next ? Object.freeze(next) : previous);
  }
  invalidate(view: WordChunkView): void {
    this.cache.delete(view);
  }
}
