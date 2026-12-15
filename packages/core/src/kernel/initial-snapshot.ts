import type { KernelChunkSnapshot, KernelLwwRegisterTuple, KernelMarkKey, KernelPeritextMarkTuple, KernelTreeCheckpointNode, KernelValue } from "./types.js";
import { DocumentError } from "../errors.js";

/** Reserve the entire UTF-16 prefix before assigning any non-text identities.
 * Native import can stream properties while discovering later text leaves. */
export function createInitialChunkSnapshotBuilder({ chunkId, actorId, clock = 1 }: { chunkId: string; actorId: string; clock?: number }) {
  const parts: string[] = [], tree: [string, string | null, string, string][] = [];
  const properties = new Map<string, Map<string, { value: KernelValue; order: number }>>();
  let count = 0;
  const marks: [number, number, KernelMarkKey, KernelValue][] = [];
  let length = 0;
  return {
    appendText(text: string) {
      const chunkTextOffset = length;
      if (text) { parts.push(text); length += text.length; }
      return { startSeq: chunkTextOffset + 1, chunkTextOffset };
    },
    addTreeNode(nodeId: string, parentId: string | null, position: string, nodeKind: string) {
      tree.push([nodeId, parentId, position, nodeKind]);
    },
    setProperty(nodeId: string, key: string, value: KernelValue) {
      let node = properties.get(nodeId);
      if (!node) properties.set(nodeId, node = new Map());
      node.set(key, { value, order: node.get(key)?.order ?? ++count });
    },
    addMark(startSeq: number, endSeq: number, key: KernelMarkKey, value: KernelValue) {
      marks.push([startSeq, endSeq, key, value]);
    },
    build(): KernelChunkSnapshot {
      let seq = length;
      const nodes = tree.map(([id, parent, position, kind]): KernelTreeCheckpointNode => [id, parent, position, kind, 0, 0, ++seq, clock]);
      const propertyStart = seq;
      seq += count;
      const map = [...properties.keys()].sort().map(id => {
        const node = properties.get(id)!;
        return [id, [...node.keys()].sort().map((key): KernelLwwRegisterTuple => {
          const { order, value } = node.get(key)!;
          return [key, 0, propertyStart + order, clock, 1, value];
        })] as const;
      });
      const formatting = marks.map(([start, end, key, value]): KernelPeritextMarkTuple => {
        if (start < 1 || end < start || end > length) throw new DocumentError("InvalidOperation", "Initial mark is outside the text prefix.");
        return [0, ++seq, clock, 0, start, 0, end, key, value];
      });
      return { formatVersion: 3, chunkId, operations: [], versionVector: seq ? { [actorId]: seq } : {},
        ...(seq ? { stateCheckpoint: { actors: [actorId], clock, seen: [[0, 1, seq]],
          ...(length ? { text: { runs: [{ start: [0, 1], length, text: parts.join(""), parent: null, side: "right", leftOrigin: null, rightOrigin: null, deletions: [] }], restoredDeletions: [] } } : {}),
          ...(nodes.length ? { tree: nodes } : {}), ...(map.length ? { map } : {}), ...(formatting.length ? { marks: formatting } : {}),
        } } : {}),
      };
    },
  };
}
