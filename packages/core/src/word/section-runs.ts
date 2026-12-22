import { DocumentError } from "../errors.js";
import { DocumentSectionSchema } from "../contracts/word-page.js";
import type { DocumentSection } from "../contracts/word-page.js";
import type { WordSharedData, WordRecord, WordChunkView, WordSourceNode, WordSourceElement } from "./types.js";

/** A section is a flow boundary, not a storage boundary. Several sections
 * may share one permanent chunk and one section may span many cold chunks. */
export interface SectionStart {
  readonly chunkId: string;
  readonly nodeId?: string;
  readonly position?: string;
}
export function sectionRuns(base: WordSharedData, records: readonly WordRecord[]) {
  const edits = records.filter((record) => record.field === "sectionStarts");
  if (!edits.length && !base.sectionStarts) return;
  const order = new Map(base.chunks.map((chunk, index) => [chunk.chunkId, index]));
  const initial =
    base.sectionStarts ??
    base.metadata.sections.map((_, index) => ({
      chunkId: base.chunks.find((chunk) => chunk.sectionIndex === index)!.chunkId,
    }));
  const entries = new Map(
    base.metadata.sections.map((section, i) => [
      section.sectionId,
      { section: section as DocumentSection, start: initial[i]! as SectionStart },
    ]),
  );
  for (const record of edits) {
    const { sectionId, section, start, removed } = record.value as unknown as {
      sectionId: string;
      section: DocumentSection;
      start: SectionStart;
      removed?: boolean;
    };
    if (removed) entries.delete(sectionId);
    else {
      if (!start || !order.has(start.chunkId) || !start.nodeId || !start.position || sectionId !== section.sectionId)
        throw new DocumentError("InvalidDocument", "Invalid Word section boundary.");
      entries.set(sectionId, { section: DocumentSectionSchema.parse(section), start });
    }
  }
  if (!entries.size) throw new DocumentError("InvalidDocument", "The body must retain a Word section.");
  const sorted = [...entries.values()].sort((a, b) => {
    const p = a.start.position ?? "",
      q = b.start.position ?? "";
    return order.get(a.start.chunkId)! - order.get(b.start.chunkId)! || (p < q ? -1 : p > q ? 1 : 0);
  });
  const starts = sorted.map((entry) => entry.start);
  const indexes = new Map<string, number>();
  let index = 0;
  for (const chunk of base.chunks)
    if (chunk.sectionIndex !== undefined) {
      while (index + 1 < starts.length) {
        const next = starts[index + 1]!;
        if (order.get(next.chunkId)! > order.get(chunk.chunkId)! || (next.chunkId === chunk.chunkId && next.nodeId))
          break;
        index++;
      }
      indexes.set(chunk.chunkId, index);
    }
  return { sections: sorted.map((entry) => entry.section), starts, indexes };
}

export function sectionIndexAt(shared: WordSharedData, view: WordChunkView, nodeId: string, index: number): number {
  if (!shared.sectionStarts) return index;
  const starts = new Map<string, number>();
  for (let i = index + 1; i < shared.sectionStarts.length; i++) {
    const start = shared.sectionStarts[i]!;
    if (start.chunkId !== view.chunkId || !start.nodeId) break;
    starts.set(start.nodeId, i);
  }
  if (!starts.size) return index;
  const contains = (node: WordChunkView["blocks"][number]): boolean =>
    node.nodeId === nodeId || node.children.some(contains);
  let current = index;
  for (const block of view.blocks) {
    current = starts.get(block.nodeId) ?? current;
    if (contains(block)) return current;
  }
  return index;
}

/** Partition the source only at the explicit export boundary. A copied
 * paragraph, table or embedded run never gets new identity here. */
export function sectionShell(shared: WordSharedData, views: ReadonlyMap<string, { readonly chunkId: string; readonly blocks: readonly { readonly nodeId: string }[] }>): WordSourceNode {
  if (!shared.sectionStarts) return shared.shell;
  const starts = new Map(shared.sectionStarts.map((start, i) => [start.nodeId, i]));
  const parts = shared.metadata.sections.map((): WordSourceNode[] => []);
  for (const descriptor of shared.chunks) {
    if (descriptor.sectionIndex === undefined) continue;
    let index = descriptor.sectionIndex;
    const view = views.get(descriptor.chunkId);
    if (!view) throw new DocumentError("InvalidDocument", "Missing source section.");
    for (const node of view.blocks) {
      index = starts.get(node.nodeId) ?? index;
      parts[index]!.push({ kind: "chunks", chunkIds: [view.chunkId], nodeId: node.nodeId });
    }
  }
  const rewrite = (node: WordSourceNode): WordSourceNode => {
    if (node.kind !== "element") return node;
    if (node.attributes["data-office-story"] !== "main") return { ...node, children: node.children.map(rewrite) };
    const templates = new Map(
      node.children
        .filter((child): child is WordSourceElement => child.kind === "element")
        .map((child) => [child.attributes["data-node-id"], child]),
    );
    return {
      ...node,
      children: shared.metadata.sections.map((section, index) => {
        const prior = templates.get(section.rootNodeId);
        return {
          kind: "element",
          tagName: prior?.tagName ?? "section",
          attributes: { ...prior?.attributes, "data-node-id": section.rootNodeId },
          children: parts[index]!,
        };
      }),
    };
  };
  return rewrite(shared.shell);
}
