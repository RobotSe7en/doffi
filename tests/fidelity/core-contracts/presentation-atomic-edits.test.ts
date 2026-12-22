import { afterEach, expect, it, vi } from "vitest";
import { createPresentationSource } from "../../../packages/core/src/presentation/create-presentation.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { createPresentationChunkPlan, createPresentationKernelSession, slideNodeHtml } from "../../../packages/core/src/presentation/index.js";
import type { PresentationAtomicEdit } from "../../../packages/core/src/presentation/index.js";
import { InMemoryChunkStore } from "../../../packages/core/src/chunk-package/memory-store.js";
import { encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import * as digest from "../../../packages/core/src/document/assets.js";
afterEach(() => vi.restoreAllMocks());
async function fixture() {
  const plan = createPresentationChunkPlan(openDocument(new Map(createPresentationSource({ documentId: "atomic-presentation" })), { kind: "presentation" }));
  const store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock)));
  const session = createPresentationKernelSession({ actorId: "atomic-human", store, clientOptions: { inlineFallback: true } }); await session.open();
  const chunkId = session.getSlides()[0]!.chunkId;
  const a = { chunkId, nodeId: await session.insertTextBox(chunkId, "AB远CD", { x: 10, y: 20, width: 100, height: 40 }) };
  const b = { chunkId, nodeId: await session.insertTextBox(chunkId, "第二个", { x: 30, y: 40, width: 100, height: 40 }) };
  return { session, chunkId, a, b, node: (id: string) => session.getSlide(chunkId)!.nodes.get(id)! };
}
it("commits multi-object transforms once and compensates the entire batch with one undo/redo", async () => {
  const { session, a, b, node } = await fixture(), applied = vi.spyOn(session.client, "applyLocalOps"), sha = vi.spyOn(digest, "assetDigest");
  try {
    await session.applyAtomicEdits([{ kind: "setObjectProperties", target: a, properties: { x: 50, rotation: 30 } }, { kind: "setObjectProperties", target: b, properties: { y: 70 } }]);
    expect(applied).toHaveBeenCalledTimes(1); expect(node(a.nodeId).properties.x).toBe(50); expect(node(b.nodeId).properties.y).toBe(70);
    await session.undo(); expect(node(a.nodeId).properties.x).toBe(10); expect(node(b.nodeId).properties.y).toBe(40);
    await session.redo(); expect(node(a.nodeId).properties.x).toBe(50); expect(node(b.nodeId).properties.y).toBe(70); expect(sha).not.toHaveBeenCalled();
  } finally { await session.dispose(); }
});
it("rejects an invalid later command before any mutation, event or undo entry", async () => {
  const { session, a, b, node } = await fixture(), applied = vi.spyOn(session.client, "applyLocalOps"), changed = vi.fn(), off = session.onChange(changed);
  try {
    await expect(session.applyAtomicEdits([{ kind: "setObjectProperties", target: a, properties: { x: 99 } }, { kind: "setObjectProperties", target: b, properties: { width: -1 } }])).rejects.toMatchObject({ code: "InvalidOperation" });
    expect(applied).not.toHaveBeenCalled(); expect(changed).not.toHaveBeenCalled(); expect(node(a.nodeId).properties.x).toBe(10);
    await session.undo(); expect(session.getSlide(a.chunkId)!.nodes.has(b.nodeId)).toBe(false);
  } finally { off(); await session.dispose(); }
});
it("replaces discontiguous original fragments atomically while retaining intervening concurrent text", async () => {
  const { session, a, node } = await fixture();
  try {
    // Selection originally covered BC; a remote insertion now lies between B/C.
    await session.applyAtomicEdits([{ kind: "replaceText", target: a, from: 3, to: 4, text: "" }, { kind: "replaceText", target: a, from: 1, to: 2, text: "" }, { kind: "replaceText", target: a, from: 1, to: 1, text: "新" }]);
    expect(node(a.nodeId).text).toBe("A新远D"); await session.undo(); expect(node(a.nodeId).text).toBe("AB远CD"); await session.redo(); expect(node(a.nodeId).text).toBe("A新远D");
    await expect(session.applyAtomicEdits([{ kind: "replaceText", target: a, from: 0, to: 2, text: "" }, { kind: "replaceText", target: { nodeId: a.nodeId, chunkId: a.chunkId }, from: 1, to: 3, text: "" }])).rejects.toThrow("overlap"); expect(node(a.nodeId).text).toBe("A新远D");
  } finally { await session.dispose(); }
});
it("preserves pending group transforms during ungroup and rejects nested ungroup before mutation", async () => {
  const { session, chunkId, a, b, node } = await fixture();
  try {
    const group = { chunkId, nodeId: await session.groupObjects(chunkId, [a.nodeId, b.nodeId]) };
    await session.applyAtomicEdits([{ kind: "setObjectProperties", target: group, properties: { x: 100 } }, { kind: "ungroupObject", target: group }]);
    expect(node(a.nodeId).properties.x).toBeCloseTo(110); expect(node(b.nodeId).properties.x).toBeCloseTo(130);
    await session.undo(); expect(node(group.nodeId).properties.x).toBe(0); expect(node(a.nodeId).parentId).toBe(group.nodeId);
    const c = await session.insertTextBox(chunkId, "C", { x: 60, y: 40, width: 100, height: 40 }), parent = await session.groupObjects(chunkId, [group.nodeId, c]);
    const applied = vi.spyOn(session.client, "applyLocalOps"), before = session.getSlide(chunkId)!;
    await expect(session.applyAtomicEdits([{ kind: "ungroupObject", target: { chunkId, nodeId: parent } }, { kind: "ungroupObject", target: group }])).rejects.toThrow("Nested groups");
    expect(applied).not.toHaveBeenCalled(); expect(session.getSlide(chunkId)).toBe(before);
  } finally { await session.dispose(); }
});
it("orders/deletes multiple selected objects and restores their exact order in one undo", async () => {
  const { session, chunkId, a, b } = await fixture(), c = { chunkId, nodeId: await session.insertTextBox(chunkId, "C", { x: 50, y: 60, width: 100, height: 40 }) };
  const order = () => session.getSlide(chunkId)!.roots[0]!.children.map(node => node.nodeId);
  try {
    const before = order(); await session.applyAtomicEdits([a, b].map(target => ({ kind: "reorderObject", target })));
    expect(order().slice(-3)).toEqual([c.nodeId, a.nodeId, b.nodeId]); await session.undo(); expect(order()).toEqual(before);
    await session.applyAtomicEdits([a, b].map(target => ({ kind: "deleteObject", target }))); expect(session.getSlide(chunkId)!.nodes.has(a.nodeId)).toBe(false); expect(session.getSlide(chunkId)!.nodes.has(b.nodeId)).toBe(false);
    await session.undo(); expect(order()).toEqual(before);
  } finally { await session.dispose(); }
});
it("applies text formatting across selected objects through one shared boundary", async () => {
  const { session, a, b, node } = await fixture(), applied = vi.spyOn(session.client, "applyLocalOps");
  const html = (id: string) => slideNodeHtml(node(id), session.getSlide(a.chunkId)!.projection);
  const commands: PresentationAtomicEdit[] = [a, b].map(target => ({ kind: "formatText", target, from: 0, to: 2, format: { bold: true, eastAsia: '"SimSun"' } }));
  try { await session.applyAtomicEdits(commands); expect(applied).toHaveBeenCalledTimes(1); expect(html(a.nodeId)).toContain("font-weight:bold"); expect(html(b.nodeId)).toContain("font-weight:bold"); await session.undo(); expect(html(a.nodeId)).not.toContain("font-weight:bold"); expect(html(b.nodeId)).not.toContain("font-weight:bold"); }
  finally { await session.dispose(); }
});
it("checks the projected source identity inside the edit queue before allocating or applying stale offsets", async () => {
  const { session, a, node } = await fixture(), before = session.getSlide(a.chunkId)!.projection, applied = vi.spyOn(session.client, "applyLocalOps");
  try {
    // The first edit is queued but has not applied when the caller derives its
    // offsets. A guard at method invocation would incorrectly accept the next.
    const first = session.insertText(a, 1, "X");
    const stale = session.applyAtomicEdits([{ kind: "replaceText", target: a, from: 1, to: 2, text: "Q" }], { expectedProjections: [before] });
    await first; await expect(stale).rejects.toMatchObject({ code: "RevisionConflict", message: "Presentation projection changed before atomic commit." });
    expect(node(a.nodeId).text).toBe("AXB远CD"); expect(applied).toHaveBeenCalledTimes(1);
    await session.applyAtomicEdits([{ kind: "replaceText", target: a, from: 2, to: 3, text: "Q" }], { expectedProjections: [session.getSlide(a.chunkId)!.projection] });
    expect(node(a.nodeId).text).toBe("AXQ远CD"); await session.undo(); expect(node(a.nodeId).text).toBe("AXB远CD");
  } finally { await session.dispose(); }
});

it("applies a transition across slides in one undo and restores each previous effect", async () => {
  const { session, chunkId } = await fixture();
  try {
    const other = await session.duplicateSlide(chunkId);
    const wipe = { wipe: "u", speed: "med", advanceOnClick: false } as const;
    const read = () => [chunkId, other].map(id => session.getSlide(id)!.roots[0]!.attributes["data-office-wipe"]);
    await session.setSlideTransition(other, wipe);
    await expect(session.setSlideTransition([chunkId, "slide.missing"], wipe)).rejects.toThrow();
    expect(read()).toEqual([undefined, "u"]);
    const applied = vi.spyOn(session.client, "applyLocalOps");
    await session.setSlideTransition([chunkId, other], { ...wipe, wipe: "none" });
    expect(applied).toHaveBeenCalledTimes(1);
    expect(read()).toEqual(["none", "none"]);
    await session.undo(); expect(read()).toEqual([undefined, "u"]);
    await session.redo(); expect(read()).toEqual(["none", "none"]);
  } finally { await session.dispose(); }
});
