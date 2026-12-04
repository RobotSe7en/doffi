import { expect, it, vi } from "vitest";
import { createWordDocument, createWordChunkPlan, openDocument, createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { WordV3Selection } from "../src/word-v3/selection.js";
import { WordV3Commands } from "../src/word-v3/commands.js";
import * as digest from "../../core/dist/document/assets.js";
async function setup(count = 501) {
  const enc = new TextEncoder(), dec = new TextDecoder(), files = new Map(createWordDocument({ documentId: "selection" }));
  files.set("content.html", enc.encode(dec.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: count }, (_, i) => `<p data-node-id="p${i}">中文𠀀-${i}</p>`).join(""))));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snap of plan.snapshots) await store.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), 0);
  const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); return { session, store };
}
it("selects 501 cold logical blocks and copies precise UTF-16 without any DOM or SHA", async () => {
  const { session, store } = await setup(), reads = vi.spyOn(store, "readChunk"), sha = vi.spyOn(digest, "assetDigest"), selection = new WordV3Selection(session);
  await selection.selectAll(); expect(reads).toHaveBeenCalledTimes(1);
  expect(selection.clipboardText()).toBeUndefined();
  expect(await selection.text()).toBe(Array.from({ length: 501 }, (_, i) => `中文𠀀-${i}`).join("\n"));
  expect(selection.clipboardText()).toBe(await selection.text()); expect(sha).not.toHaveBeenCalled();
  sha.mockRestore(); await session.dispose();
});
it("keeps permanent selection endpoints while human inserts before them", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session);
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 2 }, { chunkId: "s0.c0", nodeId: "p0", offset: 4 });
  await session.insertText("p0", 0, "前"); expect(selection.range?.anchor.offset).toBe(3); expect(selection.range?.focus.offset).toBe(5); expect(await selection.text()).toBe("𠀀");
  await session.dispose();
});
it("deletes across cold blocks and paragraph boundaries in one compensating undo step", async () => {
  const { session } = await setup(3), selection = new WordV3Selection(session); await session.ensureChunksLoaded(["s0.c2"]);
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 2 }, { chunkId: "s0.c2", nodeId: "p2", offset: 4 });
  const before = await selection.text(); await selection.delete(); expect((await session.readParagraph("p0")).text).toBe("中文-2");
  expect(await session.undo()).toBe(true); expect((await session.readParagraph("p0")).text).toBe("中文𠀀-0"); expect(session.getChunk("s0.c2")!.nodes.get("p2")!.text).toBe("中文𠀀-2");
  expect(before).toBe("𠀀-0\n中文𠀀-1\n中文𠀀"); await session.dispose();
});
it("routes typography, table, revision and permanent annotation commands through the session", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session), commands = new WordV3Commands(session, selection, work => work());
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 2 });
  await commands.format({ bold: true, eastAsia: '"宋体"', ascii: '"Arial"', hAnsi: '"Arial"', cs: '"Noto Sans"' });
  expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.some(r => r.marks.bold)).toBe(true);
  const anchor = await session.createTextAnchor("p0", 0, 2), id = await commands.addAnnotation(anchor, "old"); await commands.updateAnnotation(id, { body: "new", status: "resolved" });
  expect(session.getAnnotations()[0]).toMatchObject({ annotationId: id, body: "new", status: "resolved" });
  const table = await commands.insertTable("p0", 2, 2); await commands.setTableColumnWidths(table, [90, 120]); await commands.undo(); await commands.redo();
  await commands.removeAnnotation(id); expect(session.getAnnotations()).toHaveLength(0); await session.dispose();
});

it("moves a permanent endpoint out of an undone split paragraph", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session), id = await session.splitParagraph("p0", 2);
  selection.set({ chunkId: "s0.c0", nodeId: id, offset: 1 });
  await session.undo(); expect(selection.range?.focus).toMatchObject({ nodeId: "p0", offset: 3 });
  await session.redo(); expect(selection.range?.focus.nodeId).toBe(id); await session.dispose();
});
