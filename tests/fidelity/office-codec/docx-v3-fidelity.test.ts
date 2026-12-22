import { expect, it } from "vitest";
import { createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";

it.each([false, true])("exports built-in lists through two reopens (numbering-free import: %s)", async imported => {
  const plan = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "lists" }), { kind: "document" }));
  let store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const chunk of plan.snapshots) await store.commitChunkSnapshot(chunk.chunkId, encodeChunkSnapshot(chunk), 0);
  if (imported) {
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "unlisted", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "unlisted" });
  }
  for (let pass = 0; pass < 3; pass++) {
    const s = createWordKernelSession({ store, actorId: "list-" + pass, clientOptions: { inlineFallback: true } });
    await s.open();
    const p = s.getChunk(s.loadedChunkIds[0]!)!.blocks[0]!;
    const numberingId = pass === 0 ? "doffi-bullet" : "doffi-decimal";
    await s.setListNumbering(p.nodeId, numberingId, 1);
    if (pass === 0) await s.insertText(p.nodeId, 0, "原生列表𠀀");
    await s.flush(); await s.dispose();
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "reopen" });
    const reopened = createWordKernelSession({ store, actorId: "check", clientOptions: { inlineFallback: true } });
    await reopened.open();
    const block = reopened.getChunk(reopened.loadedChunkIds[0]!)!.blocks[0]!;
    const id = block.attributes["data-word-numbering"];
    expect(block.text!.replace(/\ufffc/g, "")).toBe("原生列表𠀀");
    expect(reopened.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === id)!.levels[1]!.format).toBe(pass === 0 ? "bullet" : "decimal");
    await reopened.dispose();
  }
});

it("persists inert hyperlinks through native reopens, partial change, clear and undo", async () => {
  const plan = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "links" }), { kind: "document" }));
  let store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const chunk of plan.snapshots) await store.commitChunkSnapshot(chunk.chunkId, encodeChunkSnapshot(chunk), 0);
  for (let pass = 0; pass < 3; pass++) {
    const session = createWordKernelSession({ store, actorId: "link-" + pass, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const node = session.getChunk(session.loadedChunkIds[0]!)!.blocks[0]!;
      if (pass === 0) {
        await session.insertText(node.nodeId, 0, "alpha beta gamma");
        await session.formatText(node.nodeId, 0, 16, { hyperlink: "https://example.com/first", bold: true });
      } else {
        const runs = node.runs!.filter(run => !run.embed);
        expect(runs.some(run => ({ ...run.sourceMarks, ...run.marks }).hyperlink === "https://example.com/first")).toBe(true);
        if (pass === 1) {
          await session.formatText(node.nodeId, 0, 5, { bold: false });
          await session.formatText(node.nodeId, 6, 10, { hyperlink: "mailto:second@example.com" });
          await session.formatText(node.nodeId, 11, 16, { hyperlink: null });
          await session.undo();
          expect(session.getChunk(session.loadedChunkIds[0]!)!.blocks[0]!.runs!.some(run => run.text.includes("gamma") && ({ ...run.sourceMarks, ...run.marks }).hyperlink === "https://example.com/first")).toBe(true);
          await session.redo();
        } else {
          expect(runs.some(run => run.text.includes("alpha") && ({ ...run.sourceMarks, ...run.marks }).bold !== true)).toBe(true);
          expect(runs.some(run => run.text.includes("beta") && ({ ...run.sourceMarks, ...run.marks }).hyperlink === "mailto:second@example.com")).toBe(true);
          expect(runs.some(run => run.text.includes("gamma") && !({ ...run.sourceMarks, ...run.marks }).hyperlink)).toBe(true);
        }
      }
      await session.flush();
    } finally { await session.dispose(); }
    const { bytes } = await exportChunkedPackageToDocx(store);
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "links", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "links" });
  }
});
