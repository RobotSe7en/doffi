import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { createWordV3AcceptanceBrowser } from "../../../scripts/phase2-4-word-acceptance.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

it("retains every awaited refresh measurement as a native TOC changes the visible chunk window", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "refresh-retention", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 100, revisions: 30, tableRows: 2, complexToc: true, tocRows: 100, pages: 120, preface: true }), store, { documentId: "refresh-retention", blocksPerChunk: 20 });
  const harness = await createWordV3AcceptanceBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "refresh-retention", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) });
      const canvas = editor.canvas, pool = canvas.measurePool, cancelled: { step: string; id: string; duringRetention: boolean; awaited: boolean }[] = [];
      let step = "first frame", duringRetention = false, failure: string | undefined, entries = 0, revisionsAfter = -1, anchorStable = false;
      const cancel = pool.cancel.bind(pool), retain = pool.retainWindow.bind(pool);
      pool.cancel = (id: string) => { if (pool.jobs.has(id)) cancelled.push({ step, id, duringRetention, awaited: canvas.invalidatingChunks.has(id) }); return cancel(id); };
      pool.retainWindow = (ids: ReadonlySet<string>) => { duringRetention = true; try { return retain(ids); } finally { duringRetention = false; } };
      try {
        await editor.ready; step = "ordered source layout"; await canvas.measureAll();
        const fields = [...session.getStyles().word.metadata.word.fields, ...session.loadedChunkIds.flatMap((id: string) => session.getChunk(id).records.filter((record: any) => record.field === "fields").map((record: any) => record.value))];
        step = "native TOC atomic refresh"; entries = (await editor.fields.refreshToc(fields.find((field: any) => /^\s*TOC\b/i.test(field.instruction)).nodeId)).length; await editor.idle();
        const first = session.readOutline()[0]; step = "comment creation"; await canvas.jumpToNode(first.nodeId, first.chunkId); await editor.idle();
        editor.selection.set({ chunkId: first.chunkId, nodeId: first.nodeId, offset: 0 }, { chunkId: first.chunkId, nodeId: first.nodeId, offset: 2 });
        const id = await editor.annotations.create("测量事务锚点"), anchor = JSON.stringify(session.getAnnotations().find((value: any) => value.annotationId === id).anchor);
        step = "comment anchor edits"; await session.insertText(first.nodeId, 0, "前".repeat(80)); await session.deleteText(first.nodeId, 0, 60); await editor.idle();
        step = "comment virtual-page navigation"; await canvas.jumpToPage(canvas.layout.pageCount() - 1); await editor.annotations.open(id); await editor.idle();
        const comment = session.getAnnotations().find((value: any) => value.annotationId === id); anchorStable = JSON.stringify(comment.anchor) === anchor && comment.range.from === 20 && comment.range.to === 22;
        step = "batch revision refresh"; await editor.commands.reviewRevisions("all", "accept"); await editor.idle();
        revisionsAfter = session.loadedChunkIds.flatMap((id: string) => session.getChunk(id).records.filter((record: any) => record.field === "revisions")).length;
      } catch (error) { failure = String((error as Error).message); }
      const result = { step, failure, entries, revisionsAfter, anchorStable, errors, cancelled: [...cancelled] };
      await editor.dispose(); await session.dispose(); return result;
    }, await wordStoreData(store));
    console.log(JSON.stringify(result));
    expect(result.failure, JSON.stringify(result)).toBeUndefined(); expect(result.entries).toBe(100);
    expect(result.revisionsAfter).toBe(0); expect(result.anchorStable).toBe(true); expect(result.errors).toEqual([]);
    expect(result.cancelled.filter(value => value.duringRetention && value.awaited)).toEqual([]);
  } finally { await harness.close(); }
}, 20000);
