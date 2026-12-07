import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture, nativeThreadDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { createWordV3AcceptanceBrowser } from "../../../scripts/phase2-4-word-acceptance.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
let harness: Awaited<ReturnType<typeof createWordV3AcceptanceBrowser>>;
beforeAll(async () => { harness = await createWordV3AcceptanceBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
async function source(bytes: Uint8Array): Promise<InMemoryChunkStore> {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "complete-ui", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "complete-ui", blocksPerChunk: 2 }); return store;
}
it("atomically refreshes a native cross-chunk TOC, retaining exact candidate page caches through undo/redo and native reopen", async () => {
  const store = await source(completeDocxV3Fixture({ headings: 42, revisions: 0, tableRows: 2, complexToc: true, tocRows: 12, tocSharedText: true }));
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "toc-ui", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready; await editor.canvas.measureAll();
    const views = () => editor.canvas.layout.chunkIds.map((id: string) => session.getChunk(id)), original = JSON.stringify(views().map((view: any) => view.blocks));
    const fields = [...session.getStyles().word.metadata.word.fields, ...views().flatMap((view: any) => view.records.filter((record: any) => record.field === "fields").map((record: any) => record.value))], field = fields.find((field: any) => /^\s*TOC\b/i.test(field.instruction));
    w.__wordV3DigestCalls = 0; let commits = 0; const off = session.subscribe(() => { commits++; });
    const entries = await editor.fields.refreshToc(field.nodeId); await editor.idle(); const committed = commits; off();
    const actualPages = session.readOutline().map((heading: any) => w.wordV3.wordV3PageLabel(session, editor.canvas.layout, w.wordV3.wordV3NodePage(editor.canvas.layout, heading.chunkId, heading.nodeId))), cached = entries.map((entry: any) => entry.pageLabel);
    const current = JSON.stringify(views().map((view: any) => view.blocks)), prefix = current.includes("目录前同段正文"), suffix = current.includes("目录后同段正文"), noOld = !current.includes("旧目录缓存");
    const pages = editor.canvas.layout.pageCount(); await editor.commands.undo(); await editor.idle(); const undone = JSON.stringify(views().map((view: any) => view.blocks)) === original;
    await editor.commands.redo(); await editor.idle(); const redone = !JSON.stringify(views().map((view: any) => view.blocks)).includes("旧目录缓存");
    const digest = w.__wordV3DigestCalls;
    const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }); const printed = print.pages.length; print.dispose();
    let native: any = undefined;
    if (w.wordV3Office) {
      const output = await w.wordV3Office.exportChunkedPackageToDocx(session.store), reopenedStore = new w.wordV3.InMemoryChunkStore({ formatVersion: 2, documentId: "toc-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      await w.wordV3Office.importDocxToChunkedPackage(output.bytes, reopenedStore, { documentId: "toc-reopen" });
      const reopened = w.wordV3.createWordKernelSession({ actorId: "toc-reopen", store: reopenedStore, clientOptions: { inlineFallback: true } }); await reopened.open();
      const views: any[] = await reopened.ensureChunksLoaded(reopened.getStyles().word.chunks.map((chunk: any) => chunk.chunkId));
      const text = views.map((view: any) => w.wordV3.wordChunkHtml(view)).join(""), fields = [...reopened.getStyles().word.metadata.word.fields, ...views.flatMap(view => view.records.filter((record: any) => record.field === "fields").map((record: any) => record.value))];
      native = { noOld: !text.includes("旧目录缓存"), prefix: text.includes("目录前同段正文"), suffix: text.includes("目录后同段正文"), breaks: (text.match(/<br/g) ?? []).length, tocCount: fields.filter((value: any) => /^\s*TOC\b/i.test(value.instruction)).length };
      await reopened.dispose();
    }
    await editor.dispose(); await session.dispose(); return { entries: entries.length, committed, cached, actualPages, prefix, suffix, noOld, undone, redone, pages, printed, digest, native, errors };
  }, await wordStoreData(store));
  expect(result.entries).toBe(42); expect(result.committed).toBe(1); expect(result.cached).toEqual(result.actualPages);
  expect(result).toMatchObject({ prefix: true, suffix: true, noOld: true, undone: true, redone: true, digest: 0, errors: [] }); expect(result.printed).toBe(result.pages);
  expect(result.native).toMatchObject({ noOld: true, prefix: true, suffix: true, tocCount: 1 }); expect(result.native.breaks).toBeGreaterThanOrEqual(41);
}, 30000);
it("lazily shows imported rich comment bodies and replies, then retains a new reply and permanent anchor across virtual unload", async () => {
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "thread-ui", store, clientOptions: { inlineFallback: true } }); await session.open();
    const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready;
    const original = session.getAnnotations()[0], originalAnchor = JSON.stringify(original.anchor), reply = original.original.replies[0], bodyChunk = session.getStyles().word.nodeChunks[reply.bodyNodeId];
    const replyWasCold = !session.getChunk(bodyChunk); w.__wordV3DigestCalls = 0;
    await editor.annotations.open(original.annotationId); await editor.idle();
    const root = editor.canvas.element.shadowRoot, messages = () => [...root.querySelectorAll("[data-word-v3-annotation-message]")].map((node: any) => node.textContent), imported = messages();
    const newId = await editor.annotations.reply(original.annotationId, "新回复"); await editor.idle();
    const range = original.range, nodeId = range.nodeId; await session.insertText(nodeId, 0, "前".repeat(1000)); await session.deleteText(nodeId, 0, 900); await editor.idle();
    await editor.canvas.measureAll(); await editor.canvas.jumpToPage(editor.canvas.layout.pageCount() - 1); await editor.canvas.syncViewport();
    const unloaded = !editor.canvas.stage.querySelector('[data-node-id="' + nodeId + '"]'); await editor.annotations.open(original.annotationId); await editor.idle();
    const current = session.getAnnotations().find((value: any) => value.annotationId === original.annotationId), digest = w.__wordV3DigestCalls, updated = messages();
    await editor.run(() => session.resolveAnnotation(original.annotationId)); const resolved = session.getAnnotations().find((value: any) => value.annotationId === original.annotationId).status === "resolved";
    let native: any = undefined;
    if (w.wordV3Office) {
      const output = await w.wordV3Office.exportChunkedPackageToDocx(store), reopenedStore = new w.wordV3.InMemoryChunkStore({ formatVersion: 2, documentId: "thread-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      await w.wordV3Office.importDocxToChunkedPackage(output.bytes, reopenedStore, { documentId: "thread-reopen" });
      const reopened = w.wordV3.createWordKernelSession({ actorId: "thread-reopen", store: reopenedStore, clientOptions: { inlineFallback: true } }); await reopened.open();
      const views: any[] = await reopened.ensureChunksLoaded(reopened.getStyles().word.chunks.map((chunk: any) => chunk.chunkId));
      native = { replies: reopened.getAnnotations()[0].original.replies.length, html: views.map((view: any) => w.wordV3.wordChunkHtml(view)).join("") };
      await reopened.dispose();
    }
    const result = { replyWasCold, imported, updated, unloaded, anchorStable: JSON.stringify(current.anchor) === originalAnchor, range: current.range, replyTo: session.getAnnotations().find((value: any) => value.annotationId === newId).replyTo, parent: original.annotationId, resolved, digest, native };
    await editor.dispose(); await session.dispose(); return result;
  }, await wordStoreData(await source(nativeThreadDocxV3Fixture())));
  expect(result.replyWasCold).toBe(true); expect(result.imported.join("\n")).toContain("原意见"); expect(result.imported.join("\n")).toContain("第一回复\n第二段漢𠀀");
  expect(result.updated.join("\n")).toContain("新回复"); expect(result.unloaded).toBe(true); expect(result.anchorStable).toBe(true); expect(result.range).toMatchObject({ from: 102, to: 104 }); expect(result.replyTo).toBe(result.parent); expect(result.resolved).toBe(true); expect(result.digest).toBe(0);
  expect(result.native.replies).toBe(2); expect(result.native.html).toContain("第一回复"); expect(result.native.html).toContain("新回复");
}, 30000);
