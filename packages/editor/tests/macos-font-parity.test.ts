import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage, readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../office/src/document-zip.js";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

it("MAC-FONT-LATE preserves active composition, logical selection and subsequent input when a hosted font finishes loading", async () => {
  const parts = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url))))), key = "word/document.xml";
  parts.set(key, new TextEncoder().encode(new TextDecoder().decode(parts.get(key)!).replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body><w:p><w:r><w:t>原文 ABC</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body>')));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-font", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(writeOpcZip(parts), store, { documentId: "mac-font" });
  const browser = await createMacosWordBrowser();
  let release!: () => void, requested!: () => void;
  const gate = new Promise<void>(yes => { release = yes; }), started = new Promise<void>(yes => { requested = yes; });
  await browser.page.route("**/mac-late-font.woff2", async route => { requested(); await gate; await route.fulfill({ path: "apps/playground/src/assets/word-fonts/serif-regular.woff2", contentType: "font/woff2" }); });
  try {
    await browser.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, s = w.wordV3.createWordKernelSession({ actorId: "mac-font", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } });
      await s.open(); const errors: string[] = [], fonts = [...w.wordV3Fonts, { family: "Mac Parity Late Serif", aliases: [], load: async () => (await fetch("/mac-late-font.woff2")).arrayBuffer() }], e = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session: s, mode: "edit", canvas: { background: false, fonts }, onError: (error: Error) => errors.push(error.message) });
      await e.ready;
      const chunkId = s.loadedChunkIds.find((id: string) => s.getChunk(id).blocks.some((node: any) => node.textRange)), paragraph = s.getChunk(chunkId).blocks.find((node: any) => node.textRange), first = { chunkId, nodeId: paragraph.nodeId }, text = paragraph.text;
      e.selection.set({ ...first, offset: 0 }, { ...first, offset: text.length }); e.input.restore();
      w.macFont = { s, e, errors, first, text, active: e.canvas.stage.querySelector('[data-word-source-node="' + first.nodeId + '"]') };
      w.fontCommit = e.commands.setFontFamily("Mac Parity Late Serif");
    }, await wordStoreData(store));
    await started;
    await browser.page.evaluate(() => { const m = (window as any).macFont; m.e.canvas.stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); });
    release();
    await browser.page.waitForFunction(() => document.fonts.check('12px "Mac Parity Late Serif"'));
    const during = await browser.page.evaluate(() => { const m = (window as any).macFont; return { connected: m.active.isConnected && m.e.canvas.stage.contains(m.active), composing: m.e.input.composing, text: m.s.getChunk(m.first.chunkId).nodes.get(m.first.nodeId).text }; });
    expect(during).toEqual({ connected: true, composing: true, text: "原文 ABC" });
    await browser.page.evaluate(async () => { const w = window as any, m = w.macFont; m.e.canvas.stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); await w.fontCommit; await m.e.idle(); m.e.input.restore(); m.e.canvas.stage.focus(); });
    const selected = await browser.page.evaluate(() => { const m = (window as any).macFont, range = m.e.selection.range; return { from: range.anchor.offset, to: range.focus.offset }; });
    expect(selected).toEqual({ from: 0, to: 6 });
    await browser.page.keyboard.insertText("新内容");
    const result = await browser.page.evaluate(async () => { const m = (window as any).macFont; await m.e.idle(); const typed = m.s.getChunk(m.first.chunkId).nodes.get(m.first.nodeId).text; await m.e.commands.undo(); await m.e.idle(); return { typed, undone: m.s.getChunk(m.first.chunkId).nodes.get(m.first.nodeId).text, errors: m.errors }; });
    expect(result).toEqual({ typed: "新内容", undone: "原文 ABC", errors: [] });
  } finally {
    release();
    await browser.page.evaluate(async () => { const m = (window as any).macFont; if (m) { await m.e.dispose(); await m.s.dispose(); } });
    await browser.close();
  }
}, 30000);
