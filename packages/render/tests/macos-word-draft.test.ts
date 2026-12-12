import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { macosWordDocx, wordParagraph, wordRun } from "../../../tests/office-parity-v3/word-showcase-fixture.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

let browser: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { browser = await createMacosWordBrowser(); });
afterAll(async () => { await browser?.close(); });

it("MAC-WORD-DRAFT measures viewport-width continuous virtual bands while retaining source, input and physical print geometry", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-draft", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const body = Array.from({ length: 24 }, (_, i) => wordParagraph(wordRun("段落" + i + "正文与 English ".repeat(35)))).join("");
  await importDocxToChunkedPackage(macosWordDocx(body, { section: '<w:cols w:num="2" w:space="720"/>' }), store, { documentId: "mac-draft", blocksPerChunk: 4 });
  await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.wordV3.createWordKernelSession({ actorId: "draft", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await s.open();
    const errors: string[] = [], e = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session: s, mode: "readonly", canvas: { fonts: w.wordV3Fonts, background: false }, onError: (error: Error) => errors.push(error.message) }); await e.ready; await e.canvas.measureAll(); await e.idle();
    w.draftTest = { s, e, errors };
  }, await wordStoreData(store));
  try {
    const result = await browser.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { s, e, errors } = w.draftTest, stage = e.canvas.stage, canvas = e.canvas, source = s.getStyles(), chunks = s.loadedChunkIds.slice(), before = JSON.stringify(await s.client.querySemanticSlice({ chunkIds: chunks }));
      const paper = stage.querySelector(".word-v3-page"), physicalWidth = paper.getBoundingClientRect().width, first = s.getChunk(chunks[0]).blocks.find((n: any) => n.textRange), firstText = first.text;
      await e.setLayoutMode("draft"); await e.canvas.measureAll(); await e.idle();
      const viewWidth = e.canvas.element.clientWidth, band = stage.querySelector(".word-v3-page"), body = band.querySelector(".word-v3-body"), rect = band.getBoundingClientRect(), area = body.getBoundingClientRect(), draftSetup = e.canvas.layout.setupForChunk(chunks[0]), noSourceEdit = before === JSON.stringify(await s.client.querySemanticSlice({ chunkIds: chunks })) && !s.canUndo;
      const large = { width: rect.width, height: e.canvas.layout.getChunk(chunks[0]).heightPx }, nodes = e.canvas.element.shadowRoot.querySelectorAll("*").length;
      e.canvas.element.style.width = "500px"; await new Promise(yes => requestAnimationFrame(() => requestAnimationFrame(yes))); await e.idle(); await e.canvas.measureAll(); await e.canvas.syncViewport();
      const narrow = { width: e.canvas.layout.view.draftWidthPx, height: e.canvas.layout.getChunk(chunks[0]).heightPx };
      e.setMode("edit"); e.selection.set({ chunkId: chunks[0], nodeId: first.nodeId, offset: 0 }); e.input.restore(); await e.input.paste("草稿输入"); await e.idle();
      const typed = s.getChunk(chunks[0]).nodes.get(first.nodeId).text; await e.commands.undo(); await e.idle();
      const undone = s.getChunk(chunks[0]).nodes.get(first.nodeId).text, printed = await w.wordV3.renderWordV3Print(s, { fonts: w.wordV3Fonts }), printWidth = printed.pages[0].getBoundingClientRect().width; printed.dispose();
      await e.setLayoutMode("pages"); await e.canvas.measureAll(); await e.idle();
      return { sameCanvas: e.canvas === canvas && e.canvas.stage === stage, physicalWidth, viewWidth, large, narrow, bodyLeft: area.left - rect.left, margins: draftSetup.margins, nodes, noSourceEdit, sourceWidth: s.getStyles().word.metadata.pageSetup.width === source.word.metadata.pageSetup.width, typed: typed === '草稿输入' + firstText, undone: undone === firstText, printWidth, restoredWidth: stage.querySelector(".word-v3-page").getBoundingClientRect().width, errors };
    });
    expect(result.sameCanvas).toBe(true); expect(result.noSourceEdit).toBe(true); expect(result.sourceWidth).toBe(true);
    expect(result.margins).toEqual({ top: 0, right: 0, bottom: 0, left: 0 }); expect(result.bodyLeft).toBeCloseTo(0, 2);
    expect(result.large.width).toBeCloseTo(result.viewWidth, 0); expect(result.narrow.width).toBeLessThan(result.large.width); expect(result.narrow.height).toBeGreaterThan(result.large.height);
    expect(result.nodes).toBeLessThan(8000); expect(result.typed).toBe(true); expect(result.undone).toBe(true);
    expect(result.printWidth).toBeCloseTo(result.physicalWidth, 2); expect(result.restoredWidth).toBeCloseTo(result.physicalWidth, 2); expect(result.errors).toEqual([]);
  } finally { await browser.page.evaluate(async () => { const { s, e } = (window as any).draftTest; await e.dispose(); await s.dispose(); }); }
}, 60000);
