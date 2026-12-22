import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { multiSectionEndnoteDocxFixture } from "../shared/docx-complete-fixture.js";
import { createWordBrowser, wordStoreData } from "../shared/word-browser-harness.mjs";
let harness: Awaited<ReturnType<typeof createWordBrowser>>;
beforeAll(async () => { harness = await createWordBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
it.each([
  { position: "docEnd" as const, suppressed: [], targets: [2, 2, 2] },
  { position: "sectEnd" as const, suppressed: [], targets: [0, 1, 2] },
  { position: "sectEnd" as const, suppressed: [0], targets: [1, 1, 2] },
  { position: "sectEnd" as const, suppressed: [0, 1, 2], targets: [2, 2, 2] },
])("keeps source order and exact note targets in $position with suppressed $suppressed", async ({ position, suppressed, targets }) => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "note-sections", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(multiSectionEndnoteDocxFixture(position, suppressed), store, { documentId: "note-sections", blocksPerChunk: 1 });
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.doffiWord.createWordKernelSession({ actorId: "endnotes", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await session.open();
    const canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordFonts }); await canvas.ready;
    // Cold tail read deliberately discovers C before B. Full layout must still
    // order document-end notes by source occurrence, matching a fresh print.
    const ids = canvas.layout.chunkIds, tail = ids.find((id: string) => canvas.layout.descriptor(id).sectionIndex === 2), middle = ids.find((id: string) => canvas.layout.descriptor(id).sectionIndex === 1); await canvas.jumpToNode(canvas.layout.descriptor(tail).topNodeIds[0], tail); const middleCold = !session.getChunk(middle); await canvas.measureAll();
    const preview: string[] = [], previewSections: number[] = [];
    for (let i = 0; i < canvas.layout.pageCount(); i++) { await canvas.jumpToPage(i); await canvas.syncViewport(); preview.push(canvas.stage.querySelector('[data-word-page-index="' + i + '"]').textContent); previewSections.push(canvas.layout.page(i).sectionIndex); }
    const print = await w.doffiWord.renderWordPrint(session, { fonts: w.wordFonts });
    const printed = print.pages.map((page: HTMLElement) => page.textContent ?? ""), noteSections = ["A", "B", "C"].map(label => printed.flatMap((text: string, index: number) => text.includes("尾注正文 " + label) ? [print.layout.page(index).sectionIndex] : []));
    const all = printed.join("\n"), order = ["A", "B", "C"].map(label => all.indexOf("尾注正文 " + label));
    const result = { middleCold, preview, printed, previewSections, noteSections, order, pages: print.pages.length };
    print.dispose(); canvas.dispose(); await session.dispose(); return result;
  }, await wordStoreData(store));
  expect(result.middleCold).toBe(true); expect(result.preview).toEqual(result.printed); expect(result.noteSections).toEqual(targets.map(section => [section]));
  expect(result.order[0]).toBeLessThan(result.order[1]!); expect(result.order[1]).toBeLessThan(result.order[2]!);
}, 15000);
