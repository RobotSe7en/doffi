import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage, readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import { createWordV3AcceptanceBrowser } from "../../performance/stress/word-acceptance.mjs";
import { wordStoreData } from "../shared/word-browser-harness.mjs";

it("paginates and refreshes a 2,500-entry native TOC after keepNext under a tight candidate budget", async () => {
  const files = new Map(readDocumentZip(completeDocxV3Fixture({ headings: 2500, revisions: 0, tableRows: 1 })));
  const documentXml = new TextDecoder().decode(files.get("word/document.xml"));
  const title = "<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>目录</w:t></w:r></w:p>";
  files.set("word/document.xml", new TextEncoder().encode(documentXml.replace("<w:body>", "<w:body>" + title)));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "long-toc", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(writeOpcZip(files), store, { documentId: "long-toc", blocksPerChunk: 32 });
  const harness = await createWordV3AcceptanceBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, api = w.wordV3, store = await w.wordV3Store(data);
      const session = api.createWordKernelSession({ actorId: "directory", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      const canvas = editor.canvas, root = canvas.element.shadowRoot as ShadowRoot;
      let peak = 0, maxBatchRows = 0;
      const observer = new MutationObserver(() => {
        peak = Math.max(peak, 1 + root.querySelectorAll("*").length);
        maxBatchRows = Math.max(maxBatchRows, root.querySelectorAll("[data-word-measure-pool] .sdk-field-line").length);
      });
      observer.observe(root, { subtree: true, childList: true });
      try {
        await editor.ready; await canvas.measureAll();
        const chunk = canvas.layout.chunkIds[0], view = session.getChunk(chunk);
        const fields = [...session.getStyles().word.metadata.word.fields, ...view.records.filter((r: any) => r.field === "fields").map((r: any) => r.value)];
        const field = fields.find((f: any) => /^\s*TOC\b/i.test(f.instruction));
        const reserve = canvas.reserveMeasurementSpace.bind(canvas);
        canvas.reserveMeasurementSpace = () => {
          const lease = reserve();
          return { ...lease, maxNodes: Math.min(lease.maxNodes, 900) };
        };
        const refresh = async () => {
          const entries = await editor.fields.refreshToc(field.nodeId); await editor.idle();
          const outline = session.readOutline();
          const exact = entries.every((entry: any, index: number) => {
            const h = outline[index];
            return h.nodeId === entry.targetNodeId && entry.pageLabel === api.wordV3PageLabel(session, canvas.layout, api.wordV3NodePage(canvas.layout, h.chunkId, h.nodeId));
          });
          const fragments = canvas.measurePool.get(chunk).fragments.filter((f: any) => f.blockId === view.blocks[1].nodeId);
          const targets: string[] = [];
          const scan = (node: any): void => {
            if (typeof node === "string") return;
            if (node.attrs["data-word-toc-target"]) targets.push(node.attrs["data-word-toc-target"]);
            node.children.forEach(scan);
          };
          fragments.forEach((f: any) => scan(f.data));
          const continuous = fragments.every((f: any, index: number) => f.page === fragments[0].page + index);
          const ordered = targets.length === entries.length && targets.every((target, index) => target === entries[index].targetNodeId);
          return { count: entries.length, exact, continuous, ordered, pages: fragments.length,
            labels: entries.map((entry: any) => entry.pageLabel) };
        };
        const first = await refresh(), second = await refresh();
        let rejected: string | undefined;
        try {
          const print = await api.renderWordV3Print(session, { fonts: w.wordV3Fonts, maxNodes: 900 });
          print.dispose();
        } catch (error) { rejected = (error as { code?: string }).code; }
        const print = await api.renderWordV3Print(session, { fonts: w.wordV3Fonts });
        const printedRows = print.pages.reduce((sum: number, page: HTMLElement) => sum + page.querySelectorAll(".sdk-field-line").length, 0);
        print.dispose();
        await session.flush();
        const bytes = (await w.wordV3Office.exportChunkedPackageToDocx(store)).bytes;
        const xml = new TextDecoder().decode(w.wordV3Office.readDocumentZip(bytes).get("word/document.xml"));
        const fieldsWritten = xml.match(/<w:fldSimple\b[^>]*\bTOC\b|<w:instrText\b[^>]*>\s*TOC\b/g)?.length ?? 0;
        return { first, second, peak, maxBatchRows, fieldsWritten, errors, rejected, printedRows };
      } finally { observer.disconnect(); await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(store));
    console.log("Word long TOC", { peak: result.peak, maxBatchRows: result.maxBatchRows, pages: result.first.pages, fields: result.fieldsWritten });
    expect(result.errors).toEqual([]);
    expect(result.first).toMatchObject({ count: 2500, exact: true, continuous: true, ordered: true });
    expect(result.second).toEqual(result.first);
    expect(result.first.pages).toBeGreaterThan(10);
    expect(result.maxBatchRows).toBeGreaterThan(0); expect(result.maxBatchRows).toBeLessThanOrEqual(128);
    expect(result.peak).toBeLessThan(8000);
    expect(result.fieldsWritten).toBe(1);
    expect(result.rejected).toBe("ResourceLimitExceeded");
    expect(result.printedRows).toBe(2500);
  } finally { await harness.close(); }
}, 120000);

it.each([256, 257, 280, 2500])("keeps all %i directory rows inside their physical columns in edit, preview and print", async count => {
  const files = new Map(readDocumentZip(completeDocxV3Fixture({ headings: count, revisions: 0, tableRows: 1 })));
  const xml = new TextDecoder().decode(files.get("word/document.xml"))
    .replace("<w:body>", "<w:body><w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>目录</w:t></w:r></w:p>")
    .replace("<w:docGrid", '<w:cols w:num="2" w:space="720"/><w:docGrid');
  files.set("word/document.xml", new TextEncoder().encode(xml));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "columns", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(writeOpcZip(files), store, { documentId: "columns", blocksPerChunk: 32 });
  const harness = await createWordV3AcceptanceBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, api = w.wordV3;
      const session = api.createWordKernelSession({ actorId: "columns", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } });
      await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      try {
        await editor.ready;
        const canvas = editor.canvas;
        await canvas.measureAll();
        const chunk = canvas.layout.chunkIds[0], view = session.getChunk(chunk), id = view.blocks[1].nodeId;
        const toc = view.records.find((record: any) => record.field === "fields" && /^\s*TOC\b/i.test(record.value.instruction)).value;
        const entries = await editor.fields.refreshToc(toc.nodeId);
        await editor.idle();
        const second = await editor.fields.refreshToc(toc.nodeId);
        await editor.idle();
        const headings = session.readOutline();
        const stable = entries.every((entry: any, i: number) => entry.targetNodeId === headings[i].nodeId &&
          entry.targetNodeId === second[i].targetNodeId && entry.pageLabel === second[i].pageLabel &&
          entry.pageLabel === api.wordV3PageLabel(session, canvas.layout, api.wordV3NodePage(canvas.layout, headings[i].chunkId, headings[i].nodeId)));
        const pages: number[] = canvas.measurePool.get(chunk).fragments.filter((f: any) => f.blockId === id).map((f: any) => f.page);
        const inspect = async (printed?: HTMLElement[]) => {
          let seen = 0, outside = 0, unordered = 0, overlap = 0, both = 0;
          for (const index of pages) {
            if (!printed) { await canvas.jumpToPage(index); await editor.idle(); }
            const page: HTMLElement = printed ? printed[index]! : canvas.stage.querySelector('[data-word-page-index="' + index + '"]');
            const body = page.querySelector<HTMLElement>(".word-v3-body")!, box = body.getBoundingClientRect();
            const ends: number[] = [];
            for (const line of body.querySelectorAll<HTMLElement>(".sdk-field-line")) {
              const rect = line.getBoundingClientRect(), col = rect.left - box.left > box.width / 2 ? 1 : 0;
              const entry = entries[seen++];
              if (line.dataset.wordTocTarget !== entry?.targetNodeId ||
                line.querySelector(".sdk-field-line-page")?.textContent !== entry?.pageLabel) unordered++;
              if (rect.width <= 0 || rect.height <= 0 || rect.top < box.top - 1 || rect.bottom > box.bottom + 1 ||
                rect.left < box.left + col * box.width / 2 - 1 || rect.right > box.left + (col + 1) * box.width / 2 + 1) outside++;
              if (rect.top < (ends[col] ?? -Infinity) - 1 || (!col && ends[1] !== undefined)) overlap++;
              ends[col] = rect.bottom;
            }
            if (ends[0] !== undefined && ends[1] !== undefined) both++;
          }
          return { seen, outside, unordered, overlap, twoColumns: both > 0 };
        };
        const edit = await inspect();
        editor.setMode("readonly"); await editor.idle();
        const preview = await inspect();
        const print = await api.renderWordV3Print(session, { fonts: w.wordV3Fonts });
        try {
          return { errors, stable, continuous: pages.every((page, i) => page === i), edit, preview, print: await inspect(print.pages) };
        } finally { print.dispose(); }
      } finally { await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(store));
    const expected = { seen: count, outside: 0, unordered: 0, overlap: 0, twoColumns: true };
    expect(result).toEqual({ errors: [], stable: true, continuous: true, edit: expected, preview: expected, print: expected });
  } finally { await harness.close(); }
}, 120000);
