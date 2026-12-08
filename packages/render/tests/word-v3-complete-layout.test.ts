import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { createWordV3EditorBrowser } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
let harness: Awaited<ReturnType<typeof createWordV3EditorBrowser>>;
beforeAll(async () => { harness = await createWordV3EditorBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
it("matches every native story, table/text fragment and physical page between viewing, editing and print", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "complete-layout", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 15, revisions: 12, tableRows: 100 }), store, { documentId: "complete-layout", blocksPerChunk: 4, tableRowsPerChunk: 32 });
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "layout", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) });
    await editor.ready; await editor.canvas.measureAll(); w.__wordV3DigestCalls = 0;
    const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts });
    const geometry = (page: HTMLElement): unknown[] => {
      const body = page.getBoundingClientRect(), round = (n: number) => Math.round(n * 64) / 64;
      return [["paper", round(body.width), round(body.height)], ...[...page.querySelectorAll<HTMLElement>("[data-word-source-node],.sdk-page-story,.word-v3-fragment,.sdk-word-notes > *")].map(node => {
        const rect = node.getBoundingClientRect();
        return [node.dataset.wordSourceNode ?? node.dataset.officeStory ?? node.dataset.wordBlockId ?? node.dataset.nodeId ?? node.localName, node.dataset.wordFrom, node.dataset.wordTo, node.textContent,
          rect.width && rect.height ? round(rect.x - body.x) : 0, rect.width && rect.height ? round(rect.y - body.y) : 0, round(rect.width), round(rect.height)];
      })];
    };
    const differences: unknown[] = [], text = print.pages.map((page: HTMLElement) => page.textContent).join("\n");
    for (let index = 0; index < print.pages.length; index++) {
      await editor.canvas.jumpToPage(index); await editor.canvas.syncViewport(); await editor.idle();
      const page = editor.canvas.stage.querySelector('[data-word-page-index="' + index + '"]') as HTMLElement;
      const a = geometry(page), b = geometry(print.pages[index]);
      if (JSON.stringify(a) !== JSON.stringify(b)) { const mismatch = a.findIndex((value, i) => JSON.stringify(value) !== JSON.stringify(b[i])); differences.push({ index, lengthA: a.length, lengthB: b.length, mismatch, preview: a[mismatch], print: b[mismatch], previewStyle: page.style.cssText, printStyle: print.pages[index].style.cssText, previewComputed: getComputedStyle(page).height, printComputed: getComputedStyle(print.pages[index]).height }); }
    }
    await editor.canvas.jumpToPage(0); await editor.idle();
    const before = editor.canvas.stage.querySelector("p"), stage = editor.canvas.stage;
    editor.setMode("edit"); await editor.idle(); const sameNode = before === stage.querySelector("p");
    const sourceCss = print.pages.flatMap((page: HTMLElement) => [...page.querySelectorAll<HTMLElement>("[data-word-script]")]).map((node: HTMLElement) => [node.dataset.wordScript, getComputedStyle(node).getPropertyValue("--word-font-" + node.dataset.wordScript).trim()]);
    const grid = print.pages.flatMap((page: HTMLElement) => [...page.querySelectorAll<HTMLElement>('[style*="--word-contextual-spacing"]')]).map((node: HTMLElement) => ({ lineHeight: parseFloat(getComputedStyle(node).lineHeight), contextual: getComputedStyle(node).getPropertyValue("--word-contextual-spacing").trim() }));
    const tables = print.pages.filter((page: HTMLElement) => page.textContent?.includes("表格行")), headers = tables.map((page: HTMLElement) => page.querySelectorAll("[data-word-tbl-header],[data-word-repeat-header],thead").length);
    const result = { typographyCount: text.split("中文（标点），句号。ABCéمرحبا𠀀").length - 1, endnotePages: print.pages.flatMap((page: HTMLElement, index: number) => page.textContent?.includes("尾注内容") ? [index] : []), pages: print.pages.length, preview: editor.canvas.layout.pageCount(), differences, sameNode, sourceCss: [...new Map(sourceCss.map((value: unknown[]) => [JSON.stringify(value), value])).values()], grid, headers, textStart: text.slice(0, 350), metrics: editor.canvas.layout.chunkIds.map((id: string) => [id, editor.canvas.layout.getChunk(id).heightPx, print.layout.getChunk(id).heightPx]),
      stories: [text.includes("固定页眉𠀀"), text.includes("固定页脚"), text.includes("脚注内容𠀀"), text.includes("尾注内容")], digest: w.__wordV3DigestCalls, errors };
    print.dispose(); await editor.dispose(); await session.dispose(); return result;
  }, await wordStoreData(store));
  console.log(JSON.stringify(result));
  expect(result.pages).toBeGreaterThan(2); expect(result.preview).toBe(result.pages); expect(result.differences).toEqual([]);
  expect(result.typographyCount).toBe(2); expect(result.endnotePages).toEqual([result.pages - 1]);
  expect(result.sameNode).toBe(true); expect(result.stories).toEqual([true, true, true, true]);
  for (const [role, family] of [["ascii", '"Arial"'], ["hAnsi", '"Calibri"'], ["eastAsia", '"SimSun"'], ["cs", '"Times New Roman"']]) expect(result.sourceCss).toContainEqual([role, family]);
  expect(result.grid.length).toBeGreaterThan(0); expect(result.grid.every((entry: { contextual: string }) => entry.contextual === "1")).toBe(true);
  expect(result.headers.length).toBeGreaterThan(1); expect(result.headers.every((count: number) => count > 0)).toBe(true);
  expect(result.digest).toBe(0); expect(result.errors).toEqual([]);
}, 30000);
