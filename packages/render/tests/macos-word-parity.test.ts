import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { macosWordShowcase, macosWordWave2, macosWordTypography, macosWordDocx, wordParagraph, wordRun, wordField } from "../../../tests/office-parity-v3/word-showcase-fixture.js";
let harness: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { harness = await createMacosWordBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
async function open(bytes: Uint8Array): Promise<void> {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "macos-parity", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "macos-parity", blocksPerChunk: 64 });
  await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>;
    await w.macosParity?.editor.dispose(); await w.macosParity?.session.dispose();
    const session = w.wordV3.createWordKernelSession({ actorId: "macos-parity", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) });
    await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    w.macosParity = { session, editor, errors };
  }, await wordStoreData(store));
}
async function reopened(bytes: Uint8Array): Promise<Uint8Array> {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "macos-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "macos-reopen" });
  return (await exportChunkedPackageToDocx(store)).bytes;
}
describe("macOS Office 1:1 Word source assertions through the current v3 pipeline", () => {
  it("MAC-WORD-01 keeps page color, native line numbers, drop cap, ruby, enclosed, effects, diagonal border and SUM in preview/edit/print", async () => {
    for (const bytes of [macosWordShowcase(), await reopened(macosWordShowcase())]) {
      await open(bytes);
      const results = await harness.page.evaluate(async () => {
        const w = window as unknown as Record<string, any>, { editor, session, errors } = w.macosParity;
        const inspect = (scope: HTMLElement) => {
          const paper = scope.matches(".word-v3-page") ? scope : scope.querySelector<HTMLElement>(".word-v3-page")!, cs = (node: Element) => getComputedStyle(node);
          const cap = scope.querySelector<HTMLElement>(".sdk-word-drop-cap,[data-sdk-word-drop-cap]"), para = scope.querySelector<HTMLElement>('p:not([data-sdk-word-drop-cap])')!;
          const effect = [...scope.querySelectorAll<HTMLElement>(".sdk-word-run-decoration")].find(node => node.textContent?.includes("发光效果"));
          const body = scope.querySelector<HTMLElement>(".word-v3-body")!;
          return { paperBg: cs(paper).backgroundColor, lineNumbers: [...scope.querySelectorAll(".sdk-line-number")].map(node => node.textContent), capFloat: cap ? cs(cap).float : "", capSize: cap ? parseFloat(cs(cap).fontSize) : 0, bodySize: parseFloat(cs(para).fontSize), rubyText: scope.querySelector(".sdk-word-ruby-rt")?.textContent, enclosed: !!scope.querySelector(".sdk-word-enclosed"), diagonal: !!scope.querySelector(".sdk-word-diagonal-border"), reflection: effect ? cs(effect).display : "", brackets: [...scope.querySelectorAll(".sdk-word-ea-bracket")].map(node => node.textContent), sum: [...scope.querySelectorAll<HTMLElement>("td,th")].at(-1)?.innerText.trim(), bodyTop: parseFloat(body.style.top), errors: [...errors] };
        };
        const before = JSON.stringify(session.getStyles()), states = [inspect(editor.canvas.stage)];
        editor.setMode("edit"); await editor.idle(); states.push(inspect(editor.canvas.stage));
        const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }); states.push(inspect(print.pages[0])); print.dispose();
        return { states, sameSource: before === JSON.stringify(session.getStyles()), undo: session.canUndo };
      });
      for (const state of results.states) {
        expect(state.paperBg).toBe("rgb(255, 248, 231)"); expect(state.lineNumbers.length).toBeGreaterThanOrEqual(2);
        expect(state.capFloat).toBe("left"); expect(state.bodySize).toBeLessThan(24); expect(state.capSize).toBeGreaterThan(state.bodySize * 1.8);
        expect(state.rubyText).toBe("pīn yīn zhǐ nán"); expect(state.enclosed).toBe(true); expect(state.diagonal).toBe(true); expect(state.reflection).toBe("inline-block"); expect(state.brackets).toEqual(["(", ")"]); expect(state.sum).toBe("500"); expect(state.bodyTop).toBeGreaterThan(96); expect(state.errors).toEqual([]);
      }
      expect(results.sameSource).toBe(true); expect(results.undo).toBe(false);
    }
  });
  it("MAC-WORD-13 preserves the native typography metrics of WORD-03 in preview/edit/print", async () => {
    for (const bytes of [macosWordTypography(), await reopened(macosWordTypography())]) {
      await open(bytes);
      const results = await harness.page.evaluate(async () => {
        const w = window as unknown as Record<string, any>, { editor, session } = w.macosParity;
        const inspect = (scope: HTMLElement) => {
          const p = scope.querySelector("p")!, find = (needle: string): HTMLElement => { const walker = document.createTreeWalker(p, 4); for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent?.includes(needle)) return node.parentElement!; throw new Error("Missing native text " + needle); }, strike = find("DoubleStrike"), hidden = find("HiddenSecret"), raised = find("Raised"), base = find("Base"), em = find("着重点"), boxed = find("Boxed"), alpha = find("Alpha"), openType = find("fi 123"), space = alpha.nextElementSibling;
          return { strike: getComputedStyle(strike).backgroundImage, underlineColor: getComputedStyle(strike).textDecorationColor, hidden: getComputedStyle(hidden).display, hiddenWidth: hidden.getBoundingClientRect().width, raisedTop: raised.getBoundingClientRect().top, baseTop: base.getBoundingClientRect().top, emphasis: getComputedStyle(em).getPropertyValue("text-emphasis-style") || getComputedStyle(em).getPropertyValue("-webkit-text-emphasis-style"), border: getComputedStyle(boxed).borderTopStyle, underline: getComputedStyle(alpha).textDecorationLine, spaceUnderline: space ? getComputedStyle(space).textDecorationLine : "missing", features: getComputedStyle(openType).fontFeatureSettings };
        };
        const values = [inspect(editor.canvas.stage)]; editor.setMode("edit"); await editor.idle(); values.push(inspect(editor.canvas.stage));
        editor.setMode("readonly"); await editor.idle(); await editor.setLayoutMode("draft"); await editor.canvas.measureAll(); await editor.idle(); values.push(inspect(editor.canvas.stage));
        editor.setMode("edit"); await editor.idle(); values.push(inspect(editor.canvas.stage)); await editor.setLayoutMode("pages"); await editor.canvas.measureAll(); await editor.idle();
        const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }); values.push(inspect(print.pages[0])); print.dispose(); return values;
      });
      for (const result of results) { expect(result.strike).toContain("linear-gradient"); expect(result.underlineColor).toBe("rgb(204, 0, 0)"); expect(result.hidden).toBe("none"); expect(result.hiddenWidth).toBe(0); expect(result.raisedTop).toBeLessThan(result.baseTop - 2); expect(result.emphasis).toContain("dot"); expect(result.border).toBe("solid"); expect(result.underline).toContain("underline"); expect(result.spaceUnderline).toBe("none"); expect(result.features).toContain("liga"); expect(result.features).toContain("onum"); }
    }
  });
  it("MAC-WORD-14 resolves INDEX and TOA page labels from the current measured source", async () => {
    const bytes = macosWordDocx(wordParagraph(wordRun("First") + wordField(' XE "Alpha" ', '') + wordField(' TA \\l "Alpha law" \\c 2 ', '')) + wordParagraph(wordField(' INDEX \\c "2" ')) + wordParagraph(wordField(' TOA \\h \\c 2 ')) + wordParagraph(wordRun("Second") + wordField(' XE "Beta" ', '') + wordField(' TA \\l "Beta law" \\c 2 ', ''), '<w:pageBreakBefore/>'));
    await open(bytes);
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { editor, session } = w.macosParity;
      const preview = [...editor.canvas.stage.querySelectorAll(".sdk-field-line")].map((node: Element) => node.textContent), print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts });
      const printed = [...print.pages[0].querySelectorAll(".sdk-field-line")].map((node: Element) => node.textContent); print.dispose(); return { preview, printed, pages: editor.canvas.layout.pageCount(), undo: session.canUndo };
    });
    expect(result.pages).toBe(2); expect(result.undo).toBe(false);
    for (const rows of [result.preview, result.printed]) { expect(rows).toContain("Alpha, 1"); expect(rows).toContain("Beta, 2"); expect(rows).toContain("Alpha law1"); expect(rows).toContain("Beta law2"); }
  });
  it("MAC-WORD-21 rejects derived directory rows before exceeding the current measurement node budget", async () => {
    await open(macosWordDocx(Array.from({ length: 12 }, (_, index) => wordParagraph(wordField(' XE "Entry' + index + '" ', ''))).join("") + wordParagraph(wordField(' INDEX ', 'directory cache'))));
    const result = await harness.page.evaluate(() => {
      const w = window as unknown as Record<string, any>, { session } = w.macosParity, styles = session.getStyles(), descriptor = styles.word.chunks.find((chunk: any) => chunk.sectionIndex !== undefined), view = session.getChunk(descriptor.chunkId), scope = document.createElement("div");
      for (const block of view.blocks) scope.append(w.wordV3.instantiateWordNode(document, block));
      const fields = [...styles.word.metadata.word.fields, ...view.records.filter((record: any) => record.field === "fields").map((record: any) => record.value)], field = fields.find((item: any) => /^\s*INDEX\b/.test(item.instruction)), target = scope.querySelector('[data-node-id="' + CSS.escape(field.resultNodeIds?.[0] ?? field.nodeId) + '"]');
      if (!target) throw new Error("Missing current INDEX field source.");
      const before = target.outerHTML;
      let code: string | undefined;
      try { w.wordV3.composeWordV3ChunkFields(document, scope, view, styles, descriptor, scope.querySelectorAll("*").length); } catch (error) { code = (error as { code: string }).code; }
      return { code, rows: scope.querySelectorAll(".sdk-field-line").length, sameTarget: target.outerHTML === before, undo: session.canUndo };
    });
    expect(result).toMatchObject({ code: "ResourceLimitExceeded", rows: 0, sameTarget: true, undo: false });
  });
  it("MAC-WORD-02 keeps art border corners, gradient WordArt, bibliography, index/TOA, advanced fields and autofit in preview/edit/print", async () => {
    for (const bytes of [macosWordWave2(), await reopened(macosWordWave2())]) {
      await open(bytes);
      await harness.page.waitForFunction(() => { const image = (window as any).macosParity.editor.canvas.stage.querySelector("img.sdk-picture-bullet"); return image?.complete && image.naturalWidth > 0; });
      const result = await harness.page.evaluate(async () => {
        const w = window as unknown as Record<string, any>, { editor, session, errors } = w.macosParity;
        const inspect = (scope: HTMLElement) => {
          const art = [...scope.querySelectorAll<HTMLElement>('[data-sdk-page-border][data-sdk-page-border-style="stars"]')], top = art.find(n => n.dataset.sdkPageBorder === "top"), left = art.find(n => n.dataset.sdkPageBorder === "left"), effect = [...scope.querySelectorAll<HTMLElement>(".sdk-word-run-decoration")].find(n => n.textContent?.includes("三维渐变艺术字标题"));
          const text = scope.textContent ?? "";
          return { artTiles: art.filter(n => n.querySelector("svg pattern")).length, corners: !!top && !!left && parseFloat(left.style.top) >= parseFloat(top.style.top) + parseFloat(top.style.height) - .1, gradient: effect ? getComputedStyle(effect).backgroundImage : "", filter: effect ? getComputedStyle(effect).filter : "", indexColumns: [...scope.querySelectorAll<HTMLElement>(".sdk-field-display")].map(n => getComputedStyle(n).columnCount), leader: !!scope.querySelector(".sdk-toa-entry .sdk-toa-leader"), autofitColumns: scope.querySelectorAll("table > colgroup > col").length, pictureBullet: !!scope.querySelector<HTMLImageElement>("img.sdk-picture-bullet")?.src, text };
        };
        const states = [inspect(editor.canvas.stage)]; editor.setMode("edit"); await editor.idle(); states.push(inspect(editor.canvas.stage));
        const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }); states.push(inspect(print.pages[0])); print.dispose();
        return { states, errors };
      });
      for (const state of result.states) {
        expect(state.artTiles).toBeGreaterThanOrEqual(4); expect(state.corners).toBe(true); expect(state.gradient).toContain("linear-gradient"); expect(state.filter).toContain("drop-shadow"); expect(state.indexColumns).toContain("2"); expect(state.leader).toBe(true); expect(state.autofitColumns).toBe(3); expect(state.pictureBullet).toBe(true);
        for (const text of ["[1]", "浏览器端高保真文档布局引擎", "[J]", "排版引擎", "分页算法", "民法典第577条", "法规", "达标", "★", "二千〇二十六", "CorpTemplate.dotx"]) expect(state.text).toContain(text);
      }
      expect(result.errors).toEqual([]);
    }
  });
});
