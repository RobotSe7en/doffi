import { mutateDocx, body as nativeBody } from "../../office/tests/regression-fixtures.js";
import { strFromU8, strToU8, unzipSync, zipSync } from "../../../tests/office-parity-v3/word-zip.js";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { macosWordShowcase, macosWordWave2, macosWordTypography, macosWordDocx, wordParagraph, wordRun, wordField } from "../../../tests/office-parity-v3/word-showcase-fixture.js";
let harness: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { harness = await createMacosWordBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
async function open(bytes: Uint8Array, blocksPerChunk = 64, measureAll = true, paintDirectoryPrefix = false): Promise<void> {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "macos-parity", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "macos-parity", blocksPerChunk });
  await harness.page.evaluate(async ({data, measureAll, paintDirectoryPrefix}) => {
    const w = window as unknown as Record<string, any>;
    await w.macosParity?.editor.dispose(); await w.macosParity?.session.dispose();
    const session = w.wordV3.createWordKernelSession({ actorId: "macos-parity", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) });
    if (paintDirectoryPrefix) {
      // Paint the first paragraph and INDEX while TOA is still being measured.
      const canvas = editor.canvas, options = canvas.measurePool.options, original = options.onProgress;
      options.onProgress = (part: any) => {
        original(part);
        if (part.fragments.length <= 2) void canvas.syncViewport();
      };
    }
    await editor.ready; if (measureAll) await editor.canvas.measureAll(); await editor.idle();
    w.macosParity = { session, editor, errors };
  }, { data: await wordStoreData(store), measureAll, paintDirectoryPrefix });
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
  it.each([64, 4, 2, 1])("MAC-WORD-14 resolves INDEX and TOA page labels from the current measured source (%i blocks per chunk)", async size => {
    const bytes = macosWordDocx(wordParagraph(wordRun("First") + wordField(' XE "Alpha" ', '') + wordField(' TA \\l "Alpha law" \\c 2 ', '')) + wordParagraph(wordField(' INDEX \\c "2" ')) + wordParagraph(wordField(' TOA \\h \\c 2 ')) + wordParagraph(wordRun("Page 2 Start"), '<w:pageBreakBefore/>') + wordParagraph(wordRun("Second") + wordField(' XE "Beta" ', '') + wordField(' TA \\l "Beta law" \\c 2 ', '')));
    await open(bytes, size, true, size === 64);
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { editor, session } = w.macosParity;
      const rows = () => [...editor.canvas.stage.querySelectorAll(".sdk-field-line")].map((node: Element) => node.textContent);
      const preview = rows(); editor.setMode("edit"); await editor.idle();
      const edit = rows(), print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts });
      const printed = [...print.pages[0].querySelectorAll(".sdk-field-line")].map((node: Element) => node.textContent); print.dispose(); return { preview, edit, printed, pages: editor.canvas.layout.pageCount(), undo: session.canUndo };
    });
    expect(result.pages).toBe(2); expect(result.undo).toBe(false);
    for (const rows of [result.preview, result.edit, result.printed]) { expect(rows).toContain("Alpha, 1"); expect(rows).toContain("Beta, 2"); expect(rows).toContain("Alpha law1"); expect(rows).toContain("Beta law2"); }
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
          const fields = session.loadedChunkIds.flatMap((id: string) => session.getChunk(id).records)
            .filter((record: any) => record.field === "fields").map((record: any) => record.value);
          const resultText = (instruction: RegExp) => {
            const field = fields.find((item: any) => instruction.test(item.instruction));
            return field && scope.querySelector('[data-node-id="' + CSS.escape(field.nodeId) + '"]')?.textContent?.trim();
          };
          return { formula: resultText(/^\s*=\s*2026\b/), template: resultText(/^\s*TEMPLATE\b/i), artTiles: art.filter(n => n.querySelector("svg pattern")).length, corners: !!top && !!left && parseFloat(left.style.top) >= parseFloat(top.style.top) + parseFloat(top.style.height) - .1, gradient: effect ? getComputedStyle(effect).backgroundImage : "", filter: effect ? getComputedStyle(effect).filter : "", indexColumns: [...scope.querySelectorAll<HTMLElement>(".sdk-field-display")].map(n => getComputedStyle(n).columnCount), leader: !!scope.querySelector(".sdk-toa-entry .sdk-toa-leader"), autofitColumns: scope.querySelectorAll("table > colgroup > col").length, pictureBullet: !!scope.querySelector<HTMLImageElement>("img.sdk-picture-bullet")?.src, text };
        };
        const states = [inspect(editor.canvas.stage)]; editor.setMode("edit"); await editor.idle(); states.push(inspect(editor.canvas.stage));
        const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }); states.push(inspect(print.pages[0])); print.dispose();
        return { states, errors };
      });
      for (const state of result.states) {
        expect(state.formula).toBe("二千〇二十六");
        expect(state.template).toBe("CorpTemplate.dotx");
        expect(state.artTiles).toBeGreaterThanOrEqual(4); expect(state.corners).toBe(true); expect(state.gradient).toContain("linear-gradient"); expect(state.filter).toContain("drop-shadow"); expect(state.indexColumns).toContain("2"); expect(state.leader).toBe(true); expect(state.autofitColumns).toBe(3); expect(state.pictureBullet).toBe(true);
        for (const text of ["[1]", "浏览器端高保真文档布局引擎", "[J]", "排版引擎", "分页算法", "民法典第577条", "法规", "达标", "★", "二千〇二十六", "CorpTemplate.dotx"]) expect(state.text).toContain(text);
      }
      expect(result.errors).toEqual([]);
    }
  });
});

it("selects wrapped lines, paragraphs and the document from the paper margin in preview and edit", async () => {
  const text = "这是一个用于核对自动换行和左侧整行选择的段落，包含中文、Office、😀 和 12345。".repeat(10);
  await open(macosWordDocx(wordParagraph(wordRun(text)) + wordParagraph(wordRun("项目实施报告"))));
  const { page } = harness;
  const read = () => page.evaluate(async () => {
    const { editor, session, errors } = (window as any).macosParity;
    await editor.idle();
    const stage = editor.canvas.stage;
    return { native: stage.getRootNode().getSelection()?.toString(), logical: await editor.selection.text(),
      cursor: getComputedStyle(stage.querySelector(".word-v3-page")).cursor, undo: session.canUndo, errors };
  });
  for (const mode of ["readonly", "edit"]) for (const zoom of [1, 1.25]) {
    const pt = await page.evaluate(async ({ mode, zoom }) => {
      const { editor } = (window as any).macosParity;
      editor.setMode(mode); await editor.idle(); editor.canvas.setZoom(zoom); await editor.idle();
      const stage: HTMLElement = editor.canvas.stage, root = stage.querySelector("p")!;
      const range = document.createRange(); range.selectNodeContents(root);
      const rects = [...range.getClientRects()].filter(r => r.width && r.height);
      const tops = rects.map(r => r.top).filter((top, i, values) => values.findIndex(v => Math.abs(v - top) < 2) === i).sort((a,b) => a - b);
      const center = (line: number) => { const r = rects.find(r => Math.abs(r.top - tops[line]!) < 2)!; return (r.top + r.bottom) / 2; };
      const y = center(1), walker = document.createTreeWalker(root, 4);
      let expected = "";
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        let offset = 0;
        for (const ch of node.textContent!) {
          range.setStart(node, offset); range.setEnd(node, offset + ch.length);
          const rect = range.getBoundingClientRect();
          if (rect.top < y && rect.bottom > y) expected += ch;
          offset += ch.length;
        }
      }
      return { x: stage.querySelector(".word-v3-page")!.getBoundingClientRect().left + 12 * zoom, textX: root.getBoundingClientRect().left + 20, y, later: center(3), expected };
    }, { mode, zoom });
    expect(pt.expected.length).toBeGreaterThan(5);
    await page.mouse.move(pt.x, pt.y);
    expect((await read()).cursor).toContain("M18");
    await page.mouse.click(pt.x, pt.y);
    expect(await read()).toMatchObject({ native: pt.expected, logical: pt.expected, undo: false, errors: [] });
    await page.mouse.down(); await page.mouse.move(pt.x, pt.later, { steps: 4 }); await page.mouse.up();
    const drag = (await read()).logical;
    expect(drag).toContain(pt.expected); expect(drag.length).toBeGreaterThan(pt.expected.length); expect(drag.length).toBeLessThan(text.length);
    // Continue the same gesture through the gray gutter outside the page.
    if (pt.x > 20 * zoom) {
      await page.mouse.move(pt.x, pt.y); await page.mouse.down();
      await page.mouse.move(pt.x - 20 * zoom, pt.later);
      await page.mouse.up();
      expect((await read()).logical).toBe(drag);
    }
    await page.mouse.dblclick(pt.x, pt.y);
    expect((await read()).logical).toBe(text);
    await page.mouse.click(pt.x, pt.y, { clickCount: 3 });
    expect((await read()).logical).toContain("项目实施报告");
    await page.mouse.move(pt.textX, pt.y);
    const final = await read();
    expect(final.cursor).not.toContain("M18"); expect(final.undo).toBe(false); expect(final.errors).toEqual([]);
  }
});

// The same geometry is required of mounted pages, editable pages and print.
async function measureStates(inspector: string): Promise<any[]> {
  const result = await harness.page.evaluate<Record<string, any>>(`(async () => {
    const { editor, session, errors } = window.macosParity;
    const inspect = ${inspector};
    const preview = inspect(editor.canvas.stage);
    editor.setMode("edit"); await editor.idle();
    const editing = inspect(editor.canvas.stage);
    const print = await wordV3.renderWordV3Print(session, { fonts: wordV3Fonts });
    const printed = inspect(print.pages[0]); print.dispose();
    return { states: [preview, editing, printed], errors };
  })()`);
  expect(result.errors).toEqual([]);
  return result.states;
}

const tables = `function inspect(scope){
    const cs=[...scope.querySelectorAll('table')].map(t=>{const b=t.getBoundingClientRect(),a=t.closest('.word-v3-body').getBoundingClientRect();
     const line=[];const w=document.createTreeWalker(t,NodeFilter.SHOW_TEXT);for(let n=w.nextNode();n;n=w.nextNode()){for(let i=0;i<n.length;i++){if(!'甲庚辛'.includes(n.data[i]))continue;const r=document.createRange();r.setStart(n,i);r.setEnd(n,i+1);line.push([n.data[i],r.getBoundingClientRect().top]);}};
     return {center:(b.left+b.right-a.left-a.right)/2,width:b.width*.75,cols:[...t.rows[0].cells].map(c=>c.getBoundingClientRect().width*.75),line:line.slice(0,3)};});
     return cs;
   }
`;

it("preserves the V1 compatibility 14 and 15 centered table widths and seventh-character wrap", async () => {
  const cell = (width: number, text: string): string =>
    '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="' + width + '"/></w:tcPr>' +
    '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="Noto Serif CJK SC"/><w:sz w:val="24"/></w:rPr><w:t>' +
    text + "</w:t></w:r></w:p></w:tc>";
  for (const mode of [14, 15]) {
    const docx = mutateDocx("01-text-numbering.docx", {
      "word/settings.xml": (source) => source.replace("</w:settings>",
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="' +
          mode + '"/></w:compat></w:settings>'),
      "word/document.xml": (source) => nativeBody(source,
        '<w:tbl><w:tblPr><w:tblW w:type="auto" w:w="0"/><w:jc w:val="center"/>' +
        '<w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/>' +
        '<w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/>' +
        '<w:insideV w:val="single" w:sz="4"/></w:tblBorders>' +
        '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
        '</w:tblPr><w:tblGrid><w:gridCol w:w="6320"/><w:gridCol w:w="1896"/></w:tblGrid>' +
        "<w:tr>" + cell(6320, "LABEL") + cell(1896, "甲乙丙丁戊己庚辛壬") + "</w:tr></w:tbl>" +
        '<w:sectPr><w:pgSz w:w="10000" w:h="12000"/>' +
        '<w:pgMar w:top="1000" w:right="1000" w:bottom="1000" w:left="1000"/></w:sectPr>'),
    });

    await open(docx);
    for (const [table] of await measureStates(tables)) {
      const [first, seventh, eighth] = table.line;
      expect(table.center).toBeCloseTo(0, 1);
      expect(eighth[1]).toBeGreaterThan(first[1] + 10);
      if (mode === 14) {
        expect(seventh[1]).toBeCloseTo(first[1]);
        expect(table.width).toBeGreaterThan(410.5); expect(table.width).toBeLessThan(412);
      } else {
        expect(seventh[1]).toBeGreaterThan(first[1] + 10);
        expect(table.width).toBeCloseTo(400, 0);
      }
    }
  }
});
it("redistributes automatic cell widths without changing the 284pt AutoFit table", async () => {
  const grid = [640, 2840, 2200];
  const cell = (width: number, text: string, automatic: boolean): string =>
    '<w:tc><w:tcPr><w:tcW w:type="' + (automatic ? "auto" : "dxa") + '" w:w="' +
    (automatic ? 0 : width) + '"/></w:tcPr><w:p><w:r><w:rPr><w:rFonts w:eastAsia="Noto Serif CJK SC"/><w:sz w:val="24"/></w:rPr>' +
    '<w:t>' + text + "</w:t></w:r></w:p></w:tc>";
  const row = (text: readonly string[], automatic = false): string =>
    "<w:tr>" + grid.map((width, index) => cell(width, text[index]!, automatic)).join("") + "</w:tr>";
  const table = (automatic: boolean): string =>
    '<w:tbl><w:tblPr><w:tblW w:type="auto" w:w="0"/><w:jc w:val="center"/>' +
    '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>' +
    "</w:tblPr><w:tblGrid>" + grid.map((width) => '<w:gridCol w:w="' + width + '"/>').join("") +
    "</w:tblGrid>" + row(["编号", "说明", "验收"]) +
    row(["甲", "甲乙丙丁戊己庚辛壬癸甲乙丙丁戊己庚辛壬癸甲乙", "确认事项"], automatic) + "</w:tbl>";
  const native = mutateDocx("01-text-numbering.docx", {
    "word/settings.xml": (source) => source.replace(
      "</w:settings>",
      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>',
    ),
    "word/document.xml": (source) => nativeBody(
      source,
      table(false) + "<w:p/>" + table(true) +
        '<w:sectPr><w:pgSz w:w="7600" w:h="9800"/><w:pgMar w:top="960" w:right="960" w:bottom="960" w:left="960"/></w:sectPr>',
    ),
  });

  await open(native);
  for (const [fixed, auto] of await measureStates(tables)) {
    expect(fixed.cols.map(Math.round)).toEqual([32, 142, 110]);
    expect(auto.cols[1]).toBeGreaterThan(170); expect(auto.cols[2]).toBeLessThan(85);
    expect(auto.width).toBeCloseTo(284, 0);
  }
});

it("keeps a supplementary Han character and its variation selector on one 14pt grid cell", async () => {
  await open(macosWordDocx(wordParagraph(wordRun('汉𠀀\u{e0100}文','<w:sz w:val="36"/>'),'<w:spacing w:before="0" w:after="0"/>'),{section:'<w:docGrid w:type="snapToChars" w:linePitch="480" w:charSpace="8192"/>'}));
  for (const state of await measureStates(`function inspect(scope) {
   const root=scope.querySelector('p');const textNodes=[],walker=document.createTreeWalker(root,4);
   for(let node=walker.nextNode();node;node=walker.nextNode())textNodes.push(node);
   const points=[0,1,5].map(offset=>{
    for (const text of textNodes){if(offset<text.length){const range=document.createRange();range.setStart(text,offset);range.setEnd(text,offset+(text.data.codePointAt(offset)>65535?2:1));const rect=range.getBoundingClientRect(),spacing=parseFloat(getComputedStyle(text.parentElement).letterSpacing)||0;return rect.left+(rect.width-spacing)/2;}offset-=text.length;}
   });
   const width=[...root.querySelectorAll(".sdk-grid-run")].reduce((sum,node)=>sum+node.getBoundingClientRect().width,0);
   return {text:root.textContent,pitch1:points[1]-points[0],pitch2:points[2]-points[1],width};
  }
`)) {
    expect(state.text).toBe("汉𠀀\u{e0100}文");
    for (const pitch of [state.pitch1, state.pitch2]) expect(Math.abs(pitch - 14 * 4 / 3)).toBeLessThan(1);
    expect(Math.abs(state.width - 56)).toBeLessThan(1);
  }
});

it("repeats the 48-row table header at the same height across both columns", async () => {
 const rows=Array.from({length:49},(_,n)=>'<w:tr>'+(n?'':'<w:trPr><w:tblHeader/></w:trPr>')+'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/><w:tcBorders>'+['top','left','bottom','right'].map(x=>'<w:'+x+' w:val="single" w:sz="8" w:color="000000"/>').join('')+'</w:tcBorders></w:tcPr>'+wordParagraph(wordRun(n?'ROW-'+(n-1):'HEADER'),'<w:spacing w:line="240" w:lineRule="auto"/>')+'</w:tc></w:tr>').join('');
 const parts=unzipSync(macosWordDocx('<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>'+rows+'</w:tbl>',{section:'<w:cols w:num="2" w:space="480" w:sep="1"/>'}));
 parts['word/document.xml']=strToU8(strFromU8(parts['word/document.xml']!).replace('w:w="11906" w:h="16838"','w:w="6000" w:h="4800"').replaceAll('"1440"','"480"'));

  await open(zipSync(parts));
  for (const rows of await measureStates(`scope=>[...scope.querySelectorAll('tr')].filter(row=>row.textContent.includes('HEADER')).map(node=>{const rect=node.getBoundingClientRect(),p=node.closest('.word-v3-page')?.getBoundingClientRect();return {cls:node.className,x:rect.left-(p?.left??0),y:rect.top-(p?.top??0)};})`)) {
    expect(rows.length).toBeGreaterThan(1);
    expect(rows[1].y).toBeCloseTo(rows[0].y, 1);
    expect(rows[1].x - rows[0].x).toBeCloseTo(184, 1);
  }
});

it("evaluates body formulas, word and character counts and file name from source instead of stale fields", async () => {
  await open(macosWordDocx(wordParagraph(wordRun('A word count test 你好！'))+wordParagraph(wordField(' = 2026 \\* CHINESENUM3 ','0')+wordRun(' | ')+wordField(' SYMBOL 0x2605 \\u ','?')+wordRun(' | ')+wordField(' NUMWORDS ','words')+wordRun(' | ')+wordField(' NUMCHARS ','chars')+wordRun(' | ')+wordField(' QUOTE 2026 \\* CHINESENUM3 ','0')+wordRun(' | ')+wordField(' FILENAME ','name cache'))), 1);
  for (const text of await measureStates(`scope => scope.querySelectorAll(".word-v3-body p")[1].innerText`))
    expect(text).toBe("二千〇二十六 | ★ | 6 | 22 | 二千〇二十六 | 文档.docx");
});

it("wraps outside both adjacent 72pt shapes at x=0 and x=84pt", async () => {
  await open(macosWordDocx(wordParagraph(wordRun("浮动对象环绕的多行文字与标点，验证左右矩形占位的并集。".repeat(12)))));
  await harness.page.evaluate(async () => {
    const { session, editor } = (window as any).macosParity;
    const id = session.getChunk(session.loadedChunkIds[0]).blocks[0].nodeId;
    for (const x of [0, 84]) await session.insertWordDrawing(id, 0, {
      geometry: { x, y: 0, width: 72, height: 48, rotation: 0, flipH: false, flipV: false },
      layout: { mode: "floating", wrap: "square", horizontal: "column", vertical: "paragraph", distances: { top: 4, right: 6, bottom: 4, left: x ? 6 : 4 } },
      object: { kind: "shape", preset: x ? "roundRect" : "rect", text: x ? "邻浮动" : "左浮动" },
    });
    await editor.idle();
  });
  for (const state of await measureStates(`scope => {
    const boxes = [...scope.querySelectorAll("[data-sdk-word-object]")].filter(n => getComputedStyle(n).visibility === "visible")
      .map(n => n.getBoundingClientRect()).filter(r => r.width).sort((a,b) => a.left - b.left);
    const rects = [];
    for (const p of scope.querySelectorAll(".word-v3-body p")) {
      const walker = document.createTreeWalker(p, 4);
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (n.parentElement.closest("[data-sdk-word-object]")) continue;
        const r = document.createRange(); r.selectNodeContents(n);
        for (const rect of r.getClientRects()) if (rect.width > .1 && boxes.some(b => rect.top < b.bottom - 1 && rect.bottom > b.top + 1)) rects.push(rect);
      }
    }
    return { positions: boxes.map(b => b.left - boxes[0].left), lines: new Set(rects.map(r => Math.round(r.top))).size,
      overlap: rects.some(r => r.left < boxes.at(-1).right - 1) };
  }`)) {
    expect(state.positions).toEqual([0, 112]); expect(state.lines).toBeGreaterThanOrEqual(2); expect(state.overlap).toBe(false);
  }
});

it("resolves unsaved XE and TA markers on their physical page in preview, editing and print", async () => {
  await open(macosWordDocx(wordParagraph(wordField("INDEX", "stale") + wordField("TOA", "stale")) +
    wordParagraph(wordRun("Second page"), "<w:pageBreakBefore/>")), 1);
  const owners = await harness.page.evaluate(async () => {
    const { session, editor } = (window as any).macosParity;
    const target = session.getChunk("s0.c1").blocks[0].nodeId;
    await session.insertFields([{ target, offset: 0, instruction: 'XE "Beta"' },
      { target, offset: 1, instruction: 'TA \\l "Beta case" \\s "Case" \\c 1' }]);
    await editor.idle(); await editor.canvas.measureAll(); await editor.idle();
    return session.getChunk("s0.c1").records.filter((r: any) => r.field === "fields")
      .map((r: any) => session.getStyles().word.nodeChunks[r.value.nodeId] ?? null);
  });
  expect(owners).toEqual([null, null]);
  for (const text of await measureStates("scope => scope.textContent")) {
    expect(text).toContain("Beta, 2");
    expect(text).toMatch(/Beta case\s*2/);
  }
});

it("settles a cold directory prefix before reporting the page while leaving later body chunks cold", async () => {
  await open(macosWordDocx(wordParagraph(wordField("INDEX", "stale")) + Array.from({ length: 30 }, (_, index) =>
    wordParagraph(wordRun("P" + index) + (index === 15 ? wordField('XE "Beta"', "") : ""), "<w:pageBreakBefore/>")).join("")), 1, false);
  const result = await harness.page.evaluate(() => {
    const { editor, errors } = (window as any).macosParity;
    return { text: editor.canvas.stage.querySelector(".word-v3-page").textContent,
      measured: editor.canvas.measurePool.measuredChunkIds, errors };
  });
  expect(result.errors).toEqual([]);
  expect(result.text).toContain("Beta, 17");
  expect(result.measured).not.toContain("s0.c30");
});

it("invalidates only the edited chunk after a theme change on a measured document", async () => {
  await open(macosWordDocx(Array.from({ length: 12 }, (_, i) =>
    wordParagraph(wordRun("Body " + i), i ? "<w:pageBreakBefore/>" : "")).join("")), 1);
  const result = await harness.page.evaluate(async () => {
    const { session, editor, errors } = (window as any).macosParity;
    await session.setWordOptions({theme:{colors:{accent1:"112233"},minorLatin:"Arial"}});
    await editor.idle(); await editor.canvas.measureAll(); await editor.idle();
    const pool = editor.canvas.measurePool, tail = pool.get("s0.c11");
    const views = session.getStyles().word.metadata.word;
    const preserved = [];
    for (let i = 0; i < 3; i++) {
      await session.insertText(session.getChunk("s0.c0").blocks[0].nodeId, 0, "x");
      await editor.idle();
      preserved.push(tail && pool.get("s0.c11") === tail && views === session.getStyles().word.metadata.word);
    }
    return { preserved, errors };
  });
  expect(result).toEqual({ preserved: [true,true,true], errors: [] });
});

it("resolves the same Unicode counts as the panel across cold chunks on screen and in print", async () => {
  await open(macosWordDocx(wordParagraph(wordRun("a-b - -")) + wordParagraph(wordRun("𠮷𠮷 A好 don’t")) +
    wordParagraph(wordField("NUMWORDS", "stale") + wordRun(" ") + wordField("NUMCHARS", "stale"))), 1);
  for (const text of await measureStates(`scope => scope.querySelectorAll(".word-v3-body p")[2].innerText`))
    expect(text.trim()).toBe("6 14");
});

it("locates imported and unsaved XE markers on the final fragment of a multipage paragraph", async () => {
  await open(macosWordDocx(wordParagraph(wordField("INDEX", "stale")) +
    wordParagraph(wordRun("word ".repeat(1700) + "PHYSICALEND") + wordField('XE "Beta"', ""))), 1);
  const value = await harness.page.evaluate(async () => {
    const { session, editor, errors } = (window as any).macosParity;
    const paragraph = session.getChunk("s0.c1").blocks[0];
    await session.insertField(paragraph.nodeId, paragraph.text.length, 'XE "Gamma"');
    await editor.idle();
    const print = await (window as any).wordV3.renderWordV3Print(session, { fonts: (window as any).wordV3Fonts });
    const page = print.pages.findIndex((item: HTMLElement) => item.textContent?.includes("PHYSICALEND")) + 1;
    const text = print.pages[0].textContent;
    print.dispose();
    return { page, text, errors };
  });
  expect(value.errors).toEqual([]);
  expect(value.page).toBeGreaterThan(1);
  expect(value.text).toContain("Beta, " + value.page);
  expect(value.text).toContain("Gamma, " + value.page);
});

it.each(["NUMWORDS", "INDEX"])("resolves %s inserted into a pinned page while the body is cold", async instruction => {
  await open(macosWordDocx(Array.from({ length: 42 }, (_, i) => wordParagraph(
    wordRun("abc") + (i === 35 ? wordField('XE "Omega"', "") : ""), i ? "<w:pageBreakBefore/>" : "")).join("")), 1, false);
  const value = await harness.page.evaluate(async instruction => {
    const { session, editor, errors } = (window as any).macosParity;
    editor.setMode("edit");
    await editor.idle();
    const pin = editor.canvas.pinPageRange(0, 0);
    const cold = !session.getChunk("s0.c35");
    await session.insertField(session.getChunk("s0.c0").blocks[0].nodeId, 0, instruction, "stale");
    await editor.idle();
    const text = editor.canvas.stage.querySelector(".word-v3-page").innerText;
    editor.canvas.unpin(pin);
    return { cold, errors, text };
  }, instruction);
  expect(value.cold).toBe(true);
  expect(value.errors).toEqual([]);
  expect(value.text).toContain(instruction === "NUMWORDS" ? "42" : "Omega, 36");
  expect(value.text).not.toContain("stale");
});
