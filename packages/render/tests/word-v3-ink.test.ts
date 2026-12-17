import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "../../../tests/office-parity-v3/word-zip.js";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { drawingWrapFixture } from "../../../tests/office-parity-v3/word-drawing-wrap-fixture.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

it("uses native baselines and reserves the empty anchor line below a floating rule", async () => {
  const files = unzipSync(drawingWrapFixture({wrap:"topAndBottom"}));
  const part = "word/document.xml", original = strFromU8(files[part]!);
  const rule = original.match(/<w:r><w:drawing[\s\S]*?<\/w:drawing><\/w:r>/)![0]
    .replaceAll('cy="1270000"', 'cy="0"').replace('prst="rect"', 'prst="line"')
    .replace('<wps:cNvSpPr/>', '<wps:cNvCnPr/>');
  const content = (value: string, multiple = false) =>
    '<w:p><w:pPr><w:spacing w:before="0" w:after="0" ' +
    (multiple ? 'w:line="360" w:lineRule="auto"' : 'w:line="560" w:lineRule="exact"') +
    '/></w:pPr>' + value + '</w:p>';
  const text = '<w:r><w:t>会议通知</w:t></w:r>';
  files[part] = strToU8(original.replace(/<w:p>[\s\S]*?(?=<w:sectPr>)/, content(rule) + content(text) + content(text, true)));
  const store = new InMemoryChunkStore({formatVersion:2,documentId:"ink",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
  await importDocxToChunkedPackage(zipSync(files),store,{documentId:"ink"});
  const h = await createMacosWordBrowser();
  try {
    const values = await h.page.evaluate(async input => {
      const w = window as unknown as Record<string, any>;
      const session = w.wordV3.createWordKernelSession({actorId:"ink",store:await w.wordV3Store(input),clientOptions:{inlineFallback:true}});
      await session.open();
      const host = document.getElementById("host")!;
      host.style.color = "rgb(41, 41, 41)";
      const editor = w.WordV3Editor.mountWordV3Editor(host, {session, mode:"readonly", canvas:{background:false}});
      await editor.ready;
      await editor.canvas.measureAll();
      const print = await w.wordV3.renderWordV3Print(session);
      const read = (page: HTMLElement) => {
        const [anchor, fixed, multi] = Array.from(page.querySelectorAll<HTMLElement>(".word-v3-body p"));
        const painted = page.querySelector<HTMLElement>('.word-v3-front [data-word-drawing]')!;
        return {
          clearance: fixed!.getBoundingClientRect().top - anchor!.getBoundingClientRect().bottom + parseFloat(getComputedStyle(anchor!).paddingTop),
          ink: getComputedStyle(fixed!).color,
          fit: painted.querySelector("svg")?.getAttribute("preserveAspectRatio"),
          relative: painted.getBoundingClientRect().top - painted.parentElement!.getBoundingClientRect().top,
          exact: parseFloat(fixed!.style.getPropertyValue("--sdk-word-ink-shift")),
          auto: parseFloat(multi!.style.getPropertyValue("--sdk-word-ink-shift")),
        };
      };
      const result = [read(editor.canvas.stage.querySelector(".word-v3-page")), read(print.pages[0])];
      editor.setMode("edit");
      await editor.idle();
      result.push(read(editor.canvas.stage.querySelector(".word-v3-page")));
      print.dispose();
      await editor.dispose();
      await session.dispose();
      return result;
    }, await wordStoreData(store));
    for (const view of values) {
      expect(view.clearance).toBeCloseTo(20, 0);
      expect(view.relative).toBeCloseTo(0, 1);
      expect(view.fit).toBe("none");
      expect(view.ink).toBe("rgb(0, 0, 0)");
      expect(view.exact).toBeGreaterThan(0);
      expect(view.auto).toBeLessThan(0);
    }
  } finally { await h.close(); }
}, 30000);

it("keeps both lines of inherited exact paragraphs together unless widow control is off", async () => {
  const h = await createMacosWordBrowser();
  try {
    for (const control of ["", '<w:widowControl w:val="0"/>']) {
      const files = unzipSync(drawingWrapFixture());
      // 8,560 twips of available height fit 23 lines of 360 twips each.
      const spacing = '<w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="exact"/>';
      files["word/styles.xml"] = strToU8(strFromU8(files["word/styles.xml"]!).replace(
        /(<w:style [^>]*w:styleId="Normal"[^>]*>)/, "$1<w:pPr>" + spacing + "</w:pPr>",
      ));
      const body = '<w:p><w:r><w:t>序</w:t></w:r></w:p>'.repeat(22) +
        "<w:p><w:pPr>" + control + "</w:pPr><w:r><w:t>甲</w:t><w:br/><w:t>乙</w:t></w:r></w:p>";
      files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]!).replace(/<w:p>[\s\S]*?(?=<w:sectPr>)/, body));
      const store = new InMemoryChunkStore({formatVersion:2,documentId:"widows",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
      await importDocxToChunkedPackage(zipSync(files), store, {documentId:"widows"});
      const pages = await h.page.evaluate(async input => {
        const w = window as unknown as Record<string, any>;
        const session = w.wordV3.createWordKernelSession({actorId:"widows",store:await w.wordV3Store(input),clientOptions:{inlineFallback:true}});
        await session.open();
        const print = await w.wordV3.renderWordV3Print(session);
        const result = print.pages.map((page: HTMLElement) => page.querySelector(".word-v3-body")?.textContent);
        print.dispose();
        await session.dispose();
        return result;
      }, await wordStoreData(store));
      expect(pages).toEqual(control ? ["序".repeat(22) + "甲", "乙"] : ["序".repeat(22), "甲乙"]);
    }
  } finally { await h.close(); }
}, 30000);
