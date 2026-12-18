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
          mac: navigator.platform.startsWith("Mac") && devicePixelRatio < 1.5,
          offset: new DOMMatrix(getComputedStyle(painted.querySelector("svg")!).transform).f,
          paintOffset: new DOMMatrix(getComputedStyle(painted.querySelector("svg path")!).transform).f,
          relative: painted.getBoundingClientRect().top - painted.parentElement!.getBoundingClientRect().top,
          exact: parseFloat(fixed!.style.getPropertyValue("--sdk-word-ink-shift")),
          auto: parseFloat(multi!.style.getPropertyValue("--sdk-word-ink-shift")),
        };
      };
      const result = [read(editor.canvas.stage.querySelector(".word-v3-page")), read(print.pages[0])];
      editor.setMode("edit");
      await editor.idle();
      result.push(read(editor.canvas.stage.querySelector(".word-v3-page")));
      const width = (page: HTMLElement) =>
        parseFloat(getComputedStyle(page.querySelector(".word-v3-front svg path")!).strokeWidth);
      await editor.canvas.setZoom(.5);
      const half = width(editor.canvas.stage), paper = width(print.pages[0]);
      await editor.canvas.setZoom(1);
      const restored = width(editor.canvas.stage);
      print.dispose();
      await editor.dispose();
      await session.dispose();
      return {result, half, paper, restored};
    }, await wordStoreData(store));
    expect(values.half).toBe(values.result[0]!.mac ? 1.5 : .75);
    expect(values.paper).toBe(.75);
    expect(values.restored).toBe(.75);
    for (const [index,view] of values.result.entries()) {
      expect(view.offset).toBeCloseTo(0, 2);
      expect(view.paintOffset).toBeCloseTo(view.mac && index !== 1 ? .375 : 0, 3);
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

it("uses a synthetic Chinese face and the host's bold Latin face in one native run across surfaces", async () => {
  const files = unzipSync(drawingWrapFixture());
  const properties = '<w:rFonts w:ascii="LatinPair" w:hAnsi="LatinPair" w:eastAsia="SimHei"/>';
  const body = '<w:p><w:r><w:rPr>' + properties + '<w:b/><w:color w:val="DB1717"/><w:sz w:val="24"/>' +
    '</w:rPr><w:t>山海AZ</w:t></w:r><w:r><w:rPr>' + properties + '</w:rPr><w:t>书</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:shd w:fill="1F3445"/></w:pPr>' +
    ["SimHei", "LatinPair"].map(family => '<w:r><w:rPr><w:rFonts w:eastAsia="' + family +
      '"/><w:b/><w:sz w:val="24"/><w:color w:val="E1F5F9"/></w:rPr><w:t>复核</w:t></w:r>').join("") + '</w:p>' +
    '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="LatinPair"/><w:b/></w:rPr><w:t>核准</w:t></w:r></w:p>';
  files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]!).replace(/<w:p>[\s\S]*?(?=<w:sectPr>)/, body));
  const store = new InMemoryChunkStore({formatVersion:2,documentId:"faces",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
  await importDocxToChunkedPackage(zipSync(files),store,{documentId:"faces"});
  const h = await createMacosWordBrowser();
  try {
    const views = await h.page.evaluate(async input => {
      const w = window as unknown as Record<string, any>;
      const session = w.wordV3.createWordKernelSession({actorId:"ink",store:await w.wordV3Store(input),clientOptions:{inlineFallback:true}});
      await session.open();
      // A fixed open-source fixture makes face availability deterministic on CI.
      const fonts = [["SimHei","400"],["LatinPair","400"],["LatinPair","700"]].map(([family,weight]) =>
        ({family,aliases:[],weight,style:"normal",load:w.wordV3Fonts[0].load}));
      const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), {
        session, mode:"readonly",canvas:{background:false,fonts},
      });
      await editor.ready;
      await editor.canvas.measureAll();
      const read = (root: HTMLElement) =>
        [...root.querySelectorAll<HTMLElement>(".word-v3-body [data-sdk-word-script-view]")].map(node => {
          const css = getComputedStyle(node);
          return { text:node.textContent, color:css.webkitTextStrokeColor, weight:css.fontWeight,
            smoothing:css.getPropertyValue("-webkit-font-smoothing"),
            stroke:parseFloat(css.webkitTextStrokeWidth), spacing:parseFloat(css.letterSpacing) || 0 };
        });
      const print = await w.wordV3.renderWordV3Print(session,{fonts});
      const result = [read(editor.canvas.stage),read(print.pages[0])];
      editor.setMode("edit");
      await editor.idle();
      result.push(read(editor.canvas.stage));
      for (const zoom of [.5, 1.25, 1]) {
        await editor.canvas.setZoom(zoom);
        result.push(read(editor.canvas.stage));
      }
      result.push(read(print.pages[0]));
      print.dispose();
      await editor.dispose();
      await session.dispose();
      return {result, lowDensityMac:navigator.platform.startsWith("Mac") && devicePixelRatio < 1.5};
    }, await wordStoreData(store));
    for (const [index,view] of views.result.entries()) {
      const screen = views.lowDensityMac && index !== 1 && index !== 6;
      expect(view).toHaveLength(6);
      expect(view[0]).toMatchObject({text:"山海",weight:"700",color:"rgb(219, 23, 23)"});
      const delta = index === 3 ? .85 : index === 4 ? -.17 : 0;
      expect(view[0]!.stroke).toBeCloseTo(screen ? 1.046 + delta : .596, 2);
      expect(view[0]!.spacing).toBeCloseTo(16 * 5 / 256, 3);
      expect(view[1]).toMatchObject({text:"AZ",weight:"700",stroke:screen ? .18 : 0,spacing:0});
      expect(view[2]).toMatchObject({text:"书",weight:"400",stroke:0,spacing:0,
        smoothing:screen ? "antialiased" : "auto"});
      if (screen) expect(view[0]!.smoothing).toBe("auto");
      expect(view[3]).toMatchObject({text:"复核",weight:"700",color:"rgb(225, 245, 249)"});
      expect(view[3]!.stroke).toBeCloseTo(screen ? 16 * .03 : .596, 2);
      expect(view[3]!.spacing).toBeCloseTo(view[0]!.spacing, 3);
      expect(view[4]).toMatchObject({text:"复核",weight:"700",stroke:0,spacing:0});
      expect(view[5]).toMatchObject({text:"核准",weight:"700",stroke:0,spacing:0});
      if (screen) expect(view.slice(3).map(run => run.smoothing)).toEqual(["antialiased", "antialiased", "antialiased"]);
    }
  } finally { await h.close(); }
}, 30000);
