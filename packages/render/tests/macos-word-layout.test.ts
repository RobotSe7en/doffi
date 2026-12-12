import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { createWordKernelSession } from "../../core/src/word-v3/word-session.js";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { tableIndentFixture } from "../../../tests/office-parity-v3/word-table-indent-fixture.js";
import { tableDefaultCases, tableDefaultFixture, rowHeightCases, rowHeightFixture, fontLineFixture } from "../../../tests/office-parity-v3/word-table-default-fixture.js";
import { rowExceptionScopeFixture } from "../../../tests/office-parity-v3/word-row-exception-scope-fixture.js";
import { drawingBodyDefaultsFixture, floatingCompatibilityFixture } from "../../../tests/office-parity-v3/word-floating-compatibility-fixture.js";
import { nativeSingleSpacingFixture, nativeTextBoxGridFixture, wordProducerDrawingFixture } from "../../../tests/office-parity-v3/word-producer-drawing-fixture.js";
import { macosCenteredWrapFixture } from "../../../tests/office-parity-v3/word-center-wrap-fixture.js";
let harness: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { harness = await createMacosWordBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
async function sourceStore(bytes: Uint8Array) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "macos-geometry", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "macos-geometry", blocksPerChunk: 64, tableRowsPerChunk: 128 }); return store;
}
async function inspect(bytes: Uint8Array, fontAlias?: string) {
  const source = await sourceStore(bytes), roundtrip = await sourceStore((await exportChunkedPackageToDocx(source)).bytes);
  return inspectStores([source, roundtrip], fontAlias);
}
async function inspectStores(stores: readonly InMemoryChunkStore[], fontAlias?: string) {
  const results = [];
  for (const store of stores) {
    const states = await harness.page.evaluate(async ({ data, fontAlias }) => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "macos-geometry", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const fonts = fontAlias ? w.wordV3Fonts.filter((font: any) => font.family === "Doffi Sans SC").map((font: any) => ({ ...font, family: fontAlias, aliases: [], fallbackOnly: false })) : w.wordV3Fonts;
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    const descriptor = session.getStyles().word.chunks.find((item: any) => item.sectionIndex === 0), parent = document.createElement("div"); editor.canvas.element.shadowRoot.append(parent);
    const measured = await w.wordV3.createWordChunkDom(document, parent, session.getChunk(descriptor.chunkId), session.getStyles(), descriptor, { limits: editor.canvas.measurePool.limits, fonts, storyViews: session.loadedChunkIds.filter((id: string) => id !== descriptor.chunkId).map((id: string) => session.getChunk(id)) });
    const nativeMargins = [...measured.flow.querySelectorAll("table")].map((node: Element) => ({ left: parseFloat(getComputedStyle(node).marginLeft), right: parseFloat(getComputedStyle(node).marginRight) })); measured.dispose(); parent.remove();
    const snapshot = () => {
      const stage = editor.canvas.stage as HTMLElement, body = stage.querySelector<HTMLElement>(".word-v3-body")!, origin = body.getBoundingClientRect(), reference = [...stage.querySelectorAll<HTMLElement>("p")].find(node => node.textContent === "REFERENCE");
      const left = (node: Element): number => { const range = document.createRange(); range.selectNodeContents(node); return range.getBoundingClientRect().left; }, referenceX = reference ? left(reference) : origin.left;
      const tables = [...stage.querySelectorAll<HTMLTableElement>("table")].map(node => ({ offset: (node.getBoundingClientRect().left - origin.left) * .75, margin: parseFloat(getComputedStyle(node).marginLeft) * .75, padding: [...node.querySelectorAll<HTMLElement>("td")].map(cell => ({ left: parseFloat(getComputedStyle(cell).paddingLeft) * .75, top: parseFloat(getComputedStyle(cell).paddingTop) * .75, bottom: parseFloat(getComputedStyle(cell).paddingBottom) * .75 })) }));
      const rows = [...stage.querySelectorAll<HTMLTableRowElement>('tr:not([data-word-row-placeholder])')].map(row => row.getBoundingClientRect().height * .75);
      const points = Object.fromEntries([...stage.querySelectorAll<HTMLElement>("td p")].filter(node => node.textContent?.startsWith("R")).map(node => [node.textContent!, (left(node) - referenceX) * .75]));
      const objects = [...stage.querySelectorAll<HTMLElement>("[data-sdk-word-object]")].filter(node => getComputedStyle(node).visibility === "visible" && node.getBoundingClientRect().width > 0).map(node => { const rect = node.getBoundingClientRect(), paper = node.closest(".word-v3-page")!.getBoundingClientRect(), text = node.querySelector<HTMLElement>(".sdk-word-drawing-text"), scale = node.querySelector<HTMLElement>(".sdk-word-run-width-text"); return { x: (rect.x - paper.x) * .75, y: (rect.y - paper.y) * .75, width: rect.width * .75, height: rect.height * .75, text: node.textContent, scale: scale ? new DOMMatrix(getComputedStyle(scale).transform).a : undefined, padding: text ? { left: parseFloat(getComputedStyle(text).paddingLeft) * .75, top: parseFloat(getComputedStyle(text).paddingTop) * .75, right: parseFloat(getComputedStyle(text).paddingRight) * .75 } : undefined }; });
      const floatObject = [...stage.querySelectorAll<HTMLElement>("[data-sdk-word-object]")].find(node => getComputedStyle(node).visibility === "visible" && node.getBoundingClientRect().width > 0), objectBox = floatObject?.getBoundingClientRect(), wrappingRects: DOMRect[] = [];
      if (objectBox) for (const para of stage.querySelectorAll(".word-v3-body p")) { const walker = document.createTreeWalker(para, 4); for (let node = walker.nextNode(); node; node = walker.nextNode()) { if (node.parentElement?.closest("[data-sdk-word-object]")) continue; const range = document.createRange(); range.selectNodeContents(node); wrappingRects.push(...range.getClientRects()); } }
      const beside = objectBox ? wrappingRects.filter(rect => rect.top < objectBox.bottom - 1 && rect.bottom > objectBox.top + 1 && rect.width > .1) : [];
      const wrap = objectBox ? { left: beside.some(rect => rect.right <= objectBox.left + 1), right: beside.some(rect => rect.left >= objectBox.right - 1), overlap: beside.some(rect => rect.right > objectBox.left + 1 && rect.left < objectBox.right - 1) } : undefined;
      let cellTextTop: number | undefined;
      const cell = stage.querySelector("td");
      if (cell) { const walker = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT); for (let text = walker.nextNode(); text; text = walker.nextNode()) { if (!text.textContent?.trim() || text.parentElement?.closest("[data-sdk-word-object]")) continue; const range = document.createRange(); range.setStart(text, 0); range.setEnd(text, 1); const rect = range.getBoundingClientRect(); if (rect.width > 0) { cellTextTop = (rect.top - cell.closest(".word-v3-page")!.getBoundingClientRect().top) * .75; break; } } }
      const nativeLayoutInCell = session.getDrawings()[0]?.layout.layoutInCell;
      const textBox = floatObject?.querySelector(".sdk-word-drawing-text p"), lineTops: number[] = [];
      if (textBox) { const walker = document.createTreeWalker(textBox, 4); for (let node = walker.nextNode(); node; node = walker.nextNode()) { if (node.textContent !== "Single" && node.textContent !== "Second") continue; const range = document.createRange(); range.selectNodeContents(node); lineTops.push(range.getBoundingClientRect().top); } }
      const textBoxPitch = lineTops.length === 2 ? (lineTops[1]! - lineTops[0]!) * .75 : undefined;
      const lineHeights = [...stage.querySelectorAll<HTMLElement>("td p,.sdk-word-drawing-text p")].map(node => { const range = document.createRange(); range.selectNodeContents(node); return { text: node.textContent, height: node.getBoundingClientRect().height, line: parseFloat(getComputedStyle(node).lineHeight), rects: [...range.getClientRects()].filter(rect => rect.width > 0).map(rect => ({ top: rect.top, height: rect.height })) }; });
      return { tables, rows, points, objects, lineHeights, nativeMargins, wrap, textBoxPitch, cellTextTop, nativeLayoutInCell, errors: [...errors] };
    };
    const states = [snapshot()]; editor.setMode("edit"); await editor.idle(); states.push(snapshot());
    const canonical = () => session.loadedChunkIds.map((id: string) => [id, w.wordV3.wordChunkHtml(session.getChunk(id))]);
    const liveStage = editor.canvas.stage as HTMLElement;
    const paragraph = [...liveStage.querySelectorAll<HTMLElement>(".word-v3-body [data-word-source-node]")].map(span => ({span, node: session.getChunk((span.closest("[data-word-chunk-id]") as HTMLElement)!.dataset.wordChunkId).nodes.get(span.dataset.wordSourceNode)})).find(({span,node}) => node?.text?.length > 2 && !node.attributes["data-word-native-object"] && getComputedStyle(span).visibility === "visible" && span.getClientRects().length > 0 && span.getBoundingClientRect().width > 0 && !!span.textContent && /[^\ufffc]/.test(node.text.slice(Number(span.dataset.wordFrom),Number(span.dataset.wordTo))));
    const tableProperties = () => session.loadedChunkIds.flatMap((id: string) => [...session.getChunk(id).nodes.values()].filter((node: any) => node.kind === "table").map((node: any) => [node.nodeId, node.properties]));
    const current = { editor, session, snapshot, canonical, tableProperties, beforeSource: JSON.stringify(canonical()), beforeTables: JSON.stringify(tableProperties()), beforeGeometry: JSON.stringify(snapshot(), (key,value)=>key==="errors"?undefined:value), paragraph: paragraph?.node, errors };
    w.macosGeometry = current;
    if (paragraph) { const chunkId = (paragraph.span.closest("[data-word-chunk-id]") as HTMLElement)!.dataset.wordChunkId, offset = Math.min(w.wordV3.wordParagraphContentEnd(paragraph.node), Number(paragraph.span.dataset.wordTo)); Object.assign(current,{chunkId,offset,beforeText:paragraph.node.text}); editor.selection.set({chunkId,nodeId:paragraph.node.nodeId,offset}); editor.canvas.stage.focus({preventScroll:true}); editor.input.restore(); }
    return states;
    }, { data: await wordStoreData(store), fontAlias });
    try {
      if (await harness.page.evaluate(() => !!(window as unknown as Record<string,any>).macosGeometry.paragraph)) {
        await harness.page.keyboard.insertText("Z");
        await harness.page.evaluate(async () => {
          const w=window as unknown as Record<string,any>,current=w.macosGeometry,{editor,session,paragraph,errors}=current;
          await editor.idle();
          const changed=session.getChunk(current.chunkId).nodes.get(paragraph.nodeId).text;
          if(changed!==current.beforeText.slice(0,current.offset)+"Z"+current.beforeText.slice(current.offset)) errors.push("Native input did not preserve exact source text: "+JSON.stringify({offset:current.offset,from:current.paragraph.from,before:current.beforeText.length,after:changed.length,inserted:changed.indexOf("Z"),selection:editor.selection.range}));
          if(JSON.stringify(current.tableProperties())!==current.beforeTables) errors.push("Native input changed table source properties");
          await editor.commands.undo(); await editor.idle();
          if(JSON.stringify(current.canonical())!==current.beforeSource) errors.push("Native input Undo changed canonical source");
          if(JSON.stringify(current.snapshot(), (key,value)=>key==="errors"?undefined:value)!==current.beforeGeometry) errors.push("Native geometry changed after current native input and undo");
        });
      }
      const errors = await harness.page.evaluate(() => [...(window as unknown as Record<string,any>).macosGeometry.errors] as string[]);
      results.push(...states.map(state=>({...state,errors})));
    } finally { await harness.page.evaluate(async () => { const w=window as unknown as Record<string,any>,{editor,session}=w.macosGeometry; delete w.macosGeometry; await editor.dispose(); await session.dispose(); }); }
  }
  return results;
}
const indentCases = [{}, { mode: 12 }, { mode: 14, styled: true }, { mode: 15, styled: true }, { mode: 14, styled: true, cellOverride: true }, { mode: 14, rtl: true, cellOverride: true }, { mode: 14, nested: true }, { mode: 14, styled: true, ignoredIndent: true }];
describe("macOS native Word geometry migrated to current v3", () => {
  it.each(indentCases)("MAC-WORD-03 native compatibility/inheritance/leading-cell table origin %j", async options => {
    const results = await inspect(tableIndentFixture(options));
    const expected = options.mode === 15 ? 12 : 12 - (options.cellOverride ? 5 : 7);
    for (const state of results) { expect(state.errors).toEqual([]); expect(options.rtl ? state.nativeMargins[0]!.right : state.nativeMargins[0]!.left).toBeCloseTo(expected * 4 / 3, 2); if (!options.rtl) expect(Math.abs(state.tables[0]!.offset - expected)).toBeLessThanOrEqual(1 / 64); if (options.nested) expect(state.tables[1]!.margin).toBe(0); }
  });
  it("MAC-WORD-20 physical CSS table margins keep one inset through current Kernel formatting, export, input undo and reset", async () => {
    const source = await sourceStore(tableIndentFixture({ mode: 12 })), session = createWordKernelSession({ actorId: "physical-table", store: source, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const table = session.getChunk(session.loadedChunkIds[0]!)!.blocks.find(node => node.tagName === "table")!;
      await session.formatNode(table.nodeId, { "--word-table-indent-origin": "initial", "margin-left": "18pt" }); await session.flush();
      const native = await sourceStore((await exportChunkedPackageToDocx(source)).bytes);
      for (const state of await inspectStores([source, native])) { expect(state.errors).toEqual([]); expect(state.nativeMargins[0]!.left).toBeCloseTo(24, 2); expect(Math.abs(state.tables[0]!.offset - 18)).toBeLessThanOrEqual(1 / 64); }
      await session.formatNode(table.nodeId, { "margin-left": "initial" }); await session.flush();
      const reset = await sourceStore((await exportChunkedPackageToDocx(source)).bytes);
      for (const state of await inspectStores([source, reset])) { expect(state.errors).toEqual([]); expect(state.nativeMargins[0]!.left).toBeCloseTo(0, 2); }
    } finally { await session.dispose(); }
  });
  it.each(tableDefaultCases.flatMap(spec => ([14, 15] as const).map(mode => ({ ...spec, mode }))))("MAC-WORD-04 native stock defaults $kind mode $mode", async ({ kind, padding, mode }) => {
    for (const state of await inspect(tableDefaultFixture(kind, { mode }))) { expect(state.errors).toEqual([]); expect(state.tables[0]!.padding[0]!.left).toBeCloseTo(padding, 4); expect(state.nativeMargins[0]!.left).toBeCloseTo((mode === 14 ? -padding : 0) * 4 / 3, 2); expect(Math.abs(state.tables[0]!.offset - (mode === 14 ? -padding : 0))).toBeLessThanOrEqual(1 / 64); }
  });
  it.each(["Layout Coverage Fixture", "serif"])("MAC-WORD-19 font coverage drives automatic table line metrics independently of family name: %s", async family => {
    for (const state of await inspect(fontLineFixture(family), "Layout Coverage Fixture")) {
      expect(state.errors).toEqual([]); const lines = state.lineHeights.map(item => item.line);
      for (const index of [0, 2, 4]) { expect(state.rows[index]! * 4 / 3).toBeCloseTo(lines[index]! * 2, 0); if (family === "Layout Coverage Fixture") { expect(state.rows[index]! * 4 / 3).toBeCloseTo(state.rows[index + 1]! * 4 / 3, 1); expect(lines[index]).toBeCloseTo(lines[index + 1]!, 2); } }
      expect(lines[2]! / lines[0]!).toBeCloseTo(1.5, 2); expect(lines[4]! / lines[2]!).toBeCloseTo(1.5, 2);
    }
  });
  it.each([14, 15] as const)("MAC-WORD-05 exact/minimum row heights and whole-row margins mode %s", async mode => {
    for (const state of await inspect(rowHeightFixture(mode))) {
      expect(state.errors).toEqual([]);
      for (const [index, spec] of rowHeightCases.entries()) { const top = Math.max(spec.top, "otherTop" in spec ? spec.otherTop : 0); if (spec.rule === "auto") expect(state.rows[index]).toBeLessThan(spec.height); else expect(state.rows[index]).toBeCloseTo(spec.height + spec.bottom + (spec.rule === "atLeast" ? top + 1 : 0), 1); if ("otherTop" in spec) { expect(state.tables[0]!.padding[index * 2]!.top).toBeCloseTo(top, 3); expect(state.tables[0]!.padding[index * 2 + 1]!.bottom).toBeCloseTo(spec.bottom, 3); } }
    }
  });
  const rowCases = ([14, 15] as const).flatMap(mode => (["indent", "width", "align", "first-indent", "first-width", "first-align"] as const).flatMap(kind => [false, true].flatMap(merged => (kind.endsWith("align") ? [false, true] : [false]).map(direct => ({ mode, kind, merged, direct })))));
  it.each(rowCases)("MAC-WORD-06 row exception mode $mode / $kind / merged $merged / direct $direct", async ({ mode, kind, merged, direct }) => {
    for (const state of await inspect(rowExceptionScopeFixture(mode, kind, merged, direct))) {
      expect(state.errors).toEqual([]); const track = kind === "first-width" || kind === "first-align" ? 60 : 80;
      for (let row = 0; row < 3; row++) { let start = (mode === 14 ? 12 : 19.5) + (kind === "first-indent" ? 18 : 0); if (kind === "indent" && row > 0) start += row === 1 ? 4 : -4; if ((kind === "align" && mode === 14 && row > 0) || (kind === "first-align" && (mode === 15 || row === 0))) start = kind === "align" && row === 2 ? 225.3 : (451.3 - track * 3) / 2 + 7; for (let col = 0; col < 3; col++) { if (merged && row === 1 && col === 0) continue; expect(Math.abs(state.points[`R${row}C${col}`]! - start - col * track)).toBeLessThan(1.1); } }
    }
  });
  const floatCases = ([14, 15] as const).flatMap(mode => (["drawing", "cell", "cell-outside", "cell-none"] as const).flatMap(kind => (kind === "cell-outside" ? [undefined, "paragraph", "row"] as const : [undefined]).map(preceding => ({ mode, kind, preceding }))));
  it.each(floatCases)("MAC-WORD-07 floating scope mode $mode / $kind / preceding $preceding", async ({ mode, kind, preceding }) => {
    for (const state of await inspect(floatingCompatibilityFixture(mode, kind, preceding))) {
      expect(state.errors).toEqual([]); expect(state.objects.length).toBe(1); const box = state.objects[0]!, inCell = kind !== "drawing" && (kind === "cell" || mode === 15), offset = preceding === "row" ? 44 : preceding === "paragraph" && inCell ? 16 : 0;
      expect(box.x).toBeCloseTo(inCell ? 43 : 130, 1); expect(box.y).toBeCloseTo((inCell ? 52 : 48) + offset, 1); expect(box.width).toBeCloseTo(160, 1); expect(box.height).toBeCloseTo(100, 1);
      expect(state.nativeLayoutInCell).toBe(kind === "cell");
      if (inCell && kind !== "cell-none" && !preceding) { expect(state.cellTextTop).toBeGreaterThan(box.y + box.height); expect(state.cellTextTop! - box.y - box.height).toBeLessThan(10); }
    }
  });
  it.each(["", 'lIns="0" tIns="25400"'])("MAC-WORD-08 shape text native margins %s", async body => {
    for (const state of await inspect(drawingBodyDefaultsFixture(body))) { expect(state.errors).toEqual([]); const box = state.objects[0]!; expect(box.padding?.left).toBeCloseTo(body ? 0 : 7.2, 2); expect(box.padding?.top).toBeCloseTo(body ? 2 : 3.6, 2); expect(box.padding?.right).toBeCloseTo(7.2, 2); }
  });
  it.each([{ scale: 75 }, { connector: true }, { hidden: true }, { oversized: true, scale: 90 }, { offset: -5, scale: 90 }])("MAC-WORD-09 producer fonts/scale/hidden/extent %j", async options => {
    for (const state of await inspect(wordProducerDrawingFixture(options))) { expect(state.errors).toEqual([]); if (options.hidden) expect(state.objects).toEqual([]); else { expect(state.objects.length).toBe(1); if ("scale" in options) { expect(state.objects[0]!.scale).toBeCloseTo(options.scale! / 100, 3); expect(state.objects[0]!.text).toContain("合成文本框"); } if (options.offset !== undefined) expect(state.objects[0]!.x).toBeCloseTo(36, 1); } }
  });
  it.each(["center", "right", "snapToChars", "linesAndChars", "long", "multi"] as const)("MAC-WORD-11 centered wrapping uses both sides without overlap: %s", async variant => {
    for (const state of await inspect(macosCenteredWrapFixture(variant))) { expect(state.errors).toEqual([]); expect(state.wrap).toEqual({ left: true, right: true, overlap: false }); if (variant === "multi") expect(state.objects.length).toBe(2); }
  });
  it("MAC-WORD-12 textbox section grid, snap-off and exact spacing remain independent", async () => {
    const baseline = await inspect(nativeTextBoxGridFixture());
    for (const options of [{ grid: true }, { grid: true, snap: false }, { grid: true, exact: 20 }]) {
      const states = await inspect(nativeTextBoxGridFixture(options));
      for (const [index, state] of states.entries()) { expect(state.errors).toEqual([]); const pitch = state.textBoxPitch!; expect(pitch).toBeGreaterThan(0); if ("exact" in options) expect(pitch).toBeCloseTo(20, 1); else if ("snap" in options) expect(pitch).toBeCloseTo(baseline[index]!.textBoxPitch!, 1); else { expect(pitch).toBeCloseTo(Math.round(pitch / 15.6) * 15.6, 1); expect(Math.abs(pitch - baseline[index]!.textBoxPitch!)).toBeGreaterThan(.5); } }
    }
  });
  it("MAC-WORD-10 omitted native line spacing matches explicit automatic single in table and floating text", async () => {
    const omitted = await inspect(nativeSingleSpacingFixture(false)), explicit = await inspect(nativeSingleSpacingFixture(true));
    const reference=omitted[0]!.lineHeights; for (const state of [...omitted,...explicit]) for(const[index,box]of state.lineHeights.entries()){expect(box.height).toBeCloseTo(reference[index]!.height,1);expect(box.line).toBeCloseTo(reference[index]!.line,1);}
    for (const [index, state] of omitted.entries()) { expect(state.errors).toEqual([]); expect(explicit[index]!.errors).toEqual([]); expect(state.lineHeights.length).toBeGreaterThan(2); expect(state.lineHeights.every(box=>Number.isFinite(box.line)&&box.line>30)).toBe(true); expect(state.lineHeights.map(({ text, height, line }) => ({ text, height, line }))).toEqual(explicit[index]!.lineHeights.map(({ text, height, line }) => ({ text, height, line }))); }
  });
});

it.each([14, 15] as const)("MAC-WORD-06 deleting the first row re-resolves native row width exceptions and undo restores source and geometry in mode %s", async mode => {
  const store = await sourceStore(rowExceptionScopeFixture(mode, "width", false, false));
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "row-exception-edit", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { fonts: w.wordV3Fonts, background: false }, onError: (error: Error) => errors.push(error.message) });
    try {
      await editor.ready; await editor.canvas.measureAll(); await editor.idle();
      const chunkId = editor.canvas.layout.chunkIds[0], table = session.getChunk(chunkId).blocks.find((node: any) => node.tagName === "table"), source = () => session.getChunk(chunkId).blocks.map((node: any) => w.wordV3.wordNodeHtml(node)).join(""), width = () => editor.canvas.stage.querySelector("table").getBoundingClientRect().width;
      const before = { source: source(), width: width() };
      await editor.run(() => session.deleteTableRow(table.nodeId, 0)); await editor.canvas.measureAll(); await editor.idle(); const deleted = width();
      await editor.commands.undo(); await editor.canvas.measureAll(); await editor.idle();
      return { before, deleted, undo: { source: source(), width: width() }, errors };
    } finally { await editor.dispose(); await session.dispose(); }
  }, await wordStoreData(store));
  expect(result.deleted).toBeLessThan(result.before.width - 50); expect(result.undo.source).toBe(result.before.source); expect(result.undo.width).toBeCloseTo(result.before.width, 1); expect(result.errors).toEqual([]);
}, 60000);

it.each([14, 15] as const)("MAC-WORD-05 native keyboard row resizing changes the outer height by one point with exact source undo in mode %s", async mode => {
  const store = await sourceStore(rowHeightFixture(mode));
  await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "row-keyboard", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { fonts: w.wordV3Fonts, background: false }, onError: (error: Error) => errors.push(error.message) });
    await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    const canonical = () => session.loadedChunkIds.map((id: string) => w.wordV3.wordChunkHtml(session.getChunk(id))).join("");
    w.macosRowEditor = { session, editor, errors, canonical, before: canonical() };
  }, await wordStoreData(store));
  try {
    for (const index of [0, 2, 6]) {
      const before = await harness.page.evaluate(index => { const w = window as unknown as Record<string,any>; return w.macosRowEditor.editor.canvas.stage.querySelectorAll("tr")[index].getBoundingClientRect().height * .75; }, index);
      await harness.page.getByRole("button", { name: `调整第 ${index + 1} 行高度`, exact: true }).press("ArrowDown");
      const result = await harness.page.evaluate(async index => {
        const w = window as unknown as Record<string,any>, current = w.macosRowEditor; await current.editor.idle(); await current.editor.canvas.measureAll(); await current.editor.idle();
        const height = current.editor.canvas.stage.querySelectorAll("tr")[index].getBoundingClientRect().height * .75;
        await current.editor.commands.undo(); await current.editor.idle();
        return { height, source: current.canonical(), before: current.before, errors: current.errors };
      }, index);
      expect(result.height).toBeCloseTo(before + 1, 1); expect(result.source).toBe(result.before); expect(result.errors).toEqual([]);
    }
    const rapid = await harness.page.evaluate(async () => {
      const w=window as unknown as Record<string,any>,current=w.macosRowEditor,stage=current.editor.canvas.stage as HTMLElement,first=stage.querySelector("tr")!,before=first.getBoundingClientRect().height*.75,handle=current.editor.canvas.element.shadowRoot.querySelector('[data-word-v3-resize-row="'+CSS.escape(first.getAttribute("data-node-id")!)+'"]');
      handle.dispatchEvent(new KeyboardEvent("keydown",{key:"ArrowDown",bubbles:true,cancelable:true}));handle.dispatchEvent(new KeyboardEvent("keydown",{key:"ArrowDown",bubbles:true,cancelable:true}));await current.editor.idle();
      const after=stage.querySelector("tr")!.getBoundingClientRect().height*.75;await current.editor.commands.undo();await current.editor.commands.undo();await current.editor.idle();return{before,after,source:current.canonical(),original:current.before};
    });
    expect(rapid.after).toBeCloseTo(rapid.before+2,1);expect(rapid.source).toBe(rapid.original);
  } finally { await harness.page.evaluate(async () => { const w = window as unknown as Record<string,any>, {editor,session}=w.macosRowEditor; delete w.macosRowEditor; await editor.dispose(); await session.dispose(); }); }
}, 60000);
