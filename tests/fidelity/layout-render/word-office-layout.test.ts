import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { resolve } from "node:path";
import { build } from "vite";
import { readFileSync } from "node:fs";
import { readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
const strFromU8 = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const strToU8 = (text: string): Uint8Array => new TextEncoder().encode(text);
const unzipSync = (bytes: Uint8Array): Record<string, Uint8Array> => Object.fromEntries(readDocumentZip(bytes));
const zipSync = (files: Record<string, Uint8Array>): Uint8Array => writeOpcZip(new Map(Object.entries(files)));
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createWordEditorBrowser } from "../../performance/stress/word-editor-benchmark.mjs";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
let harness: Awaited<ReturnType<typeof createWordEditorBrowser>>;
beforeAll(async () => {
  harness = await createWordEditorBrowser();
  const built = await build({ configFile: false, logLevel: "error", build: { write: false, target: "es2019", minify: false, lib: { entry: resolve("packages/editor/src/editors/word/dom.ts"), name: "Reconcile", formats: ["iife"] } } });
  const result = Array.isArray(built) ? built[0]! : built; if (!("output" in result)) throw new Error("Unexpected reconciliation watcher."); const bundle = result.output.find(item => item.type === "chunk"); if (!bundle || bundle.type !== "chunk") throw new Error("Missing reconciliation bundle."); await harness.page.addScriptTag({ content: bundle.code });
}, 120000);
afterAll(async () => { await harness?.close(); });
const p = (text: string, extra = ""): string => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>${extra}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const text = "Wrapping ordinary text around native Office geometry preserves line positions. ";
function fixture(body: string, height = 8000, styles = ""): Uint8Array {
  const files = unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url))));
  files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]!).replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${body}<w:sectPr><w:pgSz w:w="8400" w:h="${height}"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:body>`));
  files["word/styles.xml"] = strToU8('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:sz w:val="24"/></w:rPr></w:style>' + styles + '</w:styles>');
  return zipSync(files);
}
function table(position = ""): string { return `<w:tbl><w:tblPr>${position}<w:tblW w:type="dxa" w:w="2400"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="8"/><w:bottom w:val="single" w:sz="8"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1100" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2400"/></w:tcPr>${p("FLOAT CELL")}</w:tc></w:tr></w:tbl>`; }
function drawing(behind: boolean, tight: boolean): string {
  const wrap = tight ? '<wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="1"><wp:start x="10800" y="0"/><wp:lineTo x="21600" y="10800"/><wp:lineTo x="10800" y="21600"/><wp:lineTo x="0" y="10800"/></wp:wrapPolygon></wp:wrapTight>' : '<wp:wrapSquare wrapText="bothSides"/>';
  return `<w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:anchor distT="25400" distB="38100" distL="38100" distR="50800" simplePos="0" relativeHeight="1" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>152400</wp:posOffset></wp:positionV><wp:extent cx="1524000" cy="1016000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}<wp:docPr id="1" name="Native shape"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="1016000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FACC15"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}
async function inspect(bytes: Uint8Array, tableRowsPerChunk = 128, tight = false) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "office-layout", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId: "office-layout", blocksPerChunk: 16, tableRowsPerChunk });
  return harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, session = w.doffiWord.createWordKernelSession({ actorId: "layout", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await session.open();
    const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordFonts }, onError: (e: Error) => errors.push(e.message) });
    await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    const canvas = editor.canvas as import("../../../packages/render/src/word/virtualized-canvas.js").VirtualizedWordCanvas, stage = canvas.stage;
    const snapshot = () => [...stage.querySelectorAll<HTMLElement>(".doffi-word-fragment")].map(node => {
      const page = node.closest<HTMLElement>(".doffi-word-page")!.getBoundingClientRect(), rect = node.getBoundingClientRect();
      return [node.closest<HTMLElement>(".doffi-word-page")!.dataset.wordPageIndex, node.dataset.wordBlockId, node.dataset.wordLayer, Math.round((rect.left - page.left) * 64) / 64, Math.round((rect.top - page.top) * 64) / 64, Math.round(rect.width * 64) / 64, node.textContent];
    }).sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b)));
    const before = snapshot(); w.__wordDigestCalls = 0;
    const target = canvas.layout.chunkIds.flatMap((id: string) => session.getChunk(id)?.blocks ?? []).find((node: any) => node.text?.length > 3);
    if (target) { await session.insertText({ chunkId: session.getStyles().word.nodeChunks[target.nodeId], nodeId: target.nodeId }, 1, "Z"); await editor.refresh(); await session.undo(); await editor.refresh(); }
    const after = snapshot();
    const glyphs: DOMRect[] = [], range = document.createRange();
    for (const paragraph of stage.querySelectorAll<HTMLElement>(".doffi-word-body p")) {
      if (paragraph.closest(".sdk-word-floating-table,[data-sdk-word-object]")) continue;
      const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
      for (let child = walker.nextNode(); child; child = walker.nextNode()) {
        const value = child as Text;
        if (getComputedStyle(value.parentElement!).visibility !== "visible") continue;
        for (let from = 0; from < value.length;) {
          const size = (value.data.codePointAt(from) ?? 0) > 65535 ? 2 : 1;
          if (value.data.slice(from, from + size).trim()) { range.setStart(value, from); range.setEnd(value, from + size); const box = range.getBoundingClientRect(); if (box.width && box.height) glyphs.push(box); }
          from += size;
        }
      }
    }
    const floats = [...stage.querySelectorAll<HTMLElement>(".sdk-word-floating-table,[data-sdk-word-object]")].filter(node => node.getBoundingClientRect().width > 0 && getComputedStyle(node).visibility === "visible").map(node => {
      const rect = node.getBoundingClientRect(), page = node.closest<HTMLElement>(".doffi-word-page")!, box = page.getBoundingClientRect();
      const obstacle = node.matches(".sdk-word-floating-table") ? node.querySelector("table")!.getBoundingClientRect() : rect;
      const band = glyphs.filter(box => box.bottom > obstacle.top + 2 && box.top < obstacle.bottom - 2);
      const overlaps = band.filter(box => data.tight
        ? Math.abs((box.left + box.right - obstacle.left - obstacle.right) / obstacle.width) + Math.abs((box.top + box.bottom - obstacle.top - obstacle.bottom) / obstacle.height) < 0.8
        : box.right > obstacle.left + 1 && box.left < obstacle.right - 1);
      return { bandText: band.length, overlaps: overlaps.length, layer: node.closest<HTMLElement>("[data-word-layer]")?.dataset.wordLayer, left: rect.left - box.left, top: rect.top - box.top, width: rect.width, height: rect.height, visible: getComputedStyle(node).visibility, position: node.style.position };
    });
    const paints = [...stage.querySelectorAll<HTMLElement>(".sdk-word-continuation-segment")].map(node => ({ row: Number(node.dataset.sdkWordPhysicalRow), color: getComputedStyle(node).backgroundColor, top: node.getBoundingClientRect().top, height: node.getBoundingClientRect().height }));
    const exclusions = stage.querySelectorAll(".sdk-word-center-exclusion").length;
    const fragments = canvas.layout.chunkIds.flatMap((id: string) => canvas.measurePool.get(id)?.fragments ?? []).map((f: any) => ({ layer: f.layer ?? "body", blockId: f.blockId, top: f.topPx, left: f.leftPx }));
    const chunkId = canvas.layout.chunkIds[0]!, view = session.getChunk(chunkId), descriptor = canvas.layout.descriptor(chunkId), parent = document.createElement("div"); document.body.append(parent);
    const dom = await w.doffiWord.createWordChunkDom(document, parent, view, session.getStyles(), descriptor, { limits: canvas.measurePool.limits, fonts: w.wordFonts });
    const active = { floating: dom.floatingTables.active, centered: dom.centeredWrap.active }; dom.dispose(); parent.remove();
    const emptyLayers = ["behind", "front"].map(layer => stage.querySelectorAll(".doffi-word-" + layer + " [data-word-chunk-id]").length);
    const result = { emptyLayers, floats, paints, exclusions, fragments, active, same: JSON.stringify(before) === JSON.stringify(after), digest: w.__wordDigestCalls, errors, pages: canvas.layout.pageCount() };
    await editor.dispose(); await session.dispose(); return result;
  }, { ...await wordStoreData(store), tight });
}
describe("Word Office layout", () => {
  it.each(["margin", "page"])("paints %s anchored floating tables and wraps following paragraphs without doubled offsets", async anchor => {
    const position = `<w:tblpPr w:horzAnchor="${anchor}" w:vertAnchor="${anchor}" w:tblpXSpec="center" w:tblpY="${anchor === "page" ? 481 : 961}" w:leftFromText="120" w:rightFromText="120"/>`;
    const result = await inspect(fixture(p("BEFORE") + table(position) + p(text.repeat(10)) + table() + p("TAIL")));
    expect(result.errors).toEqual([]); expect(result.floats.length).toBe(1); expect(result.floats[0]!.layer).toBe("front");
    expect(result.floats[0]!.left).toBeCloseTo(192, 0); expect(result.floats[0]!.top).toBeCloseTo(anchor === "page" ? 32 : 112, 0);
    expect(result.floats[0]!.bandText).toBeGreaterThan(0); expect(result.floats[0]!.overlaps).toBe(0);
    expect(result.floats[0]!.visible).toBe("visible"); expect(result.exclusions).toBeGreaterThan(0); expect(result.active).toEqual({ floating: true, centered: true }); expect(result.same).toBe(true); expect(result.digest).toBe(0);
  });
  it.each([[false, false], [false, true], [true, false]])("paints centered/tight native shapes behind=%s tight=%s and preserves edited geometry", async (behind, tight) => {
    const result = await inspect(fixture(p(text.repeat(12), drawing(behind, tight)) + p(text.repeat(2))), 128, tight);
    expect(result.errors).toEqual([]); expect(result.floats.length).toBe(1); expect(result.floats[0]!.layer).toBe(behind ? "behind" : "front");
    expect(result.floats[0]!.width).toBeCloseTo(160, 0); expect(result.floats[0]!.visible).toBe("visible"); expect(result.floats[0]!.top).toBeGreaterThan(0);
    if (!behind) { expect(result.floats[0]!.bandText).toBeGreaterThan(0); expect(result.floats[0]!.overlaps).toBe(0); }
    expect(result.exclusions)[behind ? "toBe" : "toBeGreaterThan"](0); expect(result.same).toBe(true); expect(result.digest).toBe(0);
  });
  it.each([false, true])("paints logical continuation rows through page gaps and row-slice offsets: %s", async sliced => {
    const rows = Array.from({ length: sliced ? 40 : 6 }, (_, i) => {
      const merged = i === (sliced ? 34 : 1), continuation = i > (sliced ? 34 : 1) && i < (sliced ? 37 : 4), color = continuation ? "FFFF88" : "DDEEFF";
      return `<w:tr><w:trPr>${sliced && i === 0 ? "<w:tblHeader/>" : ""}<w:trHeight w:val="${sliced ? 380 : 1200}" w:hRule="exact"/></w:trPr><w:tc><w:tcPr>${merged ? '<w:vMerge w:val="restart"/>' : continuation ? '<w:vMerge/>' : ''}<w:shd w:val="clear" w:fill="${color}"/></w:tcPr>${p(continuation ? "" : "MERGE" + i)}</w:tc><w:tc>${p("ROW" + i)}</w:tc></w:tr>`;
    }).join("");
    const result = await inspect(fixture(p("BEFORE") + `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${rows}</w:tbl>`, 5200), sliced ? 16 : 128);
    expect(result.errors).toEqual([]); expect(result.pages).toBeGreaterThan(1); expect(result.paints.some(paint => paint.row === (sliced ? 35 : 2) && paint.color === "rgb(255, 255, 136)")).toBe(true); expect(result.paints.every(paint => paint.height > 0)).toBe(true); expect(result.same).toBe(true);
  });
  it.each([false, true])("mounts and removes retained-page floating layers on undo and redo: behind=%s", async behind => {
    const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "office-layout", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(fixture(p("stable body text", drawing(behind, false)) + p("TAIL")), store, { documentId: "office-layout" });
    const result = await harness.page.evaluate(async ({ data, behind }) => {
      const w = window as unknown as Record<string, any>, session = w.doffiWord.createWordKernelSession({ actorId: "retained-layers", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await session.open();
      const canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordFonts }); await canvas.ready; await canvas.measureAll();
      const id = canvas.layout.chunkIds[0], paragraph = session.getChunk(id).blocks.find((node: any) => node.runs?.some((run: any) => run.embed)), drawing = paragraph.runs.find((run: any) => run.embed), layer = behind ? "behind" : "front";
      // The held stage belongs to this test, so background canvas paint cannot replace it.
      await session.deleteText(paragraph.nodeId, drawing.from, drawing.to); canvas.measurePool.invalidate([id]); await canvas.measurePool.measureAll();
      const stage = document.createElement("div"), page = document.createElement("div"), body = document.createElement("div");
      page.className = "doffi-word-page"; page.dataset.wordPageIndex = "0"; body.className = "doffi-word-body";
      for (const name of ["behind", "body", "front"]) { const element = name === "body" ? body : document.createElement("div"); element.className = "doffi-word-" + name; page.append(element); }
      const { chunk } = w.doffiWord.createWordChunkLayer(document, id, "body", session.getChunk(id), canvas.layout.descriptor(id), session.getStyles()); body.append(chunk); stage.append(page); document.getElementById("host")!.append(stage);
      const held = { stage, session, layout: canvas.layout, measurePool: canvas.measurePool }, reconcile = () => w.Reconcile.reconcileWordFragments(held, [id], new Set([page]), { chunkId: id, nodeId: paragraph.nodeId, offset: 1 });
      const counts: number[] = [], count = () => counts.push(page.querySelectorAll(".doffi-word-" + layer + " [data-word-chunk-id]").length);
      reconcile(); count(); const flow = chunk.querySelector("section")!, stable = flow.querySelector("p");
      await session.undo(); canvas.measurePool.invalidate([id]); await canvas.measurePool.measureAll(); reconcile(); count();
      const shape = page.querySelector(".doffi-word-" + layer + " [data-sdk-word-object]");
      await session.redo(); canvas.measurePool.invalidate([id]); await canvas.measurePool.measureAll(); reconcile(); count();
      await session.undo(); canvas.measurePool.invalidate([id]); await canvas.measurePool.measureAll(); reconcile(); count();
      const same = stable === flow.querySelector("p"), objects = page.querySelectorAll(".doffi-word-" + layer + " [data-sdk-word-object]").length;
      stage.remove(); canvas.dispose(); await session.dispose(); return { counts, same, added: !!shape, objects };
    }, { data: await wordStoreData(store), behind });
    expect(result).toEqual({ counts: [0, 1, 0, 1], same: true, added: true, objects: 1 });
  });
  it.each([false, true])("retains lastRow conditional formatting on ordinary and sliced continuation cells: %s", async sliced => {
    const count = sliced ? 40 : 6, rows = Array.from({ length: count }, (_, i) => `<w:tr><w:trPr>${i === 0 ? '<w:tblHeader/>' : ''}<w:trHeight w:val="500" w:hRule="exact"/></w:trPr><w:tc><w:tcPr>${i === count - 2 ? '<w:vMerge w:val="restart"/>' : i === count - 1 ? '<w:vMerge/><w:vAlign w:val="center"/>' : ''}</w:tcPr>${p(i === count - 1 ? '' : 'CELL' + i)}</w:tc><w:tc>${p('ROW' + i)}</w:tc></w:tr>`).join("");
    const styles = '<w:style w:type="table" w:styleId="LastRow"><w:tblStylePr w:type="lastRow"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr></w:style>';
    const result = await inspect(fixture(`<w:tbl><w:tblPr><w:tblStyle w:val="LastRow"/><w:tblLook w:lastRow="1" w:noHBand="1" w:noVBand="1"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${rows}</w:tbl>`, 8000, styles), sliced ? 16 : 128);
    expect(result.errors).toEqual([]); expect(result.paints.some(paint => paint.row === count - 1 && paint.color === "rgb(255, 0, 0)")).toBe(true);
    expect(result.paints.filter(paint => paint.row < count - 1).every(paint => paint.color !== "rgb(255, 0, 0)")).toBe(true); expect(result.same).toBe(true);
  });
  it.each([false, true])("keeps ordinary paragraph/table chunks outside floating and centered-wrap passes: %s", async hasTable => {
    const result = await inspect(fixture(p(text) + (hasTable ? table() : "") + p("TAIL")));
    expect(result.emptyLayers).toEqual([0, 0]); expect(result.active).toEqual({ floating: false, centered: false }); expect(result.fragments.every(f => f.layer === "body")).toBe(true); expect(result.exclusions).toBe(0); expect(result.same).toBe(true); expect(result.digest).toBe(0); expect(result.errors).toEqual([]);
  });
});

/** Non-private native fixtures. Compare editor surfaces as well as print
 * because editable roots have their own default line-breaking behavior. */
async function nativeFlow(body: string, height = 8000, blocksPerChunk = 128) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "native-flow", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(fixture(body, height), store, { documentId: "native-flow", blocksPerChunk });
  return harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>;
    const session = w.doffiWord.createWordKernelSession({ actorId: "native-flow", store: await w.wordStore(data), clientOptions: { inlineFallback: true } });
    await session.open();
    const fonts = w.wordFonts;
    const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts } });
    await editor.ready;
    await editor.canvas.measureAll();
    const print = await w.doffiWord.renderWordPrint(session, { fonts });
    const geometry = (page: HTMLElement) => {
      const body = page.querySelector<HTMLElement>(".doffi-word-body")!;
      const top = body.getBoundingClientRect().top;
      return {
        rows: [...body.querySelectorAll("tr")].map(row => ({
          text: row.textContent,
          widths: [...row.cells].map(cell => Math.round(cell.getBoundingClientRect().width)),
          clip: getComputedStyle(row.closest("table")!).clipPath,
        })),
        paragraphs: [...body.querySelectorAll("p")].map(node => {
          const marks = [...node.querySelectorAll<HTMLElement>(".sdk-word-punctuation")].filter(el => el.style.inlineSize === "0px");
          const rect = node.getBoundingClientRect();
          return {
            text: node.textContent,
            indent: getComputedStyle(node).textIndent,
            kerning: getComputedStyle(node.querySelector("[data-word-run]") ?? node).fontKerning,
            breakGuards: node.querySelectorAll("wbr.sdk-word-kinsoku-boundary").length,
            overflow: node.scrollWidth - node.clientWidth,
            y: rect.top - top, height: rect.height,
            hanging: marks.map(mark => mark.textContent),
            gaps: [...node.querySelectorAll<HTMLElement>("[data-sdk-word-autospace]")].map(space => parseFloat(space.style.wordSpacing)),
          };
        }),
      };
    };
    try {
      const paper = (print.pages as HTMLElement[]).map(geometry);
      const modes: (typeof paper)[] = [];
      for (const mode of ["readonly", "edit"]) {
        editor.setMode(mode);
        const pages = [];
        for (let page = 0; page < editor.canvas.layout.pageCount(); page++) {
          await editor.canvas.jumpToPage(page);
          await editor.canvas.syncViewport();
          await editor.idle();
          pages.push(geometry(editor.canvas.stage.querySelector('[data-word-page-index="' + page + '"]')));
        }
        modes.push(pages);
      }
      return { paper, modes };
    } finally {
      print.dispose();
      await editor.dispose();
      await session.dispose();
    }
  }, await wordStoreData(store));
}

it("resolves stale fixed grids from complete cell hints and repeats unclipped headers in each short-table slice", async () => {
  const rows = Array.from({ length: 8 }, (_, index) => {
    const cell = (width: number, text: string) => `<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="${width}"/></w:tcPr>${p(text)}</w:tc>`;
    return `<w:tr><w:trPr>${index === 0 ? "<w:tblHeader/>" : ""}<w:cantSplit/><w:trHeight w:hRule="exact" w:val="600"/></w:trPr>${cell(1440, index ? "row" + index : "head")}${cell(2880, "value")}</w:tr>`;
  }).join("");
  const { paper, modes } = await nativeFlow(`<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="40000"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${rows}</w:tbl>`, 3540);
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper.length).toBeGreaterThan(1);
  for (const page of paper) {
    expect(page.rows[0]?.text).toBe("headvalue");
    expect(page.rows.length).toBeGreaterThan(1);
    for (const row of page.rows) {
      expect(row.widths).toEqual([96, 192]);
      expect(row.clip).toBe("none");
    }
  }
  expect(paper.flatMap(page => page.rows.slice(1).map(row => row.text))).toEqual(Array.from({ length: 7 }, (_, i) => "row" + (i + 1) + "value"));
});

it("collapses adjacent margins across the measurement batch and suppresses the second first-line indent", async () => {
  const lead = Array.from({ length: 10 }, (_, i) => `<w:p><w:pPr><w:spacing w:before="90" w:after="90" w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>line ${i}</w:t></w:r></w:p>`).join("");
  const tail = `<w:p><w:pPr><w:ind w:firstLine="360"/><w:spacing w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>${text.repeat(16)}</w:t></w:r></w:p>`;
  const { paper, modes } = await nativeFlow(lead + tail, 6600);
  for (const mode of modes) expect(mode).toEqual(paper);
  const lines = paper[0]!.paragraphs;
  expect(lines.slice(1, 10).map((line, index) => line.y - lines[index]!.y)).toEqual(Array(9).fill(26));
  expect(lines[10]?.indent).toBe("24px");
  expect(paper[1]!.paragraphs[0]?.indent).toBe("0px");
  expect(paper.flatMap(page => page.paragraphs).slice(10).map(line => line.text).join("")).toBe(text.repeat(16));
});

it("collapses unequal paragraph margins identically on either side of a storage boundary", async () => {
  const body = [[0,120], [180,180], [60,0]].map(([before, after], i) =>
    `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}" w:line="300" w:lineRule="exact"/></w:pPr><w:r><w:t>段落 ${i}</w:t></w:r></w:p>`).join("");
  for (const capacity of [3, 2, 1]) {
    const { paper, modes } = await nativeFlow(body, 8000, capacity);
    for (const pages of [paper, ...modes]) {
      const paragraphs = pages[0]!.paragraphs;
      expect(paragraphs).toHaveLength(3);
      for (let i = 1; i < 3; i++) expect(paragraphs[i]!.y - paragraphs[i - 1]!.y).toBeCloseTo(32, 1);
    }
  }
});

it("honors the East Asian script even with English proofing and updates adjacent hanging marks after reflow", async () => {
  const fonts = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="24"/><w:lang w:val="en-US"/></w:rPr>';
  const run = (value: string) => `<w:p><w:pPr><w:spacing w:line="348" w:lineRule="auto"/></w:pPr><w:r>${fonts}<w:t>${value}</w:t></w:r></w:p>`;
  const marks = "林".repeat(29) + "。" + "峰".repeat(29) + "，" + "山".repeat(10);
  const { paper, modes } = await nativeFlow(run(marks) + run("温度为3度"));
  for (const mode of modes) expect(mode).toEqual(paper);
  const [first, second] = paper[0]!.paragraphs;
  expect(first?.text).toBe(marks);
  expect(first?.hanging).toEqual(["。", "，"]);
  expect(second?.text).toBe("温度为3度");
  expect(second?.gaps[0]).toBeCloseTo(4, 1);
  expect(second?.gaps[1]).toBeGreaterThanOrEqual(3);
});

it("wraps a long numeric token inside a fixed Word table cell without invading its neighbor", async () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="1080"/></w:tcPr>${p(text)}</w:tc>`;
  const token = "1234.5678.9012.3456";
  const { paper, modes } = await nativeFlow(
    '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="2160"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1080"/><w:gridCol w:w="1080"/></w:tblGrid>' +
    '<w:tr>' + cell(token) + cell("OK") + '</w:tr></w:tbl>',
  );
  for (const mode of modes) expect(mode).toEqual(paper);
  const [long, short] = paper[0]!.paragraphs;
  expect(long?.text).toBe(token);
  expect(long!.height).toBeGreaterThan(short!.height);
  expect(long!.overflow).toBe(0);
});

it("allows a line break before straight quotes in Chinese prose without splitting Latin words", async () => {
  const run = (text: string) => '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/><w:lang w:eastAsia="zh-CN"/></w:rPr><w:t>' + text + '</w:t></w:r>';
  const lead = "说明".repeat(19);
  const { paper, modes } = await nativeFlow('<w:p>' + run(lead) + run('"示例"测试') + '</w:p>' +
    '<w:p>' + run('example"example') + '</w:p>');
  for (const mode of modes) expect(mode).toEqual(paper);
  const [han, latin] = paper[0]!.paragraphs;
  expect(han?.text).toBe(lead + '"示例"测试');
  expect(han!.breakGuards).toBe(2);
  expect(latin!.breakGuards).toBe(0);
});

it("only kerns Latin pairs at the explicit Word size threshold", async () => {
  const test = (threshold: number) =>
    '<w:p><w:r><w:rPr><w:sz w:val="24"/>' +
    (threshold ? `<w:kern w:val="${threshold}"/>` : "") + '</w:rPr><w:t>AVATAR</w:t></w:r></w:p>';
  const { paper, modes } = await nativeFlow(test(0) + test(24) + test(28));
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper[0]!.paragraphs.map(p => p.kerning)).toEqual(["none", "normal", "none"]);
});

it("allows a Chinese table label to break after a plus sign while keeping a signed number intact", async () => {
  const { paper, modes } = await nativeFlow(table().replace("FLOAT CELL", "文字+示例+12"));
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper[0]!.paragraphs[0]!.breakGuards).toBe(1);
});

it("hangs only the trailing mark when a closing bracket still fits with its base", async () => {
  const run = (text: string) => '<w:r><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/></w:rPr><w:t>' + text + '</w:t></w:r>';
  const { paper, modes } = await nativeFlow("<w:p>" + run("文".repeat(28) + "）") + run("，后文") + "</w:p>");
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper[0]!.paragraphs[0]!.hanging).toEqual(["，"]);
});

it("keeps consecutive closing marks readable at a line break across native runs", async () => {
  const fonts = '<w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/><w:lang w:eastAsia="zh-CN"/></w:rPr>';
  const run = (text: string) => `<w:r>${fonts}<w:t>${text}</w:t></w:r>`;
  const head = "文".repeat(29);
  const paired = head + "）；接续";
  const { paper, modes } = await nativeFlow(
    "<w:p>" + run(paired) + "</w:p><w:p>" + run(head + "）") + run("；接续") + "</w:p>",
  );
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper[0]!.paragraphs.map(p => p.text)).toEqual([paired, paired]);
  for (const p of paper[0]!.paragraphs) expect(p.hanging).toEqual([]);
});

it.each(["paragraph", "table"])("keeps a heading with a %s across storage chunks", async kind => {
  const block = (value: string, line: number, keep = false) =>
    `<w:p><w:pPr>${keep ? "<w:keepNext/>" : ""}<w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="exact"/></w:pPr><w:r><w:t>${value}</w:t></w:r></w:p>`;
  const body = block("lead", 1200) + block("heading", 300, true) +
    (kind === "paragraph" ? block("following", 360) : table());
  const { paper, modes } = await nativeFlow(body, 3165, 2);
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper.map(page => page.paragraphs.map(node => node.text))).toEqual([
    ["lead"], ["heading", kind === "paragraph" ? "following" : "FLOAT CELL"],
  ]);
});

it("keeps a chain of headings and its first row across simultaneous measurement and storage boundaries", async () => {
  const lead = Array.from({ length: 7 }, (_, i) => p("lead " + i)).join("");
  const heading = (text: string) => p(text).replace("<w:pPr>", "<w:pPr><w:keepNext/>");
  const { paper, modes } = await nativeFlow(lead + heading("heading") + heading("caption") + table(), 4200, 9);
  for (const mode of modes) expect(mode).toEqual(paper);
  expect(paper.map(page => page.paragraphs.map(node => node.text))).toEqual([
    Array.from({ length: 7 }, (_, i) => "lead " + i), ["heading", "caption", "FLOAT CELL"],
  ]);
});
