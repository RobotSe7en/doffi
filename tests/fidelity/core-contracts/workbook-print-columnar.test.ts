import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, decodeChunkManifest, encodeWorkbookTile,
  InMemoryWorkbookChunkStore, readWorkbookStyles, type WorkbookSharedData } from "@doffi/core";
import { createWorkbookReadSession, createWorkbookPrintVisualReader, createWorkbookReadView, createWorkbookResolvedValues } from "@doffi/core/internal";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { captureWorkbookPrintSource } from "../../../packages/render/src/workbook/print-source.js";
import { nativeStore, nativeVisualStore } from "../shared/fixtures.js";
import { printFixture, printOptions, pdfText } from "../shared/workbook-print-fixture.js";

it("only transfers distinct display assets, never retained XLSX parts, and never publishes a print change", async () => {
  const store = await nativeStore("xlsx", "xlsx/08-images-shapes.xlsx");
  const styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens);
  const assets = Object.values(shared.assets!), digests = new Set(assets.map(ref => ref.sha256));
  expect(Object.keys(shared.nativeParts!).length).toBeGreaterThan(0);
  const data = { ...shared, assets: { ...shared.assets, "assets/alias.png": assets[0]! } };
  await store.writeStyles({ ...styles.tokens, workbook: { ...styles.tokens.workbook!, data: data as never } }, styles.themeCss);
  const ranges = vi.spyOn(store, "readRange"), write = vi.spyOn(store, "writeChunkDelta");
  const pdf = await renderToPdfPng(store, printOptions);
  expect(pdf.report.kind).toBe("workbook");
  expect(ranges.mock.calls.map(([sha]) => sha)).toEqual([...digests]);
  expect(write).not.toHaveBeenCalled();
});

it("reports the four saved states without recalculating stale or missing results", async () => {
  const store = await printFixture(xml => xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
    '<sheetData><row r="1"><c r="A1"><f>111</f><v>911</v></c><c r="B1"><f>222</f><v>922</v></c>' +
    '<c r="C1"><f>333</f><v>933</v></c><c r="D1"><f>444</f></c></row></sheetData>'), "01-values-text");
  const styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens);
  const at = (column: number) => ({ sheetId: shared.sheets[0]!.sheetId, row: 0, column });
  const data: WorkbookSharedData = { ...shared, calculatedResults: [
    { at: at(0), expression: "=111", result: { value: 111, error: false } },
    { at: at(1), expression: "=222" },
  ] };
  await store.writeStyles({ ...styles.tokens, workbook: { ...styles.tokens.workbook!, data: data as never } }, styles.themeCss);
  const pdf = await renderToPdfPng(store, { ...printOptions, workbook: { formulaValues: "cached", context: { locale: "zh-CN" } } });
  expect(pdf.report).toMatchObject({ formulaCells: { valid: 1, stale: 1, imported: 1, unavailable: 1 } });
  const text = pdfText(pdf.bytes).replace(/\s/g, "");
  expect(text).toContain("未重算·使用公式缓存");
  expect(text).toContain("111");
  expect(text).toContain("933");
  expect(text).not.toMatch(/911|922|222|333|444/);
});

it("keeps manual rows distinct from filtered rows for SUBTOTAL and hides both in the printed grid", async () => {
  const store = await printFixture(xml => xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
    '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUBTOTAL(9,A2:A5)</f><v>70</v></c><c r="C1"><f>SUBTOTAL(109,A2:A5)</f><v>40</v></c></row>' +
    [10, 20, 30, 40].map((v, i) => '<row r="' + (i + 2) + '"><c r="A' + (i + 2) + '"><v>' + v + '</v></c></row>').join("") +
    '</sheetData><autoFilter ref="A1:A5"><filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="20"/></customFilters></filterColumn></autoFilter>'), "01-values-text");
  const session = createWorkbookKernelSession({ store, actorId: "subtotal", clientOptions: { inlineFallback: true } });
  try {
    await session.open();
    await session.setAxisHidden(session.getStyles().workbook.sheets[0]!.sheetId, "row", [3], true);
    await session.flush();
  } finally { await session.dispose(); }
  const pdf = await renderToPdfPng(store, printOptions);
  expect(pdfText(pdf.bytes).trim().split(/\s+/)).toEqual(["1", "70", "40", "40"]);
});

it("uses the range winner when the printed text is edited back to the imported string", async () => {
  const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx");
  const rich = readWorkbookStyles((await store.readStyles()).tokens).richTextCells![0]!;
  const { sheetId, row, column, text } = rich;
  async function printed() {
    const session = createWorkbookReadSession(store);
    try {
      await session.open();
      const { view } = await captureWorkbookPrintSource(session, store, new AbortController().signal);
      return view.getCell(sheetId, row, column);
    } finally { await session.dispose(); }
  }
  expect((await printed())!.runs).toEqual(rich.runs);
  const writer = createWorkbookKernelSession({ store, actorId: "rich", clientOptions: { inlineFallback: true } });
  try {
    await writer.open();
    const area = { sheetId, from: { row, column }, to: { row, column } };
    expect(await writer.replaceAll(area, { text }, "Interim")).toBe(1);
    expect(await writer.replaceAll(area, { text: "Interim" }, text)).toBe(1);
    await writer.flush();
  } finally { await writer.dispose(); }
  const cell = await printed();
  expect(cell!.text).toBe(text);
  expect(cell!.runs).toBeUndefined();
});

it("prints a journal-only destination past the clean tile residency limit", async () => {
  const id = "s.t0.0", from = { row: 0, column: 0 }, to = { row: 33000, column: 0 };
  const data: WorkbookSharedData = {
    sheets: [{ sheetId: "s", name: "Sparse", rowCount: 40000, columnCount: 1, tileIds: [id],
      metadata: { defaultColumnWidth: 8.43, rowDimensions: [{ from: 0, to: 39999, heightPt: 15, autoHeight: false }] } }],
    strings: [""], styles: [null], dateSystem: "1900",
  };
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "sparse", kind: "workbook", outline: [],
    assetIndex: {}, versionVector: {}, chunkIndex: { [id]: { snapshotPath: "chunks/" + id + ".snap.bin" } } });
  const engine = new ColumnarWorkbookStore(data);
  engine.setCell("s", 0, 0, { value: 1717 });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {},
    workbook: { format: "doffi-workbook-chunks", version: 1, data: data as never } }, "");
  await store.commitChunkSnapshot(id, encodeWorkbookTile(engine.tiles.get(id)!), 0);
  const writer = createWorkbookKernelSession({ store, actorId: "fill", clientOptions: { inlineFallback: true } });
  try {
    await writer.open();
    await writer.fillRange("s", { from, to: from }, { from, to }, { axis: "row", format: "source", mode: "copy" });
    await writer.flush();
  } finally { await writer.dispose(); }
  expect(decodeChunkManifest(await store.readManifest()).chunkIndex["s.t128.0"]).toBeUndefined();
  const pdf = await renderToPdfPng(store, { ...printOptions, workbook: { sheets: [{ sheetId: "s", areas: [{ from: to, to }] }] } });
  expect(pdfText(pdf.bytes).trim()).toBe("1717");
});

it("reserves output pixels before allocating visual overlays and closes the failed job", async () => {
  const store = await nativeVisualStore(), events: string[] = [];
  const pdf = await renderToPdfPng(store, printOptions);
  const { width, height } = pdf.report.pages[0]!.rect;
  const maxPixels = Math.ceil(width * 96 / 72) * Math.ceil(height * 96 / 72) + 1;
  await expect(renderToPdfPng(store, { ...printOptions, maxPixels, onLifecycle: event => events.push(event) }))
    .rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
});

it("refuses a retained workbook XML part disguised as an unused display alias before host ranges or Chromium", async () => {
  const store = await nativeStore("xlsx", "xlsx/08-images-shapes.xlsx");
  const styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens);
  const xml = shared.nativeParts![shared.nativeWorkbookPart!]!;
  expect(xml.mimeType).not.toMatch(/^image\//);
  const data = { ...shared, assets: { ...shared.assets, "assets/alias.png": xml } };
  await store.writeStyles({ ...styles.tokens, workbook: { ...styles.tokens.workbook!, data: data as never } }, styles.themeCss);
  const ranges = vi.spyOn(store, "readRange"), events: string[] = [];
  await expect(renderToPdfPng(store, { ...printOptions, onLifecycle: event => events.push(event) }))
    .rejects.toMatchObject({ code: "UnsupportedFeature" });
  expect(ranges).not.toHaveBeenCalled();
  expect(events).toEqual([]);
});

it("rejects a reversed stored print area instead of producing a blank PDF", async () => {
  const store = await nativeStore("xlsx", "xlsx/11-print-layout.xlsx"), styles = await store.readStyles();
  const tokens = structuredClone(styles.tokens), shared = readWorkbookStyles(tokens);
  const settings = (shared.sheets[0]!.metadata as { print: { areas: unknown[]; repeatRows?: unknown; repeatColumns?: unknown } }).print;
  settings.areas = [{ from: { row: 9, column: 0 }, to: { row: 1, column: 0 } }];
  delete settings.repeatRows;
  delete settings.repeatColumns;
  await store.writeStyles(tokens, styles.themeCss);
  await expect(renderToPdfPng(store, printOptions)).rejects.toMatchObject({ code: "InvalidDocument" });
});

it("checks the visual rule count before scanning any large percentile range", async () => {
  const input = await nativeVisualStore(), shared = readWorkbookStyles((await input.readStyles()).tokens);
  const bar = shared.visualRules!.find(rule => rule.kind === "dataBar")!;
  const ranges = [{ from: bar.origin, to: { row: 32768, column: 0 } }];
  const visualRules = Array.from({ length: 257 }, (_, n) => ({
    ...bar, ruleId: "bar-" + n, priority: n + 1, ranges,
    thresholds: [{ type: "percentile", value: 5, gte: true }, { type: "max", gte: true }] as const,
  }));
  const store = new ColumnarWorkbookStore({ ...shared, visualRules });
  const values = createWorkbookResolvedValues(createWorkbookReadView(store));
  const read = createWorkbookPrintVisualReader(store, values, new AbortController().signal);
  const scan = vi.spyOn(store.tiles, "has");
  await expect(read(bar.sheetId, [bar.origin])).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  expect(scan).not.toHaveBeenCalled();
});
