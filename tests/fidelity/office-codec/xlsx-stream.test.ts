import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { unzipSync,zipSync,strFromU8,strToU8 } from "fflate";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "@doffi/core";
import type { StreamingSheet } from "../../../packages/office/src/xlsx/chunk-codec/stream-sheet.js";
import { DenseRowReader } from "../../../packages/office/src/xlsx/scan.js";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../../../packages/office/src/xlsx/chunk-codec/index.js";

const file = new Uint8Array(readFileSync(new URL("../../../examples/xlsx/15-ten-thousand-rows.xlsx",import.meta.url)));
const part = "xl/worksheets/sheet1.xml", options = {documentId:"workbook"};
async function open(bytes: Uint8Array) {
  const store = new InMemoryWorkbookChunkStore();
  const imported = await importXlsxToChunkedPackage(bytes,store,options);
  const session = createWorkbookKernelSession({store,actorId:"xlsx-human",clientOptions:{inlineFallback:true}});
  await session.open();
  const sheet = session.getStyles().workbook.sheets[0]!;
  return {session,store,sheet,imported};
}

it("reuses unedited native row content, streams cross-band edits and localized formulas through two reopens", async()=>{
  const {session,store,sheet,imported} = await open(file);
  expect(imported.cells).toBe(200000);
  expect(imported.formulas).toBe(20000);
  expect(imported.chunkIds).toHaveLength(40);
  const read = vi.spyOn(store,"readChunk");
  const untouched = await exportChunkedPackageToXlsx(store);
  expect(read.mock.calls.length).toBeLessThan(3);
  expect(strFromU8(unzipSync(untouched.bytes)[part]!)).toBe(strFromU8(unzipSync(file)[part]!));
  read.mockClear();
  const id=sheet.sheetId;
  await session.setCell(id,9999,0,{value:98});
  await session.setCell(id,256,1,{value:"跨块 🧮"});
  await session.setAxisSize(id,"row",255,38);
  await session.flush();
  const total = (await session.getCell(id,9999,19)).value;
  await session.dispose();
  read.mockClear();
  const saved = await exportChunkedPackageToXlsx(store);
  expect(new Set(read.mock.calls.map(call=>call[0])).size).toBeLessThan(5);
  expect(strFromU8(unzipSync(saved.bytes)[part]!)).toMatch(/<row r="256"[^>]*ht="28.5"/);
  const next = await open(saved.bytes);
  expect((await next.session.getCell(id,9999,19)).value).toBe(total);
  expect((await next.session.getCell(id,256,1)).value).toBe("跨块 🧮");
  expect((await next.session.getCell(id,9999,0)).value).toBe(98);
  await next.session.dispose();
},30000);

function sample(rows: string): Uint8Array {
  const parts=unzipSync(file);
  const raw=strFromU8(parts[part]!);
  // Irregular XML including comments, surrogate pairs and sparse rows.
  const padding="<!--" + "辅助😄".repeat(430000) + "-->";
  parts[part]=strToU8(raw.slice(0,raw.indexOf("<sheetData>"))+"<sheetData>"+rows+"</sheetData>"+padding+"</worksheet>");
  return zipSync(parts,{level:1});
}
const row = (n:number,v:number) => '<row r="'+n+'"><c r="A'+n+'"><v>'+v+'</v></c></row>';
it("rewrites native row coordinates and compact range records across a 256-row boundary",async()=>{
  const bytes = sample(row(1,1)+row(256,2)+row(257,4)+row(258,3));
  const {session,store,sheet}=await open(bytes);
  const sheetId=sheet.sheetId;
  await session.sortRange({sheetId,from:{row:255,column:0},to:{row:257,column:0}},0);
  expect((await session.getCell(sheetId,256,0)).value).toBe(3);
  await session.flush();
  const sorted = await open((await exportChunkedPackageToXlsx(store)).bytes);
  expect((await sorted.session.getCell(sheetId,257,0)).value).toBe(4);
  await sorted.session.insertRows(sheetId,255,2);
  await sorted.session.flush();
  const changed=await open((await exportChunkedPackageToXlsx(sorted.store)).bytes);
  expect((await changed.session.getCell(sheetId,255,0)).value).toBeNull();
  expect((await changed.session.getCell(sheetId,259,0)).value).toBe(4);
  await changed.session.dispose(); await sorted.session.dispose(); await session.dispose();
},30000);

it("keeps explicit limits, duplicate coordinates, cancellation and malformed XML ahead of package writes",async()=>{
  const store=new InMemoryWorkbookChunkStore(),write=vi.spyOn(store,"writeManifest"),asset=vi.spyOn(store,"putAsset");
  const valid = sample(row(1,12)+row(2,23)+row(3,45));
  await expect(importXlsxToChunkedPackage(valid,store,{...options,workbookLimits:{maxCells:2}})).rejects.toThrow();
  await expect(importXlsxToChunkedPackage(valid,store,{...options,nativeLimits:{maxPartBytes:4*1024*1024}})).rejects.toMatchObject({code:"ResourceLimitExceeded"});
  for (const malformed of [row(1,12)+row(1,2),row(1,3)+'<row r="2"><c r="C1"><v>3</v></c></row>',row(1,9)+"</bad>"])
    await expect(importXlsxToChunkedPackage(sample(malformed),store,options)).rejects.toThrow();
  const controller=new AbortController();
  await expect(importXlsxToChunkedPackage(valid,store,{...options,signal:controller.signal,onProgress(progress){if(progress.phase==="worksheet")controller.abort();}})).rejects.toMatchObject({code:"OperationCancelled"});
  expect(write).not.toHaveBeenCalled();
  expect(asset).not.toHaveBeenCalled();
},30000);

function withStrings(rows: string) {
  const parts = unzipSync(sample(rows));
  const inject = (name: string, tag: string, addition: string) => {
    parts[name] = strToU8(strFromU8(parts[name]!).replace(tag, addition + tag));
  };
  inject("[Content_Types].xml", "</Types>",
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>');
  inject("xl/_rels/workbook.xml.rels", "</Relationships>",
    '<Relationship Id="rIdShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>');
  parts["xl/sharedStrings.xml"] = strToU8('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uniqueCount="2" count="3">' +
    '<si><t>地区 &amp; 城市</t></si><si><r><rPr><b/></rPr><t>粗体</t></r><r><t>文本</t></r></si></sst>');
  parts[part] = strToU8(strFromU8(parts[part]!).replace("<worksheet ",
    '<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '));
  return zipSync(parts, { level: 1 });
}

it("matches SAX cell by cell for styled dense rows and rich, hidden, height and formula fallbacks", async () => {
  const rows = '<row r="1" spans="1:3" x14ac:dyDescent="0.25"><c r="A1" s="1"><v>-2.7E2</v></c>' +
    '<c r="B1" s="2" t="s"><v>0</v></c><c r="C1" s="1"><f>A1+1</f><v>-269</v></c></row>' +
    '<row r="2" spans="1:3" x14ac:dyDescent="0.25"><c r="A2" s="1" t="s"><v>0</v></c><c r="B2"><v>42</v></c><c r="C2" s="2"><f>B2+1</f><v>43</v></c></row>' +
    '<row r="3" spans="1:3"><c r="A3" t="s"><v>1</v></c></row>' +
    '<row r="4" ht="22" customHeight="1" hidden="1" x14ac:dyDescent="0.3"><c r="A4" s="1"><v>77</v></c>' +
    '<c r="B4"><f>SUM(A1,A4)</f><v>-193</v></c></row>';
  const parse = vi.spyOn(DenseRowReader.prototype, "parse");
  try {
    const dense = await open(withStrings(rows));
    expect(parse.mock.results.some(r => r.value === true)).toBe(true);
    parse.mockClear();
    const sax = await open(withStrings(rows.replaceAll("<row ", "<row  ")));
    expect(parse.mock.results.every(r => !r.value)).toBe(true);
    try {
      for (let row = 0; row < 4; row++) for (let col = 0; col < 3; col++)
        expect(await dense.session.getCell(dense.sheet.sheetId, row, col)).toEqual(await sax.session.getCell(sax.sheet.sheetId, row, col));
      expect(dense.sheet.metadata).toEqual(sax.sheet.metadata);
      expect(dense.sheet.metadata).toMatchObject({ rowDimensions: [{ from: 3, heightPt: 22, hidden: true }] });
      const rich = dense.session.getStyles().workbook.richTextCells;
      expect(rich).toHaveLength(1);
      expect(rich).toEqual(sax.session.getStyles().workbook.richTextCells);
      expect((await dense.session.getCell(dense.sheet.sheetId, 0, 1)).value).toBe("地区 & 城市");
    } finally { await dense.session.dispose(); await sax.session.dispose(); }
    for (const bad of [rows.replace('s="2"', 's="4294967296"'), rows.replace('s="2"', 's="999999"'),
      rows.replace("<v>0</v>", "<v>2</v>"), rows.replace("<v>0</v>", "<v>0.5</v>"),
      rows.replace('dyDescent="0.25"', 'dyDescent="bad"')]) {
      await expect(open(withStrings(bad))).rejects.toThrow();
    }
  } finally { parse.mockRestore(); }
}, 30000);

it("preserves nonuniform styles and doubles through a stable signed multikey sort, cold frames and native export", async () => {
  const keys = Array.from({ length: 4608 }, (_, i) => ({
    i, a: (i * 87 % 131) - 65, b: i % 11 === 0 ? -2147483648 : i % 13 === 0 ? 2147483647 : i % 23 - 11,
    value: i % 2 ? -i / 8 : i * 1e8, style: i % 3,
  }));
  const rows = keys.map(({i,a,b,value,style}) => {
    const r = i + 1;
    return '<row r="' + r + '" spans="1:3"><c r="A' + r + '"><v>' + a + '</v></c>' +
      '<c r="B' + r + '"><v>' + b + '</v></c><c r="C' + r + '" s="' + style + '"><v>' + value + '</v></c></row>';
  }).join("");
  const { session, store, sheet: { sheetId } } = await open(sample(rows));
  const expected = keys.slice().sort((x, y) => x.a - y.a || y.b - x.b);
  try {
    await session.sortRange({sheetId, from:{row:0,column:0},to:{row:keys.length - 1,column:2}},
      [{column:0}, {column:1, descending:true}]);
    const { frame } = await session.projectViewport({ sheetId, row: 244, column: 0, rows: 32, columns: 3 });
    const data = new DataView(frame.buffer, frame.byteOffset, frame.byteLength);
    for (let i = 0; i < 32; i++) {
      const offset = 32 + (i * 3 + 2) * 24;
      expect(data.getFloat64(offset + 8, true)).toBe(expected[244 + i]!.value);
      expect(data.getUint32(offset + 4, true)).toBe(expected[244 + i]!.style);
    }
    await session.flush();
    // A new session has neither the sorting worker's source cache nor a
    // materialized target. The frame must not publish a partial tile.
    const cold = createWorkbookKernelSession({ store, actorId: "cold-reader", clientOptions: { inlineFallback: true } });
    await cold.open();
    const reads = vi.spyOn(store, "readChunk");
    try {
      const { frame } = await cold.projectViewport({ sheetId, row: 2024, column: 2, rows: 2, columns: 1 });
      const values = new DataView(frame.buffer, frame.byteOffset, frame.byteLength);
      expect(values.getFloat64(40, true)).toBe(expected[2024]!.value);
      expect(values.getFloat64(64, true)).toBe(expected[2025]!.value);
      expect(reads.mock.calls.length).toBeLessThanOrEqual(3);
      expect((await cold.getCell(sheetId, 2026, 2)).value).toBe(expected[2026]!.value);
    } finally { reads.mockRestore(); await cold.dispose(); }
    const exportReads = vi.spyOn(store, "readChunk");
    const reopened = await open((await exportChunkedPackageToXlsx(store)).bytes);
    try {
      // One journal read, then a source and destination read per band.
      expect(exportReads.mock.calls.length).toBeLessThanOrEqual(2 * Math.ceil(keys.length / 256) + 2);
      for (let i = 0; i < expected.length; i++) {
        const cell = await reopened.session.getCell(sheetId, i, 2);
        expect(cell.value).toBe(expected[i]!.value);
        expect(cell.styleId ?? 0).toBe(expected[i]!.style);
      }
    } finally { await reopened.session.dispose(); }
  } finally { await session.dispose(); }
}, 30000);

it("falls back on hosts without raw DEFLATE and rejects a corrupted native segment", async () => {
  const { session, store, sheet } = await open(sample(row(1, 8) + row(302, 4)));
  const segment = (sheet as StreamingSheet).nativeRows!.segments[0]!;
  await session.dispose();
  const unsupported = vi.fn();
  vi.stubGlobal("DecompressionStream", class {
    constructor(format: string) { unsupported(format); throw new TypeError("Only zlib/gzip supported"); }
  });
  try {
    const saved = await exportChunkedPackageToXlsx(store);
    expect(unsupported).toHaveBeenCalledWith("deflate-raw");
    const result = await open(saved.bytes);
    try { expect((await result.session.getCell(sheet.sheetId, 301, 0)).value).toBe(4); }
    finally { await result.session.dispose(); }
  } finally { vi.unstubAllGlobals(); }
  const read = store.readRange.bind(store);
  vi.spyOn(store, "readRange").mockImplementation(async (id, offset, length) => {
    const bytes = await read(id, offset, length);
    if (id !== segment.sha256) return bytes;
    const corrupt = bytes.slice();
    corrupt[0] = 255; // invalid DEFLATE block type
    return corrupt;
  });
  await expect(exportChunkedPackageToXlsx(store)).rejects.toThrow();
}, 30000);
