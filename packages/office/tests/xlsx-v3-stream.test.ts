import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { unzipSync,zipSync,strFromU8,strToU8 } from "fflate";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../src/xlsx-v3/index.js";

const file = new Uint8Array(readFileSync(new URL("../../../examples/xlsx/15-ten-thousand-rows.xlsx",import.meta.url)));
const part = "xl/worksheets/sheet1.xml", options = {documentId:"workbook-v3"};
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
