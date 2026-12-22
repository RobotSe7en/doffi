import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { exportChunkedPackageToXlsx, importXlsxToChunkedPackage, readDocumentZip, writeDocumentZip } from "@doffi/office";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "../../../packages/core/src/workbook/columnar/index.js";

const part = "xl/worksheets/sheet1.xml", options = { documentId: "workbook-v3" };
const letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ".split("").concat(["AA", "AB", "AC", "AD", "AE", "AF"]);
function native(rows: number) {
    const files = new Map(readDocumentZip(readFileSync(new URL("../../../examples/xlsx/15-ten-thousand-rows.xlsx", import.meta.url))));
    const data = Array.from({ length: rows }, (_, r) => '<row r="' + (r + 1) + '">' +
        letters.map((name, c) => '<c r="' + name + (r + 1) + '"><v>' + (100000 + r * 32 + c) + '</v></c>').join("") + "</row>");
    const xml = new TextDecoder().decode(files.get(part)!);
    files.set(part, new TextEncoder().encode(xml.replace(/<sheetData>.*?<\/sheetData>/s, "<sheetData>" + data.join("") + "</sheetData>")));
    return writeDocumentZip(files, { container: "opc" });
}
async function open(bytes: Uint8Array) {
    const store = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes, store, options);
    const s = createWorkbookKernelSession({ store, actorId: "axis", clientOptions: { inlineFallback: true } });
    await s.open();
    return { s, store, id: s.getStyles().workbook.sheets[0]!.sheetId };
}

it.each([256, 5120])("exports moved writes, cleared cells, new bands and vacated tails with %i native rows", async rows => {
    const { s, store, id } = await open(native(rows));
    try {
        expect("nativeRows" in s.getStyles().workbook.sheets[0]!).toBe(rows === 5120);
        await s.setCell(id, rows - 1, 31, { value: 12345 });
        await s.setCell(id, rows - 1, 30, { value: null });
        await s.insertColumns(id, 1); await s.insertRows(id, 1);
        expect((await s.getCell(id, rows, 32)).value).toBe(12345);
        await s.flush();
    } finally { await s.dispose(); }
    const next = await open((await exportChunkedPackageToXlsx(store)).bytes);
    try {
        expect((await next.s.getCell(id, rows, 32)).value).toBe(12345);
        expect((await next.s.getCell(id, rows, 31)).value).toBeNull();
        expect((await next.s.getCell(id, rows, 30)).value).toBe(100000 + rows * 32 - 3);
        await next.s.deleteColumns(id, 1); await next.s.deleteRows(id, 1);
        await next.s.flush();
    } finally { await next.s.dispose(); }
    const { bytes } = await exportChunkedPackageToXlsx(next.store);
    const xml = new TextDecoder().decode(readDocumentZip(bytes).get(part)!);
    expect(xml).not.toContain('r="AG' + (rows + 1) + '"');
    const final = await open(bytes);
    try {
        expect((await final.s.getCell(id, rows - 1, 31)).value).toBe(12345);
        expect((await final.s.getCell(id, rows - 1, 30)).value).toBeNull();
        expect((await final.s.getCell(id, rows, 32)).value).toBeNull();
    } finally { await final.s.dispose(); }
}, 120000);
