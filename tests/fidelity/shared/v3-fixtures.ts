import { readFile } from "node:fs/promises";
import { decodeChunkManifest, encodeChunkManifest, encodeOpLogFrame, opEnd } from "@doffi/core";
import type { ChunkPackageStore, OpEnvelope } from "@doffi/core";
import { emptyChunkPackage } from "../../../packages/node/src/chunked/package-io.js";
import { importOfficeToChunkedPackage } from "../../../packages/node/src/chunked/codec.js";
export async function nativeStore(kind: "docx" | "xlsx" | "pptx", fixture?: string): Promise<ChunkPackageStore> { const file = fixture ?? ({ docx: "docx/08-comments-revisions.docx", xlsx: "xlsx/06-rules-validation.xlsx", pptx: "pptx/01-rich-text.pptx" } as const)[kind], store = emptyChunkPackage(kind === "docx" ? "document" : kind === "xlsx" ? "workbook" : "presentation", "node-" + kind); await importOfficeToChunkedPackage(new Uint8Array(await readFile(new URL("../../../examples/" + file, import.meta.url))), store, { documentId: "node-" + kind }); return store; }
/** Native source rules are deliberately injected into a valid independent ZIP;
 * the ordinary Office v3 importer, not a test-side second model, admits them. */
export async function nativeVisualStore(): Promise<ChunkPackageStore> {
    const { readDocumentZip } = await import("@doffi/office"), { writeOpcZip } = await import("../../../packages/office/src/document-zip.js");
    const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/01-values-text.xlsx", import.meta.url))))), path = "xl/worksheets/sheet1.xml";
    const source = new TextDecoder().decode(files.get(path)!), values = [-10, 0, 10, 20];
    const rows = values.map((value, index) => `<row r="${index + 1}"><c r="A${index + 1}"><v>${value}</v></c><c r="B${index + 1}"><v>${value}</v></c></row>`).join("");
    const rules = '<conditionalFormatting sqref="A1:A4"><cfRule type="dataBar" priority="1"><dataBar showValue="0" minLength="10" maxLength="90"><cfvo type="min"/><cfvo type="max"/><color rgb="FF3366CC"/></dataBar></cfRule></conditionalFormatting><conditionalFormatting sqref="B1:B4"><cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows" percent="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>';
    files.set(path, new TextEncoder().encode(source.replace(/<sheetData>[\s\S]*?<\/sheetData>/, `<sheetData>${rows}</sheetData>`).replace("</worksheet>", rules + "</worksheet>")));
    const store = emptyChunkPackage("workbook", "node-native-visual");
    await importOfficeToChunkedPackage(writeOpcZip(files), store, { documentId: "node-native-visual" });
    return store;
}
export async function appendOps(store: ChunkPackageStore, ops: readonly OpEnvelope[]): Promise<void> {
    const groups = new Map<string, OpEnvelope[]>();
    for (const op of ops) {
        const entries = groups.get(op.chunkId) ?? [];
        entries.push(op);
        groups.set(op.chunkId, entries);
    }
    for (const [id, entries] of groups)
        await store.writeChunkDelta(id, encodeOpLogFrame(entries));
    const manifest = decodeChunkManifest(await store.readManifest()), vector = { ...manifest.versionVector };
    for (const op of ops)
        vector[op.opId.actor] = Math.max(vector[op.opId.actor] ?? 0, opEnd(op));
    await store.writeManifest(encodeChunkManifest({ ...manifest, versionVector: vector }));
}
export async function pngColorCount(bytes: Uint8Array, target: readonly [
    number,
    number,
    number
], tolerance = 0): Promise<number> {
    const { inflateSync } = await import("node:zlib"), data = Buffer.from(bytes), width = data.readUInt32BE(16), height = data.readUInt32BE(20), channels = data[25] === 6 ? 4 : data[25] === 2 ? 3 : 0;
    if (data[24] !== 8 || !channels || data[28] !== 0)
        throw new Error("Unexpected PNG screenshot format");
    const parts: Buffer[] = [];
    for (let at = 8; at < data.length;) {
        const length = data.readUInt32BE(at), type = data.subarray(at + 4, at + 8).toString();
        if (type === "IDAT")
            parts.push(data.subarray(at + 8, at + 8 + length));
        at += length + 12;
    }
    const raw = inflateSync(Buffer.concat(parts)), rowLength = width * channels;
    let previous = new Uint8Array(rowLength), offset = 0, count = 0;
    const paeth = (a: number, b: number, c: number): number => { const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c); return pa <= pb && pa <= pc ? a : pb <= pc ? b : c; };
    for (let y = 0; y < height; y++) {
        const filter = raw[offset++]!, row = new Uint8Array(rowLength);
        for (let x = 0; x < rowLength; x++) {
            const left = x >= channels ? row[x - channels]! : 0, up = previous[x]!, corner = x >= channels ? previous[x - channels]! : 0, delta = filter === 0 ? 0 : filter === 1 ? left : filter === 2 ? up : filter === 3 ? Math.floor((left + up) / 2) : filter === 4 ? paeth(left, up, corner) : (() => { throw new Error("Invalid PNG filter"); })();
            row[x] = (raw[offset++]! + delta) & 255;
        }
        for (let x = 0; x < rowLength; x += channels)
            if (Math.abs(row[x]! - target[0]) <= tolerance && Math.abs(row[x + 1]! - target[1]) <= tolerance && Math.abs(row[x + 2]! - target[2]) <= tolerance)
                count++;
        previous = row;
    }
    return count;
}
