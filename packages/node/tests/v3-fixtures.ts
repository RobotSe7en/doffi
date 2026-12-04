import { readFile } from "node:fs/promises";
import { decodeChunkManifest, encodeChunkManifest, encodeOpLogFrame, opEnd } from "@doffi/core";
import type { ChunkPackageStore, OpEnvelope } from "@doffi/core";
import { emptyChunkPackage } from "../src/v3/package-io.js";
import { importOfficeToChunkedPackage } from "../src/v3/codec.js";
export async function nativeStore(kind: "docx" | "xlsx" | "pptx", fixture?: string): Promise<ChunkPackageStore> { const file = fixture ?? ({ docx: "docx/08-comments-revisions.docx", xlsx: "xlsx/06-rules-validation.xlsx", pptx: "pptx/01-rich-text.pptx" } as const)[kind], store = emptyChunkPackage(kind === "docx" ? "document" : kind === "xlsx" ? "workbook" : "presentation", "node-" + kind); await importOfficeToChunkedPackage(new Uint8Array(await readFile(new URL("../../../examples/" + file, import.meta.url))), store, { documentId: "node-" + kind }); return store; }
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
]): Promise<number> {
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
            if (row[x] === target[0] && row[x + 1] === target[1] && row[x + 2] === target[2])
                count++;
        previous = row;
    }
    return count;
}
