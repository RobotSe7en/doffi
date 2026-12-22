import { inflateRawSync } from "node:zlib";
import { DocumentError, decodeChunkManifest } from "@doffi/core";
import type { ChunkPackageStore, DocumentKind } from "@doffi/core";
import { DEFAULT_OFFICE_FILE_BYTES, importDocxToChunkedPackage, importPptxToChunkedPackage, importXlsxToChunkedPackage, exportChunkedPackageToDocx, exportChunkedPackageToPptx, exportChunkedPackageToXlsx } from "@doffi/office";
import type { DocxChunkImportOptions, DocxChunkExportOptions, PptxImportOptions, PptxExportOptions, XlsxChunkImportOptions, DocxChunkImportResult, PptxChunkImportResult, XlsxChunkImportResult, DocxExportResult, PptxExportResult } from "@doffi/office";
export type OfficeKind = "docx" | "xlsx" | "pptx";
export interface OfficeChunkImportOptions {
    readonly kind?: OfficeKind;
    readonly documentId: string;
    readonly maxInputBytes?: number;
    readonly docx?: Omit<DocxChunkImportOptions, "documentId">;
    readonly xlsx?: Omit<XlsxChunkImportOptions, "documentId">;
    readonly pptx?: Omit<PptxImportOptions, "documentId">;
}
export interface OfficeChunkExportOptions {
    readonly verifyReopen?: boolean;
    readonly maxOutputBytes?: number;
    readonly docx?: DocxChunkExportOptions;
    readonly xlsx?: NonNullable<Parameters<typeof exportChunkedPackageToXlsx>[1]>;
    readonly pptx?: PptxExportOptions;
}
export type OfficeChunkImportResult = ({ readonly kind: "docx" } & DocxChunkImportResult) | ({ readonly kind: "xlsx" } & XlsxChunkImportResult) | ({ readonly kind: "pptx" } & PptxChunkImportResult);
export type OfficeChunkExportResult = ({ readonly kind: "docx" } & DocxExportResult) | ({ readonly kind: "xlsx" } & Awaited<ReturnType<typeof exportChunkedPackageToXlsx>>) | ({ readonly kind: "pptx" } & PptxExportResult);
function xmlText(data: Buffer): string {
    if (data.length >= 2 && data[0] === 255 && data[1] === 254)
        return data.subarray(2).toString("utf16le");
    if (data.length >= 2 && data[0] === 254 && data[1] === 255 || data.length >= 4 && data[0] === 0 && data[1] === 60) {
        const value = Buffer.from(data[0] === 254 ? data.subarray(2) : data);
        if (value.length % 2)
            throw new DocumentError("InvalidDocument", "Invalid UTF-16 Office metadata.");
        value.swap16();
        return value.toString("utf16le");
    }
    if (data.length >= 4 && data[0] === 60 && data[1] === 0)
        return data.toString("utf16le");
    return data.toString("utf8");
}
const kindMap = { document: "docx", workbook: "xlsx", presentation: "pptx" } as const;
function quota(value: number): number {
    if (!Number.isSafeInteger(value) || value < 1)
        throw new DocumentError("InvalidOperation", "A byte quota must be a positive safe integer.");
    return value;
}
/** Only inspect bounded central-directory names. The selected native codec then
 * validates ZIP records, XML, relationships and all decompressed byte budgets. */
export function detectOfficeKind(bytes: Uint8Array): OfficeKind {
    if (!(bytes instanceof Uint8Array) || bytes.length < 22)
        throw new DocumentError("InvalidDocument", "Expected an Office ZIP archive.");
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let end = -1;
    for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 65557); at--) {
        if (view.getUint32(at, true) === 0x06054b50 && at + 22 + view.getUint16(at + 20, true) === bytes.length) {
            end = at;
            break;
        }
    }
    if (end < 0 || view.getUint16(end + 4, true) !== 0 || view.getUint16(end + 6, true) !== 0)
        throw new DocumentError("InvalidDocument", "Invalid Office ZIP directory.");
    const count = view.getUint16(end + 10, true), size = view.getUint32(end + 12, true), offset = view.getUint32(end + 16, true);
    if (count === 65535 || offset + size !== end || view.getUint16(end + 8, true) !== count)
        throw new DocumentError("InvalidDocument", "Unsupported or inconsistent Office ZIP directory.");
    const roots = new Set<OfficeKind>();
    let cursor = offset;
    let contentTypes: {
        method: number;
        compressed: number;
        size: number;
        offset: number;
    } | undefined;
    for (let i = 0; i < count; i++) {
        if (cursor + 46 > end || view.getUint32(cursor, true) !== 0x02014b50)
            throw new DocumentError("InvalidDocument", "Malformed Office ZIP directory entry.");
        const length = view.getUint16(cursor + 28, true), extra = view.getUint16(cursor + 30, true), comment = view.getUint16(cursor + 32, true), next = cursor + 46 + length + extra + comment;
        if (next > end)
            throw new DocumentError("InvalidDocument", "Truncated Office ZIP directory entry.");
        const name = Buffer.from(bytes.buffer, bytes.byteOffset + cursor + 46, length).toString("utf8");
        if (name === "[Content_Types].xml")
            contentTypes = { method: view.getUint16(cursor + 10, true), compressed: view.getUint32(cursor + 20, true), size: view.getUint32(cursor + 24, true), offset: view.getUint32(cursor + 42, true) };
        if (name === "word/document.xml")
            roots.add("docx");
        if (name === "xl/workbook.xml")
            roots.add("xlsx");
        if (name === "ppt/presentation.xml")
            roots.add("pptx");
        cursor = next;
    }
    if (cursor !== end)
        throw new DocumentError("InvalidDocument", "Inconsistent Office directory length.");
    if (contentTypes) {
        const part = contentTypes, start = part.offset;
        if (part.size > 1024 * 1024 || start + 30 > offset || view.getUint32(start, true) !== 0x04034b50)
            throw new DocumentError("ResourceLimitExceeded", "Office type metadata exceeds its bounded sniffing budget.");
        const dataStart = start + 30 + view.getUint16(start + 26, true) + view.getUint16(start + 28, true);
        if (dataStart + part.compressed > offset)
            throw new DocumentError("InvalidDocument", "Truncated Office type metadata.");
        const data = bytes.subarray(dataStart, dataStart + part.compressed), xml = xmlText((part.method === 0 ? Buffer.from(data) : part.method === 8 ? inflateRawSync(data, { maxOutputLength: 1024 * 1024 }) : (() => { throw new DocumentError("UnsupportedFormat", "Unsupported Office type compression."); })()));
        const types = new Set<OfficeKind>();
        for (const [mime, kind] of [["application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml", "docx"], ["application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "xlsx"], ["application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml", "pptx"]] as const)
            if (xml.includes(mime))
                types.add(kind);
        if (types.size === 1)
            return [...types][0]!;
        if (types.size > 1)
            throw new DocumentError("UnsupportedFormat", "Ambiguous Office document root types.");
    }
    if (roots.size !== 1)
        throw new DocumentError("UnsupportedFormat", "The archive must contain exactly one supported Office document root.");
    return [...roots][0]!;
}
export async function importOfficeToChunkedPackage(bytes: Uint8Array, store: ChunkPackageStore, options: OfficeChunkImportOptions): Promise<OfficeChunkImportResult> {
    if (!(bytes instanceof Uint8Array) || bytes.byteLength > quota(options.maxInputBytes ?? DEFAULT_OFFICE_FILE_BYTES))
        throw new DocumentError("ResourceLimitExceeded", "Office input exceeds its byte quota.");
    const detected = detectOfficeKind(bytes), kind = options.kind ?? detected;
    if (kind !== detected)
        throw new DocumentError("UnsupportedFormat", "The requested Office kind differs from the archive root.");
    if (kind === "docx")
        return { kind, ...await importDocxToChunkedPackage(bytes, store, { ...options.docx, documentId: options.documentId }) };
    if (kind === "xlsx")
        return { kind, ...await importXlsxToChunkedPackage(bytes, store, { ...options.xlsx, documentId: options.documentId }) };
    return { kind, ...await importPptxToChunkedPackage(bytes, store, { ...options.pptx, documentId: options.documentId }) };
}
export async function exportChunkedPackageToOffice(store: ChunkPackageStore, options: OfficeChunkExportOptions = {}): Promise<OfficeChunkExportResult> {
    const manifest = decodeChunkManifest(await store.readManifest()), kind = kindMap[manifest.kind as DocumentKind];
    let result: OfficeChunkExportResult;
    if (kind === "docx") result = { kind, ...await exportChunkedPackageToDocx(store, options.docx) };
    else if (kind === "xlsx") result = { kind, ...await exportChunkedPackageToXlsx(store, {repairThreadPlaceholders:true,...options.xlsx}) };
    else result = { kind, ...await exportChunkedPackageToPptx(store, { ...options.pptx, verifyReopen: false }) };
    if (result.bytes.length > quota(options.maxOutputBytes ?? DEFAULT_OFFICE_FILE_BYTES))
        throw new DocumentError("ResourceLimitExceeded", "Office output exceeds its byte quota.");
    if (options.verifyReopen) {
        const { emptyChunkPackage } = await import("./package-io.js");
        await importOfficeToChunkedPackage(result.bytes, emptyChunkPackage(manifest.kind, manifest.documentId), { kind, documentId: manifest.documentId, maxInputBytes: options.maxOutputBytes ?? DEFAULT_OFFICE_FILE_BYTES });
    }
    return result;
}
