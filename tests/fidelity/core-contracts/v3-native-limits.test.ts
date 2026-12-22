import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { DEFAULT_MAX_ZIP_BYTES, DEFAULT_OFFICE_FILE_BYTES } from "@doffi/office";
import { exportChunkedPackageToOffice, importOfficeToChunkedPackage } from "../../../packages/node/src/chunked/codec.js";
import type { OfficeChunkImportOptions } from "../../../packages/node/src/chunked/codec.js";
import { emptyChunkPackage } from "../../../packages/node/src/chunked/package-io.js";

const fixtures = [
    ["docx", "document", "08-comments-revisions.docx"],
    ["xlsx", "workbook", "01-values-text.xlsx"],
    ["pptx", "presentation", "01-rich-text.pptx"],
] as const;

describe("v3 native file budgets", () => {
    it("keeps the generic ZIP ceiling independent", () => {
        expect(DEFAULT_OFFICE_FILE_BYTES).toBe(256 * 1024 * 1024);
        expect(DEFAULT_MAX_ZIP_BYTES).toBe(64 * 1024 * 1024);
    });

    it.each(fixtures)("respects smaller host and format limits on %s import and export", async (kind, model, file) => {
        const bytes = new Uint8Array(await readFile(new URL(`../../../examples/${kind}/${file}`, import.meta.url)));
        const documentId = "native-limits";
        const read = (options: Omit<OfficeChunkImportOptions, "documentId">) =>
            importOfficeToChunkedPackage(bytes, emptyChunkPackage(model, documentId), { documentId, ...options });
        const zip = (maxZipBytes: number) => kind === "xlsx" ? { xlsx: { nativeLimits: { maxZipBytes } } } : { [kind]: { maxZipBytes } };
        const budget = /limit|budget|exceed|large/i;
        await expect(read({ maxInputBytes: bytes.length - 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        await expect(read(zip(bytes.length - 1))).rejects.toThrow(budget);
        const smallLimits = kind === "xlsx"
            ? [{ maxFiles: 1 }, { maxPartBytes: 16 }, { maxPackageBytes: 16 }, { maxXmlNodes: 1 }, { maxSharedStrings: 1 }]
            : [{ maxFiles: 1 }, { maxFileBytes: 16 }, { maxPackageBytes: 16 }, { maxNodes: 1 }, { maxCssNodes: 1 }];
        for (const limits of smallLimits)
            await expect(read(kind === "xlsx" ? { xlsx: { nativeLimits: limits } } : { [kind]: { limits } })).rejects.toThrow(budget);
        if (kind === "xlsx")
            await expect(read({ xlsx: { workbookLimits: { maxCells: 1 } } })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        const store = emptyChunkPackage(model, documentId);
        await importOfficeToChunkedPackage(bytes, store, { documentId, maxInputBytes: bytes.length });
        await expect(exportChunkedPackageToOffice(store, zip(1))).rejects.toThrow(budget);
        await expect(exportChunkedPackageToOffice(store, { maxOutputBytes: 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        await expect(exportChunkedPackageToOffice(store, { verifyReopen: true })).resolves.toMatchObject({ kind });
    });
});
