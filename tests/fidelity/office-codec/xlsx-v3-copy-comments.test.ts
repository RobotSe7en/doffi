import { readFileSync } from "node:fs";
import { it, expect } from "vitest";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, workbookCommentThreads } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";

it.each(["09-classic-notes", "10-modern-threads"])("copies %s with independent comment identities across native reopen", async name => {
    const fixture = new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + name + ".xlsx", import.meta.url)));
    const store = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(fixture, store, { documentId: "workbook-v3" });
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const check = (book: typeof session) => {
        const shared = book.getStyles().workbook;
        const source = workbookCommentThreads(shared.sheets[0]!, shared.axisEdits);
        const other = workbookCommentThreads(shared.sheets.find(s => s.name === "Dup")!, shared.axisEdits);
        expect(other.map(item => item.root.text)).toEqual(source.map(item => item.root.text));
        const ids = [...source, ...other].flatMap(item => [item.root, ...item.replies].map(message => message.id));
        expect(new Set(ids).size).toBe(ids.length);
        expect(other.length).toBeGreaterThan(0);
    };
    await session.copySheet(session.getStyles().workbook.sheets[0]!.sheetId, "Dup");
    check(session);
    await session.flush();
    await session.dispose();
    const bytes = (await exportChunkedPackageToXlsx(store)).bytes;
    const next = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes, next, { documentId: "workbook-v3" });
    const reopened = createWorkbookKernelSession({ actorId: "reader", store: next, clientOptions: { inlineFallback: true } });
    await reopened.open();
    try { check(reopened); } finally { await reopened.dispose(); }
});
