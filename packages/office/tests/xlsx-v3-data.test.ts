import { readFileSync } from "node:fs";
import { it, expect } from "vitest";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, workbookV3SheetMetadata } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../src/xlsx-v3/codec.js";

async function open(input: string | Uint8Array) {
    const bytes = typeof input === "string" ? new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + input + ".xlsx", import.meta.url))) : input;
    const store = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes, store, { documentId: "workbook-v3" });
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const sheet = () => session.getStyles().workbook.sheets[0]!;
    const metadata = () => workbookV3SheetMetadata(sheet());
    const save = async () => {
        await session.flush();
        await session.dispose();
        return (await exportChunkedPackageToXlsx(store)).bytes;
    };
    return { session, sheetId: sheet().sheetId, metadata, save };
}
it("round trips table criteria on the table part and leaves the totals row visible", async () => {
    const book = await open("05-native-table");
    const table = book.metadata().tables![0]!;
    const filter = { range: table.autoFilter!.range, columns: [{ column: 0, hiddenButton: false, showButton: true,
        criterion: { kind: "values" as const, values: ["乙"], blank: false, dates: [] } }] };
    await book.session.applyFilter(book.sheetId, filter, table.tableId);
    const reopened = await open(await book.save());
    expect(reopened.metadata().tables![0]!.autoFilter).toEqual(filter);
    expect(reopened.metadata().autoFilter).toBeUndefined();
    const heights = await Promise.all([0, 1, 2, 3, 5].map(async row => (await reopened.session.queryAxisPosition(reopened.sheetId, row, 0)).height > 0));
    expect(heights).toEqual([true, false, true, false, true]);
    await reopened.session.dispose();
});
