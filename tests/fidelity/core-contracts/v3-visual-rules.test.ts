import { expect, it, vi } from "vitest";
import { createWorkbookKernelSession, readWorkbookV3Styles } from "@doffi/core";
import * as assets from "../../../packages/core/dist/document/assets.js";
import { prepareWorkbookPrintVisuals } from "../../../packages/node/src/chunked/workbook-print-visuals.js";
import { nativeVisualStore } from "../shared/v3-fixtures.js";
const settings = { maxPixels: 1024 * 1024, maxNodes: 10000, scale: 2 };
it("projects dynamic canonical data bars/icons only for actual printed coordinates without hashes or source writes", async () => {
    const store = await nativeVisualStore(), shared = readWorkbookV3Styles((await store.readStyles()).tokens), sheetId = shared.sheets[0]!.sheetId;
    const digest = vi.spyOn(assets, "assetDigest"), write = vi.spyOn(store, "writeChunkDelta"), coordinates = [{ row: 0, column: 0 }, { row: 3, column: 0 }, { row: 3, column: 1 }, { row: 3, column: 1 }];
    try {
        const payload = await prepareWorkbookPrintVisuals(store, [{ sheetId, coordinates }], settings), rules = payload.sheets[0]!.rules;
        expect(rules).toHaveLength(2);
        expect(rules[0]).toMatchObject({ kind: "dataBar", minimum: -10, maximum: 20, showValue: false });
        expect(rules[1]).toMatchObject({ kind: "iconSet", cuts: [{ value: expect.closeTo(-.1, 10) }, { value: expect.closeTo(10.1, 10) }] });
        expect(payload.sheets[0]!.cells).toHaveLength(3);
        expect(payload.sheets[0]!.cells[2]).toMatchObject({ row: 3, column: 1, value: 20 });
        expect(write).not.toHaveBeenCalled(); expect(digest).not.toHaveBeenCalled();
    } finally { write.mockRestore(); digest.mockRestore(); }
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open();
    try { await session.setCell(sheetId, 3, 0, { value: 200 }); await session.flush(); } finally { await session.dispose(); }
    const changed = await prepareWorkbookPrintVisuals(store, [{ sheetId, coordinates }], settings);
    expect(changed.sheets[0]!.rules[0]).toMatchObject({ minimum: -10, maximum: 200 });
    expect(changed.sheets[0]!.cells[1]).toMatchObject({ value: 200 });
});
it("bounds full-output visual coordinates and respects cancellation", async () => {
    const store = await nativeVisualStore(), sheetId = readWorkbookV3Styles((await store.readStyles()).tokens).sheets[0]!.sheetId;
    await expect(prepareWorkbookPrintVisuals(store, [{ sheetId, coordinates: [{ row: 0, column: 0 }, { row: 1, column: 0 }] }], { ...settings, maxNodes: 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    const controller = new AbortController(); controller.abort();
    await expect(prepareWorkbookPrintVisuals(store, [{ sheetId, coordinates: [] }], { ...settings, signal: controller.signal })).rejects.toMatchObject({ code: "OperationCancelled" });
});
