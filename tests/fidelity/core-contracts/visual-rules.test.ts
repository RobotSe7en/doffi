import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, readWorkbookStyles } from "@doffi/core";
import * as assets from "../../../packages/core/dist/document/assets.js";
import { createWorkbookPrintVisualReader, createWorkbookReadSession, createWorkbookReadView, createWorkbookResolvedValues } from "@doffi/core/internal";
import { captureWorkbookPrintSource } from "../../../packages/render/src/workbook/print-source.js";
import { resolvePrintRules } from "../../../packages/render/src/workbook/print-visuals.js";
import { nativeVisualStore } from "../shared/fixtures.js";
async function resolve(store: Awaited<ReturnType<typeof nativeVisualStore>>, sheetId: string,
  points: { row: number; column: number }[], maxNodes = 10000, signal = new AbortController().signal) {
    const reader = createWorkbookReadSession(store);
    try {
        await reader.open();
        const { view } = await captureWorkbookPrintSource(reader, store, new AbortController().signal);
        return await resolvePrintRules(reader, createWorkbookResolvedValues(view), points.map(point => ({ sheetId, ...point })), maxNodes, signal);
    } finally { await reader.dispose(); }
}
it("projects dynamic canonical data bars/icons only for actual printed coordinates without hashes or source writes", async () => {
    const store = await nativeVisualStore(), shared = readWorkbookStyles((await store.readStyles()).tokens), sheetId = shared.sheets[0]!.sheetId;
    const digest = vi.spyOn(assets, "assetDigest"), write = vi.spyOn(store, "writeChunkDelta"), coordinates = [{ row: 0, column: 0 }, { row: 3, column: 0 }, { row: 3, column: 1 }, { row: 3, column: 1 }];
    try {
        const payload = await resolve(store, sheetId, coordinates), rules = payload[0]!.rules;
        expect(rules).toHaveLength(2);
        expect(rules[0]).toMatchObject({ kind: "dataBar", minimum: -10, maximum: 20, showValue: false });
        expect(rules[1]).toMatchObject({ kind: "iconSet", cuts: [{ value: expect.closeTo(-.1, 10) }, { value: expect.closeTo(10.1, 10) }] });
        expect(payload[0]!.cells).toHaveLength(3);
        expect(payload[0]!.cells[2]).toMatchObject({ row: 3, column: 1, value: 20 });
        expect(write).not.toHaveBeenCalled(); expect(digest).not.toHaveBeenCalled();
    } finally { write.mockRestore(); digest.mockRestore(); }
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open();
    try { await session.setCell(sheetId, 3, 0, { value: 200 }); await session.flush(); } finally { await session.dispose(); }
    const changed = await resolve(store, sheetId, coordinates);
    expect(changed[0]!.rules[0]).toMatchObject({ minimum: -10, maximum: 200 });
    expect(changed[0]!.cells[1]).toMatchObject({ value: 200 });
});
it("bounds full-output visual coordinates and respects cancellation", async () => {
    const store = await nativeVisualStore(), sheetId = readWorkbookStyles((await store.readStyles()).tokens).sheets[0]!.sheetId;
    await expect(resolve(store, sheetId, [{ row: 0, column: 0 }, { row: 1, column: 0 }], 1)).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    const controller = new AbortController(); controller.abort();
    await expect(resolve(store, sheetId, [], 10000, controller.signal)).rejects.toMatchObject({ code: "OperationCancelled" });
});

it("samples a failed percentile domain only once across pinned batches, without masking aborts or stale captures", async () => {
    const input = await nativeVisualStore(), shared = readWorkbookStyles((await input.readStyles()).tokens);
    const bar = shared.visualRules!.find(rule => rule.kind === "dataBar")!;
    const domain = { from: { row: 0, column: 0 }, to: { row: 32768, column: 0 } };
    const store = new ColumnarWorkbookStore({ ...shared, visualRules: [{ ...bar, ranges: [domain],
        thresholds: [{ type: "percentile", value: 10, gte: true }, { type: "max", gte: true }] }] });
    store.setCell(bar.sheetId, 0, 0, { value: 0 });
    const controller = new AbortController();
    const values = createWorkbookResolvedValues(createWorkbookReadView(store));
    const read = createWorkbookPrintVisualReader(store, values, controller.signal);
    const scan = vi.spyOn(store.tiles, "has");
    const issue = [{ ruleId: bar.ruleId, reason: "equal-threshold-domain" }];
    expect((await read(bar.sheetId, Array.from({ length: 4096 }, (_, row) => ({ row, column: 0 })))).issues).toEqual(issue);
    expect(scan).toHaveBeenCalled();
    scan.mockClear();
    expect((await read(bar.sheetId, [{ row: 4096, column: 0 }])).issues).toEqual(issue);
    expect(scan).not.toHaveBeenCalled();
    controller.abort();
    await expect(read(bar.sheetId, [domain.from])).rejects.toMatchObject({ code: "OperationCancelled" });
    store.setCell(bar.sheetId, 1, 0, { value: 2 });
    await expect(read(bar.sheetId, [domain.from])).rejects.toMatchObject({ code: "RevisionConflict" });
});
