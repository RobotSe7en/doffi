import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, InMemoryWorkbookChunkStore, encodeWorkbookTile, WorkbookFormulaBridge, WorkbookV3VisualRules, StyleTable } from "../src/workbook-v3/index.js";
import type { WorkbookV3NativeVisualRule, WorkbookV3SharedData } from "../src/workbook-v3/index.js";
import * as digest from "../src/document/assets.js";
import * as codec from "../src/workbook-v3/codec.js";
import { InMemorySyncRelay } from "../src/chunk-package/memory-store.js";
import { encodeSyncFrame, decodeSyncFrame } from "../src/chunk-package/sync-codec.js";
async function fixture() {
    const shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 600, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }], strings: [""], styles: [null], dateSystem: "1900" }, engine = new ColumnarWorkbookStore(shared);
    engine.setCell("s", 0, 0, { value: 1 });
    engine.setCell("s", 300, 0, { value: 2 });
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "regression", kind: "workbook", outline: [], chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" }, "s.t1.0": { snapshotPath: "chunks/s.t1.0.snap.bin" } }, assetIndex: {}, versionVector: {} });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared as never } }, "");
    for (const [id, tile] of engine.tiles)
        await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
    return store;
}
it("cold load decodes once with no encode or digest; new Tile edits survive reopen", async () => { const store = await fixture(), sha = vi.spyOn(digest, "assetDigest"), encode = vi.spyOn(codec, "encodeWorkbookTile"), decode = vi.spyOn(codec, "decodeWorkbookTile"), session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await session.open(); decode.mockClear(); await session.ensureChunksLoaded(["s.t1.0"]); expect(decode).toHaveBeenCalledTimes(1); expect(encode).not.toHaveBeenCalled(); expect(sha).not.toHaveBeenCalled(); await session.setCell("s", 1, 40, { value: "new tile" }); expect(sha).not.toHaveBeenCalled(); await session.flush(); expect(sha).toHaveBeenCalledTimes(1); await session.dispose(); const next = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await next.open(); expect((await next.getCell("s", 1, 40)).value).toBe("new tile"); expect(next.getStyles().workbook.sheets[0]!.tileIds).toContain("s.t0.1"); await next.dispose(); vi.restoreAllMocks(); });
it("replays persisted formulas with fresh dependent caches", async () => { const store = await fixture(), first = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await first.open(); await first.setCell("s", 0, 1, { value: null, formula: "=A301*3" }); await first.setCell("s", 300, 0, { value: 5 }); await first.flush(); await first.dispose(); const second = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await second.open(); expect((await second.getCell("s", 0, 1)).value).toBe(15); await second.dispose(); });
it("uses topological results through a chain deeper than the scalar recursion limit", () => {
    const count = 200, shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: count + 1, columnCount: 1, tileIds: ["s.t0.0"] }], strings: [""], styles: [null], dateSystem: "1900" }, store = new ColumnarWorkbookStore(shared), bridge = new WorkbookFormulaBridge(store);
    store.setCell("s", 0, 0, { value: 1 });
    for (let row = 1; row <= count; row++) {
        const formula = `=A${row}+1`;
        store.setCell("s", row, 0, { value: null, formula });
        bridge.register({ sheetId: "s", row, column: 0 }, formula);
    }
    bridge.recalculate([{ sheetId: "s", row: 0, column: 0 }]);
    expect(store.getCell("s", count, 0).value).toBe(count + 1);
    bridge.dispose();
});
it("initializes hidden/fixed axes and measures automatic rows using unhidden column widths", () => { const shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 10, columnCount: 5, tileIds: [], metadata: { defaultColumnWidth: 8, defaultColumnWidthUnit: "baseCharacters", rowDimensions: [{ from: 1, to: 1, heightPt: 30 }, { from: 2, to: 2, hidden: true }], columnDimensions: [{ from: 1, to: 1, width: 10, hidden: true }], defaultRowHeightCustom: false } as never }], strings: [""], styles: [null], dateSystem: "1900" }, store = new ColumnarWorkbookStore(shared, 7); expect(store.rowHeights.get("s")!.get(1)).toBe(40); expect(store.rowHeights.get("s")!.get(2)).toBe(0); expect(store.hiddenRows.get("s")!.get(2)).toBe(true); expect(store.columnWidths.get("s")!.get(0)).toBe(61); expect(store.columnWidths.get("s")!.get(1)).toBe(0); expect(store.measurementColumnWidths.get("s")!.get(1)).toBe(70); store.setMeasuredRowHeight("s", 0, 55); store.setMeasuredRowHeight("s", 1, 55); expect(store.rowHeights.get("s")!.get(0)).toBe(55); expect(store.rowHeights.get("s")!.get(1)).toBe(40); });
it("answers an up-to-date handshake without resending operation history", async () => { const relay = new InMemorySyncRelay(), ta = relay.createTransport(), tb = relay.createTransport(), send = vi.spyOn(ta, "sendSyncFrame"), a = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "a", store: await fixture(), transport: ta }), b = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "b", store: await fixture(), transport: tb }); await a.open(); await b.open(); await a.setCell("s", 0, 0, { value: 3 }); await new Promise(resolve => setTimeout(resolve, 10)); send.mockClear(); tb.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: { a: 1 } })); await new Promise(resolve => setTimeout(resolve, 10)); expect(send.mock.calls.map(([frame]) => decodeSyncFrame(frame)).filter(frame => frame.kind === "opBatch")).toEqual([]); await a.dispose(); await b.dispose(); });
it("rejects invalid formula batches before replacing earlier valid cell values", async () => { const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store: await fixture() }); await session.open(); const base = { clock: 1, chunkId: "s.t0.0", branchId: "main" as const, actorKind: "human" as const }; await expect(session.applyRemoteOps([{ ...base, opId: { actor: "r", seq: 1 }, payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s", row: 0, column: 0, cell: { value: 99 } } } }, { ...base, clock: 2, opId: { actor: "r", seq: 2 }, payload: { kind: "map-set", nodeId: "0.1", key: "cell", value: { sheetId: "s", row: 0, column: 1, cell: { value: null, formula: "=SUM(" } } } }])).rejects.toThrow(); expect((await session.getCell("s", 0, 0)).value).toBe(1); await session.dispose(); });
it("owns and freezes deduplicated style values across host mutations", () => {
    const input = { font: { name: "宋体", bold: true }, colors: ["red"] }, styles = new StyleTable(), id = styles.intern(input);
    input.font.name = "mutated";
    input.colors[0] = "blue";
    expect(styles.get(id)).toEqual({ font: { name: "宋体", bold: true }, colors: ["red"] });
    expect(styles.intern({ colors: ["red"], font: { bold: true, name: "宋体" } })).toBe(id);
    const stored = styles.get(id) as {
        font: {
            name: string;
        };
    };
    expect(() => { stored.font.name = "bad"; }).toThrow();
    expect(styles.snapshot()[id]).toBe(stored);
});
it("uses Office mixed-type sort order, stable errors, blanks last and locale text", async () => {
    const { workbookSortComparison } = await import("../../editor/src/workbook/sort-order.js"), values = [null, 4, "10", "a", "A", "a-b", "ab", "'a", "é", "e\u0301", "中", "国", false, true, "#REF!", "#DIV/0!"], shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: values.length, columnCount: 1, tileIds: [] }], strings: [""], styles: [null], dateSystem: "1900", locale: "zh-CN" }, store = new ColumnarWorkbookStore(shared);
    for (const [row, value] of values.entries())
        store.setCell("s", row, 0, { value: value!, ...row >= 14 ? { error: true } : {} });
    const scalar = values.map((value, row) => value === null ? { type: "blank" as const } : row >= 14 ? { type: "error" as const, value: value as "#REF!" } : typeof value === "number" ? { type: "number" as const, value } : typeof value === "boolean" ? { type: "boolean" as const, value } : { type: "text" as const, value: value as string }), compare = workbookSortComparison("zh-CN", false);
    for (const descending of [false, true]) {
        const expected = values.map((_, i) => i).sort((a, b) => compare(scalar[a]!, scalar[b]!, descending) || a - b);
        expect([...store.sortRows("s", 0, 0, values.length, descending)]).toEqual(expected);
        expect([...store.sortRows("s", 0, 0, values.length, descending)].slice(-1)).toEqual([0]);
    }
});
it("filters through one compact transaction with undo, redo, persistence and lazy reopen", async () => { const store = await fixture(), a = createWorkbookKernelSession({ actorId: "a", store, clientOptions: { inlineFallback: true } }); await a.open(); await a.filterRows("s", 0, { operator: "gt", value: 1 }); expect(a.store.filteredRows.get("s")!.get(1)).toBe(true); expect(a.store.filteredRows.get("s")!.get(300)).toBe(false); await a.undo(); expect(a.store.filteredRows.get("s")!.get(1)).toBe(false); await a.redo(); expect(a.store.filteredRows.get("s")!.get(1)).toBe(true); await a.setCell("s", 1, 0, { value: 3 }); expect(a.store.filteredRows.get("s")!.get(1)).toBe(false); await a.flush(); await a.dispose(); const read = vi.spyOn(store, "readChunk"), b = createWorkbookKernelSession({ actorId: "b", store, clientOptions: { inlineFallback: true } }); await b.open(); expect(read.mock.calls.map(([id]) => id)).toEqual(["s.t0.0"]); expect(b.store.filteredRows.get("s")!.get(2)).toBe(true); expect(b.store.filteredRows.get("s")!.get(1)).toBe(false); await b.clearFilter("s"); expect(b.store.filteredRows.get("s")!.get(2)).toBe(false); await b.undo(); expect(b.store.filteredRows.get("s")!.get(2)).toBe(true); await b.dispose(); });
it("synchronizes filter decisions and keeps later peer changes during compensation", async () => { const relay = new InMemorySyncRelay(), a = createWorkbookKernelSession({ actorId: "a", store: await fixture(), transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), b = createWorkbookKernelSession({ actorId: "b", store: await fixture(), transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await a.open(); await b.open(); await a.filterRows("s", 0, { operator: "gt", value: 1 }); await new Promise(resolve => setTimeout(resolve, 10)); expect(b.store.filteredRows.get("s")!.get(2)).toBe(true); await b.clearFilter("s"); await new Promise(resolve => setTimeout(resolve, 10)); await a.undo(); expect((await a.readFilterState("s"))!.state.autoFilter).toBe(null); await a.dispose(); await b.dispose(); });
it("accepts/rejects suggested filters and compensates direct agent filter commits", async () => { const session = createWorkbookKernelSession({ actorId: "h", store: await fixture(), clientOptions: { inlineFallback: true }, allowDirectCommit: true }); await session.open(); const state = { autoFilter: { range: { from: { row: 0, column: 0 }, to: { row: 599, column: 19 } }, columns: [{ column: 0, hiddenButton: false, showButton: true, criterion: { kind: "custom" as const, and: false, tests: [{ operator: "greaterThan" as const, value: "1" }] } }] }, fast: { column: 0, filter: { operator: "gt" as const, value: 1 } } }, op = { opId: { actor: "agent", seq: 1 }, clock: 1, chunkId: "s.t0.0", branchId: "sug:filter" as const, actorKind: "agent" as const, agentRunId: "filter", payload: { kind: "map-set" as const, nodeId: "s", key: "filter", value: { sheetId: "s", state } } }; await session.applyRemoteOps([op]); expect(session.store.filteredRows.get("s")!.get(2)).toBe(false); await session.acceptBranch("sug:filter"); expect(session.store.filteredRows.get("s")!.get(2)).toBe(true); await session.undo(); expect(session.store.filteredRows.get("s")!.get(2)).toBe(false); await session.applyRemoteOps([{ ...op, opId: { actor: "agent", seq: 2 }, clock: 9, branchId: "main", agentRunId: "direct-filter" }]); expect(session.store.filteredRows.get("s")!.get(2)).toBe(true); await session.revertAgentRun("direct-filter"); expect(session.store.filteredRows.get("s")!.get(2)).toBe(false); await session.dispose(); });
it("recomputes SUBTOTAL and formula caches when a worksheet filter changes", async () => { const store = await fixture(), session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } }); await session.open(); await session.setCell("s", 1, 0, { value: 1 }); await session.setCell("s", 2, 0, { value: 3 }); await session.setCell("s", 0, 1, { value: null, formula: "=SUBTOTAL(9,A2:A3)" }); expect((await session.getCell("s", 0, 1)).value).toBe(4); await session.filterRows("s", 0, { operator: "gt", value: 2 }); expect((await session.getCell("s", 0, 1)).value).toBe(3); await session.undo(); expect((await session.getCell("s", 0, 1)).value).toBe(4); await session.dispose(); });

it("sends exactly one opBatch and no vector echoes for an online one-cell edit", async () => {
  const relay = new InMemorySyncRelay(), ta = relay.createTransport(), tb = relay.createTransport();
  const a = createWorkbookKernelSession({ actorId: "a", store: await fixture(), transport: ta, clientOptions: { inlineFallback: true } }), b = createWorkbookKernelSession({ actorId: "b", store: await fixture(), transport: tb, clientOptions: { inlineFallback: true } });
  await a.open(); await b.open(); await new Promise(resolve => setTimeout(resolve, 10));
  const sa = vi.spyOn(ta, "sendSyncFrame"), sb = vi.spyOn(tb, "sendSyncFrame");
  try {
    await a.setCell("s", 0, 0, { value: 77 }); await new Promise(resolve => setTimeout(resolve, 10));
    expect((await b.getCell("s", 0, 0)).value).toBe(77);
    expect([...sa.mock.calls, ...sb.mock.calls].map(([bytes]) => decodeSyncFrame(bytes).kind)).toEqual(["opBatch"]);
  } finally { await a.dispose(); await b.dispose(); vi.restoreAllMocks(); }
});

it("filters and restores 100,000 styled rows without dimension scans or no-op Fenwick writes", () => {
  const rowDimensions = Array.from({ length: 2000 }, (_, i) => ({ from: i * 50, to: i * 50 + 49, heightPt: 15 + i % 20, hidden: i % 17 === 0 }));
  const data: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet", rowCount: 100000, columnCount: 1, tileIds: [], metadata: { defaultColumnWidth: 8, rowDimensions, columnDimensions: [] } as never }], strings: [""], styles: [null], dateSystem: "1900" };
  const store = new ColumnarWorkbookStore(data), heights = store.rowHeights.get("s")!;
  const before = Float64Array.from({ length: 100000 }, (_, row) => heights.get(row));
  const find = vi.spyOn(rowDimensions, "find");
  const start = performance.now(); store.filterRows("s", 0, (_, row) => row % 3 === 0); store.filterRows("s", 0, () => true); const elapsed = performance.now() - start;
  expect(Float64Array.from({ length: 100000 }, (_, row) => heights.get(row))).toEqual(before);
  expect(find).not.toHaveBeenCalled(); expect(elapsed).toBeLessThan(200);
  const set = vi.spyOn(heights, "set");
  store.setRowFiltered("s", 1, false); store.setRowFiltered("s", 1, true); store.setRowFiltered("s", 1, false);
  expect(set).not.toHaveBeenCalled(); // Row 1 is natively hidden; its effective height remains zero.
  set.mockRestore(); find.mockRestore();
});

it("rejects malformed envelope fields and cyclic payloads before mutating a remote batch", async () => {
  const s = createWorkbookKernelSession({ actorId: "h", store: await fixture(), clientOptions: { inlineFallback: true } }); await s.open();
  const op = { opId: { actor: "r", seq: 1 }, clock: 1, chunkId: "s.t0.0", branchId: "main" as const, actorKind: "human" as const, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId: "s", row: 0, column: 0, cell: { value: 99 } } } };
  const cyclic: any = {}; cyclic.self = cyclic;
  try {
    for (const bad of [{ ...op, extra: true }, { ...op, opId: { actor: "r", seq: 0 } }, { ...op, payload: { ...op.payload, value: cyclic } }]) {
      await expect(s.applyRemoteOps([op, bad as never])).rejects.toMatchObject({ code: "InvalidDocument" }); expect((await s.getCell("s", 0, 0)).value).toBe(1);
    }
  } finally { await s.dispose(); }
});

it("caches manifest bytes with isolated reads and concatenates validated delta frames verbatim", async () => {
  const codec = await import("../src/chunk-package/codec.js"), store = await fixture(), encodeManifest = vi.spyOn(codec, "encodeChunkManifest");
  try {
    const first = await store.readManifest(), second = await store.readManifest(); expect(encodeManifest).toHaveBeenCalledTimes(1);
    first[0] = 0; expect(await store.readManifest()).toEqual(second);
    await store.writeManifest(second); await store.readManifest(); expect(encodeManifest).toHaveBeenCalledTimes(2);
    const base = (seq: number) => ({ clock: seq, chunkId: "s.t0.0", branchId: "main" as const, actorKind: "human" as const, opId: { actor: "r", seq }, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId: "s", row: 0, column: 0, cell: { value: seq } } } });
    const frames = [codec.encodeOpLogFrame([base(1)]), codec.encodeOpLogFrame([base(2)])];
    for (const bytes of frames) await store.writeChunkDelta("s.t0.0", bytes);
    const encode = vi.spyOn(codec, "encodeOpLogFrame"), decoded = vi.spyOn(codec, "decodeOpLogFrame"), result = await store.readChunk("s.t0.0");
    expect(result.opLog).toEqual(new Uint8Array([...frames[0]!, ...frames[1]!])); expect(encode).not.toHaveBeenCalled(); expect(decoded).not.toHaveBeenCalled();
    expect(codec.decodeOpLogFrame(result.opLog!)).toEqual([base(1), base(2)]);
    await store.commitChunkSnapshot("s.t0.0", result.snapshot!, 3); await store.readManifest(); expect(encodeManifest).toHaveBeenCalledTimes(3);
  } finally { vi.restoreAllMocks(); }
});

it("fills both offline edit histories after a disconnected peer reconnects with one vector", async () => {
  const relay = new InMemorySyncRelay(), rawA = relay.createTransport(), rawB = relay.createTransport(); let online = true;
  const wrap = (raw: typeof rawA) => ({ ...raw, sendSyncFrame(bytes: Uint8Array) { if (online) raw.sendSyncFrame(bytes); } });
  const a = createWorkbookKernelSession({ actorId: "a", store: await fixture(), transport: wrap(rawA), clientOptions: { inlineFallback: true } }), b = createWorkbookKernelSession({ actorId: "b", store: await fixture(), transport: wrap(rawB), clientOptions: { inlineFallback: true } });
  try {
    await a.open(); await b.open(); await new Promise(resolve => setTimeout(resolve, 10)); online = false; rawA.disconnect(); rawB.disconnect();
    await a.setCell("s", 0, 0, { value: 81 }); await b.setCell("s", 300, 0, { value: 92 });
    expect((await b.getCell("s", 0, 0)).value).toBe(1); expect((await a.getCell("s", 300, 0)).value).toBe(2);
    await rawA.connect("regression"); await rawB.connect("regression"); online = true;
    rawB.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: { b: 1 } })); await new Promise(resolve => setTimeout(resolve, 10)); await a.flush(); await b.flush();
    for (const s of [a, b]) { expect((await s.getCell("s", 0, 0)).value).toBe(81); expect((await s.getCell("s", 300, 0)).value).toBe(92); }
  } finally { await a.dispose(); await b.dispose(); }
});

it("restores measured and minimum automatic heights after clearing a filter", () => {
  const store = new ColumnarWorkbookStore({ sheets: [{ sheetId: "s", name: "Sheet", rowCount: 3, columnCount: 1, tileIds: [] }], strings: [""], styles: [null], dateSystem: "1900" });
  store.setMeasuredRowHeight("s", 0, 55); store.setMeasuredRowHeight("s", 1, 10);
  const heights = store.rowHeights.get("s")!, before = [heights.get(0), heights.get(1), heights.get(2)];
  store.filterRows("s", 0, () => false); store.filterRows("s", 0, () => true);
  expect([heights.get(0), heights.get(1), heights.get(2)]).toEqual(before);
});

it("preflights cell edits without allocating discarded OpLog bytes before explicit persistence", async () => {
  const codec = await import("../src/chunk-package/codec.js"), s = createWorkbookKernelSession({ actorId: "h", store: await fixture(), clientOptions: { inlineFallback: true } }); await s.open();
  const encode = vi.spyOn(codec, "encodeOpLogFrame");
  try { await s.setCell("s", 0, 0, { value: 17 }); expect(encode).not.toHaveBeenCalled(); await s.flush(); expect(encode).toHaveBeenCalled(); }
  finally { await s.dispose(); encode.mockRestore(); }
});

it("resolves visual rules with single prepare, cached revision hit and stopIfTrue scalar gating", async () => {
  const rule: WorkbookV3NativeVisualRule = {
    ruleId: "vr-bar", sheetId: "s", ranges: [{ from: { row: 0, column: 0 }, to: { row: 1, column: 0 } }], origin: { row: 0, column: 0 },
    priority: 2, showValue: true, stopIfTrue: false, dialect: "legacy", kind: "dataBar", minLength: 10, maxLength: 90,
    fillClass: "fill", gradient: false, border: false, direction: "context", axisPosition: "none",
    negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true,
    thresholds: [{ gte: true, type: "min" }, { gte: true, type: "max" }]
  };
  const makeEngine = (conditionalRules: unknown[]) => {
    const shared: WorkbookV3SharedData = {
      sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 4, columnCount: 2, tileIds: ["s.t0.0"], metadata: { defaultColumnWidth: 8, rowDimensions: [], columnDimensions: [], conditionalRules } as never }],
      strings: [""], styles: [null], dateSystem: "1900", visualRules: [rule]
    };
    const store = new ColumnarWorkbookStore(shared);
    store.setCell("s", 0, 0, { value: 10 });
    store.setCell("s", 1, 0, { value: 30 });
    const bridge = new WorkbookFormulaBridge(store), loadAreas = vi.fn(async () => { }), scalarRules = vi.fn(async () => ({ documentId: "regression", revision: 0, sheetId: "s", cells: [], steps: 0, readCells: 0, evaluatedCells: 0 }));
    return { store, bridge, loadAreas, scalarRules, rules: new WorkbookV3VisualRules(store, bridge, loadAreas, scalarRules) };
  };
  const noPreceding = makeEngine([{ ruleId: "cf-after", priority: 5, stopIfTrue: true, ranges: [{ from: { row: 0, column: 0 }, to: { row: 1, column: 0 } }], kind: "expression", formula: "=A1>0", style: {} }]);
  try {
    const first = await noPreceding.rules.readVisualRules("s", [{ row: 0, column: 0 }, { row: 1, column: 0 }]);
    expect(first.rules).toHaveLength(1);
    expect(first.rules[0]).toMatchObject({ kind: "dataBar", minimum: 10, maximum: 30 });
    expect(noPreceding.loadAreas).toHaveBeenCalledTimes(1);
    expect(noPreceding.scalarRules).not.toHaveBeenCalled();
    const cached = await noPreceding.rules.readVisualRules("s", [{ row: 0, column: 0 }]);
    expect(cached.cells).toEqual([{ row: 0, column: 0, ruleIds: ["vr-bar"] }]);
    expect(noPreceding.loadAreas).toHaveBeenCalledTimes(1);
    expect(noPreceding.scalarRules).not.toHaveBeenCalled();
  } finally { noPreceding.bridge.dispose(); }

  const precedingStop = makeEngine([{ ruleId: "cf-before", priority: 1, stopIfTrue: true, ranges: [{ from: { row: 0, column: 0 }, to: { row: 1, column: 0 } }], kind: "expression", formula: "=A1>0", style: {} }]);
  try {
    await precedingStop.rules.readVisualRules("s", [{ row: 0, column: 0 }]);
    expect(precedingStop.loadAreas).toHaveBeenCalledTimes(1);
    expect(precedingStop.scalarRules).toHaveBeenCalledTimes(1);
  } finally { precedingStop.bridge.dispose(); }
});
