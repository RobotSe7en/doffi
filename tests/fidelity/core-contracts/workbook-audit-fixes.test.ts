import { expect, it, vi } from "vitest";
import {
    ColumnarWorkbookStore, createWorkbookKernelSession, createWorkbookSessionWorkerServer,
    encodeWorkbookTile, InMemoryWorkbookChunkStore, WorkbookFormulaBridge,
} from "../../../packages/core/src/workbook/columnar/index.js";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";

async function source() {
    const data = {
        sheets: [
            { sheetId: "s", name: "Source", rowCount: 512, columnCount: 40, tileIds: ["s.t0.0"] },
            { sheetId: "t", name: "Other", rowCount: 512, columnCount: 40, tileIds: [] },
        ],
        strings: [""], styles: [null], dateSystem: "1900" as const,
    };
    const engine = new ColumnarWorkbookStore(data);
    engine.setCell("s", 0, 0, { value: 5 });
    engine.setCell("s", 1, 0, { value: 2 });
    const store = new InMemoryWorkbookChunkStore({
        formatVersion: 2, documentId: "audit", kind: "workbook", outline: [],
        chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" } }, assetIndex: {}, versionVector: {},
    });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {},
        workbook: { format: "doffi-workbook-chunks", version: 1, data } }, "");
    await store.commitChunkSnapshot("s.t0.0", encodeWorkbookTile(engine.tiles.get("s.t0.0")!), 0);
    return store;
}

const area = { sheetId: "s", from: { row: 0, column: 0 }, to: { row: 1, column: 0 } };
const formula = (expression: string) => ({ value: null, formula: expression });

for (const operation of ["sortRange", "replaceAll"]) {
    it.each(["same tile", "cold tile", "cross sheet", "indirect", "modify", "delete", "unrelated"])(
        operation + " publishes one coherent recalculation with a concurrent %s formula", async scenario => {
            const session = createWorkbookKernelSession({ store: await source(), actorId: "audit", clientOptions: { inlineFallback: true } });
            const bridge = WorkbookFormulaBridge.prototype, original = bridge.prepareRange;
            const after = operation === "sortRange" ? 2 : 8;
            const sheet = scenario === "cross sheet" || scenario === "indirect" ? "t" : "s";
            const row = scenario === "same tile" ? 0 : 300;
            const previous = scenario === "modify" || scenario === "delete";
            const chain = scenario === "indirect";
            const expression = scenario === "unrelated" ? "=4+4" : chain ? "=Source!B1*3" :
                scenario === "cross sheet" ? "=Source!A1+1" : scenario === "modify" ? "=A1*7" : "=A1+1";
            const expected = scenario === "unrelated" ? 8 : chain ? (after + 1) * 3 : scenario === "delete" ? 42 :
                scenario === "modify" ? after * 7 : after + 1;
            await session.open();
            if (previous) await session.setCell("s", row, 1, formula("=A1+1"));
            if (chain) await session.setCell("s", 0, 1, formula("=A1+1"));
            if (scenario === "same tile") await session.setCell("s", 0, 2, formula("=A1+1"));
            // Run the foreground write after the old dependency closure was computed,
            // including when the draft has no projected tiles at all.
            const spy = vi.spyOn(bridge, "prepareRange").mockImplementationOnce(async function (this: WorkbookFormulaBridge, ...args) {
                const draft = await original.apply(this, args);
                if (!chain && !previous && scenario !== "same tile") expect(args[0].size).toBe(0);
                await session.setCell(sheet, row, 1, scenario === "delete" ? { value: 42 } : formula(expression));
                return draft;
            });
            const published: unknown[] = [];
            session.onChange(() => published.push(session.store.getCell(sheet, row, 1).value));
            try {
                if (operation === "sortRange") await session.sortRange(area, 0);
                else expect(await session.replaceAll(area, { text: "5", wholeCell: true }, "8")).toBe(1);
                expect(published).toHaveLength(2);
                expect(published[1]).toBe(expected);
                expect((await session.getCell("s", 0, 0)).value).toBe(after);
                const cell = await session.getCell(sheet, row, 1);
                expect(cell.value).toBe(expected);
                expect(cell.formula).toBe(scenario === "delete" ? undefined : expression);
                if (scenario === "unrelated") expect(spy).toHaveBeenCalledTimes(1);
            } finally {
                spy.mockRestore();
                await session.dispose();
            }
        });
}

it.each(["modify", "delete", "scalar"])("keeps unrelated same-tile %s changes without restarting the draft", async kind => {
    const session = createWorkbookKernelSession({ store: await source(), actorId: "audit", clientOptions: { inlineFallback: true } });
    await session.open();
    await session.setCell("s", 0, 3, { value: 10 });
    await session.setCell("s", 0, 2, formula("=A1+1"));
    await session.setCell("s", 0, 1, formula("=D1+1"));
    const bridge = WorkbookFormulaBridge.prototype, original = bridge.prepareRange;
    const spy = vi.spyOn(bridge, "prepareRange").mockImplementationOnce(async function (this: WorkbookFormulaBridge, ...args) {
        const draft = await original.apply(this, args);
        if (kind === "scalar") await session.setCell("s", 0, 3, { value: 20 });
        else await session.setCell("s", 0, 1, kind === "delete" ? { value: 7 } : formula("=D1*2"));
        return draft;
    });
    try {
        await session.sortRange(area, 0);
        expect(spy).toHaveBeenCalledTimes(1);
        const read = async () => (await session.getCell("s", 0, 1)).value;
        expect(await read()).toBe(kind === "delete" ? 7 : kind === "scalar" ? 21 : 20);
        expect((await session.getCell("s", 0, 2)).value).toBe(3);
        await session.setCell("s", 0, 3, { value: 30 });
        expect(await read()).toBe(kind === "delete" ? 7 : kind === "scalar" ? 31 : 60);
        await session.flush();
        const formulas = session.getStyles().workbook.formulaIndex;
        expect(formulas?.find(item => item.column === 1)?.expression).toBe(
            kind === "delete" ? undefined : kind === "modify" ? "=D1*2" : "=D1+1");
    } finally {
        spy.mockRestore();
        await session.dispose();
    }
});

it("retains conflicts on a changed scalar input to a prepared formula", async () => {
    const session = createWorkbookKernelSession({ store: await source(), actorId: "audit", clientOptions: { inlineFallback: true } });
    await session.open();
    await session.setCell("s", 0, 1, formula("=A1+D1"));
    const bridge = WorkbookFormulaBridge.prototype, original = bridge.prepareRange;
    const spy = vi.spyOn(bridge, "prepareRange").mockImplementationOnce(async function (this: WorkbookFormulaBridge, ...args) {
        const draft = await original.apply(this, args);
        await session.setCell("s", 0, 3, { value: 10 });
        return draft;
    });
    try {
        await expect(session.sortRange(area, 0)).rejects.toMatchObject({ code: "RevisionConflict" });
        expect((await session.getCell("s", 0, 1)).value).toBe(15);
        expect((await session.getCell("s", 0, 0)).value).toBe(5);
    } finally {
        spy.mockRestore();
        await session.dispose();
    }
});

type Message = { kind: string; id?: number; method?: string; protocol: string; value?: unknown; event?: string; error?: string };
function pair(intercept: (message: Message) => void) {
    const listeners: Array<((event: { data: unknown }) => void) | undefined> = [];
    const endpoint = (side: number): KernelMessageEndpoint => ({
        postMessage(message, transferables) {
            const copy = structuredClone(message, { transfer: [...transferables ?? []] }) as Message;
            intercept(copy);
            queueMicrotask(() => listeners[1 - side]?.({ data: copy }));
        },
        addEventListener(_, listener) { listeners[side] = listener; },
        removeEventListener(_, listener) { if (listeners[side] === listener) delete listeners[side]; },
    });
    const stop = createWorkbookSessionWorkerServer(endpoint(1));
    return { ...endpoint(0), terminate: vi.fn(stop) };
}

it("rejects a malformed reverse store reply on its own channel and still disposes", async () => {
    const replies: number[] = [];
    const endpoint = pair(message => {
        if (message.kind === "storeResponse" && message.id === 3) message.value = Number.NaN;
        if (message.kind === "response") replies.push(message.id!);
    });
    const session = createWorkbookKernelSession({ actorId: "host", store: await source(), clientOptions: { createWorker: () => endpoint, requestTimeoutMs: 500 } });
    try {
        // Reverse readChunk #3 belongs to open #2 while getCell #3 is queued.
        const open = session.open(), pending = session.getCell("s", 0, 0);
        await Promise.all([
            expect(open).rejects.toThrow("Nonfinite Workbook RPC scalar"),
            expect(pending).resolves.toMatchObject({ value: 5 }),
        ]);
    } finally {
        await session.dispose();
    }
    expect(replies).toEqual([1, 2, 3, 4]);
    expect(endpoint.terminate).toHaveBeenCalledOnce();
});

it("settles a malformed forward reply immediately and releases its pending slot", async () => {
    const endpoint = pair(message => {
        if (message.kind === "response" && message.id === 2) message.value = undefined;
    });
    const session = createWorkbookKernelSession({ actorId: "host", store: await source(), clientOptions: {
        createWorker: () => endpoint, requestTimeoutMs: 500, maxPendingRequests: 1,
    } });
    try {
        await expect(session.open()).rejects.toThrow(/response/i);
        expect((await session.getCell("s", 0, 0)).value).toBe(5);
    } finally {
        await session.dispose();
    }
    expect(endpoint.terminate).toHaveBeenCalledOnce();
});

it("allows a large local workbook dictionary on the reverse store channel", async () => {
    let injected = false;
    const endpoint = pair(message => {
        if (message.kind !== "storeResponse") return;
        const reply = message.value as { tokens?: { workbook?: { data: { strings: string[] } } } };
        const strings = reply?.tokens?.workbook?.data.strings;
        if (!strings) return;
        strings.push(...Array.from({ length: 512 }, (_, i) => String(i) + "名".repeat(24000)));
        injected = true;
    });
    const session = createWorkbookKernelSession({ actorId: "host", store: await source(), clientOptions: { createWorker: () => endpoint } });
    try {
        await session.open();
        expect(injected).toBe(true);
        expect((await session.getCell("s", 0, 0)).value).toBe(5);
    } finally {
        await session.dispose();
    }
});

it("enforces the configured call budget on the Worker without rejecting larger internal replies", async () => {
    const endpoint = pair(() => {});
    const session = createWorkbookKernelSession({ actorId: "host", store: await source(), clientOptions: {
        createWorker: () => endpoint, requestTimeoutMs: 500, maxMessageBytes: 1024,
    } });
    try {
        await session.open();
        await expect(session.setCell("s", 0, 0, { value: "a".repeat(1024) })).rejects.toThrow("RPC byte budget exceeded");
        expect((await session.getCell("s", 0, 0)).value).toBe(5);
    } finally {
        await session.dispose();
    }
});

it("accepts large Worker summaries, style events and viewport frames without traversing their trees", async () => {
    let probes = 0, stylesEvents = 0;
    const large = new Array(1_000_001).fill(0);
    Object.defineProperty(large, "0", { enumerable: true, get() { probes++; return 0; } });
    const endpoint = pair(message => {
        if (message.kind === "response") {
            const response = message.value as { summary?: { styles?: { workbook: unknown } } };
            if (response.summary?.styles) response.summary.styles.workbook = { styles: large };
        } else if (message.kind === "event" && message.event === "styles") {
            stylesEvents++;
            message.value = { workbook: { styles: large } };
        }
    });
    const session = createWorkbookKernelSession({ actorId: "host", store: await source(), clientOptions: { createWorker: () => endpoint, requestTimeoutMs: 1000 } });
    try {
        await session.open();
        expect(session.getStyles().workbook.styles).toBe(large);
        await session.formatRanges([area], { color: "#173245" });
        expect(stylesEvents).toBeGreaterThan(0);
        expect(session.getStyles().workbook.styles).toBe(large);
        expect((await session.projectViewport({ sheetId: "s", row: 0, column: 0, rows: 2, columns: 2 })).frame.byteLength).toBeGreaterThan(0);
        await session.flush();
        expect(session.getStyles().workbook.styles).toBe(large);
        expect(probes).toBe(0);
    } finally {
        await session.dispose();
    }
});
