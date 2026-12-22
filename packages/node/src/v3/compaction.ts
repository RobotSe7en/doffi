import { filterSnapshotTail, DocumentError, decodeChunkSnapshot, decodeOpLogFrame, encodeChunkSnapshot, encodeOpLogFrame, createDocumentKernel, decodeChunkManifest, readWorkbookV3Styles, prepareWorkbookTileReplay, encodeWorkbookTile, workbookTileId, tileOffset, writeTileCell, readTileCell, StringInternPool, StyleTable, BoundedSyncHistory, VersionVectorSchema, opEnd } from "@doffi/core";
import type { ChunkPackageStore, ItemRangeAnchor, OpEnvelope, VersionVector, WorkbookV3SharedData } from "@doffi/core";

// A persisted 96 MiB snapshot can arrive together with a 32 MiB delta.
const DEFAULT_MERGE_INPUT_BYTES = 128 * 1024 * 1024;

export interface MergeOpLogOptions {
    readonly chunkId?: string;
    readonly versionVector?: VersionVector;
    readonly workbook?: WorkbookV3SharedData;
    readonly confirmedVector?: VersionVector;
    readonly activeAnchors?: readonly ItemRangeAnchor[];
    readonly maxInputBytes?: number;
}
export interface MergedOpLogs {
    readonly snapshotBytes: Uint8Array;
    readonly versionVector: VersionVector;
    readonly retainedOperations: readonly OpEnvelope[];
    readonly workbook?: WorkbookV3SharedData;
}
const key = (op: OpEnvelope): string => JSON.stringify([op.opId.actor, op.opId.seq]);
const confirmed = (op: OpEnvelope, vector: VersionVector): boolean => opEnd(op) <= (vector[op.opId.actor] ?? 0);
function stable(value: unknown): string {
    if (value === null || typeof value !== "object")
        return JSON.stringify(value);
    if (Array.isArray(value))
        return "[" + value.map(stable).join(",") + "]";
    return "{" + Object.keys(value).sort().map(key => JSON.stringify(key) + ":" + stable((value as Record<string, unknown>)[key])).join(",") + "}";
}
function unique(ops: readonly OpEnvelope[], baseline: readonly OpEnvelope[] = []): OpEnvelope[] {
    const known = new Map<string, string>(), output: OpEnvelope[] = [];
    for (const op of baseline)
        known.set(key(op), stable(op));
    for (const op of ops) {
        const id = key(op), bytes = stable(op), previous = known.get(id);
        if (previous !== undefined && previous !== bytes)
            throw new DocumentError("InvalidDocument", "An operation identity has conflicting payloads.");
        if (previous === undefined) {
            known.set(id, bytes);
            output.push(op);
        }
    }
    return output;
}
function isTile(bytes: Uint8Array): boolean { return bytes.length >= 4 && bytes[0] === 68 && bytes[1] === 87 && bytes[2] === 84 && bytes[3] === 50; }
interface WorkbookCompactionContext {
    readonly retiredAgentStyles?: ReadonlySet<string>;
    readonly shared: WorkbookV3SharedData;
    readonly historicalSheets: ReadonlySet<string>;
    readonly strings: StringInternPool;
    readonly styles: StyleTable;
    readonly formulaIndex: Map<string, NonNullable<WorkbookV3SharedData["formulaIndex"]>[number]>;
    dirty: boolean;
}
function createWorkbookCompactionContext(shared: WorkbookV3SharedData): WorkbookCompactionContext {
    // Range and axis preimages can read a different band from the log owner.
    // Until there is a common checkpoint, keep the original base and its tail
    // together on each source sheet, including cross-sheet formula seeds.
    const historicalSheets = new Set(shared.rangeChunks?.map(id => id.slice(0, id.lastIndexOf(".t"))));
    for (const edit of shared.axisEdits ?? []) if (edit.shift) {
        historicalSheets.add(edit.sheetId);
        for (const seed of edit.shift.seeds) historicalSheets.add(seed.sheetId);
    }
    return {
        shared, historicalSheets,
        ...(shared.retiredAgentStyles ? { retiredAgentStyles: new Set(shared.retiredAgentStyles) } : {}),
        strings: new StringInternPool(shared.strings),
        styles: new StyleTable(shared.styles),
        formulaIndex: new Map((shared.formulaIndex ?? []).map(formula => [`${formula.sheetId}\0${formula.row}\0${formula.column}`, formula])),
        dirty: false,
    };
}
function buildWorkbookSnapshot(ctx: WorkbookCompactionContext): WorkbookV3SharedData {
    return {
        ...ctx.shared,
        strings: ctx.strings.snapshot(),
        styles: ctx.styles.snapshot(),
        formulaIndex: [...ctx.formulaIndex.values()].sort((a, b) => a.sheetId < b.sheetId ? -1 : a.sheetId > b.sheetId ? 1 : a.row - b.row || a.column - b.column),
    };
}
function mergeTileWithContext(snapshotBytes: Uint8Array, decodedOps: readonly OpEnvelope[], ctx: WorkbookCompactionContext, chunkId: string, vector: VersionVector, confirmation?: VersionVector): Omit<MergedOpLogs, "workbook"> {
    const { tile, cells } = prepareWorkbookTileReplay(snapshotBytes, chunkId, decodedOps, {
        strings: ctx.strings.size, styles: ctx.styles.size, hasCatalog: !!ctx.shared.catalogStamp,
    });
    const sheet = ctx.shared.sheets.find(item => workbookTileId(item.sheetId, tile.tileRow, tile.tileCol) === chunkId);
    if (!sheet)
        throw new DocumentError("InvalidDocument", "Tile merge identity is outside the sheet catalog.");
    const history = new BoundedSyncHistory();
    history.seed(vector);
    const retained: OpEnvelope[] = [], touched = new Map<string, { sheetId: string; row: number; column: number }>();
    for (const stamp of tile.clocks.values())
        history.observe({ opId: { actor: stamp.actor, seq: stamp.seq }, clock: stamp.clock, chunkId, branchId: "main", actorKind: "system", payload: { kind: "map-set", nodeId: "receipt", key: "receipt", value: null } });
    for (const op of decodedOps) {
        const writes = cells.get(op);
        // Keep the predecessor in the tile and its reversible replacement in
        // the tail until the direct edit is reverted or superseded.
        const reversible = op.agentRunId && ctx.retiredAgentStyles?.has(op.opId.actor + ":" + op.opId.seq);
        if (ctx.historicalSheets.has(sheet.sheetId) || confirmation && (reversible || !confirmed(op, confirmation)) || op.branchId !== "main" || !writes) {
            retained.push(op);
            if (!confirmation || confirmed(op, confirmation)) history.observe(op);
            continue;
        }
        for (const value of writes) {
            const at = tileOffset(value.row, value.column), prior = tile.clocks.get(at);
            if (!prior || prior.clock < op.clock || prior.clock === op.clock && (prior.actor < op.opId.actor || prior.actor === op.opId.actor && prior.seq < op.opId.seq)) {
                // A retired style has a proven successor, possibly in the unconfirmed tail.
                const cell = (value.cell.styleId ?? 0) < ctx.styles.size ? value.cell : { ...value.cell, styleId: 0 };
                writeTileCell(tile, at, cell, ctx.strings);
                tile.clocks.set(at, { actor: op.opId.actor, seq: op.opId.seq, clock: op.clock });
                ctx.dirty = true;
            }
            touched.set(`${value.sheetId}\0${value.row}\0${value.column}`, value);
        }
        history.observe(op);
    }
    for (const [cellKey, at] of touched) {
        const cell = readTileCell(tile, tileOffset(at.row, at.column), ctx.strings);
        if (cell.formula)
            ctx.formulaIndex.set(cellKey, { sheetId: at.sheetId, row: at.row, column: at.column, expression: cell.formula });
        else
            ctx.formulaIndex.delete(cellKey);
    }
    return { snapshotBytes: encodeWorkbookTile(tile), versionVector: history.vector(), retainedOperations: retained };
}
function mergeSnapshotWithOps(snapshotBytes: Uint8Array, all: readonly OpEnvelope[], chunkId?: string, confirmation?: VersionVector, activeAnchors?: readonly ItemRangeAnchor[]): MergedOpLogs & { readonly baseClock: number } {
    const snapshot = decodeChunkSnapshot(snapshotBytes);
    if (chunkId && snapshot.chunkId !== chunkId)
        throw new DocumentError("InvalidDocument", "Snapshot chunk identity mismatch.");
    const ops = filterSnapshotTail(snapshot, unique(all, snapshot.operations));
    if (all.some(op => op.chunkId !== snapshot.chunkId))
        throw new DocumentError("InvalidDocument", "A merged log belongs to another chunk.");
    const kernel = createDocumentKernel({ actorId: "node-merge", allowDirectCommit: true });
    kernel.loadDecodedChunk(snapshot);
    // Even a delta that stays in the store constrains the stable tree prefix,
    // pending reviews and restore protection. Remove it only after the fold.
    const retained = confirmation ? ops.filter(op => !confirmed(op, confirmation)) : [];
    kernel.applyDecodedRemoteOps(ops);
    if (confirmation)
        kernel.compact({ confirmedVector: confirmation, ...activeAnchors ? { activeAnchors } : {} });
    let merged = kernel.exportChunkForCodec(snapshot.chunkId);
    if (retained.length) {
        const excluded = new Set(retained.map(key));
        const operations = merged.operations.filter(op => !excluded.has(key(op)));
        const receipts = new BoundedSyncHistory(), base = merged.stateCheckpoint;
        if (base) for (const [i, seq, length] of base.seen) receipts.observeSpan(base.actors[i]!, seq, length);
        for (const op of operations) receipts.observeSpan(op.opId.actor, op.opId.seq, opEnd(op) - op.opId.seq + 1);
        merged = { ...merged, operations, versionVector: receipts.vector() };
    }
    return { snapshotBytes: encodeChunkSnapshot(merged), versionVector: merged.versionVector, retainedOperations: retained, baseClock: merged.stateCheckpoint?.clock ?? 0 };
}
/** Deterministic merge has no store, digest, network, timers or host state. */
export function mergeOpLogs(snapshotBytes: Uint8Array, opLogFrames: readonly Uint8Array[], options: MergeOpLogOptions = {}): MergedOpLogs {
    if (!(snapshotBytes instanceof Uint8Array) || !Array.isArray(opLogFrames) || opLogFrames.some(frame => !(frame instanceof Uint8Array)))
        throw new DocumentError("InvalidDocument", "Snapshot merge requires owned byte frames.");
    const maximum = options.maxInputBytes ?? DEFAULT_MERGE_INPUT_BYTES;
    if (!Number.isSafeInteger(maximum) || maximum < 1 || snapshotBytes.length + opLogFrames.reduce((sum, frame) => sum + frame.length, 0) > maximum)
        throw new DocumentError("ResourceLimitExceeded", "Snapshot merge input exceeds its byte budget.");
    const vector = VersionVectorSchema.parse(options.versionVector ?? {}), confirmation = options.confirmedVector === undefined ? undefined : VersionVectorSchema.parse(options.confirmedVector);
    const all = unique(opLogFrames.flatMap(frame => decodeOpLogFrame(frame))).sort((a, b) => a.clock - b.clock || (a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq));
    if (isTile(snapshotBytes)) {
        const shared = options.workbook;
        if (!shared || !options.chunkId)
            throw new DocumentError("InvalidOperation", "A Tile merge needs its chunk identity and shared pools.");
        const ctx = createWorkbookCompactionContext(shared);
        const result = mergeTileWithContext(snapshotBytes, all, ctx, options.chunkId, vector, confirmation);
        return { ...result, workbook: buildWorkbookSnapshot(ctx) };
    }
    const { baseClock: _baseClock, ...merged } = mergeSnapshotWithOps(snapshotBytes, all, options.chunkId, confirmation, options.activeAnchors);
    return merged;
}
export interface CompactChunkOptions {
    readonly chunkIds?: readonly string[];
    readonly activeAnchors?: readonly ItemRangeAnchor[];
    readonly maxInputBytes?: number;
}
export interface CompactChunkResult {
    readonly chunks: readonly {
        readonly chunkId: string;
        readonly byteLength: number;
        readonly retainedOperations: number;
    }[];
    readonly versionVector: VersionVector;
}
/** The host confirms global causal coverage. Each durable commit computes the
 * digest once; unread/unconfirmed tails and permanent identity skeletons survive. */
export async function compactChunkSnapshot(store: ChunkPackageStore, confirmedVector: VersionVector, options: CompactChunkOptions = {}): Promise<CompactChunkResult> {
    const vector = VersionVectorSchema.parse(confirmedVector), manifest = decodeChunkManifest(await store.readManifest()), ids = [...new Set(options.chunkIds ?? Object.keys(manifest.chunkIndex))];
    if (ids.some(id => !Object.prototype.hasOwnProperty.call(manifest.chunkIndex, id)))
        throw new DocumentError("InvalidOperation", "Cannot compact an unindexed chunk.");
    for (const [actor, seq] of Object.entries(vector))
        if (seq > (manifest.versionVector[actor] ?? 0))
            throw new DocumentError("RevisionConflict", "The confirmed vector exceeds the package's received version vector.");
    const maximum = options.maxInputBytes ?? DEFAULT_MERGE_INPUT_BYTES;
    if (!Number.isSafeInteger(maximum) || maximum < 1)
        throw new DocumentError("ResourceLimitExceeded", "Snapshot merge input exceeds its byte budget.");
    const styles = await store.readStyles();
    const ctx = manifest.kind === "workbook" ? createWorkbookCompactionContext(readWorkbookV3Styles(styles.tokens)) : undefined;
    const output: {
        chunkId: string;
        byteLength: number;
        retainedOperations: number;
    }[] = [];
    let committedAny = false;
    try {
        for (const id of ids) {
            const source = await store.readChunk(id);
            if (!source.snapshot)
                throw new DocumentError("InvalidDocument", "Compaction requires an existing base snapshot.");
            if (source.snapshot.length + (source.opLog?.length ?? 0) > maximum)
                throw new DocumentError("ResourceLimitExceeded", "Snapshot merge input exceeds its byte budget.");
            const ops = source.opLog ? decodeOpLogFrame(source.opLog) : [];
            const sorted = ops.length ? unique(ops).sort((a, b) => a.clock - b.clock || (a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq)) : ops;
            const merged: MergedOpLogs & { readonly baseClock?: number } = isTile(source.snapshot)
                ? ctx ? mergeTileWithContext(source.snapshot, sorted, ctx, id, manifest.versionVector, vector) : (() => { throw new DocumentError("InvalidOperation", "A Tile merge needs its chunk identity and shared pools."); })()
                : mergeSnapshotWithOps(source.snapshot, sorted, id, vector, options.activeAnchors);
            const baseClock = merged.baseClock ?? 0;
            const clock = ops.reduce((clock, op) => confirmed(op, vector) ? Math.max(clock, op.clock) : clock, Math.max(baseClock, manifest.chunkIndex[id]!.compactedClock ?? 0));
            await store.commitChunkSnapshot(id, merged.snapshotBytes, clock);
            committedAny = true;
            if (merged.retainedOperations.length) {
                // Adapters may preserve the tail atomically themselves. Only append receipts
                // that are absent after commit; this also supports older clearing adapters.
                const after = await store.readChunk(id), retainedKeys = new Set((after.opLog ? decodeOpLogFrame(after.opLog) : []).map(key)), missing = merged.retainedOperations.filter(op => !retainedKeys.has(key(op)));
                if (missing.length)
                    await store.writeChunkDelta(id, encodeOpLogFrame(missing));
            }
            output.push({ chunkId: id, byteLength: merged.snapshotBytes.length, retainedOperations: merged.retainedOperations.length });
        }
    }
    finally {
        if (ctx?.dirty && committedAny)
            await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: buildWorkbookSnapshot(ctx) as unknown as import("@doffi/core").KernelValue } }, styles.themeCss);
    }
    return { chunks: output, versionVector: manifest.versionVector };
}
