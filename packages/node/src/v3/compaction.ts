import { DocumentError, decodeChunkSnapshot, decodeOpLogFrame, encodeChunkSnapshot, encodeOpLogFrame, createDocumentKernel, decodeChunkManifest, readWorkbookV3Styles, ColumnarWorkbookStore, decodeWorkbookTile, encodeWorkbookTile, workbookTileId, checkWorkbookCell, tileOffset, BoundedSyncHistory, VersionVectorSchema, opEnd, parseWorkbookFormula } from "@doffi/core";
import type { ChunkPackageStore, ItemRangeAnchor, OpEnvelope, VersionVector, WorkbookV3SharedData, WorkbookV3Cell } from "@doffi/core";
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
/** Deterministic merge has no store, digest, network, timers or host state. */
export function mergeOpLogs(snapshotBytes: Uint8Array, opLogFrames: readonly Uint8Array[], options: MergeOpLogOptions = {}): MergedOpLogs {
    if (!(snapshotBytes instanceof Uint8Array) || !Array.isArray(opLogFrames) || opLogFrames.some(frame => !(frame instanceof Uint8Array)))
        throw new DocumentError("InvalidDocument", "Snapshot merge requires owned byte frames.");
    const maximum = options.maxInputBytes ?? 64 * 1024 * 1024;
    if (!Number.isSafeInteger(maximum) || maximum < 1 || !Array.isArray(opLogFrames) || snapshotBytes.length + opLogFrames.reduce((sum, frame) => sum + frame.length, 0) > maximum)
        throw new DocumentError("ResourceLimitExceeded", "Snapshot merge input exceeds its byte budget.");
    const vector = VersionVectorSchema.parse(options.versionVector ?? {}), confirmation = options.confirmedVector === undefined ? undefined : VersionVectorSchema.parse(options.confirmedVector);
    const all = unique(opLogFrames.flatMap(frame => decodeOpLogFrame(frame))).sort((a, b) => a.clock - b.clock || (a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq));
    if (isTile(snapshotBytes)) {
        const shared = options.workbook;
        if (!shared || !options.chunkId)
            throw new DocumentError("InvalidOperation", "A Tile merge needs its chunk identity and shared pools.");
        const engine = new ColumnarWorkbookStore(shared), tile = decodeWorkbookTile(new Uint8Array(snapshotBytes), { strings: engine.strings.size, styles: engine.styles.size }), sheet = shared.sheets.find(sheet => workbookTileId(sheet.sheetId, tile.tileRow, tile.tileCol) === options.chunkId);
        if (!sheet)
            throw new DocumentError("InvalidDocument", "Tile merge identity is outside the sheet catalog.");
        engine.tiles.set(options.chunkId, tile);
        const history = new BoundedSyncHistory();
        history.seed(vector);
        const retained: OpEnvelope[] = [], touched = new Map<string, {
            sheetId: string;
            row: number;
            column: number;
        }>();
        for (const stamp of tile.clocks.values())
            history.observe({ opId: { actor: stamp.actor, seq: stamp.seq }, clock: stamp.clock, chunkId: options.chunkId, branchId: "main", actorKind: "system", payload: { kind: "map-set", nodeId: "receipt", key: "receipt", value: null } });
        for (const op of all) {
            if (op.chunkId !== options.chunkId)
                throw new DocumentError("InvalidDocument", "A Tile log belongs to another chunk.");
            if (confirmation && !confirmed(op, confirmation) || op.branchId !== "main" || op.payload.kind !== "map-set" || op.payload.key !== "cell") {
                retained.push(op);
                if (!confirmation || confirmed(op, confirmation))
                    history.observe(op);
                continue;
            }
            const value = op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookV3Cell;
            };
            if (!value || Object.keys(value).sort().join() !== "cell,column,row,sheetId" || value.sheetId !== sheet.sheetId || engine.tileId(value.sheetId, value.row, value.column) !== options.chunkId)
                throw new DocumentError("InvalidDocument", "A merged cell has invalid coordinates.");
            checkWorkbookCell(value.cell);
            if (value.cell.formula)
                parseWorkbookFormula(value.cell.formula, { row: value.row, column: value.column });
            engine.styles.get(value.cell.styleId ?? 0);
            const at = tileOffset(value.row, value.column), prior = tile.clocks.get(at);
            if (!prior || prior.clock < op.clock || prior.clock === op.clock && (prior.actor < op.opId.actor || prior.actor === op.opId.actor && prior.seq < op.opId.seq)) {
                engine.setCell(value.sheetId, value.row, value.column, value.cell);
                tile.clocks.set(at, { actor: op.opId.actor, seq: op.opId.seq, clock: op.clock });
            }
            touched.set(JSON.stringify([value.sheetId, value.row, value.column]), value);
            history.observe(op);
        }
        const formulaIndex = new Map((shared.formulaIndex ?? []).map(formula => [JSON.stringify([formula.sheetId, formula.row, formula.column]), formula]));
        for (const [key, at] of touched) {
            const cell = engine.getCell(at.sheetId, at.row, at.column);
            if (cell.formula)
                formulaIndex.set(key, { sheetId: at.sheetId, row: at.row, column: at.column, expression: cell.formula });
            else
                formulaIndex.delete(key);
        }
        return { snapshotBytes: encodeWorkbookTile(tile), versionVector: history.vector(), retainedOperations: retained, workbook: { ...shared, strings: engine.strings.snapshot(), styles: engine.styles.snapshot(), formulaIndex: [...formulaIndex.values()].sort((a, b) => a.sheetId < b.sheetId ? -1 : a.sheetId > b.sheetId ? 1 : a.row - b.row || a.column - b.column) } };
    }
    const snapshot = decodeChunkSnapshot(snapshotBytes);
    if (options.chunkId && snapshot.chunkId !== options.chunkId)
        throw new DocumentError("InvalidDocument", "Snapshot chunk identity mismatch.");
    const ops = unique(all, snapshot.operations);
    if (ops.some(op => op.chunkId !== snapshot.chunkId))
        throw new DocumentError("InvalidDocument", "A merged log belongs to another chunk.");
    const kernel = createDocumentKernel({ actorId: "node-merge", allowDirectCommit: true });
    kernel.loadChunk(snapshot);
    const included = confirmation ? ops.filter(op => confirmed(op, confirmation)) : ops, retained = confirmation ? ops.filter(op => !confirmed(op, confirmation)) : [];
    kernel.applyRemoteOps(included);
    if (confirmation)
        kernel.compact({ confirmedVector: confirmation, ...options.activeAnchors ? { activeAnchors: options.activeAnchors } : {} });
    return { snapshotBytes: encodeChunkSnapshot(kernel.exportChunk(snapshot.chunkId)), versionVector: kernel.versionVector(), retainedOperations: retained };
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
    const styles = await store.readStyles();
    let workbook = manifest.kind === "workbook" ? readWorkbookV3Styles(styles.tokens) : undefined;
    const output: {
        chunkId: string;
        byteLength: number;
        retainedOperations: number;
    }[] = [];
    for (const id of ids) {
        const source = await store.readChunk(id);
        if (!source.snapshot)
            throw new DocumentError("InvalidDocument", "Compaction requires an existing base snapshot.");
        const ops = source.opLog ? decodeOpLogFrame(source.opLog) : [], merged = mergeOpLogs(source.snapshot, source.opLog ? [source.opLog] : [], { chunkId: id, versionVector: manifest.versionVector, confirmedVector: vector, ...workbook ? { workbook } : {}, ...options.activeAnchors ? { activeAnchors: options.activeAnchors } : {}, ...options.maxInputBytes !== undefined ? { maxInputBytes: options.maxInputBytes } : {} });
        if (merged.workbook) {
            workbook = merged.workbook;
            await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: workbook as unknown as import("@doffi/core").KernelValue } }, styles.themeCss);
        }
        const clock = ops.reduce((clock, op) => confirmed(op, vector) ? Math.max(clock, op.clock) : clock, manifest.chunkIndex[id]!.compactedClock ?? 0);
        await store.commitChunkSnapshot(id, merged.snapshotBytes, clock);
        // Adapters may preserve the tail atomically themselves. Only append receipts
        // that are absent after commit; this also supports older clearing adapters.
        const after = await store.readChunk(id), retainedKeys = new Set((after.opLog ? decodeOpLogFrame(after.opLog) : []).map(key)), missing = merged.retainedOperations.filter(op => !retainedKeys.has(key(op)));
        if (missing.length)
            await store.writeChunkDelta(id, encodeOpLogFrame(missing));
        output.push({ chunkId: id, byteLength: merged.snapshotBytes.length, retainedOperations: merged.retainedOperations.length });
    }
    return { chunks: output, versionVector: manifest.versionVector };
}
