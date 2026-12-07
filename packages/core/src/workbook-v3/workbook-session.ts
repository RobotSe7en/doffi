import { WorkbookV3VisualRules } from "./visual-rules.js";
import type { WorkbookV3VisualRuleReadResponse } from "./visual-rules.js";
import { DEFAULT_WORKBOOK_RULE_LIMITS, readWorkbookRules } from "../workbook/rule-reader.js";
import type { WorkbookRuleReadResponse } from "../workbook/rule-reader.js";
import { workbookExpressionDependencies } from "../workbook/expression-dependencies.js";
import { copyFormula } from "../workbook/formula-rewrite.js";
import { WorkbookFilterState, createV3FilterState, validateV3FilterState } from "./filter-state.js";
import type { WorkbookV3FilterState, WorkbookV3FilterRecord } from "./filter-state.js";
import { parseFormula } from "../workbook/formula.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";
import { resolveWorkbookSortLayout } from "../workbook/sort-layout.js";
import type { WorkbookV3AxisSize, WorkbookV3Filter, WorkbookV3Range } from "./types.js";
import { createWorkbookWorkerSession } from "./worker.js";
import type { WorkbookWorkerClientOptions } from "./worker.js";
import { ColumnarWorkbookStore } from "./columnar-store.js";
import { WorkbookFormulaBridge } from "./formula-bridge.js";
import { decodeWorkbookTile, encodeWorkbookTile } from "./codec.js";
import { OpEnvelopeSchema } from "../chunk-package/schema.js";
import { invalid, validateKernelValue } from "../chunk-package/kernel-value.js";
import { decodeChunkManifest, encodeChunkManifest, decodeOpLogFrame, encodeOpLogFrame } from "../chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../chunk-package/sync-codec.js";
import { BoundedSyncHistory } from "../chunk-package/sync-history.js";
import type { ChunkManifest, ChunkStyleTokens } from "../chunk-package/schema.js";
import type { ActorPresence, BranchId, ItemId, KernelValue, OpEnvelope, SyncTransport } from "../kernel/types.js";
import type { WorkbookV3Cell, WorkbookV3SharedData, WorkbookV3PackageStore, WorkbookViewport, WorkbookViewportFrame, WorkbookSheetAxisMetrics, WorkbookAxisWindow, WorkbookAxisPosition } from "./types.js";
import { checkWorkbookCell, workbookTileId } from "./types.js";
import { tileOffset, createColumnarTile } from "./tile.js";
interface Edit {
    readonly sheetId: string;
    readonly row: number;
    readonly column: number;
    readonly before: WorkbookV3Cell;
    readonly after: WorkbookV3Cell;
    readonly filterChange?: {
        readonly before: WorkbookV3FilterState;
        readonly after: WorkbookV3FilterState;
    };
    readonly axisChange?: { readonly axis: "row" | "column"; readonly index: number; readonly before: number | null; readonly after: number };
    stamp?: OpEnvelope;
    beforeStamp?: ItemId;
    originalStamp?: ItemId;
}
export interface WorkbookKernelSessionOptions {
    readonly actorId: string;
    readonly actorKind?: "human" | "agent" | "system";
    readonly store: WorkbookV3PackageStore;
    readonly transport?: SyncTransport;
    readonly allowDirectCommit?: boolean;
    readonly hostLocale?: string;
    readonly clientOptions?: WorkbookWorkerClientOptions;
}
/** Tile bases never become CRDT maps: only edited coordinates carry OpEnvelope/LWW stamps. */
export class WorkbookKernelSession {
    private manifest!: ChunkManifest;
    private tokens!: ChunkStyleTokens;
    private themeCss = "";
    private sharedStyles!: WorkbookV3SharedData;
    private engine!: ColumnarWorkbookStore;
    private formulas!: WorkbookFormulaBridge;
    private filterState!: WorkbookFilterState;
    private visualRules!: WorkbookV3VisualRules;
    private sequence = 0;
    private clock = 0;
    private disposed = false;
    private readonly loads = new Map<string, Promise<void>>();
    private readonly pending = new Map<string, OpEnvelope[]>();
    private readonly history = new BoundedSyncHistory(op => op.actorKind === "system");
    private readonly undoSteps: Edit[][] = [];
    private readonly redoSteps: Edit[][] = [];
    private readonly reviewed = new Map<string, "accepted" | "rejected">();
    private readonly overlays = new Map<string, OpEnvelope[]>();
    private overlayVersion = 0;
    private readonly axisSizes = new Map<string, WorkbookV3AxisSize>();
    private readonly agentEdits = new Map<string, Edit[]>();
    private readonly restoredIdentities = new Map<string, ItemId | undefined>();
    private stampKey(id: ItemId): string { return JSON.stringify([id.actor, id.seq]); }
    private canonicalStamp(id: ItemId | undefined): string { let key = id ? this.stampKey(id) : ""; const seen = new Set<string>(); while (this.restoredIdentities.has(key) && !seen.has(key)) { seen.add(key); const previous = this.restoredIdentities.get(key); key = previous ? this.stampKey(previous) : ""; } return key; }
    private matchesStamp(current: ItemId, expected: ItemId): boolean { return this.canonicalStamp(current) === this.canonicalStamp(expected); }
    private writeQueue: Promise<void> = Promise.resolve();
    private mutate<T>(work: () => Promise<T>): Promise<T> { const pending = this.writeQueue.then(() => { this.check(); return work(); }); this.writeQueue = pending.then(() => {}, () => {}); return pending; }
    private readonly listeners = new Set<(ids: readonly string[]) => void>();
    private readonly presenceListeners = new Set<(presence: ActorPresence) => void>();
    private readonly disconnectors: (() => void)[] = [];
    private syncQueue: Promise<void> = Promise.resolve();
    constructor(readonly options: WorkbookKernelSessionOptions) {
        if (!options.actorId)
            throw new Error("Actor identity required.");
    }
    get store(): ColumnarWorkbookStore { this.check(); return this.engine; }
    get loadedChunkIds(): readonly string[] { return [...this.engine.tiles.keys()]; }
    /** Lightweight Worker projection versions; no Tile or overlay copy. */
    get suggestionVersion(): number { return this.overlayVersion; }
    getStyles() { return { tokens: this.tokens, themeCss: this.themeCss, workbook: this.sharedStyles }; }
    getManifest(): ChunkManifest { return this.manifest; }
    async open(firstViewport?: WorkbookViewport): Promise<void> {
        this.manifest = decodeChunkManifest(await this.options.store.readManifest());
        if (this.manifest.kind !== "workbook")
            throw new Error("Not a workbook chunk package.");
        const styles = await this.options.store.readStyles();
        this.tokens = styles.tokens;
        this.themeCss = styles.themeCss;
        const shared = readWorkbookV3Styles(this.tokens);
        this.sharedStyles = shared;
        this.engine = new ColumnarWorkbookStore(shared);
        for (const size of shared.axisSizes ?? []) this.axisSizes.set(this.axisKey(size.sheetId, size.axis, size.index), size);
        this.formulas = new WorkbookFormulaBridge(this.engine, this.options.hostLocale);
        this.filterState = new WorkbookFilterState(this.engine, this.formulas);
        this.visualRules = new WorkbookV3VisualRules(this.engine, this.formulas, areas => this.loadAreas(areas), (sheetId, coordinates) => this.readConditionalRules(sheetId, coordinates));
        this.history.seed(this.manifest.versionVector);
        this.sequence = this.manifest.allocationHighWater?.actors[this.options.actorId] ?? this.manifest.versionVector[this.options.actorId] ?? 0;
        this.clock = this.manifest.allocationHighWater?.clock ?? 0;
        const first = shared.sheets[0];
        if (firstViewport)
            await this.ensureViewport(firstViewport);
        else if (first?.tileIds[0])
            await this.ensureChunksLoaded([first.tileIds[0]]);
        const transport = this.options.transport;
        if (transport) {
            this.disconnectors.push(transport.onSyncFrame(frame => { this.syncQueue = this.syncQueue.catch(() => { }).then(() => this.receiveFrame(frame)); void this.syncQueue.catch(() => { }); }), transport.onPresence(presence => this.presenceListeners.forEach(listener => listener(presence))));
            await transport.connect(this.manifest.documentId);
            transport.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: this.history.vector() }));
        }
    }
    async ensureChunksLoaded(ids: readonly string[]): Promise<void> {
        this.check();
        for (let start = 0; start < ids.length; start += 16)
            await Promise.all(ids.slice(start, start + 16).map(async (id) => {
                if (this.engine.tiles.has(id))
                    return;
                let load = this.loads.get(id);
                if (!load) {
                    load = this.loadChunk(id);
                    this.loads.set(id, load);
                }
                try {
                    await load;
                }
                finally {
                    this.loads.delete(id);
                }
            }));
    }
    /** Raw snapshot bytes go straight to the tile decoder exactly once. */
    private async loadChunk(id: string): Promise<void> {
        if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, id))
            throw new Error("Unindexed tile.");
        const source = await this.options.store.readChunk(id);
        this.check();
        if (!source.snapshot)
            throw new Error("Missing tile snapshot.");
        const tile = decodeWorkbookTile(source.snapshot, { strings: this.engine.strings.size, styles: this.engine.styles.size }), sheet = this.sharedStyles.sheets.find(sheet => sheet.tileIds.includes(id));
        if (!sheet || workbookTileId(sheet.sheetId, tile.tileRow, tile.tileCol) !== id)
            throw new Error("Tile identity mismatch.");
        const operations = source.opLog ? decodeOpLogFrame(source.opLog) : [];
        for (const op of operations) {
            if (op.chunkId !== id)
                throw new Error("Tile delta identity mismatch.");
            if (op.payload.kind === "suggestion-status")
                continue;
            if (op.payload.kind === "map-set" && op.payload.key === "axis") { this.validateAxisOperation(op); continue; }
        if (op.payload.kind === "map-set" && op.payload.key === "filter") {
                this.validateFilterOperation(op);
                continue;
            }
            if (op.payload.kind !== "map-set" || op.payload.key !== "cell")
                throw new Error("Invalid persisted workbook operation.");
            const value = op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookV3Cell;
            };
            if (!value || Object.keys(value).sort().join() !== "cell,column,row,sheetId" || this.engine.tileId(value.sheetId, value.row, value.column) !== id)
                throw new Error("Invalid persisted cell coordinate.");
            checkWorkbookCell(value.cell); this.engine.styles.get(value.cell.styleId ?? 0);
            if (value.cell.formula)
                parseFormula(value.cell.formula, { row: value.row, column: value.column });
        }
        for (const stamp of tile.clocks.values()) {
            this.clock = Math.max(this.clock, stamp.clock);
            if (stamp.actor === this.options.actorId)
                this.sequence = Math.max(this.sequence, stamp.seq);
        }
        this.engine.tiles.set(id, tile);
        this.formulas.registerTile(sheet.sheetId, id);
        const changed = new Map<string, {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        }>();
        // Compacted edited coordinates still dirty their dependent formulas,
        // even when every confirmed delta has already moved into this tile.
        for (const at of tile.clocks.keys()) {
            const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + Math.floor(at / 256);
            changed.set(`${row}.${column}`, { sheetId: sheet.sheetId, row, column, cell: this.engine.getCell(sheet.sheetId, row, column) });
        }
        for (const op of operations) {
            const value = op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "cell" ? op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookV3Cell;
            } : undefined, before = value ? this.engine.getCell(value.sheetId, value.row, value.column) : undefined;
            this.apply(op);
            if (value) {
                changed.set(`${value.row}.${value.column}`, value);
                if (before && op.agentRunId) {
                    const edits = this.agentEdits.get(op.agentRunId) ?? [];
                    edits.push({ ...value, before, after: value.cell, stamp: op });
                    this.agentEdits.set(op.agentRunId, edits);
                }
            }
            this.history.observe(op);
        }
        this.filterState.updateTile(sheet.sheetId, tile.tileRow);
        if (changed.size) {
            await this.loadAreas(this.formulas.candidateAreas([...changed.values()]));
            this.formulas.recalculate([...changed.values()].map(value => ({ sheetId: value.sheetId, row: value.row, column: value.column })));
        }
    }
    async ensureViewport(query: WorkbookViewport): Promise<void> {
        const ids: string[] = [];
        for (let r = query.row >>> 8; r <= (query.row + Math.max(0, query.rows - 1)) >>> 8; r++)
            for (let c = query.column >>> 5; c <= (query.column + Math.max(0, query.columns - 1)) >>> 5; c++) {
                const id = workbookTileId(query.sheetId, r, c);
                if (this.manifest.chunkIndex[id])
                    ids.push(id);
            }
        await this.ensureChunksLoaded(ids);
    }
    async querySheetAxisMetrics(sheetId: string): Promise<WorkbookSheetAxisMetrics> { this.check(); return this.engine.querySheetAxisMetrics(sheetId); }
    async queryAxisPosition(sheetId: string, row: number, column: number): Promise<WorkbookAxisPosition> { this.check(); return this.engine.queryAxisPosition(sheetId, row, column); }
    async resolveAxisWindow(sheetId: string, scrollTopPx: number, scrollLeftPx: number, viewportWidthPx: number, viewportHeightPx: number): Promise<WorkbookAxisWindow> { this.check(); return this.engine.resolveAxisWindow(sheetId, scrollTopPx, scrollLeftPx, viewportWidthPx, viewportHeightPx); }
    async projectViewport(query: WorkbookViewport): Promise<WorkbookViewportFrame> { await this.ensureViewport(query); return this.engine.projectViewport(query); }
    async getCell(sheetId: string, row: number, column: number): Promise<WorkbookV3Cell> {
        const id = this.engine.tileId(sheetId, row, column);
        if (this.manifest.chunkIndex[id])
            await this.ensureChunksLoaded([id]);
        return this.engine.getCell(sheetId, row, column);
    }
    async findCellEdge(sheetId: string, row: number, column: number, dr: -1 | 0 | 1, dc: -1 | 0 | 1): Promise<{ row: number; column: number }> {
        this.check(); const sheet = this.engine.sheet(sheetId);
        if (![-1, 0, 1].includes(dr) || ![-1, 0, 1].includes(dc) || Math.abs(dr) + Math.abs(dc) !== 1) throw new Error("Cell-edge navigation requires one axis direction.");
        this.engine.tileId(sheetId, row, column);
        const first = dr ? row : column, direction = dr || dc, count = dr ? sheet.rowCount : sheet.columnCount, stride = dr ? 256 : 32;
        if (row >= sheet.rowCount || column >= sheet.columnCount) throw new Error("Cell-edge origin is outside the sheet.");
        const coordinates = (index: number): { row: number; column: number } => ({ row: dr ? index : row, column: dc ? index : column });
        const tileAt = async (index: number): Promise<import("./types.js").ColumnarTile | undefined> => {
            const at = coordinates(index), id = this.engine.tileId(sheetId, at.row, at.column);
            if (this.manifest.chunkIndex[id]) await this.ensureChunksLoaded([id]);
            return this.engine.tiles.get(id);
        };
        const blank = (tile: import("./types.js").ColumnarTile | undefined, index: number): boolean => { const at = coordinates(index); return !tile || tile.types[tileOffset(at.row, at.column)] === 0; };
        let index = first + direction;
        if (index < 0 || index >= count) return { row, column };
        const current = await tileAt(first), adjacent = await tileAt(index), contiguous = !blank(current, first) && !blank(adjacent, index);
        let previous = first;
        while (index >= 0 && index < count) {
            const tile = await tileAt(index), edge = direction > 0 ? Math.min(count, (Math.floor(index / stride) + 1) * stride) : Math.max(-1, Math.floor(index / stride) * stride - 1);
            if (!tile) {
                if (contiguous) return coordinates(previous);
                previous = edge - direction; index = edge; continue;
            }
            for (; index !== edge; index += direction) {
                const empty = blank(tile, index);
                if (contiguous ? empty : !empty) return coordinates(contiguous ? previous : index);
                previous = index;
            }
        }
        return coordinates(direction > 0 ? count - 1 : 0);
    }
    async setCell(sheetId: string, row: number, column: number, cell: WorkbookV3Cell, options: {
        readonly branchId?: BranchId;
        readonly agentRunId?: string;
    } = {}): Promise<readonly string[]> {
        return this.setCells([{ sheetId, row, column, cell }], options);
    }
    async setCells(edits: readonly { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookV3Cell }[], options: { readonly branchId?: BranchId; readonly agentRunId?: string } = {}): Promise<readonly string[]> {
        if (!Array.isArray(edits) || edits.length > 100000) throw new Error("Cell batch exceeds its budget.");
        const owned = edits.map(edit => ({ ...edit, cell: { ...edit.cell } })), scope = { ...options };
        return this.mutate(() => this.applyCellEdits(owned, scope));
    }
    private async applyCellEdits(edits: readonly { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookV3Cell }[], options: { readonly branchId?: BranchId; readonly agentRunId?: string } = {}): Promise<readonly string[]> {
        this.check();
        if (!Array.isArray(edits) || edits.length > 100000) throw new Error("Cell batch exceeds its budget.");
        const branchId = options.branchId ?? (this.options.actorKind === "agent" ? `sug:${options.agentRunId ?? this.options.actorId}` : "main");
        if (branchId === "main" && this.options.actorKind === "agent" && (!this.options.allowDirectCommit || !options.agentRunId)) throw new Error("Agent direct commit requires host authorization and run identity.");
        const unique = new Map<string, typeof edits[number]>();
        for (const edit of edits) {
            checkWorkbookCell(edit.cell); this.engine.styles.get(edit.cell.styleId ?? 0);
            this.engine.tileId(edit.sheetId, edit.row, edit.column);
            if (edit.cell.formula) parseFormula(edit.cell.formula, { row: edit.row, column: edit.column });
            unique.set(JSON.stringify([edit.sheetId, edit.row, edit.column]), { ...edit, cell: { ...edit.cell } });
        }
        const prepared = [];
        for (const edit of unique.values()) prepared.push({ ...edit, before: await this.getCell(edit.sheetId, edit.row, edit.column) });
        const steps: Edit[] = [], ops: OpEnvelope[] = [];
        for (const edit of prepared) {
            const id = this.engine.tileId(edit.sheetId, edit.row, edit.column), op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId: id, branchId, actorKind: this.options.actorKind ?? "human", ...(options.agentRunId ? { agentRunId: options.agentRunId } : {}), payload: { kind: "map-set", nodeId: `${edit.row}.${edit.column}`, key: "cell", value: { sheetId: edit.sheetId, row: edit.row, column: edit.column, cell: edit.cell as unknown as KernelValue } } };
            const previous = this.engine.tiles.get(id)?.clocks.get(tileOffset(edit.row, edit.column));
            steps.push({ ...edit, after: edit.cell, stamp: op, ...(previous ? { beforeStamp: { actor: previous.actor, seq: previous.seq } } : {}) }); ops.push(op);
        }
        await this.acceptOperations(ops);
        if (steps.length && branchId === "main") { this.undoSteps.push(steps); this.redoSteps.length = 0; }
        return [...new Set(ops.map(op => op.chunkId))];
    }
    private axisKey(sheetId: string, axis: "row" | "column", index: number): string { return JSON.stringify([sheetId, axis, index]); }
    private validateAxisOperation(op: OpEnvelope): Omit<WorkbookV3AxisSize, "opId" | "clock"> {
        if (op.payload.kind !== "map-set") throw new Error("Invalid axis operation.");
        const value = op.payload.value as unknown as Omit<WorkbookV3AxisSize, "opId" | "clock">;
        if (!value || Object.keys(value).sort().join() !== "axis,index,pixels,sheetId" || typeof value.sheetId !== "string" || !["row", "column"].includes(value.axis)) throw new Error("Invalid axis operation.");
        const sheet = this.engine.sheet(value.sheetId), limit = value.axis === "row" ? 409 / .75 : 1785;
        if (!Number.isSafeInteger(value.index) || value.index < 0 || value.index >= (value.axis === "row" ? sheet.rowCount : sheet.columnCount) || value.pixels !== null && (!Number.isFinite(value.pixels) || value.pixels < 0 || value.pixels > limit) || op.chunkId !== (sheet.tileIds[0] ?? workbookTileId(sheet.sheetId, 0, 0))) throw new Error("Invalid axis operation scope or size.");
        return value;
    }
    private axisOperation(sheetId: string, axis: "row" | "column", index: number, pixels: number | null): OpEnvelope {
        const sheet = this.engine.sheet(sheetId), chunkId = sheet.tileIds[0] ?? workbookTileId(sheetId, 0, 0);
        const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: this.sequence + 1 }, clock: this.clock + 1, chunkId, branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "map-set", nodeId: sheetId, key: "axis", value: { sheetId, axis, index, pixels } } };
        this.validateAxisOperation(op); this.sequence++; this.clock++; return op;
    }
    async setAxisSize(sheetId: string, axis: "row" | "column", index: number, pixels: number): Promise<readonly string[]> { return this.mutate(() => this.setAxisSizeNow(sheetId, axis, index, pixels)); }
    private async setAxisSizeNow(sheetId: string, axis: "row" | "column", index: number, pixels: number): Promise<readonly string[]> {
        this.check();
        if (this.options.actorKind === "agent") throw new Error("Agent axis edits require a controlled attributed patch.");
        if (!Number.isFinite(pixels)) throw new Error("Invalid axis size.");
        const op = this.axisOperation(sheetId, axis, index, pixels);
        const previous = this.axisSizes.get(this.axisKey(sheetId, axis, index)), before = previous?.pixels ?? null;
        await this.acceptOperations([op]);
        this.undoSteps.push([{ sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, axisChange: { axis, index, before, after: pixels }, stamp: op, ...(previous ? { beforeStamp: previous.opId } : {}) }]); this.redoSteps.length = 0;
        return [op.chunkId];
    }

    private apply(op: OpEnvelope): void {
        this.clock = Math.max(this.clock, op.clock);
        if (op.opId.actor === this.options.actorId)
            this.sequence = Math.max(this.sequence, op.opId.seq);
        if (op.payload.kind === "suggestion-status") {
            for (const hunk of op.payload.hunkIds)
                this.reviewed.set(hunk, op.payload.status);
            this.overlayVersion++;
            const branchId = op.payload.branchId, remaining = (this.overlays.get(branchId) ?? []).filter(previous => !this.reviewed.has(`${previous.opId.actor}:${previous.opId.seq}`));
            if (remaining.length)
                this.overlays.set(branchId, remaining);
            else
                this.overlays.delete(branchId);
            return;
        }
        if (op.branchId !== "main") {
            if (this.reviewed.has(`${op.opId.actor}:${op.opId.seq}`))
                return;
            const overlay = this.overlays.get(op.branchId) ?? [];
            if (!overlay.some(previous => previous.opId.actor === op.opId.actor && previous.opId.seq === op.opId.seq)) {
                overlay.push(op);
                this.overlayVersion++;
            }
            this.overlays.set(op.branchId, overlay);
            return;
        }
        if (op.payload.kind === "map-set" && op.payload.key === "axis") {
            const value = this.validateAxisOperation(op), key = this.axisKey(value.sheetId, value.axis, value.index), previous = this.axisSizes.get(key);
            if (previous && (previous.clock > op.clock || previous.clock === op.clock && (previous.opId.actor > op.opId.actor || previous.opId.actor === op.opId.actor && previous.opId.seq >= op.opId.seq))) return;
            if (value.pixels === null) this.engine.resetAxisSize(value.sheetId, value.axis, value.index); else this.engine.setAxisSize(value.sheetId, value.axis, value.index, value.pixels);
            this.axisSizes.set(key, { ...value, opId: op.opId, clock: op.clock });
            if (!this.engine.tiles.has(op.chunkId) && !this.manifest.chunkIndex[op.chunkId]) this.engine.tiles.set(op.chunkId, createColumnarTile(0, 0));
            return;
        }
        if (op.payload.kind === "map-set" && op.payload.key === "filter") {
            const value = op.payload.value as unknown as {
                sheetId: string;
                state: WorkbookV3FilterState;
            };
            this.filterState.apply(value.sheetId, value.state, op);
            return;
        }
        if (op.payload.kind !== "map-set" || op.payload.key !== "cell")
            throw new Error("Unsupported workbook operation.");
        const value = op.payload.value as unknown as {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        };
        if (!value || typeof value.sheetId !== "string" || Object.keys(value).sort().join() !== "cell,column,row,sheetId")
            throw new Error("Invalid cell operation.");
        checkWorkbookCell(value.cell);
        if (this.engine.tileId(value.sheetId, value.row, value.column) !== op.chunkId)
            throw new Error("Cell operation chunk mismatch.");
        const at = tileOffset(value.row, value.column), tile = this.engine.tiles.get(op.chunkId), old = tile?.clocks.get(at);
        if (old && (old.clock > op.clock || old.clock === op.clock && (old.actor > op.opId.actor || old.actor === op.opId.actor && old.seq >= op.opId.seq)))
            return;
        this.engine.setCell(value.sheetId, value.row, value.column, value.cell);
        this.engine.tiles.get(op.chunkId)?.clocks.set(at, { actor: op.opId.actor, seq: op.opId.seq, clock: op.clock });
        this.formulas.register({ sheetId: value.sheetId, row: value.row, column: value.column }, value.cell.formula);
    }
    async applyRemoteOps(ops: readonly OpEnvelope[]): Promise<void> { const owned = ops.map(ownOperation); await this.mutate(() => this.acceptOperations(owned, false)); }
    private async acceptOperations(ops: readonly OpEnvelope[], send = true): Promise<void> {
        // Preflight the complete batch before any kernel mutation.
        validateKernelValue(ops);
        if (!OpEnvelopeSchema.array().max(1_000_000).safeParse(ops).success) invalid("Chunk data violates its strict contract.");
        for (const op of ops) {
            if (op.payload.kind === "suggestion-status")
                continue;
            if (op.actorKind === "agent" && op.branchId === "main" && (!this.options.allowDirectCommit || !op.agentRunId))
                throw new Error("Unauthorized agent direct commit.");
            if (op.payload.kind === "map-set" && op.payload.key === "axis") { this.validateAxisOperation(op); continue; }
            if (op.payload.kind === "map-set" && op.payload.key === "filter") {
                this.validateFilterOperation(op);
                continue;
            }
            if (op.payload.kind !== "map-set" || op.payload.key !== "cell")
                throw new Error("Unsupported workbook operation.");
            const value = op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookV3Cell;
            };
            if (!value || typeof value.sheetId !== "string" || Object.keys(value).sort().join() !== "cell,column,row,sheetId")
                throw new Error("Invalid cell operation.");
            checkWorkbookCell(value.cell); this.engine.styles.get(value.cell.styleId ?? 0);
            if (value.cell.formula)
                parseFormula(value.cell.formula, { row: value.row, column: value.column });
            if (this.engine.tileId(value.sheetId, value.row, value.column) !== op.chunkId)
                throw new Error("Cell operation chunk mismatch.");
            if (op.actorKind === "agent" && op.branchId === "main" && (!this.options.allowDirectCommit || !op.agentRunId))
                throw new Error("Unauthorized agent direct commit.");
        }
        ops = ops.map(ownOperation);
        const ids = [...new Set(ops.filter(op => this.manifest.chunkIndex[op.chunkId]).map(op => op.chunkId))];
        await this.ensureChunksLoaded(ids);
        const candidateCells = ops.filter(op => op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "cell").map(op => (op.payload as Extract<OpEnvelope["payload"], {
            kind: "map-set";
        }>).value as unknown as {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        });
        await this.loadAreas(this.formulas.candidateAreas(candidateCells));
        for (const op of ops)
            if (op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "filter") {
                const value = op.payload.value as unknown as {
                    sheetId: string;
                };
                await this.ensureChunksLoaded(this.engine.sheet(value.sheetId).tileIds);
            }
        this.check();
        const changed: string[] = [], locations: {
            sheetId: string;
            row: number;
            column: number;
        }[] = [];
        for (const op of ops) {
            if (this.history.contains(op))
                continue;
            const value = op.payload.kind === "map-set" && op.payload.key === "cell" ? op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookV3Cell;
            } : undefined;
            const filterValue = op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "filter" ? op.payload.value as unknown as {
                sheetId: string;
                state: WorkbookV3FilterState;
            } : undefined, beforeFilter = filterValue ? this.filterState.effective(filterValue.sheetId) : undefined;
            const previous = value && op.branchId === "main" ? this.engine.getCell(value.sheetId, value.row, value.column) : undefined;
            this.apply(op);
            if (value && op.branchId === "main")
                locations.push({ sheetId: value.sheetId, row: value.row, column: value.column });
            if (value && previous && op.agentRunId && op.branchId === "main") {
                const edits = this.agentEdits.get(op.agentRunId) ?? [];
                edits.push({ ...value, before: previous, after: value.cell, stamp: op });
                this.agentEdits.set(op.agentRunId, edits);
            }
            if (filterValue && beforeFilter && op.agentRunId) {
                const edits = this.agentEdits.get(op.agentRunId) ?? [];
                edits.push({ sheetId: filterValue.sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, filterChange: { before: beforeFilter, after: filterValue.state }, stamp: op });
                this.agentEdits.set(op.agentRunId, edits);
            }
            this.history.observe(op);
            const pending = this.pending.get(op.chunkId) ?? [];
            pending.push(op);
            this.pending.set(op.chunkId, pending);
            changed.push(op.chunkId);
        }
        for (const at of this.formulas.recalculate(locations)) {
            changed.push(this.engine.tileId(at.sheetId, at.row, at.column));
            this.filterState.updateRows(at.sheetId, [at.row]);
        }
        for (const at of locations)
            this.filterState.updateRows(at.sheetId, [at.row]);
        const filteredSheets = new Set<string>();
        for (const op of ops)
            if (op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "filter")
                filteredSheets.add((op.payload.value as unknown as {
                    sheetId: string;
                }).sheetId);
        for (const sheetId of filteredSheets)
            this.filterState.updateAll(sheetId);
        if (filteredSheets.size)
            for (const at of this.formulas.recalculateFilterChanges())
                changed.push(this.engine.tileId(at.sheetId, at.row, at.column));
        if (send && ops.length)
            this.options.transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: ops }));
        if (changed.length)
            this.listeners.forEach(listener => listener([...new Set(changed)]));
    }
    private async loadAreas(areas: readonly import("../workbook/reference.js").WorkbookReferenceArea[]): Promise<void> {
        const required = new Set<string>();
        for (const area of areas)
            for (let r = area.from.row >>> 8; r <= area.to.row >>> 8; r++)
                for (let c = area.from.column >>> 5; c <= area.to.column >>> 5; c++) {
                    const id = workbookTileId(area.sheetId, r, c);
                    if (this.manifest.chunkIndex[id] && !this.engine.tiles.has(id))
                        required.add(id);
                }
        await this.ensureChunksLoaded([...required]);
    }
    private async receiveFrame(bytes: Uint8Array): Promise<void> {
        const frame = decodeSyncFrame(bytes), transport = this.options.transport;
        if (frame.kind === "opBatch") {
            await this.applyRemoteOps(frame.operations);
        }
        else if (frame.kind === "stateVector") {
            const ops = this.history.missing(frame.versionVector), known = new Set(ops.map(op => `${op.opId.actor}:${op.opId.seq}`));
            for (const values of this.pending.values())
                for (const op of values) {
                    const key = `${op.opId.actor}:${op.opId.seq}`;
                    if (op.opId.seq > (frame.versionVector[op.opId.actor] ?? 0) && !known.has(key)) {
                        ops.push(op);
                        known.add(key);
                    }
                }
            if (this.history.needsStore(frame.versionVector, this.manifest.versionVector)) {
                for (const id of Object.keys(this.manifest.chunkIndex)) {
                    const data = await this.options.store.readChunk(id);
                    for (const op of data.opLog ? decodeOpLogFrame(data.opLog) : []) {
                        const key = `${op.opId.actor}:${op.opId.seq}`;
                        if (op.opId.seq > (frame.versionVector[op.opId.actor] ?? 0) && !known.has(key)) {
                            ops.push(op);
                            known.add(key);
                        }
                    }
                }
            }
            ops.sort((a, b) => a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq);
            const window = ops.slice(0, 1024);
            for (let i = 0; i < window.length; i += 256)
                transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: window.slice(i, i + 256) }));
            const local = this.history.vector();
            if (Object.entries(frame.versionVector).some(([actor, seq]) => seq > (local[actor] ?? 0)))
                transport?.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: local }));
        }
    }
    async sortRows(sheetId: string, column: number, first = 0, count = this.engine.sheet(sheetId).rowCount - first, descending = false): Promise<Uint32Array> { const sheet = this.engine.sheet(sheetId); await this.ensureChunksLoaded(sheet.tileIds); return this.engine.sortRows(sheetId, column, first, count, descending, this.options.hostLocale ?? this.engine.shared.locale ?? "zh-CN"); }
    async filterRows(sheetId: string, column: number, filter: WorkbookV3Filter): Promise<Uint32Array> { return this.mutate(async () => this.filterRowsNow(sheetId, column, filter)); }
    private async filterRowsNow(sheetId: string, column: number, filter: WorkbookV3Filter): Promise<Uint32Array> { const before = this.filterState.effective(sheetId), state = createV3FilterState(this.engine, sheetId, column, filter, before.autoFilter); await this.setFilterState(sheetId, state); return this.engine.filteredRows.get(sheetId)!.words.slice(); }
    async readVisualRules(sheetId: string, coordinates: readonly { readonly row: number; readonly column: number }[]): Promise<WorkbookV3VisualRuleReadResponse> { this.check(); return this.visualRules.readVisualRules(sheetId, coordinates); }
    async readConditionalRules(sheetId: string, coordinates: readonly { readonly row: number; readonly column: number }[]): Promise<WorkbookRuleReadResponse> {
        this.check(); this.engine.sheet(sheetId);
        if (!Array.isArray(coordinates) || coordinates.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxCells) throw new Error("Rule viewport exceeds its cell budget.");
        for (const coordinate of coordinates) this.engine.tileId(sheetId, coordinate.row, coordinate.column);
        const model = this.formulas.model, snapshot = model.snapshot(), sheet = snapshot.metadata.workbook.sheets.find(sheet => sheet.sheetId === sheetId)!;
        const areas: import("../workbook/reference.js").WorkbookReferenceArea[] = coordinates.map(coordinate => ({ sheetId, from: coordinate, to: coordinate }));
        const intersects = (rule: { readonly ranges: readonly import("../runtime.js").DeepReadonly<import("../contracts/workbook.js").WorkbookRange>[] }, coordinate: { readonly row: number; readonly column: number }): boolean => rule.ranges.some(range => coordinate.row >= range.from.row && coordinate.row <= range.to.row && coordinate.column >= range.from.column && coordinate.column <= range.to.column);
        let steps = 0;
        for (const rule of [...sheet.conditionalRules ?? [], ...sheet.dataValidations ?? []]) {
            const matched = coordinates.filter(coordinate => intersects(rule, coordinate));
            if (!matched.length) continue;
            if (rule.kind === "colorScale") for (const range of rule.ranges) areas.push({ sheetId, from: range.from, to: range.to });
            const expressions = "expression" in rule ? [rule.expression] : "formulas" in rule ? rule.formulas : rule.kind === "colorScale" ? rule.stops.flatMap(stop => stop.kind === "formula" ? [stop.expression] : []) : [];
            for (const coordinate of matched) for (const expression of expressions) {
                const relocated = copyFormula(expression, rule.origin, coordinate);
                workbookExpressionDependencies(model, parseFormula(relocated, coordinate), { sheetId, ...coordinate }, () => { if (++steps > DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps) throw new Error("Rule dependency budget exceeded."); }, area => areas.push(area));
            }
        }
        areas.push(...this.formulas.requiredAreas(coordinates.map(coordinate => ({ sheetId, ...coordinate }))));
        const unique = new Map<string, typeof areas[number]>();
        for (const area of areas) unique.set(JSON.stringify(area), area);
        let cells = 0;
        for (const area of unique.values()) {
            cells += (area.to.row - area.from.row + 1) * (area.to.column - area.from.column + 1);
            if (cells > DEFAULT_WORKBOOK_RULE_LIMITS.maxValues) throw new Error("Rule dependency range exceeds its value budget.");
        }
        await this.loadAreas([...unique.values()]);
        const current = model.snapshot();
        return readWorkbookRules(model, { ...DEFAULT_WORKBOOK_RULE_LIMITS, documentId: current.manifest.documentId, revision: current.manifest.revision, sheetId, coordinates, includeCurrent: true });
    }
    async readCalculatedCells(): Promise<readonly import("../workbook/reference.js").WorkbookReferenceLocation[]> { return this.formulas.changedCells(); }
    async clearFilter(sheetId: string): Promise<void> { await this.mutate(() => this.setFilterState(sheetId, { autoFilter: null })); }
    async readFilterState(sheetId: string): Promise<WorkbookV3FilterRecord | undefined> { return this.filterState.record(sheetId); }
    private filterOperation(sheetId: string, state: WorkbookV3FilterState): OpEnvelope {
        const sheet = this.engine.sheet(sheetId), chunkId = sheet.tileIds[0];
        if (!chunkId)
            throw new Error("A worksheet filter requires a stored data tile.");
        return { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "map-set", nodeId: sheetId, key: "filter", value: { sheetId, state: state as unknown as KernelValue } } };
    }
    private async setFilterState(sheetId: string, state: WorkbookV3FilterState): Promise<void> { validateV3FilterState(state); const previous = this.filterState.record(sheetId)?.opId, before = this.filterState.effective(sheetId), op = this.filterOperation(sheetId, state); await this.acceptOperations([op]); this.undoSteps.push([{ sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, filterChange: { before, after: state }, stamp: op, ...(previous ? { beforeStamp: previous } : {}) }]); this.redoSteps.length = 0; }
    private validateFilterOperation(op: OpEnvelope): void {
        if (op.payload.kind !== "map-set")
            throw new Error("Invalid filter operation.");
        const value = op.payload.value as unknown as {
            sheetId: string;
            state: WorkbookV3FilterState;
        };
        if (!value || Object.keys(value).sort().join() !== "sheetId,state" || typeof value.sheetId !== "string" || op.chunkId !== this.engine.sheet(value.sheetId).tileIds[0])
            throw new Error("Invalid filter scope.");
        validateV3FilterState(value.state);
    }
    async sortRange(range: WorkbookV3Range, column: number, descending = false): Promise<void> { const owned = { ...range, from: { ...range.from }, to: { ...range.to } }; return this.mutate(() => this.sortRangeNow(owned, column, descending)); }
    private async sortRangeNow(range: WorkbookV3Range, column: number, descending = false): Promise<void> {
        this.engine.tileId(range.sheetId, range.from.row, range.from.column);
        this.engine.tileId(range.sheetId, range.to.row, range.to.column);
        if (range.from.row > range.to.row || range.from.column > range.to.column || column < range.from.column || column > range.to.column)
            throw new Error("Invalid sort range.");
        const sheet = this.engine.sheet(range.sheetId), metadata = sheet.metadata as unknown as {
            merges?: import("../contracts/workbook.js").WorkbookRange[];
        } | undefined, layout = resolveWorkbookSortLayout({ merges: metadata?.merges ?? [] }, { from: range.from, to: range.to }), count = range.to.row - range.from.row + 1;
        await this.ensureChunksLoaded(sheet.tileIds);
        let order = this.engine.sortRows(range.sheetId, column, range.from.row, count, descending, this.options.hostLocale ?? this.engine.shared.locale ?? "zh-CN");
        if (layout.rowsPerRecord > 1) {
            const starts = [...order].filter(row => (row - range.from.row) % layout.rowsPerRecord === 0);
            order = Uint32Array.from(starts.flatMap(row => Array.from({ length: layout.rowsPerRecord }, (_, i) => row + i)));
        }
        const edits: {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        }[] = [];
        for (let i = 0; i < order.length; i++)
            for (let col = range.from.column; col <= range.to.column; col++) {
                const from = order[i]!, to = range.from.row + i, cell = this.engine.getCell(range.sheetId, from, col), formula = cell.formula ? rewriteFormula(cell.formula, { sheet: sheet.name, row: from, column: col }, { sheet: sheet.name, row: to, column: col }, { kind: "sort", sheet: sheet.name, range }) : undefined;
                edits.push({ sheetId: range.sheetId, row: to, column: col, cell: { ...cell, ...formula ? { formula } : {} } });
            }
        await this.editCells(edits);
    }
    async cutRange(range: WorkbookV3Range, target: { sheetId: string; row: number; column: number }): Promise<void> { const owned = { ...range, from: { ...range.from }, to: { ...range.to } }, destination = { ...target }; return this.mutate(() => this.cutRangeNow(owned, destination)); }
    private async cutRangeNow(range: WorkbookV3Range, target: {
        sheetId: string;
        row: number;
        column: number;
    }): Promise<void> {
        const sourceSheet = this.engine.sheet(range.sheetId), targetSheet = this.engine.sheet(target.sheetId);
        this.engine.tileId(target.sheetId, target.row + range.to.row - range.from.row, target.column + range.to.column - range.from.column);
        await this.ensureChunksLoaded([...sourceSheet.tileIds, ...targetSheet.tileIds]);
        const edits = new Map<string, {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        }>(), put = (sheetId: string, row: number, column: number, cell: WorkbookV3Cell) => edits.set(`${sheetId}\0${row}\0${column}`, { sheetId, row, column, cell }), originals: {
            from: {
                row: number;
                column: number;
            };
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        }[] = [];
        for (let row = range.from.row; row <= range.to.row; row++)
            for (let column = range.from.column; column <= range.to.column; column++) {
                originals.push({ from: { row, column }, row: target.row + row - range.from.row, column: target.column + column - range.from.column, cell: await this.getCell(range.sheetId, row, column) });
                put(range.sheetId, row, column, { value: null });
            }
        const change = { kind: "move" as const, sheet: sourceSheet.name, range, target: { sheet: targetSheet.name, row: target.row, column: target.column } };
        for (const value of originals) {
            const formula = value.cell.formula ? rewriteFormula(value.cell.formula, { sheet: sourceSheet.name, ...value.from }, { sheet: targetSheet.name, row: value.row, column: value.column }, change) : undefined;
            put(target.sheetId, value.row, value.column, { ...value.cell, ...formula ? { formula } : {} });
        }
        for (const formula of this.formulas.formulaIndex()) {
            const inSource = formula.sheetId === range.sheetId && formula.row >= range.from.row && formula.row <= range.to.row && formula.column >= range.from.column && formula.column <= range.to.column, inTarget = formula.sheetId === target.sheetId && formula.row >= target.row && formula.row <= target.row + range.to.row - range.from.row && formula.column >= target.column && formula.column <= target.column + range.to.column - range.from.column;
            if (inSource || inTarget)
                continue;
            const sheet = this.engine.sheet(formula.sheetId), cell = await this.getCell(formula.sheetId, formula.row, formula.column), next = rewriteFormula(formula.expression, { sheet: sheet.name, row: formula.row, column: formula.column }, { sheet: sheet.name, row: formula.row, column: formula.column }, change);
            if (next !== formula.expression)
                put(formula.sheetId, formula.row, formula.column, { ...cell, formula: next });
        }
        await this.editCells([...edits.values()]);
    }
    private async editCells(edits: readonly { sheetId: string; row: number; column: number; cell: WorkbookV3Cell }[]): Promise<void> { await this.applyCellEdits(edits); }
    async undo(): Promise<void> { return this.mutate(() => this.undoNow()); }
    private async undoNow(): Promise<void> {
        const edits = this.undoSteps.pop();
        if (!edits)
            return;
        try { await this.compensateBatch([...edits].reverse(), false); } catch (error) { this.undoSteps.push(edits); throw error; }
        this.redoSteps.push(edits);
    }
    async redo(): Promise<void> { return this.mutate(() => this.redoNow()); }
    private async redoNow(): Promise<void> {
        const edits = this.redoSteps.pop();
        if (!edits)
            return;
        try { await this.compensateBatch(edits, true); } catch (error) { this.redoSteps.push(edits); throw error; }
        this.undoSteps.push(edits);
    }
    private async compensateBatch(edits: readonly Edit[], redo: boolean): Promise<void> {
        const prepared = edits.map(edit => ({ edit, op: this.compensation(edit, redo ? edit.after : edit.before) })).filter((entry): entry is { edit: Edit; op: OpEnvelope } => entry.op !== undefined);
        if (!prepared.length) return;
        await this.acceptOperations(prepared.map(entry => entry.op));
        for (const entry of prepared) { this.restoredIdentities.set(this.stampKey(entry.op.opId), redo ? entry.edit.originalStamp : entry.edit.beforeStamp); entry.edit.stamp = entry.op; }
    }
    private async compensate(edit: Edit, cell: WorkbookV3Cell): Promise<void> { const op = this.compensation(edit, cell); if (op) { await this.acceptOperations([op]); this.restoredIdentities.set(this.stampKey(op.opId), cell === edit.before ? edit.beforeStamp : edit.originalStamp); edit.stamp = op; } }
    private compensation(edit: Edit, cell: WorkbookV3Cell): OpEnvelope | undefined {
        if (!edit.originalStamp && edit.stamp) edit.originalStamp = edit.stamp.opId;
        if (edit.axisChange) {
            const size = edit.axisChange, current = this.axisSizes.get(this.axisKey(edit.sheetId, size.axis, size.index));
            if (edit.stamp && current && !this.matchesStamp(current.opId, edit.stamp.opId)) return;
            const op = this.axisOperation(edit.sheetId, size.axis, size.index, cell === edit.before ? size.before : size.after);
            return op;
        }
        if (edit.filterChange) {
            const record = this.filterState.record(edit.sheetId);
            if (edit.stamp && record?.opId && !this.matchesStamp(record.opId, edit.stamp.opId))
                return;
            const state = cell === edit.before ? edit.filterChange.before : edit.filterChange.after, op = this.filterOperation(edit.sheetId, state);
            return op;
        }
        const stamp = this.engine.tiles.get(this.engine.tileId(edit.sheetId, edit.row, edit.column))?.clocks.get(tileOffset(edit.row, edit.column));
        if (edit.stamp && stamp && !this.matchesStamp(stamp, edit.stamp.opId))
            return;
        const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId: this.engine.tileId(edit.sheetId, edit.row, edit.column), branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: `${edit.row}.${edit.column}`, key: "cell", value: { sheetId: edit.sheetId, row: edit.row, column: edit.column, cell: cell as unknown as KernelValue } } };
        return op;
    }
    suggestions(branchId?: BranchId): readonly OpEnvelope[] { return (branchId ? this.overlays.get(branchId) ?? [] : [...this.overlays.values()].flat()).map(ownOperation); }
    async acceptBranch(branchId: `sug:${string}`): Promise<void> { return this.mutate(() => this.acceptBranchNow(branchId)); }
    private async acceptBranchNow(branchId: `sug:${string}`): Promise<void> {
        for (const op of [...this.overlays.get(branchId) ?? []])
            await this.acceptHunkNow(branchId, `${op.opId.actor}:${op.opId.seq}`);
    }
    async rejectBranch(branchId: `sug:${string}`): Promise<void> { return this.mutate(() => this.rejectBranchNow(branchId)); }
    private async rejectBranchNow(branchId: `sug:${string}`): Promise<void> {
        for (const op of [...this.overlays.get(branchId) ?? []])
            await this.rejectHunkNow(branchId, `${op.opId.actor}:${op.opId.seq}`);
    }
    private reviewOperation(branchId: `sug:${string}`, hunkId: string, status: "accepted" | "rejected", chunkId: string): OpEnvelope { return { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId: "main", actorKind: "human", payload: { kind: "suggestion-status", branchId, hunkIds: [hunkId], status } }; }
    async acceptHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.mutate(() => this.acceptHunkNow(branchId, hunkId)); }
    private async acceptHunkNow(branchId: `sug:${string}`, hunkId: string): Promise<void> {
        const op = (this.overlays.get(branchId) ?? []).find(op => `${op.opId.actor}:${op.opId.seq}` === hunkId);
        if (!op || op.payload.kind !== "map-set")
            return;
        if (op.payload.key === "filter") {
            const value = op.payload.value as unknown as {
                sheetId: string;
                state: WorkbookV3FilterState;
            }, before = this.filterState.effective(value.sheetId), accepted: OpEnvelope = { ...op, opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, branchId: "main", actorKind: "human" };
            await this.acceptOperations([accepted, this.reviewOperation(branchId, hunkId, "accepted", op.chunkId)]);
            this.undoSteps.push([{ sheetId: value.sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, filterChange: { before, after: value.state }, stamp: accepted }]);
            this.redoSteps.length = 0;
            return;
        }
        const value = op.payload.value as unknown as {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        }, before = await this.getCell(value.sheetId, value.row, value.column), accepted: OpEnvelope = { ...op, opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, branchId: "main", actorKind: "human" };
        await this.acceptOperations([accepted, this.reviewOperation(branchId, hunkId, "accepted", op.chunkId)]);
        this.undoSteps.push([{ ...value, before, after: value.cell, stamp: accepted }]);
        this.redoSteps.length = 0;
    }
    async rejectHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.mutate(() => this.rejectHunkNow(branchId, hunkId)); }
    private async rejectHunkNow(branchId: `sug:${string}`, hunkId: string): Promise<void> {
        const op = (this.overlays.get(branchId) ?? []).find(op => `${op.opId.actor}:${op.opId.seq}` === hunkId);
        if (op)
            await this.acceptOperations([this.reviewOperation(branchId, hunkId, "rejected", op.chunkId)]);
    }
    async revertAgentRun(agentRunId: string): Promise<void> { return this.mutate(() => this.revertAgentRunNow(agentRunId)); }
    private async revertAgentRunNow(agentRunId: string): Promise<void> {
        for (const edit of [...this.agentEdits.get(agentRunId) ?? []].reverse()) {
            if (edit.filterChange) {
                await this.compensate(edit, edit.before);
                continue;
            }
            const tile = this.engine.tiles.get(this.engine.tileId(edit.sheetId, edit.row, edit.column)), stamp = tile?.clocks.get(tileOffset(edit.row, edit.column));
            if (stamp && edit.stamp && stamp.actor === edit.stamp.opId.actor && stamp.seq === edit.stamp.opId.seq)
                await this.compensate(edit, edit.before);
        }
        this.agentEdits.delete(agentRunId);
    }
    sendPresence(presence: Omit<ActorPresence, "actorId" | "actorKind">): void { this.options.transport?.sendPresence({ ...presence, actorId: this.options.actorId, actorKind: this.options.actorKind ?? "human" }); }
    onChange(listener: (ids: readonly string[]) => void): () => void { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; }
    onPresence(listener: (presence: ActorPresence) => void): () => void { this.presenceListeners.add(listener); return () => { this.presenceListeners.delete(listener); }; }
    async flush(): Promise<void> { return this.mutate(() => this.flushNow()); }
    private async flushNow(): Promise<void> {
        this.check();
        await this.syncQueue;
        for (const [id, ops] of this.pending) {
            if (!this.manifest.chunkIndex[id]) {
                this.manifest = { ...this.manifest, chunkIndex: { ...this.manifest.chunkIndex, [id]: { snapshotPath: `chunks/${id}.snap.bin` } } };
                await this.options.store.writeManifest(encodeChunkManifest(this.manifest));
                const first = ops.find(op => op.payload.kind === "map-set");
                if (!first || first.payload.kind !== "map-set")
                    throw new Error("New tile has no cell coordinates.");
                const location = first.payload.value as unknown as {
                    row: number;
                    column: number;
                };
                await this.options.store.commitChunkSnapshot(id, encodeWorkbookTile(createColumnarTile((location.row ?? 0) >>> 8, (location.column ?? 0) >>> 5)), 0);
                await this.options.store.writeChunkDelta(id, encodeOpLogFrame(ops));
            }
            else
                await this.options.store.writeChunkDelta(id, encodeOpLogFrame(ops));
            this.pending.delete(id);
        }
        const workbook = { ...this.engine.shared, axisSizes: [...this.axisSizes.values()], sheets: this.engine.shared.sheets.map(sheet => ({ ...sheet, tileIds: [...new Set([...sheet.tileIds, ...[...this.engine.tiles].filter(([id, tile]) => workbookTileId(sheet.sheetId, tile.tileRow, tile.tileCol) === id).map(([id]) => id)].filter(id => id.startsWith(sheet.sheetId + ".t")))] })), strings: this.engine.strings.snapshot(), styles: this.engine.styles.snapshot(), formulaIndex: this.formulas.formulaIndex(), filterOverrides: this.filterState.snapshot() };
        this.sharedStyles = workbook;
        this.tokens = { ...this.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: workbook as unknown as KernelValue } };
        await this.options.store.writeStyles(this.tokens, this.themeCss);
        this.manifest = { ...this.manifest, versionVector: this.history.vector(), allocationHighWater: { actors: { ...this.manifest.allocationHighWater?.actors, [this.options.actorId]: this.sequence }, clock: this.clock } };
        await this.options.store.writeManifest(encodeChunkManifest(this.manifest));
    }
    async dispose(): Promise<void> {
        if (this.disposed)
            return;
        this.disposed = true;
        for (const off of this.disconnectors)
            off();
        this.options.transport?.disconnect();
        this.restoredIdentities.clear();
        this.listeners.clear();
        this.presenceListeners.clear();
        this.formulas?.dispose();
        this.engine?.tiles.clear();
    }
    private check(): void {
        if (this.disposed)
            throw new Error("Workbook session disposed.");
    }
}
export function createWorkbookKernelSession(options: WorkbookKernelSessionOptions): WorkbookKernelSession { return options.clientOptions?.inlineFallback ? new WorkbookKernelSession(options) : createWorkbookWorkerSession(options, options.clientOptions ?? {}); }
export function readWorkbookV3Styles(tokens: ChunkStyleTokens): WorkbookV3SharedData {
    const extension = tokens.workbook;
    if (!extension || extension.format !== "doffi-workbook-chunks" || extension.version !== 1)
        throw new Error("Missing workbook v3 shared semantics.");
    const data = extension.data;
    if (!data || typeof data !== "object" || Array.isArray(data))
        throw new Error("Missing workbook styles.");
    const shared = data as unknown as WorkbookV3SharedData;
    if (!Array.isArray(shared.sheets) || !shared.sheets.length || !Array.isArray(shared.strings) || shared.strings[0] !== "" || !Array.isArray(shared.styles) || !["1900", "1904"].includes(shared.dateSystem))
        throw new Error("Invalid workbook styles.");
    for (const sheet of shared.sheets)
        if (!sheet || typeof sheet.sheetId !== "string" || !Array.isArray(sheet.tileIds) || !Number.isInteger(sheet.rowCount) || sheet.rowCount < 0 || sheet.rowCount > 1048576 || !Number.isInteger(sheet.columnCount) || sheet.columnCount < 0 || sheet.columnCount > 16384)
            throw new Error("Invalid workbook sheet.");
    return shared;
}
function ownOperation(op: OpEnvelope): OpEnvelope {
    const payload = op.payload.kind === "map-set" && ["filter", "axis"].includes(op.payload.key) ? { ...op.payload, value: JSON.parse(JSON.stringify(op.payload.value)) as KernelValue } : op.payload.kind === "map-set" ? (() => {
        const value = op.payload.value as unknown as {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookV3Cell;
        };
        return { ...op.payload, value: { sheetId: value.sheetId, row: value.row, column: value.column, cell: { ...value.cell } } as unknown as KernelValue };
    })() : op.payload.kind === "suggestion-status" ? { ...op.payload, hunkIds: [...op.payload.hunkIds], ...(op.payload.acceptedOps ? { acceptedOps: op.payload.acceptedOps.map(value => ({ ...value, opId: { ...value.opId } })) } : {}) } : op.payload;
    return { ...op, opId: { ...op.opId }, payload };
}
