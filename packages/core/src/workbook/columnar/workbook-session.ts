import { samePlainValue } from "../../internal/plain.js";
import { WorkbookReadConflict } from "./read-view.js";
import { transferDrawings, drawingSources, type DrawingTransfer } from "./drawing-transfer.js";
import { applyChartEdit, editWorkbookDrawing, drawingEditSchema, rewriteDrawingSeries, type WorkbookDrawingEdit } from "./drawings.js";
import { planTable, tableEditSchema, tableReferences, type WorkbookTableEdit } from "./tables.js";
import { editWorkbookLink, hyperlinkEditSchema, type WorkbookHyperlinkEdit } from "./hyperlinks.js";
import { clearContent, planContentTransfer, destinationArea, containsPoint, encloses, overlap } from "./range-content.js";
import type { WorkbookClearOptions, WorkbookGridPaste, WorkbookPasteOptions, WorkbookPasteTarget } from "./range-content.js";
import { ownWorkbookRecord, areaKey } from "./owned-record.js";
import { editName, type WorkbookNameEdit } from "./names.js";
import { changeRule, containsValidation, workbookRuleVersion } from "./rules.js";
import { admitWorkbookData } from "./admission.js";
import { changePrint } from "./print.js";
import { cloneWorkbookComments, editWorkbookComments, commentEditSchema, type WorkbookCommentEdit } from "./comments.js";
import { structureCommand, structureProposal, rebaseSuggestion, workbookAxisTransition } from "./structure-proposals.js";
import type { WorkbookStructureCommand, WorkbookStructureProposalOptions, WorkbookSuggestionAnchor, WorkbookProposalOrigin } from "./structure-proposals.js";
import { BitSet } from "./bitset.js";
import type { WorkbookScaleStatistics } from "../rule-reader.js";
import { rangeStatistics, rangeSize } from "./range-statistics.js";
import { effectiveTiles, findScanner, replacementGroups } from "./find-scope.js";
import { RangeTask, scanTiles, rowPermutation, checkRange, intersects } from "./range-task.js";
import type { SortColumn, TileScanner } from "./range-task.js";
import { prepareFill, scanMatches, sizeOf, encodeWords } from "./range-plan.js";
import type { RangePlan, WorkbookFindOptions, WorkbookFindPage, WorkbookFindQuery } from "./range-plan.js";
import { WorkbookRangeJournal, SortSources, bindTableFills, isRange, rangeWritesCell } from "./range-journal.js";
import type { Entry as RangeEntry } from "./range-journal.js";
import type { ColumnarTile } from "./types.js";
import { readTileCell, writeTileCell } from "./tile.js";
import { semanticSelection } from "../../kernel/semantic-slice.js";
import type { SemanticDefinitionKind, SemanticSliceQuery, SemanticSliceResult } from "../../kernel/types.js";
import type { WorkbookAutoFilter, WorkbookTable, WorkbookDefinedName, WorkbookSheet } from "../../contracts/workbook.js";
import { SourceStyleResolver } from "../../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../../document/validation.js";
import { StringInternPool, workbookStyleKey } from "./string-pool.js";
import { unpackWorkbookCellOperation, packWorkbookCellOperations } from "./cell-operations.js";
import { prepareWorkbookFill } from "./fill.js";
import type { WorkbookFillOptions } from "./fill.js";
import { prepareWorkbookSheetCopy } from "./sheet-copy.js";
import { normalizeWorkbookProperties, workbookStyleGroup, workbookStyleApply, workbookRawStyle, workbookStyleRecord, workbookCssDeclarations, adjustWorkbookDecimalCode, workbookDecorationProperties } from "./styles.js";
import type { WorkbookFormatOptions, WorkbookNamedCellStyleDefinition, WorkbookNamedCellStyleName } from "./styles.js";
import type { WorkbookCellStyles } from "../../contracts/workbook-cell-styles.js";
import { WorkbookCellStylesSchema } from "../../contracts/workbook-cell-styles.js";
import { compileNumberFormat } from "../number-format.js";
import { workbookBuiltinNumberFormat } from "../builtin-number-format.js";
import { resolveWorkbookDisplayLocale } from "../display-locale.js";
import { validateAxisShifts, validateWorkbookCatalog, workbookSheetMetadata, workbookShiftIndex, workbookShiftRange, workbookShiftMetadata } from "./structure.js";
import { shiftCatalog } from "./axis-shift.js";
import { advanceCatalog, packCatalog, unpackCatalog, catalogPart, catchUpBatches, composeCatalog, partStamp } from "./catalog-sync.js";
import type { CatalogVersion, CatalogChange, CatalogPart, WorkbookCatalog, WorkbookAxisEdit } from "./structure.js";
import { WorkbookSheetSchema } from "../../contracts/workbook.js";
import { checkWorkbookCoordinate } from "./types.js";
import { WorkbookVisualRuleEngine } from "./visual-rules.js";
import type { WorkbookVisualRuleReadResponse } from "./visual-rules.js";
import { createRuleBudget, DEFAULT_WORKBOOK_RULE_LIMITS, readWorkbookRules, type RuleBudget } from "../rule-reader.js";
import type { WorkbookRuleReadResponse } from "../rule-reader.js";
import { filterInputs, workbookExpressionDependencies } from "../expression-dependencies.js";
import { copyFormula } from "../formula-rewrite.js";
import { admitAutoFilter, encodeFilterRows, WorkbookFilterEngine, createWorkbookFilterState, validateWorkbookFilterState } from "./filter-state.js";
import type { WorkbookFilterState, WorkbookFilterRecord } from "./filter-state.js";
import { parseFormula } from "../formula.js";
import { rewriteFormula } from "../formula-rewrite.js";
import { resolveWorkbookSortLayout } from "../sort-layout.js";
import type { WorkbookAxisSize, WorkbookFilter, WorkbookSheetRange } from "./types.js";
import { createWorkbookWorkerSession } from "./worker.js";
import type { WorkbookWorkerClientOptions } from "./worker.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { SessionColumnarStore } from "./session-store.js";
import { WorkbookFormulaEngine } from "./formula-engine.js";
import { prepareWorkbookTileReplay, winsCell } from "./tile-replay.js";
import type { WorkbookCellOperationValue } from "./cell-operations.js";
import { encodeWorkbookTile } from "./codec.js";
import { OpEnvelopeSchema } from "../../chunk-package/schema.js";
import { invalid, validateKernelValue } from "../../chunk-package/kernel-value.js";
import { decodeChunkManifest, encodeChunkManifest, decodeOpLogFrame, encodeOpLogFrame } from "../../chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../chunk-package/sync-codec.js";
import { BoundedSyncHistory } from "../../chunk-package/sync-history.js";
import type { ChunkManifest, ChunkStyleTokens } from "../../chunk-package/schema.js";
import type { ActorPresence, BranchId, ItemId, KernelValue, OpEnvelope, SyncTransport } from "../../kernel/types.js";
import type { WorkbookCell, WorkbookSharedData, WorkbookPackageStore, WorkbookViewport, WorkbookViewportFrame, WorkbookSheetAxisMetrics, WorkbookAxisWindow, WorkbookAxisPosition } from "./types.js";
import { checkWorkbookCell, workbookTileId } from "./types.js";
import { tileOffset, createColumnarTile } from "./tile.js";
import { createWorkbookChartSource } from "../chart-source.js";
import type { WorkbookChartReadRequest, WorkbookChartReadResponse } from "../chart-source.js";
import { type WorkbookDisplayMetadata, projectWorkbookDisplayMetadata, shiftWorkbookDrawingAnchor, workbookDisplayAppearance, workbookDrawingAxis } from "./preview.js";
import type { WorkbookDrawingAnchor } from "../../contracts/workbook.js";
import { DocumentError } from "../../errors.js";
import type { KernelAbortSignal } from "../../worker/protocol.js";
import { WorkbookDependencyIndex } from "../dependency-index.js";
function axisShiftsChanged(a: readonly WorkbookAxisEdit[], b: readonly WorkbookAxisEdit[]): boolean {
    return a.length !== b.length || a.some(({ shift }, i) =>
        shift?.clock !== b[i]?.shift?.clock || shift?.opId.actor !== b[i]?.shift?.opId.actor || shift?.opId.seq !== b[i]?.shift?.opId.seq);
}
function changedHeader(sheet: WorkbookSharedData["sheets"][number], edit: WorkbookCellOperationValue): WorkbookTable | undefined {
    const tables = (sheet.metadata as unknown as WorkbookSheet | undefined)?.tables;
    if (!tables) return;
    const { row, column, cell } = edit;
    for (const table of tables) {
        const { from, to } = table.range;
        if (table.header && row === from.row && column >= from.column && column <= to.column &&
            (cell.formula || cell.error || cell.value !== table.columns[column - from.column]!.name)) return table;
    }
    return undefined;
}
function waitForPreviewRead<T>(work: Promise<T>, signal?: KernelAbortSignal): Promise<T> {
    if (!signal) return work;
    return new Promise((resolve, reject) => {
        const cancel = (): void => { signal.removeEventListener("abort", cancel); reject(new DocumentError("OperationCancelled", "Preview loading was cancelled.")); };
        signal.addEventListener("abort", cancel, { once: true });
        work.then(value => { signal.removeEventListener("abort", cancel); resolve(value); }, error => { signal.removeEventListener("abort", cancel); reject(error); });
        if (signal.aborted) cancel();
    });
}
const cellKey = (sheetId: string, row: number, column: number): string => `${sheetId}\0${row}\0${column}`;
const sameWorkbookCell = (a: WorkbookCell, b: WorkbookCell): boolean => a.value === b.value && a.formula === b.formula && a.styleId === b.styleId && a.error === b.error;
type StructuralScan = { readonly kind: "scope"; readonly range: WorkbookSheetRange } | { readonly kind: "formulas" } | { readonly kind: "sheet"; readonly sheetId: string };
interface StructuralStep {
    readonly plans?: readonly RangePlan[];
    readonly change: (catalog: WorkbookCatalog, inputs: Iterable<WorkbookCellOperationValue>) => WorkbookCatalog;
    readonly transform?: (cell: WorkbookCellOperationValue) => WorkbookCellOperationValue | undefined;
    readonly scan?: StructuralScan;
    readonly extraCells?: () => readonly WorkbookCellOperationValue[];
}
interface RangeFormulaRead {
    readonly revision: number;
    readonly visibility: number;
    readonly dependencies: readonly WorkbookSheetRange[];
    // Keep foreground changes only until the rewritten references are known.
    pendingWrites?: WorkbookSheetRange[];
    changed: boolean;
}
interface RangePublication {
    readonly journal: WorkbookRangeJournal;
    readonly ids: Set<string>;
    readonly replacements: Map<string, ColumnarTile>;
    readonly formulas: readonly import("./types.js").RangeFormulaUpdate[];
    readonly sourceClock: number;
}
interface HeaderClaim {
    sheetId: string; row: number; column: number; name: string; id: string;
    winner?: CatalogVersion; cell?: WorkbookCell;
}
interface Edit {
    readonly rangePlan?: { readonly range: WorkbookSheetRange; readonly target: number };
    rejected?: readonly OpEnvelope[];
    readonly sheetId: string;
    readonly row: number;
    readonly column: number;
    readonly before: WorkbookCell;
    readonly after: WorkbookCell;
    readonly catalogChange?: { readonly before: WorkbookCatalog; readonly after: WorkbookCatalog; readonly part?: CatalogPart; readonly axisOnly?: boolean };
    readonly filterChange?: {
        readonly before: WorkbookFilterState;
        readonly after: WorkbookFilterState;
    };
    readonly axisChange?: { readonly axis: "row" | "column"; readonly index: number; readonly before: number | null; readonly after: number };
    stamp?: OpEnvelope;
    physicalBefore?: Pick<WorkbookCellOperationValue, "cell" | "source">;
    beforeStamp?: ItemId;
    originalStamp?: CatalogVersion;
}
export function workbookSemanticDefinition(data: WorkbookSharedData, kind: SemanticDefinitionKind, id: string, sheetId?: string): KernelValue | undefined {
    const sheet = data.sheets.find(s => s.sheetId === sheetId)?.metadata as unknown as WorkbookSheet | undefined;
    let value: unknown;
    if (kind === "style" && /^(0|[1-9]\d*)$/.test(id)) value = data.styles[Number(id)];
    if (kind === "name") value = (data.definedNames as unknown as readonly WorkbookDefinedName[] | undefined)
        ?.find(name => name.nameId === id && (!sheetId || name.sheetId === sheetId));
    if (kind === "table") value = sheet?.tables?.find(table => table.tableId === id);
    if (kind === "rule") value = sheet?.conditionalRules?.find(rule => rule.ruleId === id) ?? sheet?.dataValidations?.find(rule => rule.ruleId === id) ?? data.visualRules?.find(rule=>rule.sheetId===sheetId && rule.ruleId===id);
    return value === undefined ? undefined : ownWorkbookRecord(value as KernelValue);
}
export interface WorkbookKernelSessionOptions {
    readonly actorId: string;
    readonly actorKind?: "human" | "agent" | "system";
    readonly store: WorkbookPackageStore;
    readonly transport?: SyncTransport;
    /** Receive the committed batch without encoding a transport frame. */
    readonly onLocalOperations?: (operations: readonly OpEnvelope[]) => void;
    readonly allowDirectCommit?: boolean;
    readonly hostLocale?: string;
    readonly clientOptions?: WorkbookWorkerClientOptions;
    /** Limit for clean, reloadable tiles. An explicit request can be larger. */
    readonly maxResidentTiles?: number;
}
// An output job owns its calculation context. Loading saved tiles, replaying
// the journal and projecting a viewport must never publish an incidental batch.
const deferCalculation = Symbol();
export function createWorkbookReadSession(store: WorkbookKernelSessionOptions["store"]): WorkbookKernelSession {
    const options = { store, actorId: "workbook-reader", clientOptions: { inlineFallback: true }, [deferCalculation]: true };
    return new WorkbookKernelSession(options);
}

/** Tile bases never become CRDT maps: only edited coordinates carry OpEnvelope/LWW stamps. */
export class WorkbookKernelSession {
    private viewRevision = 0;
    private visibilityRevision = 0;
    private chartPreview: WorkbookDisplayMetadata["workbook"] | undefined;
    private chartTiles: { chunks: ChunkManifest["chunkIndex"]; journal: WorkbookRangeJournal; generation: number; pending: number; index: WorkbookDependencyIndex } | undefined;
    get previewRevision(): number { return this.viewRevision; }
    private manifest!: ChunkManifest;
    private tokens!: ChunkStyleTokens;
    private themeCss = "";
    private sharedStyles!: WorkbookSharedData;
    private engine!: SessionColumnarStore;
    private formulas!: WorkbookFormulaEngine;
    private filterState!: WorkbookFilterEngine;
    private visualRules!: WorkbookVisualRuleEngine;
    private sequence = 0;
    // Allocations made while preparing a batch are tentative until apply().
    private publishedSequence = 0;
    private clock = 0;
    private disposed = false;
    private journal = new WorkbookRangeJournal((id, before) => this.readRangeBase(id, before));
    private readonly tasks = new Set<RangeTask>();
    private readonly formulaReads = new Map<RangeTask, RangeFormulaRead>();
    private readonly ruleStats = new Map<string, { revision: number; stats: WorkbookScaleStatistics }>();
    private readonly clean = new Set<string>();
    private writing = false;
    private projectingAxes = false;
    private readonly deferred: boolean;
    private readonly loads = new Map<string, Promise<void>>();
    private readonly pending = new Map<string, OpEnvelope[]>();
    // A range can evict a new physical cell before its first snapshot. Index
    // only main-branch cell writes, never a range owner or suggestion alone.
    private readonly pendingCellTiles = new Set<string>();
    private pendingTileGeneration = 0;
    private readonly history = new BoundedSyncHistory(op => op.actorKind === "system");
    private readonly undoSteps: Edit[][] = [];
    private readonly redoSteps: Edit[][] = [];
    private readonly reviewed = new Set<string>();
    private readonly origins = new Map<string, WorkbookProposalOrigin>();
    private currentOrigin: WorkbookProposalOrigin | undefined;
    private collecting: StructuralStep[] | undefined;
    private readonly overlays = new Map<string, Map<string, OpEnvelope>>();
    private readonly suggestionListeners = new Set<(op: OpEnvelope) => void>();
    onSuggestionDelta(listener: (op: OpEnvelope) => void): () => void {
        this.suggestionListeners.add(listener);
        return () => this.suggestionListeners.delete(listener);
    }
    private suggestionChanged(op: OpEnvelope): void {
        this.overlayVersion++;
        for (const listener of this.suggestionListeners) listener(op);
    }
    private overlayVersion = 0;
    private readonly axisSizes = new Map<string, WorkbookAxisSize>();
    private readonly agentEdits = new Map<string, Edit[]>();
    private retiredAgentStyles?: Set<string>;
    private readonly restoredIdentities = new Map<string, ItemId | undefined>();
    private readonly restoredCellIdentities = new Map<string, ItemId | undefined>();
    private stampKey(id: ItemId): string { return id.actor + ":" + id.seq; }
    // Tile replay requires a decision for this exact branch and tile.
    private suggestionKey(op: OpEnvelope, hunk = this.stampKey(op.opId)): string {
        const branch = op.payload.kind === "suggestion-status" ? op.payload.branchId : op.branchId;
        return branch + "\0" + op.chunkId + "\0" + hunk;
    }
    private canonicalStamp(id: ItemId | undefined): string { let key = id ? this.stampKey(id) : ""; const seen = new Set<string>(); while (this.restoredIdentities.has(key) && !seen.has(key)) { seen.add(key); const previous = this.restoredIdentities.get(key); key = previous ? this.stampKey(previous) : ""; } return key; }
    private matchesStamp(current: ItemId, expected: ItemId): boolean { return this.canonicalStamp(current) === this.canonicalStamp(expected); }
    private canonicalCellStamp(id: ItemId | undefined, at: { sheetId: string; row: number; column: number }): string { let current = id, key = current ? this.stampKey(current) : ""; const seen = new Set<string>(); while (current && !seen.has(key)) { seen.add(key); const local = key + "\0" + cellKey(at.sheetId, at.row, at.column); if (this.restoredCellIdentities.has(local)) current = this.restoredCellIdentities.get(local); else if (this.restoredIdentities.has(key)) current = this.restoredIdentities.get(key); else break; key = current ? this.stampKey(current) : ""; } return key; }
    private writeQueue: Promise<void> = Promise.resolve();
    private mutate<T>(work: () => Promise<T>): Promise<T> { const pending = this.writeQueue.then(async () => {
        this.check();
        this.writing = true;
        try { return await work(); }
        finally {
            this.writing = false;
            this.sequence = this.publishedSequence;
            this.trimClean();
        }
    }); this.writeQueue = pending.then(() => {}, () => {}); return pending; }
    private readonly listeners = new Set<(ids: readonly string[]) => void>();
    private readonly presenceListeners = new Set<(presence: ActorPresence) => void>();
    private readonly disconnectors: (() => void)[] = [];
    private syncQueue: Promise<void> = Promise.resolve();
    constructor(readonly options: WorkbookKernelSessionOptions) {
        this.deferred = deferCalculation in options;
        if (!options.actorId)
            throw new Error("Actor identity required.");
        if (options.maxResidentTiles !== undefined && (!Number.isSafeInteger(options.maxResidentTiles) || options.maxResidentTiles < 1))
            throw new Error("Invalid clean tile budget.");
    }
    get canUndo(): boolean { return this.undoSteps.length > 0; }
    get canRedo(): boolean { return this.redoSteps.length > 0; }
    get store(): ColumnarWorkbookStore { this.check(); return this.engine; }
    get loadedChunkIds(): readonly string[] { return [...this.engine.tiles.keys()]; }
    /** Lightweight Worker projection versions; no Tile or overlay copy. */
    get suggestionVersion(): number { return this.overlayVersion; }
    getStyles() { return { tokens: this.tokens, themeCss: this.themeCss, workbook: this.sharedStyles }; }
    getManifest(): ChunkManifest { return this.manifest; }
    private createStore(shared: WorkbookSharedData, previous?: ColumnarWorkbookStore): SessionColumnarStore {
        const session = this;
        return new SessionColumnarStore(shared, {
            get formulas() { return session.formulas; },
            get chunks() { return session.manifest.chunkIndex; },
            get journal() { return session.journal; },
            pendingCellTiles: this.pendingCellTiles,
            get pendingTileGeneration() { return session.pendingTileGeneration; },
        }, previous);
    }
    async open(firstViewport?: WorkbookViewport): Promise<void> {
        this.manifest = decodeChunkManifest(await this.options.store.readManifest());
        if (this.manifest.kind !== "workbook")
            throw new Error("Not a workbook chunk package.");
        const styles = await this.options.store.readStyles();
        this.tokens = styles.tokens;
        this.themeCss = styles.themeCss;
        const shared = readWorkbookStyles(this.tokens);
        const admittedSheets = admitWorkbookData(shared, this.manifest, this.themeCss);
        if (shared.retiredAgentStyles) this.retiredAgentStyles = new Set(shared.retiredAgentStyles);
        this.sharedStyles = shared; this.chartPreview = undefined; this.chartTiles = undefined;
        this.engine?.retire();
        this.engine = this.createStore(shared);
        for (const size of shared.axisSizes ?? []) this.axisSizes.set(this.axisKey(size.sheetId, size.axis, size.index), size);
        this.formulas = new WorkbookFormulaEngine(this.engine, this.options.hostLocale);
        this.formulas.restoreResults(shared.calculatedResults ?? []);
        this.filterState = new WorkbookFilterEngine(this.engine, this.formulas, areas => this.loadAreas(areas));
        this.visualRules = new WorkbookVisualRuleEngine(this.engine, this.formulas, areas => this.loadAreas(areas), (sheetId, coordinates, context) => this.projectRules(sheetId, coordinates, context));
        this.history.seed(this.manifest.versionVector);
        this.journal.bind(shared, Object.keys(this.manifest.versionVector).length <= 1);
        const fills: RangeEntry[] = [], catalogs: OpEnvelope[] = [];
        for (const id of shared.rangeChunks ?? []) {
            if (!this.manifest.chunkIndex[id]) throw new Error("Missing range journal.");
            const { opLog } = await this.options.store.readChunk(id);
            for (const op of opLog ? decodeOpLogFrame(opLog) : []) {
                if (op.payload.kind === "map-set" && op.payload.key === "catalog") catalogs.push(op);
                if (!isRange(op)) continue;
                if (op.chunkId !== id) throw new Error("Invalid range journal owner.");
                const entry = this.journal.prepare(this.engine, op, true);
                this.journal.append(entry);
                if (entry.data.kind === "fill") fills.push(entry);
                this.history.observe(op);
            }
        }
        bindTableFills(fills, catalogs);
        this.publishedSequence = this.sequence = this.manifest.allocationHighWater?.actors[this.options.actorId] ?? this.manifest.versionVector[this.options.actorId] ?? 0;
        this.clock = this.manifest.allocationHighWater?.clock ?? 0;
        if (shared.pendingStructure) {
            const { origins, records } = shared.pendingStructure;
            for (const record of records) {
                const origin = origins[record.origin];
                if (!origin || !this.manifest.chunkIndex[record.chunkId]) throw new Error("Missing workbook proposal origin.");
                this.origins.set(record.hunkId, origin);
            }
            for (const id of new Set(records.map(record => record.chunkId))) {
                const { opLog } = await this.options.store.readChunk(id);
                for (const op of opLog ? decodeOpLogFrame(opLog) : []) {
                    if (op.chunkId !== id) throw new Error("Invalid workbook proposal log.");
                    if (op.payload.kind === "suggestion-status" || this.origins.has(this.stampKey(op.opId))) {
                        if (op.payload.kind === "map-set" && op.payload.key === "structure") structureProposal(op);
                        this.apply(op);
                    }
                }
            }
        }
        // Admit only the header tiles, after journal replay. Group shared
        // tiles and bound both concurrent host reads and transient residency.
        const headers = new Map<string, { sheetId: string; table: WorkbookTable; start: number; end: number }[]>();
        for (const { sheetId, tables } of admittedSheets) for (const table of tables ?? []) if (table.header) {
            const { from, to } = table.range;
            for (let start = from.column; start <= to.column;) {
                const id = workbookTileId(sheetId, from.row >>> 8, start >>> 5);
                if (!this.hasTileSource(id)) throw new DocumentError("InvalidDocument", "Missing table header tile.");
                const spans = headers.get(id) ?? [], end = Math.min(to.column + 1, (start >>> 5) * 32 + 32);
                spans.push({ sheetId, table, start, end });
                headers.set(id, spans);
                start = end;
            }
        }
        const ids = [...headers.keys()];
        for (let i = 0; i < ids.length; i += 16) {
            const batch = ids.slice(i, i + 16);
            await this.ensureChunksLoaded(batch);
            for (const id of batch) for (const { sheetId, table, start, end } of headers.get(id)!) {
                const { row, column } = table.range.from;
                for (let c = start; c < end; c++) {
                    const cell = this.engine.getCell(sheetId, row, c);
                    if (cell.formula || cell.error || cell.value !== table.columns[c - column]!.name)
                        throw new DocumentError("InvalidDocument", "A table column name must match its constant text header cell.");
                }
            }
        }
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
    /** Inline streaming consumers can release their last batch immediately. */
    releaseCleanTiles(): void { this.check(); this.trimClean([], 0); }
    /** Inline XLSX export only needs the active projections, not every source tile. */
    changedRangeTileIds(): Iterable<string> { this.check(); return this.journal.tileIds(); }
    /** Tile-relative column-major offsets, including computed cache updates. */
    *changedTileCells(id: string): Iterable<number> {
        this.check();
        const tile = this.engine.tiles.get(id);
        if (!tile) throw new Error("Load the tile before reading changes.");
        yield* tile.clocks.keys();
        for (const at of this.journal.changed(id, tile))
            if (!tile.clocks.has(at) && !this.formulas.tileChanges(id)?.has(at)) yield at;
        for (const at of this.formulas.tileChanges(id) ?? []) if (!tile.clocks.has(at)) yield at;
    }
    private trimClean(keep: readonly string[] = [], limit = this.options.maxResidentTiles ?? 64): void {
        // Nested dependency loads and the commit path must see a stable set
        // through formula evaluation. The outer caller trims after completion.
        if (this.writing || this.loads.size || this.clean.size <= limit) return;
        const retained = new Set(keep);
        for (const id of this.clean) {
            if (this.clean.size <= limit) break;
            if (retained.has(id)) continue;
            this.clean.delete(id);
            const tile = this.engine.tiles.get(id);
            if (!tile || tile.clocks.size || this.pending.has(id) || this.formulas.tileChanges(id)?.size) continue;
            this.engine.tiles.delete(id);
            this.engine.evictionVersion++;
        }
    }
    private needsProjection(id: string): boolean {
        return this.journal.has(id) || this.pendingCellTiles.has(id);
    }
    private hasTileSource(id: string): boolean {
        return !!this.manifest.chunkIndex[id] || this.needsProjection(id);
    }
    async ensureChunksLoaded(ids: readonly string[]): Promise<void> {
        this.check();
        for (let start = 0; start < ids.length; start += 16) {
            const batch = ids.slice(start, start + 16);
            const projected = batch.filter(id => this.needsProjection(id) && !this.engine.tiles.has(id) && !this.loads.has(id));
            if (projected.length) {
                const load = this.loadProjections(projected);
                for (const id of projected) this.loads.set(id, load);
            }
            await Promise.all(batch.map(async (id) => {
                if (this.engine.tiles.has(id)) {
                    if (this.clean.delete(id)) this.clean.add(id);
                    return;
                }
                let load = this.loads.get(id);
                if (!load) {
                    load = this.loadChunk(id);
                    this.loads.set(id, load);
                }
                try {
                    await load;
                }
                finally {
                    if (this.loads.get(id) === load) this.loads.delete(id);
                }
            }));
        }
        this.trimClean(ids);
    }
    /** Reconstruct a sort source at its logical time, without replaying
     * application events, histories or overlay side effects. */
    private async readRangeBase(id: string, before?: CatalogVersion, extra: readonly OpEnvelope[] = [], strings = this.engine.strings): Promise<ColumnarTile> {
        const owner = /[.]t([0-9]+)[.]([0-9]+)$/.exec(id);
        if (!owner) throw new Error("Invalid range tile identity.");
        const indexed = !!this.manifest.chunkIndex[id], source = indexed ? await this.options.store.readChunk(id) : undefined;
        this.check();
        if (indexed && !source?.snapshot) throw new Error("Missing range tile snapshot.");
        const pools = { strings: strings.size, styles: this.engine.styles.size, hasCatalog: !!this.sharedStyles.catalogStamp };
        const pending = this.pending.get(id) ?? [];
        const replay = source?.snapshot && prepareWorkbookTileReplay(source.snapshot, id,
            source.opLog ? [...decodeOpLogFrame(source.opLog), ...pending] : pending, pools);
        const tile = replay?.tile ?? createColumnarTile(Number(owner[1]), Number(owner[2]));
        const cells = replay?.cells ?? new Map<OpEnvelope, readonly WorkbookCellOperationValue[]>();
        // Pending writes and the current frame have already passed preflight
        // against their own style catalogs, which can extend the stored pool.
        if (!replay) for (const op of pending) cells.set(op, unpackWorkbookCellOperation(op));
        for (const op of extra) if (op.chunkId === id) cells.set(op, unpackWorkbookCellOperation(op));
        if (tile.tileRow !== Number(owner[1]) || tile.tileCol !== Number(owner[2])) throw new Error("Range source identity mismatch.");
        for (const [op, writes] of cells) {
            if (op.branchId !== "main" || before && !winsCell(before, { ...op.opId, clock: op.clock })) continue;
            for (const { row, column, cell, source } of writes) {
                const at = tileOffset(row, column), old = tile.clocks.get(at);
                if (old && !winsCell(op, old)) continue;
                writeTileCell(tile, at, cell, strings);
                tile.clocks.set(at, { ...op.opId, clock: op.clock, ...(source !== undefined ? { source } : {}) });
            }
        }
        return tile;
    }
    private async loadProjections(ids: readonly string[]): Promise<void> {
        const journal = this.journal;
        const tiles = await Promise.all(ids.map(async id => {
            const tile = await this.readRangeBase(id);
            await journal.project(this.engine, id, tile);
            return { id, tile };
        }));
        this.check();
        if (journal !== this.journal) return this.loadProjections(ids);
        // Register the entire batch before querying dependencies. Rebuilding
        // the two indexes after each individual tile is quadratic on a scan.
        const locations = [];
        for (const { id, tile } of tiles) {
            const sheetId = id.slice(0, id.lastIndexOf(".t"));
            this.engine.tiles.set(id, tile);
            if (!tile.clocks.size) this.clean.add(id);
            this.formulas.registerTile(sheetId, id);
            this.filterState.updateTile(sheetId, tile.tileRow);
            for (const at of tile.cachedValues?.keys() ?? [])
                locations.push({ sheetId, row: tile.tileRow * 256 + at % 256, column: tile.tileCol * 32 + (at >>> 8) });
        }
        if (!this.deferred && locations.length && !this.projectingAxes) {
            await this.loadAreas(this.formulas.requiredAreas(locations));
            this.formulas.recalculate(locations);
        }
    }
    /** Raw snapshot bytes go straight to the tile decoder exactly once. */
    private async loadChunk(id: string): Promise<void> {
        if (this.needsProjection(id)) return this.loadProjections([id]);
        if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, id))
            throw new Error("Unindexed tile.");
        const source = await this.options.store.readChunk(id);
        this.check();
        if (this.needsProjection(id)) return this.loadProjections([id]);
        if (!source.snapshot)
            throw new Error("Missing tile snapshot.");
        const styleCount = this.engine.styles.size, operations = source.opLog ? decodeOpLogFrame(source.opLog) : [];
        const { tile, cells, retired } = prepareWorkbookTileReplay(source.snapshot, id, operations, {
            strings: this.engine.strings.size, styles: styleCount, hasCatalog: !!this.sharedStyles.catalogStamp,
        });
        const sheet = this.sharedStyles.sheets.find(sheet => sheet.tileIds.includes(id));
        if (!sheet || workbookTileId(sheet.sheetId, tile.tileRow, tile.tileCol) !== id)
            throw new Error("Tile identity mismatch.");
        for (const op of operations) {
            if (cells.has(op) || op.payload.kind === "suggestion-status" || isRange(op)) continue;
            if (op.payload.kind !== "map-set") throw new Error("Invalid persisted workbook operation.");
            if (op.payload.key === "structure") structureProposal(op);
            else if (op.payload.key === "catalog") this.validateCatalogOperation(op);
            else if (op.payload.key === "axis") this.validateAxisOperation(op);
            else if (op.payload.key === "filter") this.validateFilterOperation(op);
            else throw new Error("Invalid persisted workbook operation.");
        }
        for (const stamp of tile.clocks.values()) {
            this.clock = Math.max(this.clock, stamp.clock);
            if (stamp.actor === this.options.actorId) {
                this.publishedSequence = Math.max(this.publishedSequence, stamp.seq);
                this.sequence = Math.max(this.sequence, this.publishedSequence);
            }
        }
        this.engine.tiles.set(id, tile);
        if (!tile.clocks.size && !operations.length) this.clean.add(id);
        // A saved batch describes the final expressions, after the delta log.
        // Registering the historical base first would invalidate that evidence.
        if (!this.deferred) this.formulas.registerTile(sheet.sheetId, id);
        const changed = new Map<string, {
            sheetId: string;
            row: number;
            column: number;
            cell: WorkbookCell;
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
                cell: WorkbookCell;
            } : undefined, before = value ? this.engine.getCell(value.sheetId, value.row, value.column) : undefined;
            if (isRange(op)) continue;
            this.apply(op, cells.get(op), retired ? styleCount : undefined);
            if (!value) for (const cell of cells.get(op) ?? []) changed.set(`${cell.row}.${cell.column}`, cell);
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
        if (this.deferred) this.formulas.registerTile(sheet.sheetId, id);
        this.filterState.updateTile(sheet.sheetId, tile.tileRow);
        if (!this.deferred && changed.size) {
            await this.loadAreas(this.formulas.candidateAreas([...changed.values()]));
            this.formulas.recalculate([...changed.values()].map(value => ({ sheetId: value.sheetId, row: value.row, column: value.column })));
        }
    }
    private viewportIds(query: WorkbookViewport): string[] {
        const ids: string[] = [];
        for (let r = query.row >>> 8; r <= (query.row + Math.max(0, query.rows - 1)) >>> 8; r++)
            for (let c = query.column >>> 5; c <= (query.column + Math.max(0, query.columns - 1)) >>> 5; c++) {
                const id = workbookTileId(query.sheetId, r, c);
                if (this.hasTileSource(id))
                    ids.push(id);
            }
        return ids;
    }
    async ensureViewport(query: WorkbookViewport): Promise<void> {
        await this.ensureChunksLoaded(this.viewportIds(query));
    }
    /** Host-measured local font axes; no source mutation, revision or undo entry. */
    async setLayoutMetrics(maximumDigitWidthPx: number, minimumRowHeightPx = 0, useNormalRowHeight = false): Promise<void> {
        this.check();
        if (typeof useNormalRowHeight !== "boolean" || !Number.isFinite(maximumDigitWidthPx) || maximumDigitWidthPx <= 0 || maximumDigitWidthPx > 100 || !Number.isFinite(minimumRowHeightPx) || minimumRowHeightPx < 0 || minimumRowHeightPx > 546) throw new DocumentError("InvalidOperation", "Invalid workbook font metrics.");
        if (this.engine.maximumDigitWidthPx === maximumDigitWidthPx && this.engine.minimumRowHeightPx === minimumRowHeightPx && this.engine.useNormalRowHeight === useNormalRowHeight) return;
        this.engine.setLayoutMetrics(maximumDigitWidthPx, minimumRowHeightPx, useNormalRowHeight);
    }
    async querySheetAxisMetrics(sheetId: string): Promise<WorkbookSheetAxisMetrics> { this.check(); return this.engine.querySheetAxisMetrics(sheetId); }
    async queryAxisPosition(sheetId: string, row: number, column: number): Promise<WorkbookAxisPosition> { this.check(); return this.engine.queryAxisPosition(sheetId, row, column); }
    async queryDrawingPositions(sheetId: string, coordinates: readonly { row: number; column: number }[]): Promise<readonly WorkbookAxisPosition[]> { this.check(); return this.engine.queryDrawingPositions(sheetId, coordinates); }
    async readPreviewAsset(path: string, maxBytes: number, signal?: KernelAbortSignal): Promise<Uint8Array> {
        this.check(); const asset = this.sharedStyles.assets?.[path];
        if (!asset || !Number.isSafeInteger(maxBytes) || maxBytes < 1 || asset.byteLength > maxBytes) throw new Error("Preview asset is undeclared or exceeds its byte budget.");
        const bytes = await waitForPreviewRead(this.options.store.readRange(asset.sha256, 0, asset.byteLength), signal);
        this.check(); if (bytes.length !== asset.byteLength) throw new Error("Incomplete preview asset."); return bytes;
    }
    async readChartData(request: WorkbookChartReadRequest, signal?: KernelAbortSignal): Promise<WorkbookChartReadResponse> {
        this.check(); const revision = this.viewRevision, engine = this.engine;
        const guard = (): void => {
            this.check();
            if (signal?.aborted) throw new DocumentError("OperationCancelled", "Chart read was cancelled.");
            if (revision !== this.viewRevision || engine !== this.engine) throw new DocumentError("RevisionConflict", "Chart source changed during its read.");
        };
        guard();
        // Cell values come from the current read view. Only catalog, axis and
        // filter writes change the projected definitions used by chart reads.
        const workbook = this.chartPreview ??= projectWorkbookDisplayMetadata({
            ...this.sharedStyles, axisSizes: [...this.axisSizes.values()], filterOverrides: this.filterState.snapshot(),
        }, this.manifest.documentId, revision, this.themeCss).workbook;
        const capture = () => Object.freeze({ ...this.formulas.capture(), workbook, documentId: this.manifest.documentId, revision });
        const source = createWorkbookChartSource(capture(), undefined, undefined, async sheetId => ({ has: (row: number) => { const state = engine.filteredRows.get(sheetId); return !!state && row < state.length && state.get(row); } }), async (areas, budget) => {
            const points = this.formulas.formulaLocations(areas);
            const required = [...areas, ...this.formulas.requiredAreas(points, "upstream")], tiles = new Set<string>();
            // A sparse whole-column dependency costs its indexed tiles, not a
            // million implicit blanks. Scalar evaluation separately counts reads.
            if (this.chartTiles?.chunks !== this.manifest.chunkIndex || this.chartTiles.journal !== this.journal ||
                this.chartTiles.generation !== this.journal.generation || this.chartTiles.pending !== this.pendingTileGeneration) {
                const ids = new Set([...Object.keys(this.manifest.chunkIndex), ...this.journal.tileIds(), ...this.pendingCellTiles]);
                const entries = [...ids].flatMap(id => {
                    const match = /^(.*)\.t(\d+)\.(\d+)$/.exec(id); if (!match) return [];
                    const row = Number(match[2]) * 256, column = Number(match[3]) * 32;
                    return [{ owner: id, area: { sheetId: match[1]!, from: { row, column }, to: { row: row + 255, column: column + 31 } } }];
                });
                this.chartTiles = { chunks: this.manifest.chunkIndex, journal: this.journal, generation: this.journal.generation, pending: this.pendingTileGeneration, index: new WorkbookDependencyIndex(entries, guard) };
            }
            for (const area of required) for (const id of this.chartTiles.index.query(area, guard)) { tiles.add(id); if (tiles.size > budget.maxDependencyTiles!) throw new DocumentError("ResourceLimitExceeded", "Chart dependencies exceed their tile budget."); }
            guard();
            await waitForPreviewRead(this.ensureChunksLoaded([...tiles]), signal);
            guard();
            return capture();
        });
        const result = await source.read(request, signal ?? { aborted: false }); guard(); return result;
    }
    async resolveAxisWindow(sheetId: string, scrollTopPx: number, scrollLeftPx: number, viewportWidthPx: number, viewportHeightPx: number): Promise<WorkbookAxisWindow> { this.check(); return this.engine.resolveAxisWindow(sheetId, scrollTopPx, scrollLeftPx, viewportWidthPx, viewportHeightPx); }
    async projectViewport(query: WorkbookViewport, signal?: KernelAbortSignal): Promise<WorkbookViewportFrame> {
        if (signal?.aborted) throw new DocumentError("OperationCancelled", "Viewport superseded.");
        const ids = this.viewportIds(query), revision = this.viewRevision, journal = this.journal;
        const partial = new Map<string, ColumnarTile>();
        const cold = query.rows < 256 ? ids.filter(id => journal.has(id) && !this.engine.tiles.has(id) && !this.loads.has(id)) : [];
        if (cold.length && !this.filterState.record(query.sheetId)) {
            for (const id of cold) {
                const tile = await this.readRangeBase(id);
                await journal.project(this.engine, id, tile, undefined, query);
                // Formula registration and recalculation need a complete tile.
                if (!tile.formulaAstIds) partial.set(id, tile);
            }
        }
        await this.ensureChunksLoaded(ids.filter(id => !partial.has(id)));
        if (revision !== this.viewRevision || journal !== this.journal) {
            partial.clear();
            await this.ensureViewport(query);
        }
        if (signal?.aborted) throw new DocumentError("OperationCancelled", "Viewport superseded.");
        // Collect only visible cache misses during the ordinary frame pass.
        // A preview must never publish a calculation or dirty an imported tile.
        const project = (resolve: Parameters<ColumnarWorkbookStore["projectViewport"]>[1]) => {
            // No await while private partial tiles are installed.
            for (const [id, tile] of partial) if (!this.engine.tiles.has(id)) this.engine.tiles.set(id, tile);
            try { return this.engine.projectViewport(query, resolve); }
            finally {
                for (const [id, tile] of partial) if (this.engine.tiles.get(id) === tile) this.engine.tiles.delete(id);
            }
        };
        const missing: import("../reference.js").WorkbookReferenceLocation[] = [];
        const frame = project((row, column) => {
            missing.push({ sheetId: query.sheetId, row, column });
            return undefined;
        });
        if (this.deferred || !missing.length) return frame;
        const engine = this.engine, version = this.viewRevision;
        const task = new RangeTask([], signal, () => {
            this.check();
            if (version !== this.viewRevision || engine !== this.engine)
                throw new DocumentError("RevisionConflict", "Workbook changed during formula preview.");
        });
        const updates = await this.formulas.prepareRecalculation(missing, task, areas => this.loadAreas(areas));
        task.guard();
        const values = new Map(updates.map(({ at, result }) => [at.row * 16384 + at.column, result]));
        return project((row, column) => values.get(row * 16384 + column));
    }
    /** Read columnar bases and formula results, including cells without an LWW edit. */
    async querySemanticSlice(query: Extract<SemanticSliceQuery, { targets: unknown }>): Promise<SemanticSliceResult> {
        this.check();
        const { targets, branchId } = semanticSelection.parse(query);
        if (branchId && branchId !== "main") throw new DocumentError("UnsupportedFeature", "Workbook semantic windows read the committed sheet.");
        const result = new Map<string, Record<string, Record<string, KernelValue>>>();
        const group = (id: string): Record<string, Record<string, KernelValue>> => {
            let props = result.get(id);
            if (!props) { props = Object.create(null) as Record<string, Record<string, KernelValue>>; result.set(id, props); }
            return props;
        };
        let budget = 25000;
        for (const t of targets) {
            if (t.kind === "object") {
                const shared = this.engine.shared;
                const native = shared.nativeMetadata as unknown as import("../../contracts/workbook.js").WorkbookMetadata;
                const sources = drawingSources(native, shared.sheets);
                const object = sources.objects.find(o => o.nodeId === t.nodeId);
                if (!object) throw new DocumentError("InvalidOperation", "Unknown drawing object.");
                const sheet = this.engine.sheet(object.sheetId);
                const change = sheet.drawingChanges?.find(d => d.nodeId === object.nodeId);
                let anchor = change?.anchor ?? object.anchor;
                for (const edit of shared.axisEdits?.slice(change?.anchor ? change.axis : 0) ?? [])
                    if (edit.sheetId === object.sheetId) anchor = shiftWorkbookDrawingAnchor(anchor, edit, "object:" + object.nodeId);
                const at = anchor.kind === "absolute" ? { row: 0, column: 0 } : anchor.from;
                if (t.chunkId !== workbookTileId(object.sheetId, at.row >>> 8, at.column >>> 5))
                    throw new DocumentError("InvalidOperation", "Drawing target does not match the anchor tile.");
                const record: Record<string, KernelValue> = {
                    object: ownWorkbookRecord({ ...object, anchor } as unknown as KernelValue),
                    changes: change ? ownWorkbookRecord(change as unknown as KernelValue) : null,
                };
                const chart = sources.charts.find(c => c.nodeId === object.nodeId);
                if (chart) {
                    const model = change?.chart ? applyChartEdit(chart, change.chart) : chart;
                    const vector = (v: import("../../contracts/workbook.js").WorkbookChartVector) => "expression" in v ?
                        { expression: v.expression, valueType: v.valueType } : { kind: "literal", count: v.count, valueType: v.valueType };
                    if ((budget -= model.series.length) < 0) throw new DocumentError("ResourceLimitExceeded", "Too many chart series.");
                    record.chart = ownWorkbookRecord({ chartId: model.chartId, kind: model.kind, title: model.title ?? "",
                        ...(model.categories ? { categories: vector(model.categories) } : {}),
                        series: model.series.map(s => ({ seriesId: s.seriesId, values: vector(s.values) })),
                    } as unknown as KernelValue);
                }
                group(t.chunkId)[t.nodeId] = record;
                continue;
            }
            if (t.kind === "definition") {
                const value = workbookSemanticDefinition(this.sharedStyles, t.definition, t.id, t.sheetId);
                if (value === undefined) throw new DocumentError("InvalidOperation", "Unknown workbook definition.");
                (group(t.chunkId)[t.id] ??= Object.create(null))[t.definition] = value;
                continue;
            }
            if (t.kind !== "cells" || workbookTileId(t.sheetId, t.row >>> 8, t.column >>> 5) !== t.chunkId)
                throw new DocumentError("InvalidOperation", "A cell region must start in its owning tile.");
            if ((budget -= t.rows * t.columns) < 0 || t.row + t.rows > 1048576 || t.column + t.columns > 16384)
                throw new DocumentError("ResourceLimitExceeded", "Cell region exceeds the semantic read budget.");
            this.engine.sheet(t.sheetId);
            await this.ensureViewport(t);
            for (let r = t.row; r < t.row + t.rows; r++) for (let col = t.column; col < t.column + t.columns; col++) {
                const cell = this.engine.getCell(t.sheetId, r, col);
                group(workbookTileId(t.sheetId, r >>> 8, col >>> 5))[r + "." + col] = {
                    cell: { sheetId: t.sheetId, row: r, column: col, cell: cell as unknown as KernelValue },
                };
            }
        }
        return { chunks: Array.from(result, ([chunkId, properties]) => ({ chunkId, properties, nodes: [], marks: [], text: "", runs: [], suggestions: [] })) };
    }
    async getCell(sheetId: string, row: number, column: number): Promise<WorkbookCell> {
        const id = this.engine.tileId(sheetId, row, column);
        if (this.hasTileSource(id))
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
            if (this.hasTileSource(id)) await this.ensureChunksLoaded([id]);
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
    async setCell(sheetId: string, row: number, column: number, cell: WorkbookCell, options: {
        readonly branchId?: BranchId;
        readonly agentRunId?: string;
        readonly validated?: { readonly id:string; readonly version:string; readonly cell:string };
    } = {}): Promise<readonly string[]> {
        if (options.validated) {
            const expected = { ...options.validated };
            const entry = { sheetId, row, column, cell: { ...cell } };
            const scope = { ...options };
            return this.mutate(async () => {
                await this.getCell(sheetId, row, column);
                const sheet = this.engine.sheet(sheetId);
                const rule = containsValidation(sheet, row, column);
                if (rule?.ruleId !== expected.id || workbookRuleVersion(sheet, rule.ruleId) !== expected.version ||
                    this.validationCellStamp(sheetId, row, column) !== expected.cell)
                    throw new DocumentError("RevisionConflict", "验证期间目标单元格或规则已被修改。");
                return this.applyCellEdits([entry], scope);
            });
        }
        return this.setCells([{ sheetId, row, column, cell }], options);
    }
    async setCells(edits: readonly { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookCell }[], options: { readonly branchId?: BranchId; readonly agentRunId?: string } = {}): Promise<readonly string[]> {
        if (!Array.isArray(edits) || edits.length > 100000) throw new Error("Cell batch exceeds its budget.");
        const owned = edits.map(edit => ({ ...edit, cell: { ...edit.cell } })), scope = { ...options };
        return this.mutate(() => this.applyCellEdits(owned, scope));
    }
    private async applyCellEdits(edits: readonly { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookCell }[], options: { readonly branchId?: BranchId; readonly agentRunId?: string } = {}, maxCells = 100000): Promise<readonly string[]> {
        this.check();
        if (!Array.isArray(edits) || edits.length > maxCells) throw new Error("Cell batch exceeds its budget.");
        const branchId = options.branchId ?? (this.options.actorKind === "agent" ? `sug:${options.agentRunId ?? this.options.actorId}` : "main");
        if (branchId === "main" && this.options.actorKind === "agent" && (!this.options.allowDirectCommit || !options.agentRunId)) throw new Error("Agent direct commit requires host authorization and run identity.");
        const unique = new Map<string, typeof edits[number]>();
        for (const edit of edits) {
            checkWorkbookCell(edit.cell); this.engine.styles.get(edit.cell.styleId ?? 0);
            this.engine.tileId(edit.sheetId, edit.row, edit.column);
            if (edit.cell.formula) parseFormula(edit.cell.formula, { row: edit.row, column: edit.column });
            unique.set(cellKey(edit.sheetId, edit.row, edit.column), edit);
        }
        const prepared = [];
        let rename: { sheetId: string; table: WorkbookTable; columns: { index: number; name: string }[] } | undefined;
        let owner: WorkbookSharedData["sheets"][number] | undefined;
        for (const edit of unique.values()) {
            if (!owner || owner.sheetId !== edit.sheetId) owner = this.engine.sheet(edit.sheetId);
            const table = changedHeader(owner, edit);
            if (table) {
                const { value, formula, error } = edit.cell;
                if (branchId !== "main" || this.options.actorKind === "agent" || formula || error ||
                    typeof value !== "string" || !value.trim() || rename && rename.table !== table)
                    throw new DocumentError("InvalidOperation", "Table headers require constant text and a single table edit.");
                rename ??= { sheetId: edit.sheetId, table, columns: [] };
                rename.columns.push({ index: edit.column - table.range.from.column, name: value });
            }
            prepared.push({ ...edit, before: await this.getCell(edit.sheetId, edit.row, edit.column) });
        }
        if (rename) {
            const { sheetId, table, columns } = rename;
            // A table plan keys supplied writes within a sheet and generates
            // its own totals. Reject competing writes before creating any ops.
            for (const edit of prepared) if (edit.sheetId !== sheetId || table.totals && edit.row === table.range.to.row &&
                edit.column >= table.range.from.column && edit.column <= table.range.to.column)
                throw new DocumentError("InvalidOperation", "Edit table headers separately from other sheets or totals.");
            await this.editTableNow(sheetId, { kind: "update", tableId: table.tableId, columns }, [...unique.values()]);
            return [...new Set(prepared.map(edit => this.engine.tileId(sheetId, edit.row, edit.column)))];
        }
        if (branchId === "main" && this.options.actorKind !== "agent" && prepared.length === 1) {
            const { before, ...entry } = prepared[0]!;
            const { sheetId, row, column, cell } = entry;
            const source = this.engine.sheet(sheetId).metadata as unknown as import("../../contracts/workbook.js").WorkbookSheet | undefined;
            if (cell.value !== null || cell.formula) for (const table of source?.tables ?? []) {
                const { from, to } = table.range;
                const extendRows = !table.totals && row === to.row + 1 && column >= from.column && column <= to.column;
                const extendColumns = table.header && row === from.row && column === to.column + 1 && typeof cell.value === "string" && !cell.formula && !cell.error;
                if (!extendRows && !extendColumns) continue;
                const range = { from, to: { row: Math.max(to.row, row), column: Math.max(to.column, column) } };
                if (source?.tables?.some(other => other !== table && overlap(range, other.range)) || source?.merges.some(merge => overlap(range, merge))) continue;
                await this.editTableNow(sheetId, { kind: "update", tableId: table.tableId, range }, [entry]);
                return [this.engine.tileId(sheetId, row, column)];
            }
        }
        const steps: Edit[] = [], ops: OpEnvelope[] = [];
        for (const edit of prepared) {
            const id = this.engine.tileId(edit.sheetId, edit.row, edit.column), op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId: id, branchId, actorKind: this.options.actorKind ?? "human", ...(options.agentRunId ? { agentRunId: options.agentRunId } : {}), payload: { kind: "map-set", nodeId: `${edit.row}.${edit.column}`, key: "cell", value: { sheetId: edit.sheetId, row: edit.row, column: edit.column, cell: edit.cell as unknown as KernelValue } } };
            const previous = this.engine.tiles.get(id)?.clocks.get(tileOffset(edit.row, edit.column));
            steps.push({ ...edit, after: edit.cell, stamp: op, ...(previous ? { beforeStamp: { actor: previous.actor, seq: previous.seq } } : {}) }); ops.push(op);
        }
        const packed = packWorkbookCellOperations(ops); for (const step of steps) if (step.stamp) step.stamp = packed.replacement.get(step.stamp) ?? step.stamp;
        await this.acceptOperations(packed.operations);
        if (steps.length && branchId === "main") { this.undoSteps.push(steps); this.redoSteps.length = 0; }
        return [...new Set(ops.map(op => op.chunkId))];
    }
    private appearanceSerial = 0;
    private appearanceId(prefix: string): string { return prefix + "-" + Array.from(this.options.actorId).map(char => char.codePointAt(0)!.toString(16)).join("") + "-" + this.sequence + "-" + ++this.appearanceSerial; }
    private async rangeCells(ranges: readonly WorkbookSheetRange[], maxCells: number, allowExtended = false): Promise<{ sheetId: string; row: number; column: number; cell: WorkbookCell }[]> {
        if (!Array.isArray(ranges) || !ranges.length || !Number.isSafeInteger(maxCells) || maxCells < 1 || maxCells > 250000) throw new DocumentError("InvalidOperation", "Invalid formatting ranges or budget.");
        let total = 0;
        for (const range of ranges) {
            checkRange(this.engine, range, allowExtended);
            total += sizeOf(range);
        }
        if (total > maxCells) throw new DocumentError("ResourceLimitExceeded", `选区共 ${total} 格，本操作最多同步处理 ${maxCells} 格，请缩小选区。`);
        const result = new Map<string, { sheetId: string; row: number; column: number; cell: WorkbookCell }>();
        for (const range of ranges) { await this.ensureViewport({ sheetId: range.sheetId, row: range.from.row, column: range.from.column, rows: range.to.row - range.from.row + 1, columns: range.to.column - range.from.column + 1 }); for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) result.set(cellKey(range.sheetId, row, column), { sheetId: range.sheetId, row, column, cell: this.engine.getCell(range.sheetId, row, column) }); }
        return [...result.values()];
    }
    formatRanges(ranges: readonly WorkbookSheetRange[], properties: Readonly<Record<string, string>>, options: WorkbookFormatOptions = {}): Promise<void> {
        const owned = ranges.map(range => ({ ...range, from: { ...range.from }, to: { ...range.to } })), patch = normalizeWorkbookProperties(properties), config = { ...options };
        return this.mutate(async () => {
            const cells = await this.rangeCells(owned, Math.min(config.maxCells ?? 1024, 1024)), before = this.catalog(), styles = [...before.styles!], formats = [...before.numberFormats as unknown as import("../../contracts/workbook.js").WorkbookNumberFormat[]], model: WorkbookCellStyles = cloneCellStyles(before.cellStyles!);
            let numberFormatId = config.numberFormatId;
            if (config.numberFormatCode !== undefined || config.numberFormatBuiltinId !== undefined) {
                if (config.numberFormatCode !== undefined) compileNumberFormat(config.numberFormatCode);
                else if (!Number.isInteger(config.numberFormatBuiltinId) || config.numberFormatBuiltinId! < 0 || config.numberFormatBuiltinId! > 163) throw new DocumentError("InvalidOperation", "Invalid built-in number format.");
                numberFormatId = formats.find(format => config.numberFormatCode !== undefined ? "code" in format && format.code === config.numberFormatCode : "builtinId" in format && format.builtinId === config.numberFormatBuiltinId)?.formatId;
                if (!numberFormatId) { numberFormatId = this.appearanceId("number-format"); formats.push(config.numberFormatCode !== undefined ? { formatId: numberFormatId, code: config.numberFormatCode } : { formatId: numberFormatId, builtinId: config.numberFormatBuiltinId! }); }
            }
            if (numberFormatId !== undefined && !formats.some(format => format.formatId === numberFormatId)) throw new DocumentError("InvalidOperation", "Unknown number format.");
            if (config.borderPreset !== undefined && !["none", "all", "outside", "thickOutside", "top", "bottom", "left", "right", "diagonal"].includes(config.borderPreset)) throw new DocumentError("InvalidOperation", "Invalid border preset.");
            if (!Object.keys(patch).length && numberFormatId === undefined && config.borderPreset === undefined) return;
            const styleIds = new Map(styles.map((value, index) => [workbookStyleKey(value), index]));
            const resolver = new SourceStyleResolver([this.themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set());
            let themeCss = before.themeCss!; const derived = new Map<string, number>(), selected = new Set(cells.map(at => cellKey(at.sheetId, at.row, at.column)));
            for (const at of cells) {
                const localPatch: Record<string, string> = { ...patch }, border = config.borderPreset;
                if (border) {
                    for (const [side, dr, dc] of [["top", -1, 0], ["bottom", 1, 0], ["left", 0, -1], ["right", 0, 1]] as const) {
                        const outside = !selected.has(cellKey(at.sheetId, at.row + dr, at.column + dc));
                        if (border === "none" || border === "all" || (border === "outside" || border === "thickOutside" || border === side) && outside) { localPatch[`--office-cell-border-${side}-kind`] = border === "none" ? "none" : border === "thickOutside" ? "thick" : "thin"; localPatch[`--office-cell-border-${side}-color`] = "#000000"; }
                    }
                    if (border === "none" || border === "diagonal") { localPatch["--office-cell-border-diagonal-kind"] = border === "none" ? "none" : "thin"; localPatch["--office-cell-border-diagonal-up"] = "false"; localPatch["--office-cell-border-diagonal-down"] = String(border !== "none"); localPatch["--office-cell-border-diagonal-color"] = "#000000"; }
                }
                if (!Object.keys(localPatch).length && numberFormatId === undefined) continue;
                const previousId = at.cell.styleId ?? 0, derivedKey = previousId + ":" + workbookCssDeclarations(localPatch); let id = derived.get(derivedKey);
                if (id === undefined) {
                    const entry = workbookStyleRecord(styles[previousId]!), cssClass = entry.cssClass ?? "", tokens = cssClass.split(/\s+/).filter(Boolean), bindingToken = tokens.find(token => model.bindings.some(binding => binding.cssClass === token) || model.definitions.some(definition => definition.cssClass === token));
                    const prior = bindingToken ? model.bindings.find(binding => binding.cssClass === bindingToken) ?? model.definitions.find(definition => definition.cssClass === bindingToken) : undefined;
                    const baseline = workbookRawStyle(this.engine.shared, this.themeCss, previousId, resolver); if (Object.entries(localPatch).every(([key, value]) => baseline[key] === value) && (numberFormatId === undefined || numberFormatId === entry.numberFormatId)) continue; let nextClass = cssClass, inline = { ...baseline, ...workbookDecorationProperties(localPatch, baseline) };
                    if (prior) {
                        nextClass = this.appearanceId("workbook-local");
                        const apply = "apply" in prior && model.bindings.includes(prior as WorkbookCellStyles["bindings"][number]) ? { ...prior.apply } : workbookStyleApply();
                        for (const property of Object.keys(localPatch)) apply[workbookStyleGroup(property)] = true;
                        if (numberFormatId !== undefined) apply.numberFormat = true;
                        model.bindings.push({ cssClass: nextClass, styleId: prior.styleId, apply });
                        themeCss += `\n.${nextClass}{${workbookCssDeclarations(inline)}}`;
                        inline = {};
                    }
                    const next: KernelValue = { cssClass: nextClass, ...(Object.keys(inline).length ? { css: workbookCssDeclarations(inline) } : {}), ...((numberFormatId ?? entry.numberFormatId) ? { numberFormatId: numberFormatId ?? entry.numberFormatId! } : {}) };
                    const key = workbookStyleKey(next); id = styleIds.get(key); if (id === undefined) { id = styles.length; styles.push(next); styleIds.set(key, id); } derived.set(derivedKey, id);
                }
                at.cell = { ...at.cell, styleId: id };
            }
            await this.structuralEdit(catalog => ({ ...catalog, styles, numberFormats: formats as unknown as KernelValue, cellStyles: model, themeCss }), undefined, undefined, () => cells);
        });
    }
    applyNamedCellStyle(ranges: readonly WorkbookSheetRange[], styleId: string): Promise<void> { return this.mutate(async () => {
        const cells = await this.rangeCells(ranges, 1024), catalog = this.catalog(), model = catalog.cellStyles!, definition = model.definitions.find(definition => definition.styleId === styleId);
        if (!definition) throw new DocumentError("InvalidOperation", "Unknown named cell style.");
        const styles = [...catalog.styles!], entry: KernelValue = { cssClass: definition.cssClass, numberFormatId: definition.numberFormatId }; let id = styles.findIndex(style => workbookStyleKey(style) === workbookStyleKey(entry)); if (id < 0) { id = styles.length; styles.push(entry); }
        await this.structuralEdit(before => ({ ...before, styles }), undefined, undefined, () => cells.map(at => ({ ...at, cell: { ...at.cell, styleId: id } })));
    }); }
    defineNamedCellStyle(definition: WorkbookNamedCellStyleDefinition, properties: Readonly<Record<string, string>>, options: { name?: WorkbookNamedCellStyleName; previousName?: string; numberFormatCode?: string } = {}): Promise<void> {
        const patch = normalizeWorkbookProperties(properties), owned = { ...definition, apply: { ...definition.apply } }, config = { ...options, ...(options.name ? { name: { ...options.name } } : {}) };
        return this.mutate(async () => {
            const catalog = this.catalog(), model = cloneCellStyles(catalog.cellStyles!), formats = [...catalog.numberFormats as unknown as import("../../contracts/workbook.js").WorkbookNumberFormat[]];
            if (config.numberFormatCode !== undefined) { compileNumberFormat(config.numberFormatCode); let id = formats.find(format => "code" in format && format.code === config.numberFormatCode)?.formatId; if (!id) { id = this.appearanceId("number-format"); formats.push({ formatId: id, code: config.numberFormatCode }); } owned.numberFormatId = id; }
            if (!(formats as unknown as { formatId: string }[]).some(format => format.formatId === owned.numberFormatId)) throw new DocumentError("InvalidOperation", "命名样式需要已定义的数字格式。");
            const previous = model.definitions.find(style => style.styleId === owned.styleId), direct = previous?.cssClass ?? owned.cssClass ?? this.appearanceId("workbook-style"), next = { ...owned, cssClass: direct };
            if (previous) Object.assign(previous, next); else model.definitions.push(next);
            if (config.name) {
                const named = { ...config.name, styleId: owned.styleId }, oldIndex = config.previousName === undefined ? -1 : model.names.findIndex(name => name.name === config.previousName), index = model.names.findIndex(name => name.name.toUpperCase() === named.name.toUpperCase());
                if (index >= 0 && index !== oldIndex && model.names[index]!.styleId !== named.styleId) throw new DocumentError("InvalidOperation", "命名单元格样式名称已存在。");
                if (oldIndex >= 0) { if (index >= 0 && index !== oldIndex) model.names.splice(index, 1); const replaced = model.names.findIndex(name => name.name === config.previousName); model.names[replaced] = named; }
                else if (index < 0) model.names.push(named); else model.names[index] = named;
            }
            WorkbookCellStylesSchema.parse(model);
            let themeCss = catalog.themeCss! + `\n.${direct}{${workbookCssDeclarations(patch)}}`;
            const followers = model.bindings.filter(binding => binding.styleId === owned.styleId);
            for (const binding of followers) { const inherited = Object.fromEntries(Object.entries(patch).filter(([property]) => !binding.apply[workbookStyleGroup(property)])); if (Object.keys(inherited).length) themeCss += `\n.${binding.cssClass}{${workbookCssDeclarations(inherited)}}`; }
            const follows = (cssClass: string): boolean => cssClass.split(/\s+/).some(token => token === direct || followers.some(binding => binding.cssClass === token && !binding.apply.numberFormat));
            const styles = catalog.styles!.map(value => { const entry = workbookStyleRecord(value); return entry.cssClass && follows(entry.cssClass) ? { ...value as object, numberFormatId: next.numberFormatId } as KernelValue : value; });
            const sheets = catalog.sheets.map(sheet => { const metadata = workbookSheetMetadata(sheet); metadata.rowDimensions = metadata.rowDimensions.map(dimension => ({ ...dimension })); if (follows(metadata.defaultCssClass)) metadata.defaultNumberFormatId = next.numberFormatId; for (const dimension of [...metadata.rowDimensions, ...metadata.columnDimensions]) if (dimension.cssClass && follows(dimension.cssClass)) dimension.numberFormatId = next.numberFormatId; return { ...sheet, metadata: metadata as unknown as KernelValue }; });
            await this.structuralEdit(before => ({ ...before, styles, sheets, numberFormats: formats as unknown as KernelValue, cellStyles: model, themeCss }));
        });
    }
    setNamedCellStyleName(name: WorkbookNamedCellStyleName): Promise<void> { const owned = { ...name }; return this.mutate(async () => { const model = cloneCellStyles(this.catalog().cellStyles!); if (!model.definitions.some(definition => definition.styleId === owned.styleId)) throw new DocumentError("InvalidOperation", "Unknown named style definition."); const index = model.names.findIndex(entry => entry.name.toUpperCase() === owned.name.toUpperCase()); if (index < 0) model.names.push(owned); else model.names[index] = owned; WorkbookCellStylesSchema.parse(model); await this.structuralEdit(catalog => ({ ...catalog, cellStyles: model })); }); }
    removeNamedCellStyleName(name: string): Promise<void> { return this.mutate(async () => { const model = this.catalog().cellStyles!; await this.structuralEdit(catalog => ({ ...catalog, cellStyles: { ...model, names: model.names.filter(entry => entry.name.toUpperCase() !== name.toUpperCase()) } })); }); }
    adjustDecimals(ranges: readonly WorkbookSheetRange[], delta: 1 | -1): Promise<void> { return this.mutate(async () => {
        if (delta !== 1 && delta !== -1) throw new DocumentError("InvalidOperation", "Invalid decimal adjustment.");
        const cells = await this.rangeCells(ranges, 1024), before = this.catalog(), styles = [...before.styles!], formats = [...before.numberFormats as unknown as import("../../contracts/workbook.js").WorkbookNumberFormat[]], derived = new Map<number, number>(), model = cloneCellStyles(before.cellStyles!);
        const resolver = new SourceStyleResolver([this.themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set());
        let themeCss = before.themeCss!;
        for (const at of cells) {
            const oldId = at.cell.styleId ?? 0; let nextId = derived.get(oldId);
            if (nextId === undefined) {
                const entry = workbookStyleRecord(styles[oldId]!), format = formats.find(format => format.formatId === entry.numberFormatId), code = format && "code" in format ? format.code : workbookBuiltinNumberFormat(format && "builtinId" in format ? format.builtinId : 0, resolveWorkbookDisplayLocale({ documentLocale: this.engine.shared.locale ?? "zh-CN" }));
                const next = adjustWorkbookDecimalCode(code, delta); let id = formats.find(format => "code" in format && format.code === next)?.formatId;
                if (!id) { id = this.appearanceId("number-format"); formats.push({ formatId: id, code: next }); }
                let record = { ...entry, numberFormatId: id } as KernelValue;
                const prior = (entry.cssClass ?? "").split(/\s+/).map(token => model.bindings.find(binding => binding.cssClass === token) ?? model.definitions.find(definition => definition.cssClass === token)).find(Boolean);
                if (prior) {
                    const cssClass = this.appearanceId("workbook-local"), apply = model.bindings.includes(prior as WorkbookCellStyles["bindings"][number]) ? { ...prior.apply } : workbookStyleApply(); apply.numberFormat = true;
                    model.bindings.push({ cssClass, styleId: prior.styleId, apply }); themeCss += `\n.${cssClass}{${workbookCssDeclarations(workbookRawStyle(this.engine.shared, this.themeCss, oldId, resolver))}}`; record = { cssClass, numberFormatId: id };
                }
                nextId = styles.findIndex(style => workbookStyleKey(style) === workbookStyleKey(record)); if (nextId < 0) { nextId = styles.length; styles.push(record); } derived.set(oldId, nextId);
            }
            at.cell = { ...at.cell, styleId: nextId };
        }
        await this.structuralEdit(catalog => ({ ...catalog, styles, numberFormats: formats as unknown as KernelValue, cellStyles: model, themeCss }), undefined, undefined, () => cells);
    }); }
    clearRanges(ranges: readonly WorkbookSheetRange[], mode: "all" | "contents" | "formats" | WorkbookClearOptions): Promise<void> {
        const owned = ranges.map(range => checkRange(this.engine, range, true));
        if (!owned.length || (typeof mode === "string" && !["all", "contents", "formats"].includes(mode)))
            return Promise.reject(new DocumentError("InvalidOperation", "Invalid clear mode."));
        const options: WorkbookClearOptions = typeof mode !== "string" ? { ...mode } :
            mode === "all" ? { contents: true, formats: true, comments: true, conditional: true, validations: true, tables: true, hyperlinks: true } :
            { [mode]: true };
        return this.mutate(async () => {
            const cells = options.contents || options.formats ? await this.rangeCells(owned, 250000) : [];
            const edits = cells.map(at => ({ ...at, cell: {
                ...(options.contents ? { value: null } : at.cell),
                ...(options.formats ? { styleId: 0 } : at.cell.styleId !== undefined ? { styleId: at.cell.styleId } : {}),
            } }));
            const before = this.catalog(), next = clearContent(before, owned, options);
            const removed = options.tables ? before.sheets.flatMap(sheet => {
                const retained = workbookSheetMetadata(next.sheets.find(item => item.sheetId === sheet.sheetId)!).tables ?? [];
                return (workbookSheetMetadata(sheet).tables ?? []).filter(table => !retained.some(item => item.tableId === table.tableId))
                    .map(table => ({ kind: "convertTable" as const, table: table.name }));
            }) : [];
            if (removed.length) {
                const refs = tableReferences(before, removed);
                await this.structuralEdit(() => refs.apply(next), refs.transform, { kind: "formulas" }, () => edits);
            } else if (next !== before) await this.structuralEdit(() => next, undefined, undefined, () => edits);
            else if (edits.length) await this.applyCellEdits(edits, {}, 250000);
        });
    }
    async fillRange(sheetId: string, source: import("../../contracts/workbook.js").WorkbookRange, target: import("../../contracts/workbook.js").WorkbookRange, options: WorkbookFillOptions, signal?: KernelAbortSignal): Promise<void> {
        const from = checkRange(this.engine, { sheetId, ...source }), to = checkRange(this.engine, { sheetId, ...target }), config = { ...options };
        const merges = workbookSheetMetadata(this.engine.sheet(sheetId)).merges;
        return this.background([from, to], signal, async task => {
            if (sizeOf(to) > 32768 && !merges.some(merge => [from, to].some(area => intersects(area, { sheetId, ...merge })))) {
                const plan = await prepareFill(this.engine, from, to, config, this.scan, task);
                return this.commitRange(plan, task);
            }
            const plan = await prepareWorkbookFill({ from: from.from, to: from.to }, { from: to.from, to: to.to }, merges, config,
                (row, column) => this.getCell(sheetId, row, column), signal);
            return this.mutate(async () => {
                task.guard();
                const cells = plan.cells.map(at => ({ ...at, sheetId }));
                if (plan.merges.length) await this.structuralEdit(catalog => ({ ...catalog, sheets: catalog.sheets.map(sheet => sheet.sheetId === sheetId ? { ...sheet, metadata: { ...workbookSheetMetadata(sheet), merges: [...workbookSheetMetadata(sheet).merges, ...plan.merges] } as unknown as KernelValue } : sheet) }), undefined, undefined, () => cells);
                else await this.applyCellEdits(cells, {}, 250000);
            });
        });
    }
    private catalog(): WorkbookCatalog {
        return { styles: this.engine.styles.snapshot(), numberFormats: this.engine.shared.numberFormats ?? [], cellStyles: this.engine.shared.cellStyles ?? (this.engine.shared.nativeMetadata as unknown as { cellStyles?: WorkbookCellStyles })?.cellStyles ?? { definitions: [], names: [], bindings: [] }, themeCss: this.themeCss, sheets: this.engine.shared.sheets.map(sheet => this.filterState.snapshotSheet(sheet)), axisSizes: [...this.axisSizes.values()], filterOverrides: this.filterState.snapshot(), formulaIndex: this.formulas.formulaIndex(), definedNames: this.engine.shared.definedNames ?? [], richTextCells: this.engine.shared.richTextCells ?? [], visualRules: this.engine.shared.visualRules ?? [], axisEdits: this.engine.shared.axisEdits ?? [] };
    }
    private validateCatalogOperation(op: OpEnvelope, local?: CatalogChange): CatalogChange {
        if (op.payload.kind !== "map-set" || op.payload.key !== "catalog" || op.branchId !== "main" || op.actorKind === "agent" || op.payload.nodeId !== "workbook-catalog") throw new Error("Invalid catalog operation scope.");
        const value = local ?? unpackCatalog(op.payload.value as unknown as CatalogChange);
        validateWorkbookCatalog(value, this.engine.shared, this.themeCss);
        const latest = value.axisEdits.at(-1)?.shift;
        if (latest && (latest.clock > op.clock || latest.clock === op.clock &&
            (latest.opId.actor !== op.opId.actor || latest.opId.seq !== op.opId.seq))) throw new Error("Invalid axis catalog version.");
        return value;
    }
    private catalogOperation(value: WorkbookCatalog, part?: CatalogPart, axisOnly = false): OpEnvelope {
        const change = { ...value, ...(part ? { part } : {}),
            ...(axisOnly ? { axisBase: partStamp(this.sharedStyles.catalogStamp, "structure")?.opId ?? null } : {}) };
        if (part === "structure") {
            delete change.styles; delete change.numberFormats; delete change.cellStyles; delete change.themeCss;
        }
        const sheet = value.sheets[0] ?? this.engine.shared.sheets[0]!;
        const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: this.sequence + 1 }, clock: this.clock + 1, chunkId: sheet.tileIds[0] ?? workbookTileId(sheet.sheetId, 0, 0), branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "map-set", nodeId: "workbook-catalog", key: "catalog", value: packCatalog(change) as unknown as KernelValue } };
        this.validateCatalogOperation(op, change); this.sequence++; this.clock++; return op;
    }
    private catalogChangesVisibility(catalog: WorkbookCatalog): boolean {
        let rows = 0;
        for (const size of catalog.axisSizes) if (size.axis === "row") {
            rows++;
            const prior = this.axisSizes.get(this.axisKey(size.sheetId, "row", size.index));
            if (!prior || prior.hidden !== size.hidden || prior.pixels !== size.pixels) return true;
        }
        for (const size of this.axisSizes.values()) if (size.axis === "row") rows--;
        if (rows) return true; // Undo removed a row override.
        return catalog.sheets.some(({ sheetId, metadata }, i) => {
            const current = this.formulas.workbook.sheets[i]!;
            const sheet = metadata as unknown as WorkbookSheet | undefined;
            const override = catalog.filterOverrides[sheetId];
            return !samePlainValue(current.autoFilter, override ? override.state.autoFilter ?? undefined : sheet?.autoFilter) ||
                !samePlainValue(current.tables?.map(table => table.autoFilter), sheet?.tables?.map(table => table.autoFilter));
        });
    }
    private rebuildCatalog(change: CatalogChange, stamp: NonNullable<WorkbookSharedData["catalogStamp"]>): void {
        const base = partStamp(this.sharedStyles.catalogStamp, "structure")?.opId;
        const axisOnly = change.axisBase !== undefined && change.axisBase?.actor === base?.actor && change.axisBase?.seq === base?.seq;
        const previous = this.catalog(), catalog = axisOnly ? { ...previous, axisSizes: change.axisSizes } : composeCatalog(previous, change);
        // An active direct edit can hide a reference to a retired style.
        // Track just its ID, so later index reuse cannot recolor its preimage.
        if (change.styles && change.styles.length < this.engine.styles.size) {
            for (const edits of this.agentEdits.values()) for (const edit of edits) {
                if (!edit.stamp || (edit.before.styleId ?? 0) < change.styles.length) continue;
                const winner = this.engine.tiles.get(edit.stamp.chunkId)?.clocks.get(tileOffset(edit.row, edit.column));
                if (winner && winner.actor === edit.stamp.opId.actor && winner.seq === edit.stamp.opId.seq)
                    (this.retiredAgentStyles ??= new Set()).add(this.stampKey(winner));
            }
        }
        const old = this.engine, shared: WorkbookSharedData = { ...old.shared, ...catalog, catalogStamp: stamp, sourceSheets: old.shared.sourceSheets ?? old.shared.sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name })), strings: old.strings.snapshot(), styles: catalog.styles ?? old.styles.snapshot() };
        const appearanceOnly = change.part === "appearance" || axisOnly;
        if (catalog.themeCss !== undefined) this.themeCss = catalog.themeCss;
        if (appearanceOnly) {
            old.updateAppearance(shared); this.formulas.updateNumberFormats(shared.numberFormats); this.sharedStyles = shared;
            this.tokens = { ...this.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared as unknown as KernelValue } };
            const next = new Map(catalog.axisSizes.map(size => [this.axisKey(size.sheetId, size.axis, size.index), size]));
            for (const [key, size] of this.axisSizes) if (!next.has(key)) old.resetAxisSize(size.sheetId, size.axis, size.index);
            for (const [key, size] of next) if (size.pixels !== this.axisSizes.get(key)?.pixels || size.hidden !== this.axisSizes.get(key)?.hidden) {
                old.resetAxisSize(size.sheetId, size.axis, size.index);
                if (size.pixels !== null) old.setAxisSize(size.sheetId, size.axis, size.index, size.pixels);
                if (size.hidden !== undefined) old.setAxisHidden(size.sheetId, size.axis, size.index, size.hidden);
            }
            this.axisSizes.clear(); for (const [key, size] of next) this.axisSizes.set(key, size);
            return;
        }
        const engine = this.createStore(shared, old), ids = new Set(catalog.sheets.map(sheet => sheet.sheetId));
        const drop = new Set<string>();
        if (axisShiftsChanged(previous.axisEdits, catalog.axisEdits)) {
            const journal = this.journal.stage([]).journal;
            for (const id of journal.shiftTiles()) drop.add(id);
            journal.bind(shared, Object.keys(this.history.vector()).every(actor => actor === stamp.opId.actor));
            for (const id of journal.shiftTiles()) drop.add(id);
            this.journal = journal;
            this.projectingAxes = true;
            for (const id of drop) this.clean.delete(id);
        }
        for (const [id, tile] of old.tiles) if (!drop.has(id) && [...ids].some(sheetId => id.startsWith(sheetId + ".t"))) engine.tiles.set(id, tile);
        this.journal.rebindColumns(engine, old.shared);
        const formulas = new WorkbookFormulaEngine(engine, this.options.hostLocale);
        formulas.restoreResults(this.formulas.savedResults());
        for (const sheet of catalog.sheets) for (const [id] of engine.tiles) if (id.startsWith(sheet.sheetId + ".t")) formulas.registerTile(sheet.sheetId, id);
        const filterState = new WorkbookFilterEngine(engine, formulas, areas => this.loadAreas(areas));
        const visualRules = new WorkbookVisualRuleEngine(engine, formulas, areas => this.loadAreas(areas), (sheetId, coordinates, context) => this.projectRules(sheetId, coordinates, context));
        // Retained planes now belong to the new catalog. No previous read
        // lease may observe edits made through their new owner.
        old.retire();
        this.formulas.dispose(); this.engine = engine; this.sharedStyles = shared;
        this.tokens = { ...this.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared as unknown as KernelValue } };
        this.axisSizes.clear(); for (const size of catalog.axisSizes) this.axisSizes.set(this.axisKey(size.sheetId, size.axis, size.index), size);
        this.formulas = formulas; this.filterState = filterState; this.visualRules = visualRules;
    }
    private async structuralEdit(change: StructuralStep["change"], transform?: (cell: { sheetId: string; row: number; column: number; cell: WorkbookCell }) => { sheetId: string; row: number; column: number; cell: WorkbookCell } | undefined, scan?: StructuralScan, extraCells?: () => readonly { sheetId: string; row: number; column: number; cell: WorkbookCell }[], plans?: readonly RangePlan[]): Promise<void> {
        if (this.options.actorKind === "agent") throw new Error("Structural edits require an approved suggestion.");
        const step: StructuralStep = { change, ...(plans ? { plans } : {}), ...(transform ? { transform } : {}), ...(scan ? { scan } : {}), ...(extraCells ? { extraCells } : {}) };
        if (this.collecting) { this.collecting.push(step); return; }
        await this.commitStructure([step]);
    }
    private async commitStructure(steps: readonly StructuralStep[], decisions: readonly OpEnvelope[] = []): Promise<void> {
        const before = this.catalog(), cells = new Map<string, { sheetId: string; row: number; column: number; cell: WorkbookCell }>();
        const key = (at: { sheetId: string; row: number; column: number }): string => cellKey(at.sheetId, at.row, at.column);
        const collect = (sheetId: string, row: number, column: number): void => {
            const tile = this.engine.tiles.get(workbookTileId(sheetId, row >>> 8, column >>> 5)), index = tileOffset(row, column);
            if (!tile || !tile.types[index] && !tile.styleIds[index] && !tile.clocks.has(index)) return;
            cells.set(cellKey(sheetId, row, column), { sheetId, row, column, cell: this.engine.getCell(sheetId, row, column) });
        };
        for (const { transform, scan } of steps) {
        if (transform && scan?.kind === "scope") {
            const { sheetId, from, to } = scan.range;
            await this.ensureViewport({ sheetId, row: from.row, column: from.column, rows: to.row - from.row + 1, columns: to.column - from.column + 1 });
            for (let row = from.row; row <= to.row; row++) for (let column = from.column; column <= to.column; column++) collect(sheetId, row, column);
        } else if (transform && scan) {
            const fullSheet = scan.kind === "sheet" ? before.sheets.find(sheet => sheet.sheetId === scan.sheetId) : undefined;
            const formulaCells = before.formulaIndex.filter(at => at.sheetId !== fullSheet?.sheetId);
            const tileIds = new Set([...(fullSheet?.tileIds ?? []), ...formulaCells.map(at => workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5))]);
            await this.ensureChunksLoaded([...tileIds].filter(id => !!this.manifest.chunkIndex[id]));
            if (fullSheet) for (const [id, tile] of this.engine.tiles) if (id.startsWith(fullSheet.sheetId + ".t")) for (let index = 0; index < tile.types.length; index++) {
                if (!tile.types[index] && !tile.styleIds[index] && !tile.clocks.has(index)) continue;
                collect(fullSheet.sheetId, tile.tileRow * 256 + index % 256, tile.tileCol * 32 + Math.floor(index / 256));
            }
            for (const at of formulaCells) collect(at.sheetId, at.row, at.column);
        }
        }
        let afterCells = new Map(cells), changedCatalog = before;
        let explicitFormulas: Set<WorkbookCellOperationValue> | undefined;
        for (const { transform, change, extraCells } of steps) {
            if (transform) {
                const nextCells = new Map<string, WorkbookCellOperationValue>();
                for (const cell of afterCells.values()) {
                    const next = transform(cell);
                    if (next) { checkWorkbookCoordinate(next.row, next.column); nextCells.set(key(next), next); }
                }
                afterCells = nextCells;
            }
            const prior = changedCatalog;
            changedCatalog = change(prior, afterCells.values());
            // A mixed suggestion's preceding cell edits are now seeds of the
            // compact shift. Do not emit them again at their old addresses.
            if (changedCatalog.axisEdits.length > prior.axisEdits.length) {
                cells.clear();
                afterCells.clear();
            }
            for (const at of extraCells?.() ?? []) {
                if (!cells.has(key(at)) && before.sheets.some(sheet => sheet.sheetId === at.sheetId))
                    cells.set(key(at), { ...at, cell: this.engine.getCell(at.sheetId, at.row, at.column) });
                if (at.cell.formula) (explicitFormulas ??= new Set()).add(at);
                afterCells.set(key(at), at);
            }
        }
        const formulaIndex = new Map(changedCatalog.formulaIndex.map(at => [key(at), at]));
        for (const at of cells.values()) formulaIndex.delete(key(at)); for (const at of afterCells.values()) if (at.cell.formula) formulaIndex.set(key(at), { sheetId: at.sheetId, row: at.row, column: at.column, expression: at.cell.formula });
        const after = { ...changedCatalog, sheets: changedCatalog.sheets.map(sheet => ({ ...sheet, tileIds: [...new Set([...sheet.tileIds, ...[...afterCells.values()].filter(at => at.sheetId === sheet.sheetId).map(at => workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5))])] })), formulaIndex: [...formulaIndex.values()].filter(at => changedCatalog.sheets.some(sheet => sheet.sheetId === at.sheetId)) };
        const ids = new Set(after.sheets.map(sheet => sheet.sheetId)), ops: OpEnvelope[] = [], edits: Edit[] = [];
        const part = catalogPart(before, changedCatalog), priorCatalog = partStamp(this.sharedStyles.catalogStamp, part);
        const axisOnly = part === "structure" && before.axisSizes !== changedCatalog.axisSizes &&
            (Object.keys(before) as (keyof WorkbookCatalog)[]).every(key => key === "axisSizes" || before[key] === changedCatalog[key]);
        const catalogOp = this.catalogOperation(after, part, axisOnly);
        ops.push(catalogOp); edits.push({ sheetId: before.sheets[0]!.sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, catalogChange: { before, after, ...(part ? { part } : {}), ...(axisOnly ? { axisOnly } : {}) }, stamp: catalogOp, ...(priorCatalog ? { beforeStamp: priorCatalog.opId } : {}) });
        for (const id of new Set([...cells.keys(), ...afterCells.keys()])) {
            const prior = cells.get(id), next = afterCells.get(id), at = next ?? prior!;
            if (sameWorkbookCell(prior?.cell ?? { value: null }, next?.cell ?? { value: null })) continue;
            const tileId = workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5), tile = this.engine.tiles.get(tileId);
            // A small replacement needs its own writes after a later shrink.
            // Only reference rewrites are derived from the retained template.
            if (tile && prior?.cell.formula && next?.cell.formula && !explicitFormulas?.has(next) && prior.cell.styleId === next.cell.styleId &&
                next.cell.formula === this.journal.calculatedFormula(tileId, tile, at.row, at.column, after.sheets)) continue;
            const previousStamp = tile?.clocks.get(tileOffset(at.row, at.column));
            if (!ids.has(at.sheetId)) { edits.push({ ...at, before: prior?.cell ?? { value: null }, after: { value: null }, ...(previousStamp ? { beforeStamp: { actor: previousStamp.actor, seq: previousStamp.seq } } : {}) }); continue; }
            const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId: workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5), branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: `${at.row}.${at.column}`, key: "cell", value: { sheetId: at.sheetId, row: at.row, column: at.column, cell: next?.cell ?? { value: null } } as unknown as KernelValue } };
            ops.push(op); edits.push({ ...at, before: prior?.cell ?? { value: null }, after: next?.cell ?? { value: null }, stamp: op, ...(previousStamp ? { beforeStamp: { actor: previousStamp.actor, seq: previousStamp.seq } } : {}) });
        }
        const packed = packWorkbookCellOperations(ops); for (const edit of edits) if (edit.stamp) edit.stamp = packed.replacement.get(edit.stamp) ?? edit.stamp;
        const operations = [...packed.operations];
        // A calculated column is one fill template in the same catalog
        // envelope group. The first row is the ordinary editable seed.
        for (const step of steps) for (const plan of step.plans ?? []) {
            const op = this.rangeOperation(plan, operations.length);
            this.clock = op.clock;
            operations.push(op);
            const { range } = plan;
            edits.push({ sheetId: range.sheetId, ...range.from, before: { value: null }, after: { value: null },
                rangePlan: { range, target: op.opId.seq }, stamp: op });
        }
        this.sequence = operations.at(-1)!.opId.seq;
        const runs = new Set<string>();
        for (const suggestion of decisions) {
            if (suggestion.agentRunId) runs.add(suggestion.agentRunId);
            operations.push({ opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock,
                chunkId: suggestion.chunkId, branchId: "main", actorKind: "human", payload: {
                    kind: "suggestion-status", branchId: suggestion.branchId as `sug:${string}`,
                    hunkIds: [this.stampKey(suggestion.opId)], status: "accepted" } });
        }
        await this.acceptOperations(operations, true, catalogOp);
        this.undoSteps.push(edits);
        this.redoSteps.length = 0;
        if (runs.size === 1) {
            const run = runs.values().next().value!;
            this.agentEdits.set(run, [...this.agentEdits.get(run) ?? [], ...edits.map(edit => ({ ...edit }))]);
        }
    }
    insertRows(sheetId: string, at: number, count = 1, options: { formatSource?: "before" | "after" | "none" } = {}): Promise<void> { return this.changeAxis(sheetId, "row", "insert", at, count, options.formatSource ?? "before"); }
    deleteRows(sheetId: string, at: number, count = 1): Promise<void> { return this.changeAxis(sheetId, "row", "delete", at, count); }
    insertColumns(sheetId: string, at: number, count = 1, options: { formatSource?: "before" | "after" | "none" } = {}): Promise<void> { return this.changeAxis(sheetId, "column", "insert", at, count, options.formatSource ?? "before"); }
    deleteColumns(sheetId: string, at: number, count = 1): Promise<void> { return this.changeAxis(sheetId, "column", "delete", at, count); }
    private changeAxis(sheetId: string, axis: "row" | "column", action: "insert" | "delete", index: number, count: number, formatSource: "before" | "after" | "none" = "before"): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "axis", sheetId, axis, action, index, count, formatSource });
        return this.mutate(() => this.changeAxisNow(sheetId, axis, action, index, count, formatSource));
    }
    private async changeAxisNow(sheetId: string, axis: "row" | "column", action: "insert" | "delete", index: number, count: number, formatSource: "before" | "after" | "none" = "before"): Promise<void> {
            const sheet = this.engine.sheet(sheetId), size = axis === "row" ? sheet.rowCount : sheet.columnCount, maximum = axis === "row" ? 1048576 : 16384;
            if (!Number.isSafeInteger(index) || !Number.isSafeInteger(count) || index < 0 || count < 1 || index > size || action === "delete" && (index + count > size || count === size) || action === "insert" && size + count > maximum) throw new Error("Invalid axis edit extent.");
            if (!["before", "after", "none"].includes(formatSource)) throw new DocumentError("InvalidOperation", "Invalid inserted-axis format source.");
            const edit: WorkbookAxisEdit = { sheetId, axis, action, index, count };
            const dropped = axis === "column" && action === "delete" ? (workbookSheetMetadata(sheet).tables ?? []).flatMap(table =>
                table.columns.flatMap((column, i) => workbookShiftIndex(table.range.from.column + i, edit) === undefined ?
                    [{ kind: "deleteColumn" as const, table: table.name, column: column.name }] : [])) : [];
            const bindings = dropped.length ? tableReferences(this.catalog(), dropped) : undefined;
            const rewrite = (formula: string, from: { sheetId: string; row: number; column: number }, to = from): string => {
                const origin = this.engine.sheet(from.sheetId).name, target = this.engine.sheet(to.sheetId).name;
                if (bindings) formula = bindings.rewrite(formula, from.sheetId, from);
                return rewriteFormula(formula, { ...from, sheet: origin }, { ...to, sheet: target }, { kind: "axis", sheet: sheet.name, axis, action, index, count });
            };
            const newHeaders: { sheetId: string; row: number; column: number; cell: WorkbookCell }[] = [];
            const sources = new Set([...sheet.tileIds, ...this.engine.tiles.keys(), ...this.journal.tileIds(), ...this.pending.keys()]
                .filter(id => id.startsWith(sheetId + ".t")));
            const template = action === "insert" && formatSource !== "none" && size ?
                (formatSource === "before" ? Math.max(0, index - 1) : Math.min(size - 1, index)) : undefined;
            if (template !== undefined) {
                let inherited = 0;
                const templateTile = axis === "row" ? template >>> 8 : template >>> 5;
                const candidates = [...sources].filter(id => {
                    const coordinates = id.slice((sheetId + ".t").length).split(".").map(Number);
                    return coordinates[axis === "row" ? 0 : 1] === templateTile;
                });
                await this.ensureChunksLoaded(candidates);
                for (const id of candidates) {
                    const tile = this.engine.tiles.get(id); if (!tile) continue;
                    const extent = axis === "row" ? 32 : 256;
                    for (let n = 0; n < extent; n++) {
                        const row = axis === "row" ? template : tile.tileRow * 256 + n, column = axis === "column" ? template : tile.tileCol * 32 + n;
                        if (row >= sheet.rowCount || column >= sheet.columnCount) continue;
                        const styleId = tile.styleIds[tileOffset(row, column)]; if (!styleId) continue;
                        if ((inherited += count) > 250000) throw new DocumentError("ResourceLimitExceeded", "插入行列的格式复制超过单步 250000 格预算。");
                    }
                }
            }
            if (axis === "row" && action === "delete") for (const table of workbookSheetMetadata(sheet).tables ?? []) {
                if (!table.header || index > table.range.from.row || index + count <= table.range.from.row) continue;
                await this.ensureViewport({ sheetId, row: index + count, column: table.range.from.column,
                    rows: 1, columns: table.columns.length });
            }
            await this.structuralEdit((catalog, inputs) => {
                const input = catalog.sheets.find(s => s.sheetId === sheetId)!;
                const size = axis === "row" ? input.rowCount : input.columnCount;
                for (const id of input.tileIds) sources.add(id);
                const seeds: WorkbookCellOperationValue[] = [];
                for (const at of inputs) {
                    const target = at.sheetId === sheetId ? workbookShiftIndex(at[axis], edit) : at[axis];
                    if (target === undefined) continue;
                    const location = { ...at, [axis]: target };
                    seeds.push(at.cell.formula ? { ...location, cell: { ...at.cell, formula: rewrite(at.cell.formula, at, location) } } : location);
                }
                const next = { ...catalog, sheets: catalog.sheets.map(s => {
                const at = { sheetId: s.sheetId, row: 0, column: 0 };
                const drawings = rewriteDrawingSeries(s, expression => rewrite(expression, at, at));
                if (s.sheetId !== sheetId) return { ...s, ...drawings, metadata: workbookShiftMetadata(workbookSheetMetadata(s) as unknown as KernelValue, undefined, (expression, from, to) => rewrite(expression, { sheetId: s.sheetId, ...from }, { sheetId: s.sheetId, ...to })) };
                const metadata = workbookShiftMetadata(workbookSheetMetadata(s) as unknown as KernelValue, edit, (expression, from, to) => rewrite(expression, { sheetId, ...from }, { sheetId, ...to })) as unknown as ReturnType<typeof workbookSheetMetadata>;
                const dimensions = <T extends { from: number; to: number }>(runs: readonly T[]): T[] => runs.flatMap(run => {
                    if (action === "insert") { const parts: T[] = []; if (run.from < index) parts.push({ ...run, to: Math.min(run.to, index - 1) }); if (run.to >= index) parts.push({ ...run, from: Math.max(run.from, index) + count, to: run.to + count }); return parts; }
                    const range = workbookShiftRange({ from: { row: axis === "row" ? run.from : 0, column: axis === "column" ? run.from : 0 }, to: { row: axis === "row" ? run.to : 0, column: axis === "column" ? run.to : 0 } }, edit); return range ? [{ ...run, from: range.from[axis], to: range.to[axis] }] : [];
                });
                metadata.rowDimensions = axis === "row" ? dimensions(metadata.rowDimensions) : metadata.rowDimensions;
                metadata.columnDimensions = axis === "column" ? dimensions(metadata.columnDimensions) : metadata.columnDimensions;
                if (action === "insert" && formatSource !== "none") {
                    const priorMetadata = workbookSheetMetadata(s), template = formatSource === "before" ? Math.max(0, index - 1) : Math.min(size - 1, index);
                    if (axis === "row") { const prior = priorMetadata.rowDimensions.find(run => run.from <= template && run.to >= template); if (prior) metadata.rowDimensions.push({ ...prior, from: index, to: index + count - 1 }); }
                    else { const prior = priorMetadata.columnDimensions.find(run => run.from <= template && run.to >= template); if (prior) metadata.columnDimensions.push({ ...prior, from: index, to: index + count - 1 }); }
                    metadata.rowDimensions.sort((a, b) => a.from - b.from); metadata.columnDimensions.sort((a, b) => a.from - b.from);
                }
                metadata.tables = metadata.tables?.map(table => {
                    const original = workbookSheetMetadata(s).tables!.find(t => t.tableId === table.tableId)!;
                    let columns = table.columns.filter((_, at) => axis !== "column" || workbookShiftIndex(original.range.from.column + at, edit) !== undefined);
                    if (axis === "column" && action === "insert" && index > original.range.from.column && index <= original.range.to.column) {
                        const names = new Set(columns.map(c => c.name.toLowerCase())), added = [];
                        for (let n = 0; n < count; n++) { let serial = 1; while (names.has(`column${serial}`)) serial++; const name = `Column${serial}`; names.add(name.toLowerCase()); added.push({ columnId: `${table.tableId}-column-${this.sequence}-${n}`, name, totalFunction: "none" as const }); }
                        columns = [...columns.slice(0, index - original.range.from.column), ...added, ...columns.slice(index - original.range.from.column)];
                        if (table.header) for (let n = 0; n < count; n++) newHeaders.push({ sheetId, row: table.range.from.row, column: index + n, cell: { value: added[n]!.name } });
                    }
                    if (axis === "row" && action === "delete" && original.header && index <= original.range.from.row && index + count > original.range.from.row) {
                        const used = new Set<string>();
                        columns = columns.map((column, at) => { const raw = this.engine.getCell(sheetId, index + count, original.range.from.column + at).value; let name = raw === null || raw === "" ? `Column${at + 1}` : String(raw).slice(0, 255); let suffix = 1; const base = name; while (used.has(name.toLowerCase())) name = base.slice(0, 245) + String(++suffix); used.add(name.toLowerCase()); newHeaders.push({ sheetId, row: table.range.from.row, column: table.range.from.column + at, cell: { value: name } }); return { ...column, name }; });
                    }
                    if (axis === "row" && action === "insert" && index > original.range.from.row && index <= original.range.to.row) {
                        for (const [i, col] of columns.entries()) if (col.calculatedFormula) {
                            const column = table.range.from.column + i, origin = { row: table.range.from.row + Number(table.header), column };
                            for (let n = 0; n < count; n++) {
                                const row = index + n;
                                newHeaders.push({ sheetId, row, column, cell: { value: null, formula: copyFormula(col.calculatedFormula, origin, { row, column }) } });
                            }
                        }
                    }
                    return { ...table, columns };
                });
                if (metadata.tables === undefined) delete metadata.tables;
                const length = size + (action === "insert" ? count : -count);
                let filteredRowMask = s.filteredRowMask;
                if (axis === "row" && filteredRowMask !== undefined) {
                    const shifted = new BitSet(length);
                    for (const row of this.engine.filteredRows.get(sheetId)!.indices()) {
                        const next = workbookShiftIndex(row, edit);
                        if (next !== undefined) shifted.set(next);
                    }
                    filteredRowMask = encodeFilterRows(shifted);
                }
                return { ...s, ...drawings, [axis === "row" ? "rowCount" : "columnCount"]: length,
                    ...(filteredRowMask !== undefined ? { filteredRowMask } : {}), metadata: metadata as unknown as KernelValue };
            }), axisSizes: catalog.axisSizes.flatMap(size => { if (size.sheetId !== sheetId || size.axis !== axis) return [size]; const next = workbookShiftIndex(size.index, edit); return next === undefined ? [] : [{ ...size, index: next }]; }), filterOverrides: Object.fromEntries(Object.entries(catalog.filterOverrides).map(([id, value]) => [id, id === sheetId ? { ...value, state: { autoFilter: (workbookShiftMetadata(value.state.autoFilter as unknown as KernelValue, edit) ?? null) as unknown as WorkbookFilterState["autoFilter"] } } : value])), definedNames: (catalog.definedNames as unknown as { expression: string; sheetId?: string; origin: { row: number; column: number } }[]).map(name => { const scope = name.sheetId ?? this.engine.shared.sheets[0]!.sheetId, from = { sheetId: scope, ...name.origin }, to = scope === sheetId ? { ...from, [axis]: workbookShiftIndex(from[axis], edit) ?? index } : from; return { ...name, origin: { row: to.row, column: to.column }, expression: rewrite(name.expression, from, to) }; }) as unknown as KernelValue, richTextCells: catalog.richTextCells.flatMap(cell => { if (cell.sheetId !== sheetId) return [cell]; const next = workbookShiftIndex(cell[axis], edit); return next === undefined ? [] : [{ ...cell, [axis]: next }]; }), visualRules: catalog.visualRules.map(rule => rule.sheetId === sheetId ? workbookShiftMetadata(rule as unknown as KernelValue, edit, (expression, from, to) => rewrite(expression, { sheetId, ...from }, { sheetId, ...to })) as unknown as typeof rule : rule).filter(Boolean) };
                const shift = { clock: this.clock + 1, opId: { actor: this.options.actorId, seq: this.sequence + 1 },
                    rows: input.rowCount, columns: input.columnCount, name: input.name, seeds: [...seeds, ...newHeaders],
                    ...(template === undefined ? {} : { template }) };
                return shiftCatalog(next, { ...this.drawingAxisEdit(edit, next), shift }, sources, rewrite, !!bindings);
            });
    }
    private drawingAxisEdit(edit: WorkbookAxisEdit, catalog: WorkbookCatalog): WorkbookAxisEdit {
        const beforeShared = { ...this.sharedStyles, axisSizes: [...this.axisSizes.values()] };
        const snapshot = projectWorkbookDisplayMetadata(beforeShared, this.manifest.documentId, this.viewRevision, this.themeCss);
        const anchors: { key: string; anchor: WorkbookDrawingAnchor }[] = (snapshot.workbook.objects ?? []).filter(object => object.sheetId === edit.sheetId).map(object => ({ key: "object:" + object.nodeId, anchor: object.anchor }));
        const ids = new Set(snapshot.annotations.filter(annotation => annotation.anchor.kind === "cells" && annotation.anchor.sheetId === edit.sheetId).map(annotation => annotation.annotationId));
        for (const comment of snapshot.workbook.comments ?? []) if (comment.format === "classic" && ids.has(comment.annotationId)) {
            if (comment.box) anchors.push({ key: "comment:" + comment.annotationId, anchor: comment.box.anchor });
            if (comment.commentPrBox) anchors.push({ key: "commentPr:" + comment.annotationId, anchor: comment.commentPrBox.anchor });
        }
        const fixed = anchors.filter((item): item is { key: string; anchor: Extract<WorkbookDrawingAnchor, { kind: "two-cell" }> } => item.anchor.kind === "two-cell" && (!item.anchor.moveWithCells || !item.anchor.sizeWithCells));
        if (!fixed.length) return edit;
        const before = workbookDrawingAxis(beforeShared, edit.sheetId, edit.axis, this.engine.maximumDigitWidthPx);
        const after = workbookDrawingAxis({ ...this.sharedStyles, ...catalog }, edit.sheetId, edit.axis, this.engine.maximumDigitWidthPx), offsets: Record<string, { fromPt: number; toPt: number }> = {};
        const offset = edit.axis === "row" ? "offsetYPt" : "offsetXPt";
        for (const { key, anchor } of fixed) {
            const next = shiftWorkbookDrawingAnchor(anchor, edit, key) as typeof anchor;
            const from = before.position(anchor.from[edit.axis]), to = before.position(anchor.to[edit.axis]);
            const start = anchor.moveWithCells ? after.position(next.from[edit.axis]) + anchor.from[offset] : from + anchor.from[offset];
            const end = anchor.sizeWithCells ? after.position(next.to[edit.axis]) + anchor.to[offset] : start + to + anchor.to[offset] - from - anchor.from[offset];
            const fromPt = start - after.position(next.from[edit.axis]), toPt = end - after.position(next.to[edit.axis]);
            if (fromPt !== next.from[offset] || toPt !== next.to[offset]) offsets[key] = { fromPt, toPt };
        }
        return Object.keys(offsets).length ? { ...edit, drawingOffsets: offsets } : edit;
    }
    mergeCells(range: WorkbookSheetRange, options: { coveredContent?: "reject" | "clear"; center?: boolean } = {}): Promise<void> { return this.changeMerge(range, true, options.coveredContent ?? "reject", options.center ?? false); }
    unmergeCells(range: WorkbookSheetRange): Promise<void> { return this.changeMerge(range, false); }
    private changeMerge(range: WorkbookSheetRange, merge: boolean, coveredContent: "reject" | "clear" = "reject", center = false): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "merge", sheetId: range.sheetId,
            range: { from: range.from, to: range.to }, merge, coveredContent, center });
        return this.mutate(() => this.changeMergeNow(range, merge, coveredContent, center));
    }
    private async changeMergeNow(range: WorkbookSheetRange, merge: boolean, coveredContent: "reject" | "clear" = "reject", center = false): Promise<void> {
        const sheet = this.engine.sheet(range.sheetId), { from, to } = range;
        if (![from.row, from.column, to.row, to.column].every(Number.isSafeInteger) || from.row < 0 || from.column < 0 || from.row > to.row || from.column > to.column || to.row >= sheet.rowCount || to.column >= sheet.columnCount || merge && from.row === to.row && from.column === to.column) throw new Error("Invalid merge rectangle.");
        if (!["reject", "clear"].includes(coveredContent)) throw new DocumentError("InvalidOperation", "Invalid merge covered-content choice.");
        if (merge && workbookSheetMetadata(sheet).tables?.some(table => overlap(range, table.range)))
            throw new DocumentError("InvalidOperation", "智能表内不能合并单元格。");
        if (merge && coveredContent === "reject") { await this.ensureViewport({ sheetId: range.sheetId, row: from.row, column: from.column, rows: to.row - from.row + 1, columns: to.column - from.column + 1 }); for (let row = from.row; row <= to.row; row++) for (let column = from.column; column <= to.column; column++) if (row !== from.row || column !== from.column) { const cell = this.engine.getCell(range.sheetId, row, column); if (cell.value !== null || cell.formula) throw new DocumentError("InvalidOperation", "合并区域包含将被覆盖的内容，请选择“合并并清除覆盖内容”。", [{ code: "merge-covered-content", path: [row, column], message: "Covered cell contains source content." }]); } }
        let centerStyles: readonly KernelValue[] | undefined, centerModel: WorkbookCellStyles | undefined, centerTheme: string | undefined, centerCell: { sheetId: string; row: number; column: number; cell: WorkbookCell } | undefined;
        if (merge && center) {
            const current = await this.getCell(range.sheetId, from.row, from.column), raw = workbookStyleRecord(this.engine.styles.get(current.styleId ?? 0)), css = workbookCssDeclarations({ ...workbookRawStyle(this.engine.shared, this.themeCss, current.styleId ?? 0), "--office-cell-horizontal": "center", "text-align": "center" }), styles = [...this.engine.styles.snapshot()], model = cloneCellStyles(this.catalog().cellStyles!);
            let record: KernelValue = { ...raw, css };
            const prior = (raw.cssClass ?? "").split(/\s+/).map(token => model.bindings.find(binding => binding.cssClass === token) ?? model.definitions.find(definition => definition.cssClass === token)).find(Boolean);
            if (prior) { const cssClass = this.appearanceId("workbook-local"), apply = model.bindings.includes(prior as WorkbookCellStyles["bindings"][number]) ? { ...prior.apply } : workbookStyleApply(); apply.alignment = true; model.bindings.push({ cssClass, styleId: prior.styleId, apply }); centerModel = model; centerTheme = this.themeCss + `\n.${cssClass}{${css}}`; record = { cssClass, ...(raw.numberFormatId ? { numberFormatId: raw.numberFormatId } : {}) }; }
            let id = styles.findIndex(style => workbookStyleKey(style) === workbookStyleKey(record)); if (id < 0) { id = styles.length; styles.push(record); } centerStyles = styles; centerCell = { sheetId: range.sheetId, row: from.row, column: from.column, cell: { ...current, styleId: id } };
        }
        const overlaps = (r: typeof range): boolean => r.from.row <= to.row && r.to.row >= from.row && r.from.column <= to.column && r.to.column >= from.column;
        await this.structuralEdit(catalog => ({ ...catalog, ...(centerStyles ? { styles: centerStyles } : {}), ...(centerModel ? { cellStyles: centerModel, themeCss: centerTheme! } : {}), sheets: catalog.sheets.map(s => { if (s.sheetId !== range.sheetId) return s; const metadata = workbookSheetMetadata(s), merges = metadata.merges.filter(r => !overlaps({ ...r, sheetId: s.sheetId })); for (const prior of metadata.merges.filter(r => overlaps({ ...r, sheetId: s.sheetId }))) if (merge && (prior.from.row < from.row || prior.from.column < from.column || prior.to.row > to.row || prior.to.column > to.column)) throw new Error("A merge cannot partially overlap another merge."); return { ...s, metadata: { ...metadata, merges: merge ? [...merges, { from, to }] : merges } as unknown as KernelValue }; }) }), at => merge && at.sheetId === range.sheetId && at.row >= from.row && at.row <= to.row && at.column >= from.column && at.column <= to.column && (at.row !== from.row || at.column !== from.column) ? { ...at, cell: { value: null, ...(at.cell.styleId !== undefined ? { styleId: at.cell.styleId } : {}) } } : at, { kind: "scope", range }, () => centerCell ? [centerCell] : []);
    }
    editRule(sheetId:string, edit:import("./rules.js").WorkbookRuleEdit):Promise<void> {
        const command=structureCommand({kind:"rules",sheetId,edit});
        if(this.options.actorKind==="agent")return this.proposeStructure(command);
        if(command.kind!=="rules")throw new Error("Invalid rule request.");
        return this.mutate(()=>this.structuralEdit(catalog=>changeRule(catalog,sheetId,command.edit)));
    }
    setPrintSettings(sheetId:string,print:import("../../contracts/workbook.js").WorkbookPrint,version:string|null=this.engine.sheet(sheetId).printVersion??null):Promise<void> {
        const command=structureCommand({kind:"print",sheetId,print,version});
        if (this.options.actorKind==="agent") return this.proposeStructure(command);
        if (command.kind!=="print") throw new Error("Invalid print command.");
        return this.mutate(()=>this.structuralEdit(catalog=>changePrint(catalog,sheetId,command.print,version)));
    }
    setFreeze(sheetId: string, rows: number, columns: number): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "freeze", sheetId, rows, columns });
        return this.mutate(() => this.setFreezeNow(sheetId, rows, columns));
    }
    private async setFreezeNow(sheetId: string, rows: number, columns: number): Promise<void> {
        const sheet = this.engine.sheet(sheetId); if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || rows < 0 || columns < 0 || rows >= sheet.rowCount || columns >= sheet.columnCount) throw new Error("Invalid frozen pane."); await this.structuralEdit(catalog => ({ ...catalog, sheets: catalog.sheets.map(s => s.sheetId === sheetId ? { ...s, metadata: { ...workbookSheetMetadata(s), frozen: { rows, columns } } as unknown as KernelValue } : s) }));
    }
    async addSheet(name?: string, options: { beforeSheetId?: string } = {}): Promise<string> {
        const before = options.beforeSheetId;
        if (this.options.actorKind === "agent") {
            const newSheetId = this.appearanceId("sheet");
            await this.proposeStructure({ kind: "addSheet", sheetId: this.engine.shared.sheets[0]!.sheetId, newSheetId,
                ...(name === undefined ? {} : { name }), ...(before === undefined ? {} : { beforeSheetId: before }) });
            return newSheetId;
        }
        return this.mutate(() => this.addSheetNow(`sheet-${this.options.actorId.replace(/[^A-Za-z0-9_-]/g, "_")}-${this.sequence + 1}`, name, before));
    }
    private async addSheetNow(sheetId: string, name?: string, beforeSheetId?: string): Promise<string> {
        await this.structuralEdit(catalog => {
            let number = 1;
            while (catalog.sheets.some(sheet => sheet.name.toLowerCase() === "sheet" + number)) number++;
            const sheet = { sheetId, name: name ?? "Sheet" + number, rowCount: 1000, columnCount: 26, tileIds: [] };
            const sheets = [...catalog.sheets], index = beforeSheetId === undefined ? sheets.length : sheets.findIndex(item => item.sheetId === beforeSheetId);
            if (index < 0) throw new DocumentError("InvalidOperation", "Unknown worksheet insertion target.");
            sheets.splice(index, 0, sheet);
            return { ...catalog, sheets };
        });
        return sheetId;
    }
    moveSheet(sheetId: string, beforeSheetId?: string): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "moveSheet", sheetId, ...(beforeSheetId ? { beforeSheetId } : {}) });
        return this.mutate(() => this.moveSheetNow(sheetId, beforeSheetId));
    }
    private async moveSheetNow(sheetId: string, beforeSheetId?: string): Promise<void> {
        this.engine.sheet(sheetId); if (beforeSheetId === sheetId) return; if (beforeSheetId !== undefined) this.engine.sheet(beforeSheetId); await this.structuralEdit(catalog => { const sheets = catalog.sheets.filter(sheet => sheet.sheetId !== sheetId), at = beforeSheetId === undefined ? sheets.length : sheets.findIndex(sheet => sheet.sheetId === beforeSheetId); sheets.splice(at, 0, catalog.sheets.find(sheet => sheet.sheetId === sheetId)!); return { ...catalog, sheets }; });
    }
    setSheetVisibility(sheetId: string, visibility: "visible" | "hidden" | "veryHidden"): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "visibility", sheetId, visibility });
        return this.mutate(() => this.setSheetVisibilityNow(sheetId, visibility));
    }
    private async setSheetVisibilityNow(sheetId: string, visibility: "visible" | "hidden" | "veryHidden"): Promise<void> {
        this.engine.sheet(sheetId); if (!["visible", "hidden", "veryHidden"].includes(visibility)) throw new DocumentError("InvalidOperation", "Invalid worksheet visibility."); await this.structuralEdit(catalog => ({ ...catalog, sheets: catalog.sheets.map(sheet => sheet.sheetId === sheetId ? { ...sheet, metadata: { ...workbookSheetMetadata(sheet), visibility } as unknown as KernelValue } : sheet) }));
    }
    async copySheet(sheetId: string, name: string, options: { beforeSheetId?: string; nameConflicts?: readonly { nameId: string; name: string }[] } = {}): Promise<string> {
        const config = { ...(options.beforeSheetId !== undefined ? { beforeSheetId: options.beforeSheetId } : {}),
            ...(options.nameConflicts ? { nameConflicts: options.nameConflicts.map(choice => ({ ...choice })) } : {}) };
        if (this.options.actorKind === "agent") {
            const newSheetId = this.appearanceId("sheet");
            await this.proposeStructure({ kind: "copySheet", sheetId, newSheetId, name, ...config });
            return newSheetId;
        }
        return this.mutate(() => this.copySheetNow(sheetId, name, this.appearanceId("sheet"), config));
    }
    private async copySheetNow(sheetId: string, name: string, addedId: string,
        config: { beforeSheetId?: string | undefined; nameConflicts?: readonly { nameId: string; name: string }[] | undefined }): Promise<string> {
        const source = this.engine.sheet(sheetId); WorkbookSheetSchema.shape.name.parse(name); if (this.engine.shared.sheets.some(sheet => sheet.name.toUpperCase() === name.toUpperCase())) throw new DocumentError("InvalidOperation", "工作表名称已存在。"); if (config.beforeSheetId !== undefined) this.engine.sheet(config.beforeSheetId);
        await this.ensureChunksLoaded(source.tileIds); const catalog = this.catalog(), plan = prepareWorkbookSheetCopy(catalog.sheets.map(workbookSheetMetadata), catalog.definedNames as unknown as import("../../contracts/workbook.js").WorkbookDefinedName[], workbookSheetMetadata(source), name, addedId, config.nameConflicts ?? [], () => this.appearanceId("sheet-copy"));
        const cells: { sheetId: string; row: number; column: number; cell: WorkbookCell }[] = [];
        for (const [id, tile] of this.engine.tiles) if (id.startsWith(sheetId + ".t")) for (let at = 0; at < tile.types.length; at++) if (tile.types[at] || tile.styleIds[at]) { const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + Math.floor(at / 256), cell = this.engine.getCell(sheetId, row, column); cells.push({ sheetId: addedId, row, column, cell: cell.formula ? { ...cell, value: null, formula: plan.rewrite(cell.formula, { row, column }) } : { ...cell } }); if (cells.length >= 1000000) throw new DocumentError("ResourceLimitExceeded", "工作表复制超过单步操作预算。"); }
        const copiedTableSources = plan.tableSources.map(mapping => {
            const inherited = source.copiedTableSources?.find(previous => previous.tableId === mapping.sourceTableId);
            return inherited ? { ...mapping, sourceTableId: inherited.sourceTableId, columns: mapping.columns.map(column => ({ ...column, sourceColumnId: inherited.columns.find(previous => previous.columnId === column.sourceColumnId)?.sourceColumnId ?? column.sourceColumnId })) } : mapping;
        });
        const comments = cloneWorkbookComments(source, catalog.axisEdits);
        const { nativePart, sourceNativePart, drawingChanges: _edits, drawingCopies: _copies, drawingOrder: _order,
            drawingRemovals: _removed, objectHyperlinks: _links, ...base } = source, added = { ...base, sheetId: addedId, name, tileIds: [],
            ...(comments.length ? { commentThreads: comments, commentAxis: catalog.axisEdits.length, commentsChanged: true } : {}), ...((nativePart ?? sourceNativePart) ? { sourceNativePart: nativePart ?? sourceNativePart } : {}), metadata: plan.metadata as unknown as KernelValue, copiedTableSources };
        await this.structuralEdit(before => { const sheets = [...before.sheets], at = config.beforeSheetId === undefined ? sheets.length : sheets.findIndex(sheet => sheet.sheetId === config.beforeSheetId); sheets.splice(at, 0, added); return this.withTransferredDrawings({ ...before, sheets, definedNames: [...before.definedNames as unknown as KernelValue[], ...plan.names as unknown as KernelValue[]], axisSizes: [...before.axisSizes, ...before.axisSizes.filter(size => size.sheetId === sheetId).map(size => ({ ...size, sheetId: addedId }))], richTextCells: [...before.richTextCells, ...before.richTextCells.filter(cell => cell.sheetId === sheetId).map(cell => ({ ...cell, sheetId: addedId }))], ...(before.filterOverrides[sheetId] ? { filterOverrides: { ...before.filterOverrides, [addedId]: before.filterOverrides[sheetId]! } } : {}) },
            sheetId, { source: "", target: { sheetId: addedId, row: 0, column: 0 }, cut: false, copySheet: true,
                rewrite: expression => plan.rewrite(expression, { row: 0, column: 0 }) }); }, undefined, undefined, () => cells); return addedId;
    }
    setAxisHidden(sheetId: string, axis: "row" | "column", indices: readonly number[], hidden: boolean): Promise<void> {
        const owned = [...new Set(indices)];
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "axisHidden", sheetId, axis, indices: owned, hidden });
        return this.mutate(() => this.setAxisHiddenNow(sheetId, axis, owned, hidden));
    }
    private async setAxisHiddenNow(sheetId: string, axis: "row" | "column", indices: readonly number[], hidden: boolean): Promise<void> {
        const sheet = this.engine.sheet(sheetId);
        if (!["row", "column"].includes(axis) || typeof hidden !== "boolean" || !indices.length || indices.length > 250000 ||
            indices.some(index => !Number.isSafeInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rowCount : sheet.columnCount)))
            throw new DocumentError("InvalidOperation", "行列隐藏操作超过有效范围或单步 250000 项预算。");
        await this.structuralEdit(catalog => {
            const updates = new Map(catalog.axisSizes.map(size => [this.axisKey(size.sheetId, size.axis, size.index), size]));
            for (const index of indices) {
                const key = this.axisKey(sheetId, axis, index), previous = updates.get(key);
                updates.set(key, { ...previous, sheetId, axis, index, pixels: previous?.pixels ?? null, hidden,
                    opId: { actor: this.options.actorId, seq: this.sequence + 1 }, clock: this.clock + 1 });
            }
            return { ...catalog, axisSizes: [...updates.values()] };
        });
    }
    updateSheet(sheetId: string, changes: { name?: string; visibility?: "visible" | "hidden" | "veryHidden" }): Promise<void> { return this.changeSheet(sheetId, changes.name ?? this.engine.sheet(sheetId).name, changes.visibility); }
    renameSheet(sheetId: string, name: string): Promise<void> { return this.changeSheet(sheetId, name); }
    deleteSheet(sheetId: string): Promise<void> { return this.changeSheet(sheetId); }
    private changeSheet(sheetId: string, name?: string, visibility?: "visible" | "hidden" | "veryHidden"): Promise<void> {
        if (this.options.actorKind === "agent") return this.proposeStructure(name === undefined ?
            { kind: "deleteSheet", sheetId } : { kind: "rename", sheetId, name, ...(visibility ? { visibility } : {}) });
        return this.mutate(() => this.changeSheetNow(sheetId, name, visibility));
    }
    private async changeSheetNow(sheetId: string, name?: string, visibility?: "visible" | "hidden" | "veryHidden"): Promise<void> {
        const sheet = this.engine.sheet(sheetId); if (name === undefined && this.engine.shared.sheets.length === 1) throw new Error("Cannot delete the last sheet.");
        if (name !== undefined) WorkbookSheetSchema.shape.name.parse(name);
        const rewrite = (expression: string, sourceSheetId: string, from: { row: number; column: number }, to = from): string => {
            const origin = this.engine.sheet(sourceSheetId).name, target = sourceSheetId === sheetId && name !== undefined ? name : origin;
            return rewriteFormula(expression, { ...from, sheet: origin }, { ...to, sheet: target }, name === undefined ? { kind: "deleteSheet", sheet: sheet.name } : { kind: "renameSheet", from: sheet.name, to: name });
        };
        await this.structuralEdit(catalog => ({
            ...catalog,
            definedNames: (catalog.definedNames as unknown as { expression: string; sheetId?: string; origin: { row: number; column: number } }[])
                .filter(definition => name !== undefined || definition.sheetId !== sheetId)
                .map(definition => ({ ...definition, expression: rewrite(definition.expression, definition.sheetId ?? this.engine.shared.sheets[0]!.sheetId, definition.origin) })) as unknown as KernelValue,
            sheets: catalog.sheets.filter(s => name !== undefined || s.sheetId !== sheetId).map(s => {
                const nextName = s.sheetId === sheetId && name !== undefined ? name : s.name;
                const metadata = workbookShiftMetadata(workbookSheetMetadata(s) as unknown as KernelValue, undefined, (expression, from, to) => rewrite(expression, s.sheetId, from, to));
                return { ...s, ...rewriteDrawingSeries(s, expression => rewrite(expression, s.sheetId, { row: 0, column: 0 })), name: nextName, metadata: { ...metadata as object, name: nextName, ...(s.sheetId === sheetId && visibility !== undefined ? { visibility } : {}) } as KernelValue };
            }),
            axisSizes: catalog.axisSizes.filter(size => name !== undefined || size.sheetId !== sheetId),
            filterOverrides: Object.fromEntries(Object.entries(catalog.filterOverrides).filter(([id]) => name !== undefined || id !== sheetId)),
            richTextCells: catalog.richTextCells.filter(cell => name !== undefined || cell.sheetId !== sheetId),
            visualRules: catalog.visualRules.filter(rule => name !== undefined || rule.sheetId !== sheetId).map(rule => workbookShiftMetadata(rule as unknown as KernelValue, undefined, (expression, from, to) => rewrite(expression, rule.sheetId, from, to)) as unknown as typeof rule),
        }), at => {
            if (name === undefined && at.sheetId === sheetId) return undefined;
            return at.cell.formula ? { ...at, cell: { ...at.cell, formula: rewrite(at.cell.formula, at.sheetId, at) } } : at;
        }, name === undefined ? { kind: "sheet", sheetId } : { kind: "formulas" });
    }
    private axisKey(sheetId: string, axis: "row" | "column", index: number): string { return sheetId + "." + axis + "." + index; }
    private validateAxisOperation(op: OpEnvelope): Omit<WorkbookAxisSize, "opId" | "clock"> {
        if (op.payload.kind !== "map-set") throw new Error("Invalid axis operation.");
        const value = op.payload.value as unknown as Omit<WorkbookAxisSize, "opId" | "clock">;
        if (!value || Object.keys(value).filter(key => key !== "hidden").sort().join() !== "axis,index,pixels,sheetId" || value.hidden !== undefined && typeof value.hidden !== "boolean" || typeof value.sheetId !== "string" || !["row", "column"].includes(value.axis)) throw new Error("Invalid axis operation.");
        const sheet = this.engine.sheet(value.sheetId), limit = value.axis === "row" ? 409 / .75 : 1785;
        if (!Number.isSafeInteger(value.index) || value.index < 0 || value.index >= (value.axis === "row" ? sheet.rowCount : sheet.columnCount) || value.pixels !== null && (!Number.isFinite(value.pixels) || value.pixels < 0 || value.pixels > limit) || op.chunkId !== (sheet.tileIds[0] ?? workbookTileId(sheet.sheetId, 0, 0))) throw new Error("Invalid axis operation scope or size.");
        return value;
    }
    private axisOperation(sheetId: string, axis: "row" | "column", index: number, pixels: number | null): OpEnvelope {
        const sheet = this.engine.sheet(sheetId), chunkId = sheet.tileIds[0] ?? workbookTileId(sheetId, 0, 0);
        const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: this.sequence + 1 }, clock: this.clock + 1, chunkId, branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "map-set", nodeId: sheetId, key: "axis", value: { sheetId, axis, index, pixels, ...(this.axisSizes.get(this.axisKey(sheetId, axis, index))?.hidden === undefined ? {} : { hidden: this.axisSizes.get(this.axisKey(sheetId, axis, index))!.hidden! }) } } };
        this.validateAxisOperation(op); this.sequence++; this.clock++; return op;
    }
    async setAxisSize(sheetId: string, axis: "row" | "column", index: number, pixels: number): Promise<readonly string[]> { return this.setAxisSizes(sheetId, axis, [index], pixels); }
    async setAxisSizes(sheetId: string, axis: "row" | "column", indices: readonly number[], pixels: number): Promise<readonly string[]> {
        const unique = [...new Set(indices)];
        return this.mutate(async () => {
            if (this.options.actorKind === "agent") throw new Error("Agent axis edits require a controlled attributed patch.");
            const sheet = this.engine.sheet(sheetId), limit = axis === "row" ? 409 / .75 : 1785;
            if (!["row", "column"].includes(axis) || unique.length < 1 || unique.length > 1024 || !Number.isFinite(pixels) || pixels < 0 || pixels > limit || unique.some(index => !Number.isSafeInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rowCount : sheet.columnCount))) throw new Error("Invalid axis size batch.");
            const ops: OpEnvelope[] = [], edits: Edit[] = [];
            for (const index of unique) {
                const previous = this.axisSizes.get(this.axisKey(sheetId, axis, index)), op = this.axisOperation(sheetId, axis, index, pixels);
                ops.push(op);
                edits.push({ sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, axisChange: { axis, index, before: previous?.pixels ?? null, after: pixels }, stamp: op, ...(previous ? { beforeStamp: previous.opId } : {}) });
            }
            await this.acceptOperations(ops);
            this.undoSteps.push(edits); this.redoSteps.length = 0;
            return [...new Set(ops.map(op => op.chunkId))];
        });
    }
    private ensureMetadataTile(id: string): void {
        if (!this.engine.tiles.has(id) && !this.hasTileSource(id) && this.engine.shared.sheets.some(sheet => workbookTileId(sheet.sheetId, 0, 0) === id)) this.engine.tiles.set(id, createColumnarTile(0, 0));
    }

    private apply(op: OpEnvelope, writes?: readonly WorkbookCellOperationValue[], replayStyleCount?: number, change?: CatalogChange): void {
        this.clock = Math.max(this.clock, op.clock);
        if (op.opId.actor === this.options.actorId) {
            this.publishedSequence = Math.max(this.publishedSequence, op.opId.seq);
            this.sequence = Math.max(this.sequence, this.publishedSequence);
        }
        if (op.payload.kind === "suggestion-status") {
            const branchId = op.payload.branchId, pending = this.overlays.get(branchId);
            for (const hunk of op.payload.hunkIds) {
                this.reviewed.add(this.suggestionKey(op, hunk));
                const original = pending?.get(hunk);
                if (original?.chunkId === op.chunkId) {
                    const mapped = this.projectProposal(original).operation;
                    if (mapped.chunkId !== op.chunkId)
                        this.suggestionChanged({ ...op, chunkId: mapped.chunkId, payload: { ...op.payload, hunkIds: [hunk] } });
                    pending!.delete(hunk);
                    this.origins.delete(hunk);
                }
            }
            if (!pending?.size) this.overlays.delete(branchId);
            this.suggestionChanged(op);
            return;
        }
        if (op.branchId !== "main") {
            if (this.reviewed.has(this.suggestionKey(op))) return;
            const overlay = this.overlays.get(op.branchId) ?? new Map<string, OpEnvelope>(), key = this.stampKey(op.opId);
            if (!overlay.has(key)) {
                overlay.set(key, op);
                this.overlays.set(op.branchId, overlay);
                if (op.payload.kind === "map-set" && op.payload.key === "structure") this.ensureMetadataTile(op.chunkId);
                if (!this.origins.has(key)) this.origins.set(key, this.proposalOrigin());
                this.suggestionChanged(this.projectProposal(op).operation);
            }
            return;
        }
        if (op.payload.kind === "map-set" && op.payload.key === "catalog") {
            const catalog = change ?? unpackCatalog(op.payload.value as unknown as CatalogChange);
            const stamp = advanceCatalog(this.sharedStyles.catalogStamp, op, catalog.part);
            if (!stamp) return;
            this.rebuildCatalog(catalog, stamp);
            if (catalog.part === "appearance") {
                if (this.chartPreview) this.chartPreview = { ...this.chartPreview, ...workbookDisplayAppearance(this.sharedStyles) };
            } else {
                this.chartPreview = undefined;
                this.currentOrigin = undefined;
                for (const entries of this.overlays.values())
                    for (const proposal of entries.values()) this.suggestionChanged(this.projectProposal(proposal).operation);
            }
            this.ensureMetadataTile(op.chunkId);
            return;
        }
        if (op.payload.kind === "map-set" && op.payload.key === "axis") {
            const value = this.validateAxisOperation(op), key = this.axisKey(value.sheetId, value.axis, value.index), previous = this.axisSizes.get(key);
            if (previous && (previous.clock > op.clock || previous.clock === op.clock && (previous.opId.actor > op.opId.actor || previous.opId.actor === op.opId.actor && previous.opId.seq >= op.opId.seq))) return;
            if (value.pixels === null) this.engine.resetAxisSize(value.sheetId, value.axis, value.index); else this.engine.setAxisSize(value.sheetId, value.axis, value.index, value.pixels); if (value.hidden !== undefined) this.engine.setAxisHidden(value.sheetId, value.axis, value.index, value.hidden);
            this.axisSizes.set(key, { ...value, opId: op.opId, clock: op.clock });
            this.chartPreview = undefined;
            if (!this.engine.tiles.has(op.chunkId) && !this.manifest.chunkIndex[op.chunkId]) this.engine.tiles.set(op.chunkId, createColumnarTile(0, 0));
            return;
        }
        if (op.payload.kind === "map-set" && op.payload.key === "filter") {
            const value = op.payload.value as unknown as {
                sheetId: string;
                state: WorkbookFilterState;
            };
            this.filterState.apply(value.sheetId, value.state, op);
            this.chartPreview = undefined;
            this.ensureMetadataTile(op.chunkId);
            return;
        }
        if (!writes) throw new Error("Unsupported workbook operation.");
        for (const value of writes) this.applyCell(op, value, replayStyleCount);
    }
    private applyCell(op: OpEnvelope, value: WorkbookCellOperationValue, replayStyleCount?: number): void {
        const at = tileOffset(value.row, value.column), tile = this.engine.tiles.get(op.chunkId), old = tile?.clocks.get(at);
        if (old && !winsCell(op, old)) return;
        const rangeWrite = this.journal.winner(op.chunkId, value.row, value.column);
        if (rangeWrite && winsCell(rangeWrite, { ...op.opId, clock: op.clock })) return;
        if (old && this.retiredAgentStyles?.size) this.retiredAgentStyles.delete(this.stampKey(old));
        // A retired style was proven superseded by tile replay. Preserve
        // its value and clock for the next write's compensation preimage.
        const cell = replayStyleCount !== undefined && (value.cell.styleId ?? 0) >= replayStyleCount ? { ...value.cell, styleId: 0 } : value.cell;
        this.engine.setCell(value.sheetId, value.row, value.column, cell);
        this.engine.tiles.get(op.chunkId)?.clocks.set(at, { actor: op.opId.actor, seq: op.opId.seq, clock: op.clock });
        if (!this.deferred) this.formulas.register({ sheetId: value.sheetId, row: value.row, column: value.column }, value.cell.formula);
    }
    async applyRemoteOps(ops: readonly OpEnvelope[]): Promise<void> { validateKernelValue(ops); const owned = ops.map(op => ownOperation(op)); await this.mutate(() => this.acceptOperations(owned, false)); }
    /** Preflight each catalog together with its following writes before exposing
     * any changes. A reused index must not silently recolor an independent cell. */
    private checkStyleRetirements(ops: readonly OpEnvelope[], changes: Map<number, CatalogChange>,
        writes: Map<OpEnvelope, readonly WorkbookCellOperationValue[]>, minimum: number, local: boolean,
        closed: ReadonlySet<string> | undefined): void {
        const refs = new Map<string, { sheetId: string; style: number }>();
        const suggestions = new Map<string, number>();
        const winners = new Map<string, OpEnvelope>();
        for (const [id, tile] of this.engine.tiles) {
            const sheetId = id.slice(0, id.lastIndexOf(".t"));
            // Local undo only retires post-open allocations. Every such write
            // has a stamp. Remote undo can retire an imported, unclocked cell.
            const inspect = (at: number): void => {
                const style = tile.styleIds[at]!;
                if (style >= minimum) refs.set(cellKey(sheetId, tile.tileRow * 256 + at % 256, tile.tileCol * 32 + Math.floor(at / 256)), { sheetId, style });
            };
            if (local) for (const at of tile.clocks.keys()) inspect(at);
            else for (let at = 0; at < tile.styleIds.length; at++) inspect(at);
        }
        const remember = (op: OpEnvelope): void => {
            if (op.payload.kind !== "map-set" || op.payload.key !== "cell") return;
            const style = (op.payload.value as unknown as WorkbookCellOperationValue).cell.styleId ?? 0;
            if (style >= minimum) suggestions.set(this.suggestionKey(op), style);
        };
        for (const branch of this.overlays.values()) for (const op of branch.values()) remember(op);
        let limit = this.engine.styles.size, sheets = this.engine.shared.sheets, activeSheets: Set<string> | undefined;
        const verify = (): void => {
            for (const { sheetId, style } of refs.values()) if (style >= limit && (activeSheets ??= new Set(sheets.map(sheet => sheet.sheetId))).has(sheetId))
                throw new DocumentError("RevisionConflict", "撤销会移除其他编辑仍在使用的样式索引；整批操作未应用，请重新读取文档后提交。");
            for (const style of suggestions.values()) if (style >= limit)
                throw new DocumentError("RevisionConflict", "请先处理引用该样式的待审建议。");
        };
        for (const [index, op] of ops.entries()) {
            const next = changes.get(index);
            if (next) {
                verify();
                limit = next.styles?.length ?? limit;
                if (next.part !== "appearance") { sheets = next.sheets; activeSheets = undefined; }
            }
            if (op.payload.kind === "suggestion-status") {
                for (const id of op.payload.hunkIds) suggestions.delete(this.suggestionKey(op, id));
            } else if (op.branchId !== "main") {
                const id = this.suggestionKey(op);
                if (!closed?.has(id) && !this.reviewed.has(id)) remember(op);
            } else for (const { sheetId, row, column, cell } of writes.get(op) ?? []) {
                const key = cellKey(sheetId, row, column), previous = winners.get(key);
                const stamp = previous ? { clock: previous.clock, ...previous.opId } : this.engine.tiles.get(op.chunkId)?.clocks.get(tileOffset(row, column));
                if (stamp && !winsCell(op, stamp)) continue;
                winners.set(key, op);
                if ((cell.styleId ?? 0) >= minimum) refs.set(key, { sheetId, style: cell.styleId! });
                else refs.delete(key);
            }
        }
        verify();
    }
    // A table may claim existing text without emitting a cell operation.
    // Compare each structural transition in its own coordinate system.
    private headerClaims(previous: WorkbookSharedData | WorkbookCatalog, catalog: WorkbookCatalog) {
        const claims = new Map<string, HeaderClaim>();
        for (const sheet of catalog.sheets) {
            const tables = (sheet.metadata as unknown as WorkbookSheet | undefined)?.tables;
            if (!tables?.length) continue;
            const prior = previous.sheets.find(item => item.sheetId === sheet.sheetId);
            const old = new Map((prior?.metadata as unknown as WorkbookSheet | undefined)?.tables?.map(t => [t.tableId, t]));
            for (const table of tables) {
                if (!table.header) continue;
                const before = old.get(table.tableId), { row, column } = table.range.from;
                for (const [i, next] of table.columns.entries()) {
                    if (before?.header && before.range.from.row === row && before.range.from.column === column &&
                        before.columns[i]?.name === next.name) continue;
                    const id = workbookTileId(sheet.sheetId, row >>> 8, (column + i) >>> 5);
                    claims.set(cellKey(sheet.sheetId, row, column + i), { sheetId: sheet.sheetId, row, column: column + i, name: next.name, id });
                }
            }
        }
        return claims;
    }
    // A new axis layer moves earlier writes. Removing one can expose a
    // physical write underneath. Replay either case without interning draft
    // text in the live session, even if a later header rejects the frame.
    private async projectHeaders(catalog: WorkbookCatalog, claims: ReadonlyMap<string, HeaderClaim>, batch: readonly OpEnvelope[]) {
        const strings = new StringInternPool(this.engine.strings.snapshot());
        const shared = { ...this.engine.shared, ...catalog };
        const store = { shared, strings, sheet: (id: string) => catalog.sheets.find(sheet => sheet.sheetId === id)! };
        const read = (id: string, before?: CatalogVersion) => this.readRangeBase(id, before, batch, strings);
        const journal = this.journal.fork(read);
        journal.bind(shared, false);
        const tiles = new Map<string, ColumnarTile>();
        for (const claim of claims.values()) {
            const { id, row, column } = claim;
            let tile = tiles.get(id);
            if (!tile) {
                tile = await read(id);
                await journal.project(store, id, tile);
                tiles.set(id, tile);
            }
            const offset = tileOffset(row, column), stamp = tile.clocks.get(offset);
            claim.cell = readTileCell(tile, offset, strings);
            if (stamp) claim.winner = { opId: stamp, clock: stamp.clock };
        }
    }
    private async checkHeaderChanges(ops: readonly OpEnvelope[], changes: ReadonlyMap<number, CatalogChange>,
        writes: ReadonlyMap<OpEnvelope, readonly WorkbookCellOperationValue[]>): Promise<void> {
        const transitions = [...changes].filter(([, next]) => next.part !== "appearance");
        let previous: WorkbookSharedData | WorkbookCatalog = this.engine.shared;
        for (const [i, [, next]] of transitions.entries()) {
            const claims = this.headerClaims(previous, next);
            previous = next;
            if (!claims.size) continue;
            const end = transitions[i + 1]?.[0] ?? ops.length;
            if (axisShiftsChanged(this.engine.shared.axisEdits ?? [], next.axisEdits)) {
                await this.projectHeaders(next, claims, ops.slice(0, end).filter(op => writes.has(op) && op.branchId === "main"));
            } else {
                const ids = new Set(Array.from(claims.values(), claim => claim.id));
                await this.ensureChunksLoaded([...ids].filter(id => !this.engine.tiles.has(id) && this.hasTileSource(id)));
                for (let j = 0; j < end; j++) {
                    const op = ops[j]!;
                    if (op.branchId !== "main" || !ids.has(op.chunkId)) continue;
                    for (const { sheetId, row, column, cell } of writes.get(op) ?? []) {
                        const claim = claims.get(cellKey(sheetId, row, column));
                        if (!claim) continue;
                        const prior = claim.winner ? { clock: claim.winner.clock, ...claim.winner.opId }
                            : this.engine.tiles.get(op.chunkId)?.clocks.get(tileOffset(row, column));
                        if (prior && !winsCell(op, prior)) continue;
                        const range = this.journal.winner(op.chunkId, row, column);
                        if (range && winsCell(range, { clock: op.clock, ...op.opId })) continue;
                        claim.winner = op;
                        claim.cell = cell;
                    }
                }
            }
            for (const { id, row, column, name, cell } of claims.values()) {
                const tile = this.engine.tiles.get(id);
                const effective = cell ?? (tile && readTileCell(tile, tileOffset(row, column), this.engine.strings));
                if (!effective || effective.formula || effective.error || effective.value !== name)
                    throw new DocumentError("RevisionConflict", "A concurrent table header edit conflicts with the catalog.");
            }
        }
    }
    private async acceptOperations(ops: readonly OpEnvelope[], send = true, validatedCatalog?: OpEnvelope, task?: RangeTask, filterBitmap?: BitSet, prepared?: { entries: readonly RangeEntry[]; publication: RangePublication }): Promise<void> {
        // Preflight the complete batch before any kernel mutation.
        if (send) validateKernelValue(ops);
        if (!OpEnvelopeSchema.array().max(1_000_000).safeParse(ops).success) invalid("Chunk data violates its strict contract.");
        const changes = new Map<number, CatalogChange>();
        let stamp = this.sharedStyles.catalogStamp, styles: readonly KernelValue[] | undefined;
        let minimum = Infinity, closed: Set<string> | undefined;
        // A catch-up frame may contain several edits, undos and index reuses.
        for (const [index, op] of ops.entries()) {
            if (op.payload.kind === "suggestion-status") {
                if (op.actorKind === "agent" && (op.payload.status !== "rejected" ||
                    op.payload.hunkIds.some(id => id.slice(0, id.lastIndexOf(":")) !== op.opId.actor)))
                    throw new DocumentError("InvalidOperation", "An agent may only withdraw its own proposals.");
                closed ??= new Set();
                for (const id of op.payload.hunkIds) closed.add(this.suggestionKey(op, id));
                continue;
            }
            if (op.payload.kind !== "map-set" || op.payload.key !== "catalog") continue;
            const next = op === validatedCatalog ? unpackCatalog(op.payload.value as unknown as CatalogChange) : this.validateCatalogOperation(op);
            if (this.history.contains(op)) continue;
            const wins = advanceCatalog(stamp, op, next.part);
            if (next.styles) {
                const local = styles ?? this.engine.styles.snapshot(), incoming = next.styles;
                const conflict = (): never => { throw new DocumentError("RevisionConflict", "并发格式目录分配了冲突的样式索引；整批操作未应用，请重新读取文档后提交。"); };
                if (wins && incoming.length < local.length) {
                    if (!send && op.opId.actor !== partStamp(stamp, next.part)?.opId.actor) conflict();
                    minimum = Math.min(minimum, incoming.length);
                }
                for (let i = 0; i < Math.min(local.length, incoming.length); i++) {
                    const a = workbookStyleRecord(local[i]!), b = workbookStyleRecord(incoming[i]!);
                    if (a.cssClass !== b.cssClass || a.css !== b.css) conflict();
                    if (!send && a.numberFormatId !== b.numberFormatId && !(b.cssClass ?? "").split(/\s+/).some(token =>
                        next.cellStyles?.bindings.some(binding => binding.cssClass === token) || next.cellStyles?.definitions.some(definition => definition.cssClass === token))) conflict();
                }
                if (wins) styles = incoming;
            }
            if (wins) {
                changes.set(index, next);
                stamp = wins;
            }
        }
        const hasCatalog = changes.size > 0;
        let catalog: WorkbookCatalog | undefined, styleCount = this.engine.styles.size;
        // Public inputs are owned at entry. Packed tuples and catalog changes
        // created by this session already belong to the transaction.
        const head = ops[0]?.payload;
        if (send && head?.kind === "map-set" && head.key === "catalog") {
            (head.value as { writeCount?: number }).writeCount = ops.length - 1;
        }
        const writes = new Map<OpEnvelope, readonly WorkbookCellOperationValue[]>();
        const candidateCells: WorkbookCellOperationValue[] = [];
        const rangeEntries: RangeEntry[] = [];
        const filters = new Map<string, WorkbookFilterRecord>();
        let visibilityChanged = false;
        for (const [index, op] of ops.entries()) {
            if (op.payload.kind === "suggestion-status" || this.history.contains(op)) continue;
            if (op.actorKind === "agent" && op.branchId === "main" && (!this.options.allowDirectCommit || !op.agentRunId))
                throw new Error("Unauthorized agent direct commit.");
            if (op.payload.kind !== "map-set") throw new Error("Unsupported workbook operation.");
            if (op.payload.key === "catalog") {
                const change = changes.get(index);
                if (change) {
                    if (change.part !== "appearance") catalog = change;
                    styleCount = change.styles?.length ?? styleCount;
                }
                continue;
            }
            if (op.payload.key === "structure") {
                const command = structureProposal(op);
                this.engine.sheet(command.sheetId);
                continue;
            }
            if (isRange(op)) {
                const entry = prepared?.entries[index] ?? this.journal.prepare(this.engine, op);
                const { range } = entry.data;
                const sheet = (catalog?.sheets ?? this.engine.shared.sheets).find(s => s.sheetId === range.sheetId);
                const metadata = sheet?.metadata as unknown as WorkbookSheet | undefined;
                for (const table of metadata?.tables ?? []) {
                    const { row, column } = table.range.from;
                    if (!table.header || row < range.from.row || row > range.to.row) continue;
                    for (let c = Math.max(column, range.from.column); c <= Math.min(table.range.to.column, range.to.column); c++)
                        if (rangeWritesCell(entry, row, c))
                            throw new DocumentError("InvalidOperation", "A range operation cannot replace a table header.");
                }
                if (!send && (!stamp || op.clock > stamp.clock)) {
                    if (!sheet) throw new Error("Unknown range owner.");
                    if (entry.data.kind === "fill" && entry.data.seeds.some(cell => (cell.styleId ?? 0) >= styleCount))
                        throw new Error("Unknown style ID.");
                }
                rangeEntries.push(entry);
                continue;
            }
            if (op.payload.key === "axis") {
                const size = this.validateAxisOperation(op);
                if (op.branchId === "main" && size.axis === "row" &&
                    (size.pixels === null || (size.hidden ?? size.pixels === 0) !== this.engine.hiddenRows.get(size.sheetId)!.get(size.index)))
                    visibilityChanged = true;
                continue;
            }
            if (op.payload.key === "filter") {
                const { sheetId, state } = this.validateFilterOperation(op, !!filterBitmap);
                if (op.branchId === "main" && this.filterState.wins(sheetId, op, filters.get(sheetId)))
                    filters.set(sheetId, { state, clock: op.clock, opId: op.opId });
                continue;
            }
            if (op.payload.key !== "cell" && op.payload.key !== "cells") throw new Error("Unsupported workbook operation.");
            const values = unpackWorkbookCellOperation(op);
            writes.set(op, values);
            for (const value of values) {
                if (op.payload.key === "cell") {
                    if (!value || typeof value.sheetId !== "string") throw new Error("Invalid cell operation.");
                    checkWorkbookCell(value.cell);
                }
                if ((value.cell.styleId ?? 0) >= styleCount) {
                    // A closed suggestion can arrive after the catalog undo.
                    // It is logged for sync but never contributes a live cell.
                    const id = this.suggestionKey(op);
                    if (op.branchId === "main" || !stamp || !(this.reviewed.has(id) || closed?.has(id)))
                        throw new Error("Unknown style ID.");
                }
                if (value.cell.formula) parseFormula(value.cell.formula, value);
                checkWorkbookCoordinate(value.row, value.column);
                const owner = (catalog?.sheets ?? this.engine.shared.sheets).find(sheet => sheet.sheetId === value.sheetId);
                if (!owner || workbookTileId(value.sheetId, value.row >>> 8, value.column >>> 5) !== op.chunkId)
                    throw new Error("Cell operation chunk mismatch.");
                if (op.branchId === "main" && (!send || hasCatalog) && changedHeader(owner, value))
                    throw new DocumentError("InvalidOperation", "A table header change requires matching column metadata.");
                if (op.branchId === "main") candidateCells.push(value);
            }
        }
        const ids = [...new Set(ops.filter(op => !isRange(op) && this.hasTileSource(op.chunkId) && !(op.payload.kind === "map-set" && op.payload.key === "catalog")).map(op => op.chunkId))];
        await this.ensureChunksLoaded(hasCatalog ? ids.filter(id => this.engine.shared.sheets.some(sheet => sheet.tileIds.includes(id))) : ids);
        if (catalog && !send) await this.checkHeaderChanges(ops, changes, writes);
        if (minimum !== Infinity) {
            if (!send) await this.ensureChunksLoaded(this.engine.shared.sheets.flatMap(sheet => sheet.tileIds).filter(id => !!this.manifest.chunkIndex[id]));
            this.checkStyleRetirements(ops, changes, writes, minimum, send, closed);
        }
        const priorAxes = this.engine.shared.axisEdits ?? [];
        const sameCoordinates = catalog && catalog.axisEdits.length === priorAxes.length && catalog.axisEdits.every((edit, i) => { const prior = priorAxes[i]!; return edit.sheetId === prior.sheetId && edit.axis === prior.axis && edit.action === prior.action && edit.index === prior.index && edit.count === prior.count; }) && catalog.sheets.length === this.engine.shared.sheets.length && catalog.sheets.every((sheet, i) => { const prior = this.engine.shared.sheets[i]!; return sheet.sheetId === prior.sheetId && sheet.name === prior.name && sheet.rowCount === prior.rowCount && sheet.columnCount === prior.columnCount; });
        const affected = catalog && sameCoordinates ? changedBindings(this.engine.shared, catalog) : undefined;
        const rebound = catalog && affected?.size ? catalog.formulaIndex.flatMap(({ sheetId, row, column, expression }) => {
            const text = expression.toUpperCase();
            for (const token of affected) if (text.includes(token)) return [{ sheetId, row, column }];
            return [];
        }) : [];
        if (catalog && affected?.size && (rebound.length || candidateCells.length)) {
            const candidate = new WorkbookFormulaEngine(this.engine, this.options.hostLocale, catalog.definedNames, catalog.sheets);
            try {
                for (const { sheetId, row, column, expression } of catalog.formulaIndex) candidate.register({ sheetId, row, column }, expression);
                await this.loadAreas([...candidate.requiredAreas(rebound), ...candidate.candidateAreas(candidateCells)]);
            } finally { candidate.dispose(); }
        } else if (candidateCells.length && (!catalog || sameCoordinates)) await this.loadAreas(this.formulas.candidateAreas(candidateCells));
        for (const [sheetId, { state }] of filters) {
            if (!filterBitmap && ops.length === 1)
                filterBitmap = await this.filterState.prepare(sheetId, state, this.scan, task ?? new RangeTask([], undefined, () => this.check()));
        }
        visibilityChanged ||= filters.size > 0 || !!(catalog && sameCoordinates && this.catalogChangesVisibility(catalog));
        if (visibilityChanged) {
            const targets = this.formulas.visibilityTargets();
            if (targets.length || filters.size && !filterBitmap) {
                // New criteria can add dependencies to a subtotal. Mixed
                // remote batches also need them to derive the post-edit bitmap.
                const inputs: WorkbookSheetRange[] = [];
                const add = (area: WorkbookSheetRange) => inputs.push(area);
                for (const [id, { state }] of filters) {
                    if (state.autoFilter) filterInputs(id, state.autoFilter, add);
                    if (!catalog && !filterBitmap) {
                        const sheet = this.engine.sheet(id).metadata as unknown as WorkbookSheet | undefined;
                        for (const table of sheet?.tables ?? []) if (table.autoFilter) filterInputs(id, table.autoFilter, add);
                    }
                }
                if (catalog) for (const { sheetId, metadata } of catalog.sheets) {
                    const sheet = metadata as unknown as WorkbookSheet | undefined;
                    const override = catalog.filterOverrides[sheetId];
                    const filter = override ? override.state.autoFilter : sheet?.autoFilter;
                    if (filter) filterInputs(sheetId, filter, add);
                    for (const table of sheet?.tables ?? []) if (table.autoFilter) filterInputs(sheetId, table.autoFilter, add);
                }
                const closure = this.formulas.requiredAreas(targets);
                const required = inputs.length ? closure.concat(inputs, this.formulas.requiredAreas(this.formulas.formulaLocations(inputs), "upstream")) : closure;
                await this.loadAreas(required);
                this.formulas.assertLoaded(required);
            }
        }
        this.check();
        if (hasCatalog && rangeEntries.length) bindTableFills(rangeEntries, ops);
        const publication = prepared?.publication ?? (rangeEntries.length ? await this.preparePublication(rangeEntries, ops, task) : undefined);
        task?.guard();
        // Check the wire budget before publishing any write in this transaction.
        const frames = send && this.options.transport
            ? Array.from(catchUpBatches(ops), operations => encodeSyncFrame({ kind: "opBatch", operations })) : [];
        const changed: string[] = [], locations: {
            sheetId: string;
            row: number;
            column: number;
        }[] = [];
        if (publication) {
            this.journal = publication.journal;
            this.engine.revision++;
            for (const id of publication.ids) {
                changed.push(id);
                const projected = publication.replacements.get(id);
                if (projected) {
                    // An unrelated foreground write can share the tile with
                    // this plan. Preserve its newer physical value and stamp.
                    const live = this.engine.tiles.get(id);
                    if (live) for (const [offset, stamp] of live.clocks) {
                        if (stamp.clock <= publication.sourceClock) continue;
                        writeTileCell(projected, offset, readTileCell(live, offset, this.engine.strings), this.engine.strings);
                        projected.clocks.set(offset, stamp);
                    }
                    // Unrelated formulas can acquire newer cached values without
                    // a physical write to their own cell during preparation.
                    this.formulas.projectResults(id, projected);
                    this.engine.tiles.set(id, projected);
                    if (!projected.clocks.size) this.clean.add(id);
                } else if (this.engine.tiles.delete(id)) {
                    this.clean.delete(id);
                    this.engine.evictionVersion++;
                }
            }
            this.formulas.publishRange(publication.formulas);
            for (const { at } of publication.formulas) {
                const id = workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5);
                if (!publication.ids.has(id)) changed.push(id);
                for (const active of this.tasks) if (active !== task) active.invalidate({ sheetId: at.sheetId, from: at, to: at });
            }
            for (const item of rangeEntries) for (const active of this.tasks) if (active !== task) active.invalidate(item.data.range);
        }
        const oldJournal = this.journal;
        for (const [index, op] of ops.entries()) {
            if (this.history.contains(op))
                continue;
            const value = op.payload.kind === "map-set" && op.payload.key === "cell" ? op.payload.value as unknown as {
                sheetId: string;
                row: number;
                column: number;
                cell: WorkbookCell;
            } : undefined;
            const filterValue = op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "filter" ? op.payload.value as unknown as {
                sheetId: string;
                state: WorkbookFilterState;
            } : undefined, beforeFilter = filterValue ? this.filterState.effective(filterValue.sheetId) : undefined;
            const previous = value && op.branchId === "main" ? this.engine.getCell(value.sheetId, value.row, value.column) : undefined;
            if (isRange(op)) {
                this.clock = Math.max(this.clock, op.clock);
                if (op.opId.actor === this.options.actorId) this.publishedSequence = Math.max(this.publishedSequence, op.opId.seq);
            } else this.apply(op, writes.get(op), undefined, changes.get(index));
            if (op.branchId === "main" && op.payload.kind === "map-set" && op.payload.key === "catalog")
                for (const active of this.tasks) active.invalidate();
            if (op.payload.kind === "map-set" && op.payload.key === "cells") for (const at of writes.get(op)!) locations.push({ sheetId: at.sheetId, row: at.row, column: at.column });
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
            if (op.branchId === "main" && !this.manifest.chunkIndex[op.chunkId] && writes.get(op)?.length && !this.pendingCellTiles.has(op.chunkId)) {
                this.pendingCellTiles.add(op.chunkId);
                this.pendingTileGeneration++;
            }
            changed.push(op.chunkId);
        }
        // An out-of-order source can feed a different resident band. Replay
        // from the retained log, even if the write lost at its own address.
        const latest = this.engine.shared.axisEdits?.at(-1)?.shift;
        const late = !send && latest && ops.some(op => (writes.has(op) || isRange(op)) &&
            winsCell(latest, { ...op.opId, clock: op.clock }));
        if (late) {
            const journal = this.journal.stage([]).journal;
            journal.bind(this.engine.shared, false);
            this.journal = journal;
            for (const id of journal.shiftTiles()) {
                this.engine.tiles.delete(id);
                this.clean.delete(id);
            }
            this.engine.evictionVersion++;
            for (const active of this.tasks) active.invalidate();
        }
        if (late || this.projectingAxes) {
            this.projectingAxes = true;
            try {
                const targets = this.formulas.formulaIndex();
                const tiles = new Set(targets.map(at => workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5)));
                for (const op of writes.keys()) if (this.journal.hasShift(op.chunkId)) {
                    this.engine.tiles.delete(op.chunkId);
                    tiles.add(op.chunkId);
                }
                await this.ensureChunksLoaded([...tiles]);
                await this.loadAreas(this.formulas.requiredAreas(targets));
                for (const at of targets) locations.push(at);
                for (const id of oldJournal.shiftTiles()) changed.push(id);
                for (const id of this.journal.shiftTiles()) changed.push(id);
            } finally { this.projectingAxes = false; }
        }
        const restored = new Set<string>();
        for (const [op, values] of writes) if (this.journal.has(op.chunkId) && values.some(value => value.source !== undefined))
            restored.add(op.chunkId);
        if (restored.size) await this.loadProjections([...restored]);
        for (const at of locations) this.invalidateCell(at);
        for (const at of this.formulas.recalculate(rebound.length ? locations.concat(rebound) : locations, { includeCleared: true })) {
            this.invalidateCell(at);
            changed.push(this.engine.tileId(at.sheetId, at.row, at.column));
            this.filterState.updateRows(at.sheetId, [at.row]);
        }
        for (const at of locations)
            this.filterState.updateRows(at.sheetId, [at.row]);
        for (const sheetId of filters.keys()) {
            if (!filterBitmap) this.filterState.updateAll(sheetId);
            else {
                const winner = this.filterState.record(sheetId)?.opId;
                if (winner?.actor === ops[0]!.opId.actor && winner.seq === ops[0]!.opId.seq) this.filterState.publish(sheetId, filterBitmap);
            }
        }
        if (visibilityChanged) {
            this.visibilityRevision++;
            for (const at of this.formulas.recalculateFilterChanges()) {
                this.invalidateCell(at);
                changed.push(this.engine.tileId(at.sheetId, at.row, at.column));
                this.filterState.updateRows(at.sheetId, [at.row]);
            }
        }
        if (send && ops.length) this.options.onLocalOperations?.(ops);
        for (const frame of frames) this.options.transport!.sendSyncFrame(frame);
        if (changed.length) {
            this.viewRevision++;
            this.listeners.forEach(listener => listener([...new Set(changed)]));
        }
    }
    private async loadAreas(areas: readonly import("../reference.js").WorkbookReferenceArea[]): Promise<void> {
        const required = new Set<string>();
        for (const area of areas)
            for (let r = area.from.row >>> 8; r <= area.to.row >>> 8; r++)
                for (let c = area.from.column >>> 5; c <= area.to.column >>> 5; c++) {
                    const id = workbookTileId(area.sheetId, r, c);
                    if (this.hasTileSource(id))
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
            for (const operations of catchUpBatches(ops))
                transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations }));
            const local = this.history.vector();
            if (Object.entries(frame.versionVector).some(([actor, seq]) => seq > (local[actor] ?? 0)))
                transport?.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: local }));
        }
    }
    private readonly scan: TileScanner = (area, task, start) => scanTiles(this.engine, area, task,
        id => this.hasTileSource(id), ids => this.ensureChunksLoaded(ids), start);
    private async background<T>(areas: readonly WorkbookSheetRange[], signal: KernelAbortSignal | undefined, run: (task: RangeTask) => Promise<T>): Promise<T> {
        await this.writeQueue;
        const task = new RangeTask(areas, signal, () => this.check());
        this.tasks.add(task);
        try { task.guard(); return await run(task); }
        finally { this.tasks.delete(task); this.formulaReads.delete(task); }
    }
    private invalidateCell(at: import("../reference.js").WorkbookReferenceLocation): void {
        if (!this.tasks.size) return;
        const area = { sheetId: at.sheetId, from: at, to: at };
        for (const active of this.tasks) {
            // Writes to the actual input of a sort/replace still conflict.
            // Its formula projection can be restaged independently.
            active.invalidate(area);
            const read = this.formulaReads.get(active);
            if (!read || read.changed) continue;
            if (read.dependencies.some(input => intersects(input, area))) read.changed = true;
            else read.pendingWrites?.push(area);
        }
    }
    private async preparePublication(entries: readonly RangeEntry[], ops: readonly OpEnvelope[], task?: RangeTask, sources?: SortSources): Promise<RangePublication> {
        const sourceClock = this.clock, areas = entries.map(item => item.data.range);
        const localToggle = entries.length === ops.length &&
            entries.every(item => item.data.kind === "toggle" && item.op.opId.actor === this.options.actorId && item.op.clock > sourceClock);
        const { journal, ids } = this.journal.stage(entries, sources, localToggle);
        const guard = task ?? new RangeTask(areas, undefined, () => this.check());
        await guard.checkpoint();
        const { targets, dependencies } = this.formulas.rangeInputs(areas);
        const read: RangeFormulaRead = { visibility: this.visibilityRevision, revision: this.formulas.topologyRevision, dependencies, changed: false, pendingWrites: [] };
        if (task) this.formulaReads.set(task, read);
        await guard.checkpoint();
        const replacements = new Map<string, ColumnarTile>();
        const required = new Set<string>(targets.map(at => workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5)));
        for (const op of ops) if (op.payload.kind === "map-set" && (op.payload.key === "cell" || op.payload.key === "cells") && ids.has(op.chunkId))
            required.add(op.chunkId);
        // The old locations are needed for removals. Follow each permutation
        // as well, even when a destination tile never contained a formula.
        if (targets.length) {
            const moved = targets.slice();
            for (const entry of entries) {
                const rows = journal.sortDestinations(entry);
                if (!rows) continue;
                const { range } = entry.data;
                for (let i = 0; i < moved.length; i++) {
                    const at = moved[i]!;
                    if (at.sheetId !== range.sheetId || !containsPoint(range, at)) continue;
                    const row = rows[at.row - range.from.row]!;
                    moved[i] = { ...at, row };
                    required.add(workbookTileId(at.sheetId, row >>> 8, at.column >>> 5));
                }
            }
        }
        const project = async (needed: Iterable<string>) => {
            const inside = [...needed].filter(id => ids.has(id) && !replacements.has(id));
            for (let start = 0; start < inside.length; start += 8) {
                await guard.checkpoint();
                await Promise.all(inside.slice(start, start + 8).map(async id => {
                    const tile = await this.readRangeBase(id, undefined, ops);
                    await journal.project(this.engine, id, tile);
                    replacements.set(id, tile);
                }));
            }
        };
        await project(required);
        for (const [id, tile] of replacements) {
            for (const offset of tile.cachedValues?.keys() ?? []) {
                const at = { sheetId: id.slice(0, id.lastIndexOf(".t")), row: tile.tileRow * 256 + offset % 256, column: tile.tileCol * 32 + (offset >>> 8) };
                if (areas.some(area => area.sheetId === at.sheetId && containsPoint(area, at))) targets.push(at);
            }
        }
        const formulas = await this.formulas.prepareRange(replacements, targets, guard, async inputs => {
            // Watch rewritten references before yielding to any dependency I/O.
            if (read.pendingWrites?.some(write => inputs.some(area => intersects(area, write)))) read.changed = true;
            delete read.pendingWrites;
            for (const area of inputs) dependencies.push(area);
            for (const area of dependencies) {
                for (let r = area.from.row >>> 8; r <= area.to.row >>> 8; r++)
                    for (let c = area.from.column >>> 5; c <= area.to.column >>> 5; c++)
                        required.add(workbookTileId(area.sheetId, r, c));
            }
            await project(required);
            const outside = [...required].filter(id => !ids.has(id) && this.hasTileSource(id));
            if (outside.length) await this.ensureChunksLoaded(outside);
        });
        guard.guard();
        return { journal, ids, replacements, formulas, sourceClock };
    }
    private rangeOperation(plan: RangePlan, index = 0): OpEnvelope {
        const { range } = plan;
        const { sheetId, name, rowCount, columnCount } = this.engine.sheet(range.sheetId);
        const context = { sheetId, name, rowCount, columnCount, styles: this.engine.styles.size };
        return { opId: { actor: this.options.actorId, seq: this.publishedSequence + 1 + index }, clock: this.clock + 1 + index,
            chunkId: workbookTileId(range.sheetId, range.from.row >>> 8, range.from.column >>> 5),
            branchId: "main", actorKind: this.options.actorKind ?? "human",
            payload: { kind: "map-set", nodeId: range.sheetId, key: "range", value: { ...plan, context } as unknown as KernelValue } };
    }
    private async commitRange(plan: RangePlan | readonly RangePlan[], task: RangeTask, sources?: SortSources): Promise<void> {
        const plans: readonly RangePlan[] = Array.isArray(plan) ? plan : [plan as RangePlan];
        for (;;) {
            task.guard();
            const source = this.journal, tentative = plans.map((item, index) => this.rangeOperation(item, index));
            const entries = tentative.map(op => source.prepare(this.engine, op));
            await task.checkpoint();
            let publication: RangePublication;
            try {
                publication = await this.preparePublication(entries, tentative, task, sources);
            } catch (error) {
                if (!(error instanceof WorkbookReadConflict)) throw error;
                // A foreground read or a disjoint write can revoke our lease
                // between evaluation checkpoints. Never resume its partial batch.
                task.guard();
                const read = this.formulaReads.get(task);
                if (!read || read.changed && read.revision === this.formulas.topologyRevision) throw error;
                this.formulaReads.delete(task);
                continue;
            }
            const committed = await this.mutate(async () => {
                task.guard();
                // Another disjoint range committed during staging. Rebuild
                // the projection on top of it without occupying the queue.
                const read = this.formulaReads.get(task)!;
                this.formulaReads.delete(task);
                if (source !== this.journal || read.visibility !== this.visibilityRevision) return false;
                if (read.revision !== this.formulas.topologyRevision) {
                    // Newly introduced dependencies were not in the original
                    // watch set. Compare only the affected closure, even when
                    // no replacement tile was needed in the first attempt.
                    if (read.changed) return false;
                    // register() keeps a formula's location object until its
                    // expression changes. Reference equality covers rewrites.
                    const prior = new Set(publication.formulas.map(update => update.at));
                    const current = this.formulas.rangeInputs(entries.map(entry => entry.data.range));
                    if (current.targets.some(at => !prior.has(at))) return false;
                } else if (read.changed) {
                    throw new DocumentError("RevisionConflict", "The workbook range changed during computation.");
                }
                const ops = plans.map((item, index) => this.rangeOperation(item, index));
                // Assign from the end so a retimed actor sequence cannot
                // overwrite another provisional identity in the same batch.
                for (let i = ops.length - 1; i >= 0; i--) publication.journal.finalize(entries[i]!, ops[i]!);
                await this.acceptOperations(ops, true, undefined, task, undefined, { entries, publication });
                this.undoSteps.push(plans.map(({ range }, i) => ({
                    sheetId: range.sheetId, ...range.from, before: { value: null }, after: { value: null },
                    rangePlan: { range, target: ops[i]!.opId.seq }, stamp: ops[i]!,
                })));
                this.redoSteps.length = 0;
                return true;
            });
            if (committed) return;
        }
    }
    async sortRows(sheetId: string, column: number, first = 0, count = this.engine.sheet(sheetId).rowCount - first, descending = false, signal?: KernelAbortSignal): Promise<Uint32Array> {
        if (count === 0 && first >= 0 && first <= this.engine.sheet(sheetId).rowCount) return new Uint32Array();
        const area = checkRange(this.engine, { sheetId, from: { row: first, column }, to: { row: first + count - 1, column } });
        return this.background([area], signal, task => rowPermutation(this.engine, area, [{ column, descending }], 1, this.scan, task, this.options.hostLocale ?? this.engine.shared.locale ?? "zh-CN"));
    }
    private searchableTiles(range: WorkbookSheetRange) {
        return effectiveTiles(range, this.engine.sheet(range.sheetId).tileIds, Object.keys(this.manifest.chunkIndex),
            this.engine.tiles.keys(), this.journal.tileIds(), this.pending.keys());
    }
    private readonly readSearchTile = async (id: string): Promise<ColumnarTile> => {
        const resident = this.engine.tiles.get(id);
        if (resident) return resident;
        const tile = await this.readRangeBase(id);
        await this.journal.project(this.engine, id, tile);
        this.formulas.projectResults(id, tile);
        return tile;
    };
    async findCells(range: WorkbookSheetRange, query: WorkbookFindQuery, options: WorkbookFindOptions = {}, signal?: KernelAbortSignal): Promise<WorkbookFindPage> {
        const area = checkRange(this.engine, range), input = { ...query }, config = { ...options };
        return this.background([area], signal, async task => {
            const scan = findScanner(this.searchableTiles(area), this.readSearchTile);
            const { page } = await scanMatches(this.engine, area, input, config, task, scan);
            task.guard();
            return page;
        });
    }
    async replaceAll(range: WorkbookSheetRange | readonly WorkbookSheetRange[], query: WorkbookFindQuery, replacement: string, signal?: KernelAbortSignal): Promise<number> {
        const requested: readonly WorkbookSheetRange[] = Array.isArray(range) ? range : [range as WorkbookSheetRange];
        const areas = requested.map(area => checkRange(this.engine, area)), input = { ...query };
        if (areas.some((area, i) => areas.slice(0, i).some(other => intersects(area, other))))
            throw new DocumentError("InvalidOperation", "Replacement areas cannot overlap.");
        return this.background(areas, signal, async task => {
            const plans: RangePlan[] = [];
            let count = 0;
            for (const area of areas) for (const group of replacementGroups(area, this.searchableTiles(area))) {
                const scan = findScanner(group.tiles, this.readSearchTile);
                const result = await scanMatches(this.engine, group.range, input, {}, task, scan, replacement);
                task.guard();
                if (result.plan) plans.push(result.plan);
                count += result.count;
            }
            if (plans.length) await this.commitRange(plans, task);
            return count;
        });
    }
    async filterRows(sheetId: string, column: number, filter: WorkbookFilter, signal?: KernelAbortSignal): Promise<Uint32Array> {
        await this.writeQueue;
        const before = this.filterState.effective(sheetId);
        return this.runFilter(sheetId, createWorkbookFilterState(this.engine, sheetId, column, { ...filter }, before.autoFilter), signal);
    }
    async applyFilter(sheetId: string, filter: WorkbookAutoFilter | null, tableId?: string, signal?: KernelAbortSignal): Promise<Uint32Array> {
        const autoFilter = filter === null ? null : admitAutoFilter(filter);
        await this.writeQueue;
        const sheet = this.engine.sheet(sheetId);
        if (autoFilter) checkRange(this.engine, { sheetId, ...autoFilter.range });
        if (tableId === undefined) return this.runFilter(sheetId, { autoFilter }, signal);
        const source = workbookSheetMetadata(sheet), table = source.tables?.find(candidate => candidate.tableId === tableId);
        if (!table?.header) throw new DocumentError("InvalidOperation", "Only tables with a header can use filters.");
        const { autoFilter: _, ...rest } = table;
        const expected = { from: table.range.from, to: { ...table.range.to, row: table.range.to.row - Number(table.totals) } };
        if (autoFilter && (autoFilter.range.from.row !== expected.from.row || autoFilter.range.from.column !== expected.from.column || autoFilter.range.to.row !== expected.to.row || autoFilter.range.to.column !== expected.to.column)) throw new Error("Table filter must cover the header and data rows.");
        const tables = source.tables!.map(item => item === table ? { ...rest, autoFilter: autoFilter ?? { range: expected, columns: [] } } : item);
        return this.runFilter(sheetId, this.filterState.effective(sheetId), signal, tables);
    }
    async reapplyFilter(sheetId: string, signal?: KernelAbortSignal): Promise<Uint32Array> {
        await this.writeQueue;
        return this.runFilter(sheetId, this.filterState.effective(sheetId), signal);
    }
    private async runFilter(sheetId: string, state: WorkbookFilterState, signal?: KernelAbortSignal, tables?: WorkbookTable[]): Promise<Uint32Array> {
        const sheet = this.engine.sheet(sheetId), metadata = workbookSheetMetadata(sheet);
        const filters = [state.autoFilter, ...(tables ?? metadata.tables ?? []).map(table => table.autoFilter)];
        const areas = filters.flatMap(filter => filter?.columns.map(({ column }) => ({
            sheetId, from: { row: filter.range.from.row, column }, to: { row: filter.range.to.row, column },
        })) ?? []);
        const current = this.filterState.record(sheetId)?.opId;
        return this.background(areas, signal, async task => {
            const bitmap = await this.filterState.prepare(sheetId, state, this.scan, task, tables);
            const mask = tables ? encodeFilterRows(bitmap) : undefined;
            return this.mutate(async () => {
                task.guard();
                const latest = this.filterState.record(sheetId)?.opId;
                if (this.engine.sheet(sheetId) !== sheet || current?.actor !== latest?.actor || current?.seq !== latest?.seq)
                    throw new DocumentError("RevisionConflict", "Filter changed while reading the column.");
                if (tables && mask !== undefined) {
                    await this.structuralEdit(catalog => ({
                        ...catalog,
                        filterOverrides: { ...catalog.filterOverrides, [sheetId]: catalog.filterOverrides[sheetId] ?? { state } },
                        sheets: catalog.sheets.map(item => item.sheetId !== sheetId ? item : {
                            ...item, filteredRowMask: mask, metadata: { ...metadata, tables } as unknown as KernelValue,
                        }),
                    }));
                } else await this.setFilterState(sheetId, state, bitmap, task);
                return this.engine.filteredRows.get(sheetId)!.words.slice();
            });
        });
    }
    private async streamedScale(sheetId: string, id: string, ranges: readonly import("../../contracts/workbook.js").WorkbookRange[],
        percentiles: readonly number[], task: RangeTask, budget: RuleBudget): Promise<WorkbookScaleStatistics> {
        const key = sheetId + "\0" + id, previous = this.ruleStats.get(key);
        if (previous && previous.revision === this.viewRevision) return previous.stats;
        // The task watches these ranges, including writes propagated through
        // formula dependencies. A disjoint foreground edit can finish mid-scan.
        const stats = await rangeStatistics(sheetId, ranges, percentiles, task, this.scan,
            this.formulas.scanValues(sheetId, task, areas => this.loadAreas(areas), budget.hooks));
        this.ruleStats.set(key, { revision: this.viewRevision, stats });
        return stats;
    }
    async readVisualRules(sheetId: string, coordinates: readonly { readonly row: number; readonly column: number }[], signal?: KernelAbortSignal): Promise<WorkbookVisualRuleReadResponse> {
        if (!Array.isArray(coordinates) || coordinates.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxCells)
            throw new DocumentError("ResourceLimitExceeded", "Visual viewport exceeds its coordinate budget.");
        const points = coordinates.map(point => ({ ...point }));
        const rules = (this.sharedStyles.visualRules ?? []).filter(rule => rule.sheetId === sheetId &&
            rule.ranges.some(range => points.some(at => at.row >= range.from.row && at.row <= range.to.row && at.column >= range.from.column && at.column <= range.to.column)));
        const areas = rules.flatMap(rule => rule.ranges.map(range => ({ sheetId, ...range })));
        return this.background(areas, signal, async task => {
            const samples = new Map<string, WorkbookScaleStatistics>(), budget = createRuleBudget(undefined, signal);
            for (const rule of rules) if (rangeSize(rule.ranges) > 32768)
                samples.set(rule.ruleId, await this.streamedScale(sheetId, "visual:" + rule.ruleId, rule.ranges,
                    rule.thresholds.flatMap(source => source.type === "percentile" ? [source.value] : []), task, budget));
            task.guard();
            const result = await this.visualRules.readVisualRules(sheetId, points, task, samples, budget);
            task.guard();
            return result;
        });
    }
    /** @internal Inline readers must load the target first. Range writes never
     * expand into per-cell clocks, so both sources participate in the LWW read. */
    static loadedCellVersion(session: WorkbookKernelSession, id: string, row: number, column: number): ItemId | undefined {
        const stamp = session.engine.tiles.get(id)?.clocks.get(tileOffset(row, column));
        const range = session.journal.winner(id, row, column);
        return range && (!stamp || winsCell(range, stamp)) ? range.opId : stamp;
    }
    private validationCellStamp(sheetId:string,row:number,column:number):string {
        const id = this.engine.tileId(sheetId, row, column);
        return this.canonicalCellStamp(WorkbookKernelSession.loadedCellVersion(this, id, row, column), { sheetId, row, column });
    }
    async validateCellInput(sheetId:string,row:number,column:number,value:WorkbookCell) {
        this.check();
        await this.writeQueue;
        const rule=containsValidation(this.engine.sheet(sheetId),row,column);
        if (!rule || rule.kind==="none") return;
        const version=workbookRuleVersion(this.engine.sheet(sheetId),rule.ruleId);
        const response=await this.projectRules(sheetId, [{ row, column }], { candidate: { ...value } });
        const validation=response.cells[0]?.validation;
        if (!validation) return;
        return {...validation,validated:{id:rule.ruleId,version,cell:this.validationCellStamp(sheetId,row,column)}};
    }
    readConditionalRules(sheetId:string,coordinates:readonly {readonly row:number;readonly column:number}[],signal?:KernelAbortSignal):Promise<WorkbookRuleReadResponse> {
        return this.projectRules(sheetId, coordinates, { signal });
    }
    private async projectRules(sheetId: string, coordinates: readonly { readonly row: number; readonly column: number }[],
        { signal, candidate, visualTask, budget = createRuleBudget(undefined, signal) }: {
            signal?: KernelAbortSignal | undefined; candidate?: WorkbookCell; visualTask?: RangeTask | undefined; budget?: RuleBudget;
        }): Promise<WorkbookRuleReadResponse> {
        this.check(); this.engine.sheet(sheetId);
        if (!Array.isArray(coordinates) || coordinates.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxCells) throw new Error("Rule viewport exceeds its cell budget.");
        for (const coordinate of coordinates) this.engine.tileId(sheetId, coordinate.row, coordinate.column);
        const sheet = this.formulas.workbook.sheets.find(sheet => sheet.sheetId === sheetId)!;
        const sampled = new Map<string, WorkbookScaleStatistics>();
        const relevant = [...candidate ? [] : sheet.conditionalRules ?? [], ...sheet.dataValidations ?? []].filter(rule=>rule.ranges.some(r=>
            coordinates.some(c=>c.row>=r.from.row && c.row<=r.to.row && c.column>=r.from.column && c.column<=r.to.column)));
        const watch = relevant.flatMap(rule => rule.ranges.map(range => ({ sheetId, ...range })));
        return this.background(watch, signal, async task => {
        const areas: import("../reference.js").WorkbookReferenceArea[] = coordinates.map(coordinate => ({ sheetId, from: coordinate, to: coordinate }));
        const intersects = (rule: { readonly ranges: readonly import("../../runtime.js").DeepReadonly<import("../../contracts/workbook.js").WorkbookRange>[] }, coordinate: { readonly row: number; readonly column: number }): boolean => rule.ranges.some(range => coordinate.row >= range.from.row && coordinate.row <= range.to.row && coordinate.column >= range.from.column && coordinate.column <= range.to.column);
        for (const rule of relevant) {
            const matched = coordinates.filter(coordinate => intersects(rule, coordinate));
            if (!matched.length) continue;
            if (rule.kind === "colorScale") {
                if (rangeSize(rule.ranges) > 32768)
                    sampled.set(rule.ruleId, await this.streamedScale(sheetId, "color:" + rule.ruleId, rule.ranges,
                        rule.stops.flatMap(stop => stop.kind === "percentile" ? [stop.value] : []), task, budget));
                else for (const range of rule.ranges) areas.push({ sheetId, from: range.from, to: range.to });
            }
            const expressions = "expression" in rule ? [rule.expression] : "formulas" in rule ? rule.formulas : rule.kind === "colorScale" ? rule.stops.flatMap(stop => stop.kind === "formula" ? [stop.expression] : []) : [];
            for (const coordinate of rule.kind === "colorScale" ? [rule.origin] : matched) for (const expression of expressions) {
                const relocated = copyFormula(expression, rule.origin, coordinate);
                workbookExpressionDependencies(this.formulas, parseFormula(relocated, coordinate), { sheetId, ...coordinate }, budget.hooks.step, area => areas.push(area));
            }
        }
        // Rules and candidate expressions can refer to formulas outside the
        // requested cells. Admit their complete upstream closure, not dependents.
        const plan = this.formulas.planRuleRead(areas, budget.hooks.step, candidate && { at: { sheetId, ...coordinates[0]! }, cell: candidate });
        for (const area of plan.inputs) areas.push(area);
        const unique = new Map<string, typeof areas[number]>();
        for (const area of areas) unique.set(areaKey(area), area);
        let cells = 0;
        for (const area of unique.values()) {
            cells += (area.to.row - area.from.row + 1) * (area.to.column - area.from.column + 1);
            if (cells > DEFAULT_WORKBOOK_RULE_LIMITS.maxValues) throw new Error("Rule dependency range exceeds its value budget.");
        }
        const required = [...unique.values()];
        task.watch(required);
        // stopIfTrue decisions must survive the subsequent visual tile loads.
        visualTask?.watch(watch.concat(required));
        await this.loadAreas(required);
        const source = plan.values(), model = source.view;
        task.guard();
        const result = await readWorkbookRules(source, { ...DEFAULT_WORKBOOK_RULE_LIMITS, documentId: model.documentId, revision: model.revision, sheetId, coordinates, includeCurrent: true },
            { yield: () => task.checkpoint(), scaleStatistics: sampled, ...(signal ? { signal } : {}) }, budget);
        task.guard();
        return result;
        });
    }
    async editDefinedName(action: WorkbookNameEdit): Promise<string | undefined> {
        const owned = ownWorkbookRecord(action);
        if (this.options.actorKind === "agent") {
            const sheetId = owned.kind === "define" && owned.definition.sheetId || this.engine.shared.sheets[0]!.sheetId;
            await this.proposeStructure({ kind: "definedName", sheetId, edit: owned });
            return;
        }
        return this.mutate(() => this.editDefinedNameNow(owned));
    }
    private async editDefinedNameNow(action: WorkbookNameEdit): Promise<string | undefined> {
        const plan = editName(this.catalog(), action, () => this.appearanceId("defined-name"));
        const grouped = !!this.collecting;
        const apply = (catalog: WorkbookCatalog) => {
            if (!grouped) return plan.catalog;
            return editName(catalog, action, () => plan.nameId!).catalog;
        };
        await this.structuralEdit(apply, at => at.cell.formula ? {
            ...at, cell: { ...at.cell, formula: plan.rewrite(at.cell.formula, at.sheetId, at) },
        } : at, { kind: "formulas" });
        return plan.nameId;
    }
    async editTable(sheetId: string, input: WorkbookTableEdit): Promise<string | undefined> {
        const edit = tableEditSchema.parse(input);
        if (this.options.actorKind === "agent") {
            const version = edit.kind === "create" ? undefined : this.engine.sheet(sheetId).tableVersions?.[edit.tableId] ?? null;
            await this.proposeStructure({ kind: "table", sheetId, edit: edit.kind === "create" ? edit : { ...edit, version } });
            return;
        }
        return this.mutate(() => this.editTableNow(sheetId, edit));
    }
    private async editTableNow(sheetId: string, edit: WorkbookTableEdit, supplied: readonly WorkbookCellOperationValue[] = []): Promise<string> {
        this.engine.sheet(sheetId);
        const plan = await planTable(this.catalog(), sheetId, edit, (id, row, col) => this.getCell(id, row, col),
            () => this.appearanceId("table"), supplied);
        await this.structuralEdit(plan.change, plan.transform, plan.transform ? { kind: "formulas" } : undefined, () => plan.cells, plan.plans);
        return plan.tableId;
    }
    async recalculate(sheetId?: string, signal?: KernelAbortSignal): Promise<number> {
        if (sheetId !== undefined) this.engine.sheet(sheetId);
        const areas = this.engine.shared.sheets.filter(sheet => sheetId === undefined || sheet.sheetId === sheetId)
            .map(sheet => ({ sheetId: sheet.sheetId, from: { row: 0, column: 0 }, to: { row: sheet.rowCount - 1, column: sheet.columnCount - 1 } }));
        return this.background(areas, signal, async task => {
            const targets = this.formulas.formulaLocations(areas);
            const dependencies = this.formulas.requiredAreas(targets, "upstream");
            task.watch(dependencies);
            const updates = await this.formulas.prepareRecalculation(targets, task, required => this.loadAreas(required));
            return this.mutate(async () => {
                task.guard();
                this.formulas.publishRange(updates);
                const ids = [...new Set(updates.map(({ at }) => workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5)))];
                if (ids.length) {
                    this.engine.revision++;
                    this.viewRevision++;
                    this.listeners.forEach(listener => listener(ids));
                }
                return updates.filter(item => item.result).length;
            });
        });
    }
    async readCalculatedCells(): Promise<readonly import("../reference.js").WorkbookReferenceLocation[]> { return this.formulas.changedCells(); }
    async clearFilter(sheetId: string): Promise<void> { await this.applyFilter(sheetId, null); }
    async readFilterState(sheetId: string): Promise<WorkbookFilterRecord | undefined> { return this.filterState.record(sheetId); }
    private filterOperation(sheetId: string, state: WorkbookFilterState): OpEnvelope {
        const sheet = this.engine.sheet(sheetId), chunkId = sheet.tileIds[0] ?? workbookTileId(sheetId, 0, 0);
        return { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "map-set", nodeId: sheetId, key: "filter", value: { sheetId, state: state as unknown as KernelValue } } };
    }
    private async setFilterState(sheetId: string, state: WorkbookFilterState, bitmap?: BitSet, task?: RangeTask): Promise<void> { const previous = this.filterState.record(sheetId)?.opId, before = this.filterState.effective(sheetId), op = this.filterOperation(sheetId, state); await this.acceptOperations([op], true, undefined, task, bitmap); this.undoSteps.push([{ sheetId, row: 0, column: 0, before: { value: null }, after: { value: null }, filterChange: { before, after: state }, stamp: op, ...(previous ? { beforeStamp: previous } : {}) }]); this.redoSteps.length = 0; }
    private validateFilterOperation(op: OpEnvelope, prepared = false) {
        if (op.payload.kind !== "map-set")
            throw new Error("Invalid filter operation.");
        const value = op.payload.value as unknown as {
            sheetId: string;
            state: WorkbookFilterState;
        };
        if (!value || Object.keys(value).sort().join() !== "sheetId,state" || typeof value.sheetId !== "string" || op.chunkId !== (this.engine.sheet(value.sheetId).tileIds[0] ?? workbookTileId(value.sheetId, 0, 0)))
            throw new Error("Invalid filter scope.");
        if (!prepared) validateWorkbookFilterState(value.state);
        return value;
    }
    async sortRange(range: WorkbookSheetRange, column: number | readonly SortColumn[], descending = false, signal?: KernelAbortSignal): Promise<void> {
        const area = checkRange(this.engine, range, true), sheet = this.engine.sheet(area.sheetId);
        const keys = typeof column === "number" ? [{ column, descending }] : column.map(key => ({ ...key }));
        const layout = resolveWorkbookSortLayout({ merges: workbookSheetMetadata(sheet).merges }, { from: area.from, to: area.to });
        return this.background([area], signal, async task => {
            const sources = new SortSources(), scan = this.scan;
            const capture: TileScanner = async function* (range, operation, start) {
                for await (const slice of scan(range, operation, start)) {
                    if (slice.tile) sources.capture(slice.id, slice.tile, area.to.column + 1);
                    yield slice;
                }
            };
            const order = await rowPermutation(this.engine, area, keys, layout.rowsPerRecord, capture, task, this.options.hostLocale ?? this.engine.shared.locale ?? "zh-CN");
            task.guard();
            if (order.some((row, i) => row !== area.from.row + i))
                await this.commitRange({ kind: "sort", range: area, rows: encodeWords(order) }, task, sources);
        });
    }
    async copyRangeCells(range: WorkbookSheetRange): Promise<readonly WorkbookCell[]> {
        const area = checkRange(this.engine, range, true);
        if (sizeOf(area) > 100000) throw new DocumentError("ResourceLimitExceeded", "Selection exceeds the clipboard cell budget.");
        return this.background([area], undefined, async task => {
            const result = new Array<WorkbookCell>(sizeOf(area));
            const width = area.to.column - area.from.column + 1;
            for await (const { tile, row, endRow, column, endColumn } of this.scan(area, task)) {
                for (let r = row; r < endRow; r++) for (let c = column; c < endColumn; c++)
                    result[(r - area.from.row) * width + c - area.from.column] = tile ?
                        readTileCell(tile, tileOffset(r, c), this.engine.strings) : { value: null };
            }
            return result;
        });
    }
    async cutRange(range: WorkbookSheetRange, target: WorkbookPasteTarget): Promise<void> {
        const area = checkRange(this.engine, range, true), destination = { ...target };
        await this.mutate(() => this.transferRangeNow(area, destination, true, {}));
    }
    async pasteGrid(target: WorkbookPasteTarget, input: WorkbookGridPaste, options: WorkbookPasteOptions = {}): Promise<void> {
        const { rows, columns } = input, { sheetId, row, column } = target, mode = options.mode ?? "all", skip = !!options.skipBlanks;
        if (!["all", "values", "formulas", "formats"].includes(mode)) throw new DocumentError("InvalidOperation", "外部表格中没有内部规则或批注。");
        if (![rows, columns].every(n => Number.isSafeInteger(n) && n > 0) || rows * columns > 100000 ||
            input.cells.length > rows * columns || input.styles.length > 4096 || input.merges.length > rows * columns / 2)
            throw new DocumentError("ResourceLimitExceeded", "Clipboard table exceeds its cell or style budget.");
        const area = checkRange(this.engine, { sheetId, from: { row, column }, to: { row: row + rows - 1, column: column + columns - 1 } });
        const grid = new Map<number, WorkbookGridPaste["cells"][number]>();
        const index = (r: number, c: number) => {
            if (!Number.isInteger(r) || !Number.isInteger(c) || r < 0 || r >= rows || c < 0 || c >= columns)
                throw new DocumentError("InvalidOperation", "Clipboard cell lies outside the supplied table.");
            return r * columns + c;
        };
        const css = input.styles.map(style => workbookCssDeclarations(normalizeWorkbookProperties(style)));
        for (const cell of input.cells) {
            const id = index(cell.row, cell.column);
            checkWorkbookCell({ value: cell.value });
            if (grid.has(id) || cell.style !== undefined && !Number.isInteger(cell.style) || cell.style !== undefined && css[cell.style] === undefined)
                throw new DocumentError("InvalidOperation", "Invalid clipboard cell or style index.");
            grid.set(id, { ...cell });
        }
        const used = new Uint8Array(rows * columns);
        const merges = input.merges.map(({ from, to }) => {
            index(from.row, from.column); index(to.row, to.column);
            if (from.row > to.row || from.column > to.column || from.row === to.row && from.column === to.column)
                throw new DocumentError("InvalidOperation", "Invalid clipboard merge bounds.");
            for (let r = from.row; r <= to.row; r++) for (let c = from.column; c <= to.column; c++) {
                const id = index(r, c);
                if (used[id] || (r !== from.row || c !== from.column) && grid.get(id)?.value != null)
                    throw new DocumentError("InvalidOperation", "Overlapping or occupied clipboard merge.");
                used[id] = 1;
            }
            return { from: { row: row + from.row, column: column + from.column }, to: { row: row + to.row, column: column + to.column } };
        });
        await this.mutate(async () => {
            const cells = await this.rangeCells([area], 100000), before = this.catalog(), styles = [...before.styles!];
            const needsStyle = mode === "all" || mode === "formats";
            const ids = new Map(styles.map((value, id) => [workbookStyleKey(value), id]));
            const palette = needsStyle ? css.map(value => {
                if (!value) return 0;
                const entry = { css: value }, key = workbookStyleKey(entry);
                let id = ids.get(key);
                if (id === undefined) { id = styles.length; ids.set(key, id); styles.push(entry); }
                return id;
            }) : [];
            const edits = cells.flatMap((at, id) => {
                const item = grid.get(id), value = item?.value ?? null;
                if (!item && !used[id] || skip && value === null && !used[id]) return [];
                const styleId = needsStyle && item?.style !== undefined ? palette[item.style]! : at.cell.styleId ?? 0;
                return [{ ...at, cell: mode === "formats" ? { ...at.cell, styleId } : { value, styleId } }];
            });
            const sheet = this.engine.sheet(sheetId), metadata = workbookSheetMetadata(sheet);
            const changeMerges = needsStyle && (merges.length > 0 || metadata.merges.some(item => overlap(item, area)));
            if (changeMerges) {
                const retained = metadata.merges.filter(item => !encloses(area, item));
                if (retained.some(item => overlap(item, area))) throw new DocumentError("InvalidOperation", "目标包含不完整的合并单元格。");
                metadata.merges = [...retained, ...merges];
            }
            if (changeMerges || styles.length !== before.styles!.length)
                await this.structuralEdit(catalog => ({ ...catalog, styles, ...(changeMerges ? { sheets: catalog.sheets.map(record =>
                    record.sheetId === sheetId ? { ...record, metadata: metadata as unknown as KernelValue } : record) } : {}) }),
                    undefined, undefined, () => edits);
            else if (edits.length) await this.applyCellEdits(edits, {}, 100000);
        });
    }
    async pasteRange(range: WorkbookSheetRange, target: WorkbookPasteTarget, options: WorkbookPasteOptions = {},
        snapshot?: readonly WorkbookCell[]): Promise<void> {
        const area = checkRange(this.engine, range, true), destination = { ...target }, settings = { ...options };
        if (snapshot && (snapshot.length > 100000 || snapshot.length !== sizeOf(area))) throw new Error("Invalid clipboard snapshot.");
        const owned = snapshot?.map(cell => { checkWorkbookCell(cell); return { ...cell }; });
        await this.mutate(() => this.transferRangeNow(area, destination, false, settings, owned));
    }
    private async transferRangeNow(source: WorkbookSheetRange, target: WorkbookPasteTarget, cut: boolean,
        options: WorkbookPasteOptions, snapshot?: readonly WorkbookCell[]): Promise<void> {
        const mode = options.mode ?? "all";
        if (!["all", "values", "formulas", "formats", "comments", "validations", "rules"].includes(mode))
            throw new DocumentError("InvalidOperation", "Invalid paste mode.");
        if (sizeOf(source) > 100000) throw new DocumentError("ResourceLimitExceeded", "Selection exceeds the clipboard cell budget.");
        const destination = checkRange(this.engine, destinationArea(source, target), true);
        if (cut && source.sheetId === target.sheetId && source.from.row === target.row && source.from.column === target.column) return;
        const before = this.catalog(), plan = planContentTransfer(before, source, target, cut, options, () => this.appearanceId("copied"));
        const edits = new Map<string, WorkbookCellOperationValue>();
        const put = (at: WorkbookCellOperationValue) => edits.set(cellKey(at.sheetId, at.row, at.column), at);
        if (!["comments", "validations", "rules"].includes(mode)) {
            const cells = snapshot ?? (await this.rangeCells([source], 100000, true)).map(item => item.cell);
            const previous = await this.rangeCells([destination], 100000, true);
            const width = source.to.column - source.from.column + 1;
            if (cut) for (let row = source.from.row; row <= source.to.row; row++) for (let column = source.from.column; column <= source.to.column; column++)
                put({ sheetId: source.sheetId, row, column, cell: { value: null } });
            for (const [index, old] of previous.entries()) {
                const original = cells[index]!;
                if (options.skipBlanks && original.value === null && !original.formula) continue;
                const from = { row: source.from.row + Math.floor(index / width), column: source.from.column + index % width };
                const styleId = mode === "all" || mode === "formats" ? original.styleId ?? 0 : old.cell.styleId ?? 0;
                const cell = mode === "formats" ? { ...old.cell, styleId } :
                    original.formula && mode !== "values" ? { value: null, formula: plan.rewrite(original.formula, from), styleId } :
                    { value: original.value, ...(original.error ? { error: true } : {}), styleId };
                put({ ...old, cell });
            }
        }
        if (cut) {
            for (const formula of before.formulaIndex) {
                if (formula.sheetId === source.sheetId && containsPoint(source, formula) ||
                    formula.sheetId === destination.sheetId && containsPoint(destination, formula)) continue;
                const owner = plan.sheets.find(sheet => sheet.sheetId === formula.sheetId)!;
                const expression = plan.rewrite(formula.expression, formula, owner, formula, owner);
                if (expression === formula.expression) continue;
                const cell = await this.getCell(formula.sheetId, formula.row, formula.column);
                put({ sheetId: formula.sheetId, row: formula.row, column: formula.column, cell: { ...cell, formula: expression } });
            }
        }
        const catalog = mode === "all" && options.drawings !== false ?
            this.withTransferredDrawings(plan.catalog, source.sheetId, { source, target, cut }) : plan.catalog;
        if (catalog !== before) await this.structuralEdit(() => catalog, undefined, undefined, () => [...edits.values()]);
        else if (edits.size) await this.applyCellEdits([...edits.values()], {}, 250000);
    }
    async undo(): Promise<void> { return this.mutate(() => this.undoNow()); }
    private async undoNow(): Promise<void> {
        const edits = this.undoSteps.pop();
        if (!edits)
            return;
        const inverse = [...edits].reverse();
        try { await this.compensateBatch(inverse, false); } catch (error) { this.undoSteps.push(edits); throw error; }
        this.redoSteps.push(inverse.reverse());
    }
    async redo(): Promise<void> { return this.mutate(() => this.redoNow()); }
    private async redoNow(): Promise<void> {
        const edits = this.redoSteps.pop();
        if (!edits)
            return;
        try { await this.compensateBatch(edits, true); } catch (error) { this.redoSteps.push(edits); throw error; }
        this.undoSteps.push(edits);
    }
    private async compensateBatch(edits: Edit[], redo: boolean): Promise<void> {
        const decision = edits[0];
        if (decision?.rangePlan && edits.every(edit => edit.rangePlan)) {
            await this.acceptOperations(edits.map((edit, index) => this.rangeOperation({
                kind: "toggle", ...edit.rangePlan!, active: redo,
            }, index)));
            return;
        }
        if (decision?.rejected) {
            const branch = decision.rejected[0]!.branchId as `sug:${string}`;
            if (redo) await this.reviewNow(branch, false, decision.rejected.map(op => this.stampKey(op.opId)), false);
            else {
                // Closed identities are permanent. A human restoring a rejected
                // proposal issues fresh suggestion identities in the same branch.
                const restored = decision.rejected.map(op => ({ ...op, actorKind: "human" as const,
                    opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock }));
                await this.acceptOperations(restored);
                decision.rejected = restored;
            }
            return;
        }
        const catalog = edits.find(edit => edit.catalogChange);
        const current = partStamp(this.sharedStyles.catalogStamp, catalog?.catalogChange?.part);
        if (catalog?.stamp && current && !this.matchesStamp(current.opId, catalog.stamp.opId)) return;
        const targetCatalog = catalog?.catalogChange ? (redo ? catalog.catalogChange.after : catalog.catalogChange.before) : undefined;
        const ordered = edits.filter(edit => edit.catalogChange || !targetCatalog || targetCatalog.sheets.some(sheet => sheet.sheetId === edit.sheetId)).sort((a, b) => Number(!!b.catalogChange) - Number(!!a.catalogChange));
        // Save the physical predecessor once. A displayed value may belong to
        // a reversible range, and copying it into the log would mask its undo.
        if (!redo) {
            const bases = new Map<string, ColumnarTile>();
            const first = ordered.reduce<OpEnvelope | undefined>((min, { stamp }) =>
                stamp && (!min || stamp.clock < min.clock) ? stamp : min, undefined);
            for (const edit of ordered) {
                const op = edit.stamp;
                if (!op || edit.physicalBefore || edit.catalogChange || edit.rangePlan || edit.axisChange || edit.filterChange ||
                    !this.journal.winner(op.chunkId, edit.row, edit.column)) continue;
                let tile = bases.get(op.chunkId);
                if (!tile) bases.set(op.chunkId, tile = await this.readRangeBase(op.chunkId, first));
                const at = tileOffset(edit.row, edit.column), prior = tile.clocks.get(at);
                edit.physicalBefore = { cell: readTileCell(tile, at, this.engine.strings), source: prior?.source !== undefined ?
                    prior.source : prior ? [prior.clock, prior.actor, prior.seq] : null };
            }
        }
        const prepared = ordered.map(edit => ({ edit, op: this.compensation(edit, redo ? edit.after : edit.before) })).filter((entry): entry is { edit: Edit; op: OpEnvelope } => entry.op !== undefined);
        if (!prepared.length) return;
        // Undo can reclaim a former header edited by a peer. Restore its
        // constant title in this same batch and retain the peer value for redo.
        const reclaimed = new Map<string, Edit>();
        if (targetCatalog && catalog?.catalogChange?.part !== "appearance") {
            const claims = this.headerClaims(this.engine.shared, targetCatalog);
            for (const { edit, op } of prepared) if (op.payload.kind === "map-set" && op.payload.key === "cell")
                claims.delete(cellKey(edit.sheetId, edit.row, edit.column));
            if (claims.size && workbookAxisTransition(this.engine.shared.axisEdits ?? [], targetCatalog.axisEdits).length)
                await this.projectHeaders(targetCatalog, claims, []);
            for (const [key, claim] of claims) {
                const { sheetId, row, column, name, id } = claim;
                const cell = claim.cell ?? await this.getCell(sheetId, row, column);
                if (!cell.formula && !cell.error && cell.value === name) continue;
                const stamp = this.engine.tiles.get(id)?.clocks.get(tileOffset(row, column));
                const peer = claim.winner ?? (stamp && { opId: stamp, clock: stamp.clock });
                const title = { value: name, ...(cell.styleId ? { styleId: cell.styleId } : {}) };
                const edit: Edit = { sheetId, row, column, before: redo ? cell : title, after: redo ? title : cell,
                    ...(peer ? redo ? { beforeStamp: peer.opId } : { originalStamp: peer } : {}) };
                prepared.push({ edit, op: this.compensation(edit, title)! });
                reclaimed.set(key, edit);
            }
        }
        const packed = packWorkbookCellOperations(prepared.map(entry => entry.op)); for (const entry of prepared) entry.op = packed.replacement.get(entry.op) ?? entry.op;
        await this.acceptOperations(packed.operations, true, catalog ? packed.operations[0] : undefined);
        // A second peer write replaces the previous preimage at this address.
        if (reclaimed.size) {
            for (const [i, edit] of edits.entries()) {
                if (edit.catalogChange || edit.rangePlan || edit.axisChange || edit.filterChange) continue;
                const key = cellKey(edit.sheetId, edit.row, edit.column), replacement = reclaimed.get(key);
                if (replacement) { edits[i] = replacement; reclaimed.delete(key); }
            }
            edits.push(...reclaimed.values());
        }
        for (const entry of prepared) { const restored = redo ? entry.edit.originalStamp?.opId : entry.edit.beforeStamp; if (entry.edit.catalogChange || entry.edit.axisChange || entry.edit.filterChange || entry.edit.rangePlan) this.restoredIdentities.set(this.stampKey(entry.op.opId), restored); else this.restoredCellIdentities.set(this.stampKey(entry.op.opId) + "\0" + cellKey(entry.edit.sheetId, entry.edit.row, entry.edit.column), restored); entry.edit.stamp = entry.op; }
    }
    private compensation(edit: Edit, cell: WorkbookCell): OpEnvelope | undefined {
        if (!edit.originalStamp && edit.stamp) edit.originalStamp = { opId: edit.stamp.opId, clock: edit.stamp.clock };
        if (edit.rangePlan) {
            const op = this.rangeOperation({ kind: "toggle", ...edit.rangePlan, active: cell === edit.after }, this.sequence - this.publishedSequence);
            this.sequence = op.opId.seq; this.clock = op.clock;
            return op;
        }
        if (edit.catalogChange) return this.catalogOperation(cell === edit.before ? edit.catalogChange.before : edit.catalogChange.after, edit.catalogChange.part, edit.catalogChange.axisOnly);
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
        const stamp = this.engine.tiles.get(workbookTileId(edit.sheetId, edit.row >>> 8, edit.column >>> 5))?.clocks.get(tileOffset(edit.row, edit.column));
        const rangeWrite = this.journal.winner(workbookTileId(edit.sheetId, edit.row >>> 8, edit.column >>> 5), edit.row, edit.column);
        if (rangeWrite && edit.stamp && winsCell(rangeWrite, { clock: edit.stamp.clock, ...edit.stamp.opId })) return;
        if (edit.stamp && stamp && this.canonicalCellStamp(stamp, edit) !== this.canonicalCellStamp(edit.stamp.opId, edit))
            return;
        const { sheetId, row, column, originalStamp } = edit, chunkId = workbookTileId(sheetId, row >>> 8, column >>> 5);
        const restored = cell === edit.before ? edit.physicalBefore : originalStamp && this.journal.has(chunkId) ?
            { cell, source: [originalStamp.clock, originalStamp.opId.actor, originalStamp.opId.seq] } : undefined;
        return { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId,
            branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: `${row}.${column}`, key: "cell",
                value: { sheetId, row, column, ...(restored ?? { cell }) } as unknown as KernelValue } };
    }
    private proposalOrigin(): WorkbookProposalOrigin {
        return this.currentOrigin ??= { axes: this.sharedStyles.axisEdits ?? [], sheets: this.sharedStyles.sheets.map(({ sheetId, name }) => ({ sheetId, name })) };
    }
    private projectProposal(op: OpEnvelope): WorkbookSuggestionAnchor {
        const origin = this.origins.get(this.stampKey(op.opId)) ?? this.proposalOrigin();
        return rebaseSuggestion(op, origin, this.sharedStyles);
    }
    async readSuggestionAnchor(branch: `sug:${string}`, hunk: string): Promise<WorkbookSuggestionAnchor | undefined> {
        this.check();
        const op = this.overlays.get(branch)?.get(hunk);
        if (!op) return;
        const mapped = this.projectProposal(op);
        return { ...mapped, operation: ownOperation(mapped.operation) };
    }
    private withTransferredDrawings(catalog: WorkbookCatalog, sourceId: string, command: DrawingTransfer): WorkbookCatalog {
        const data = this.engine.shared;
        const native = data.nativeMetadata as unknown as import("../../contracts/workbook.js").WorkbookMetadata;
        if (typeof command.source !== "string" && !native?.objects?.length) return catalog;
        const projected = projectWorkbookDisplayMetadata(data, this.manifest.documentId, this.viewRevision, this.themeCss);
        return transferDrawings(catalog, this.engine, projected.workbook as import("../../contracts/workbook.js").WorkbookMetadata,
            sourceId, command, () => this.appearanceId("drawing"));
    }
    transferDrawing(sheetId: string, nodeId: string, target: WorkbookPasteTarget, cut = false): Promise<void> {
        const command = { kind: "transferDrawing", sheetId, nodeId, target: { ...target }, cut } as const;
        if (this.options.actorKind === "agent") return this.proposeStructure(command);
        return this.mutate(() => this.transferDrawingNow(sheetId, nodeId, command.target, cut));
    }
    private transferDrawingNow(sheetId: string, source: string, target: WorkbookPasteTarget, cut: boolean): Promise<void> {
        this.engine.queryAxisPosition(target.sheetId, target.row, target.column);
        return this.structuralEdit(catalog => this.withTransferredDrawings(catalog, sheetId, { source, target, cut }));
    }
    editDrawing(sheetId: string, input: WorkbookDrawingEdit): Promise<void> {
        const edit = drawingEditSchema.parse(input);
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "drawing", sheetId, edit });
        return this.mutate(() => this.editDrawingNow(sheetId, edit));
    }
    private editDrawingNow(sheetId: string, edit: WorkbookDrawingEdit): Promise<void> {
        return this.structuralEdit(catalog => {
            const snapshot = projectWorkbookDisplayMetadata(this.sharedStyles, this.manifest.documentId, this.viewRevision, this.themeCss);
            return editWorkbookDrawing(catalog, this.engine, snapshot.workbook as import("../../contracts/workbook.js").WorkbookMetadata,
                sheetId, edit, this.appearanceId("drawing"));
        });
    }
    editHyperlink(sheetId: string, input: WorkbookHyperlinkEdit): Promise<void> {
        const edit = hyperlinkEditSchema.parse(input);
        if (this.options.actorKind === "agent") return this.proposeStructure({ kind: "hyperlink", sheetId, edit });
        return this.mutate(() => this.structuralEdit(catalog => editWorkbookLink(catalog, this.engine.shared, sheetId, edit)));
    }
    editComment(sheetId:string, input:WorkbookCommentEdit):Promise<void> {
        const command = {kind:"comment",sheetId,edit:commentEditSchema.parse(input)} as const;
        if (this.options.actorKind === "agent") return this.proposeStructure(command);
        return this.mutate(()=>this.structuralEdit(catalog=>editWorkbookComments(catalog,command)));
    }
    proposeStructure(input: WorkbookStructureCommand, options: WorkbookStructureProposalOptions = {}): Promise<void> {
        const command = structureCommand(input), run = options.agentRunId ?? this.options.actorId;
        const branchId = options.branchId ?? `sug:${run}`;
        return this.mutate(async () => {
            this.engine.sheet(command.sheetId);
            const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock,
                branchId, actorKind: this.options.actorKind ?? "human", agentRunId: run, chunkId: workbookTileId(command.sheetId, 0, 0),
                payload: { kind: "map-set", nodeId: command.sheetId, key: "structure", value: command as unknown as KernelValue } };
            await this.acceptOperations([op]);
        });
    }
    /** Re-plan typed intent against the reviewed workbook. A proposal never
     * supplies a trusted catalog, source part, or executable transaction. */
    private async collectStructure(command: WorkbookStructureCommand): Promise<void> {
        switch (command.kind) {
            case "definedName": {
                if (command.edit.kind === "delete") await this.editDefinedNameNow(command.edit);
                else {
                    const {nameId, ...definition} = command.edit.definition;
                    await this.editDefinedNameNow({ kind: "define", definition: { ...definition, ...(nameId ? {nameId} : {}) } });
                }
                return;
            }
            case "table": await this.editTableNow(command.sheetId, command.edit); return;
            case "transferDrawing": return this.transferDrawingNow(command.sheetId, command.nodeId, command.target, command.cut);
            case "drawing": return this.editDrawingNow(command.sheetId, command.edit);
            case "hyperlink": return this.structuralEdit(catalog => editWorkbookLink(catalog, this.engine.shared, command.sheetId, command.edit));
            case "rules":return this.structuralEdit(catalog=>changeRule(catalog,command.sheetId,command.edit));
            case "print":return this.structuralEdit(catalog=>changePrint(catalog,command.sheetId,command.print,command.version));
            case "comment": return this.structuralEdit(catalog=>editWorkbookComments(catalog,command));
            case "axis": return this.changeAxisNow(command.sheetId, command.axis, command.action, command.index, command.count, command.formatSource);
            case "merge": return this.changeMergeNow({ sheetId: command.sheetId, ...command.range }, command.merge, command.coveredContent, command.center);
            case "freeze": return this.setFreezeNow(command.sheetId, command.rows, command.columns);
            case "rename": return this.changeSheetNow(command.sheetId, command.name, command.visibility);
            case "deleteSheet": return this.changeSheetNow(command.sheetId);
            case "addSheet": await this.addSheetNow(command.newSheetId, command.name, command.beforeSheetId); return;
            case "copySheet": await this.copySheetNow(command.sheetId, command.name, command.newSheetId, command); return;
            case "axisHidden": return this.setAxisHiddenNow(command.sheetId, command.axis, command.indices, command.hidden);
            case "moveSheet": return this.moveSheetNow(command.sheetId, command.beforeSheetId);
            case "visibility": return this.setSheetVisibilityNow(command.sheetId, command.visibility);
        }
    }
    private async reviewStructure(selected: readonly OpEnvelope[]): Promise<void> {
        const steps: StructuralStep[] = [], cells: WorkbookCellOperationValue[] = [];
        this.collecting = steps;
        try {
            for (const original of selected) {
                const anchor = this.projectProposal(original);
                if (anchor.state !== "ready") throw new DocumentError("RevisionConflict", "A suggestion needs reanchoring.");
                const op = anchor.operation, p = op.payload;
                if (p.kind !== "map-set") throw new Error("Unsupported structural proposal.");
                if (p.key === "structure") await this.collectStructure(structureProposal(op));
                else if (p.key === "cell") {
                    const value = p.value as unknown as WorkbookCellOperationValue;
                    await this.getCell(value.sheetId, value.row, value.column);
                    this.checkProposalStamp(op, value);
                    cells.push(value);
                } else if (p.key === "filter") {
                    const { sheetId, state } = p.value as unknown as { sheetId: string; state: WorkbookFilterState };
                    steps.push({ change: catalog => ({ ...catalog, filterOverrides: { ...catalog.filterOverrides, [sheetId]: { state } } }) });
                } else throw new Error("Unsupported structural proposal.");
            }
        } finally { this.collecting = undefined; }
        if (cells.length) steps.unshift({ change: catalog => catalog, extraCells: () => cells });
        await this.commitStructure(steps, selected);
    }
    private checkProposalStamp(op: OpEnvelope, value: WorkbookCellOperationValue): void {
        if (changedHeader(this.engine.sheet(value.sheetId), value))
            throw new DocumentError("RevisionConflict", "The suggested cell is now a table header.");
        const expected = op.condition?.previous;
        if (expected === undefined) return;
        const winner = WorkbookKernelSession.loadedCellVersion(this, op.chunkId, value.row, value.column);
        if (expected === null ? !!winner : expected.actor !== winner?.actor || expected.seq !== winner.seq)
            throw new DocumentError("RevisionConflict", "The suggested cell was edited.");
    }
    suggestions(branchId?: BranchId): readonly OpEnvelope[] {
        const project = (op: OpEnvelope) => ownOperation(this.projectProposal(op).operation);
        if (branchId) return Array.from(this.overlays.get(branchId)?.values() ?? [], project);
        return [...this.overlays.values()].flatMap(branch => Array.from(branch.values(), project));
    }
    acceptBranch(branch: `sug:${string}`): Promise<void> { return this.reviewSuggestions(branch, true); }
    rejectBranch(branch: `sug:${string}`): Promise<void> { return this.reviewSuggestions(branch, false); }
    acceptHunk(branch: `sug:${string}`, id: string): Promise<void> { return this.reviewSuggestions(branch, true, [id]); }
    rejectHunk(branch: `sug:${string}`, id: string): Promise<void> { return this.reviewSuggestions(branch, false, [id]); }
    reviewSuggestions(branch: `sug:${string}`, accept: boolean, ids?: readonly string[]): Promise<void> {
        return this.mutate(() => this.reviewNow(branch, accept, ids, true));
    }
    private async reviewNow(branch: `sug:${string}`, accept: boolean, ids: readonly string[] | undefined, record: boolean): Promise<void> {
        if (this.options.actorKind === "agent" && accept) throw new DocumentError("InvalidOperation", "Only a reviewer can decide suggestions.");
        const pending = this.overlays.get(branch);
        if (!pending) return;
        const selected = ids ? [...new Set(ids)].flatMap(id => pending.get(id) ?? []) : [...pending.values()];
        if (ids && ids.length > 1 && ids.length !== selected.length) throw new DocumentError("RevisionConflict", "Review selection changed.");
        if (!selected.length) return;
        if (this.options.actorKind === "agent" && selected.some(op => op.opId.actor !== this.options.actorId))
            throw new DocumentError("InvalidOperation", "An agent may only withdraw its own proposals.");
        if (accept && selected.some(op => op.payload.kind === "map-set" && op.payload.key === "structure"))
            return this.reviewStructure(selected);
        const ops: OpEnvelope[] = [], edits = new Map<string, Edit>(), chunks = new Map<string, string[]>();
        const sequence = this.sequence, clock = this.clock;
        try {
            for (const original of selected) {
                let group = chunks.get(original.chunkId);
                if (!group) chunks.set(original.chunkId, group = []);
                group.push(this.stampKey(original.opId));
                if (!accept) continue;
                const anchor = this.projectProposal(original);
                if (anchor.state !== "ready") throw new DocumentError("RevisionConflict", "A suggestion needs reanchoring.");
                const op = anchor.operation, p = op.payload;
                if (p.kind !== "map-set" || (p.key !== "cell" && p.key !== "filter")) throw new DocumentError("InvalidOperation", "Unsupported proposal.");
                const { condition: _condition, ...proposal } = op;
                const stamp: OpEnvelope = { ...proposal, opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, branchId: "main", actorKind: "human" };
                ops.push(stamp);
                if (p.key === "filter") {
                    const { sheetId, state } = p.value as unknown as { sheetId: string; state: WorkbookFilterState };
                    const beforeStamp = this.filterState.record(sheetId)?.opId;
                    edits.set("filter:" + sheetId, { sheetId, row: 0, column: 0, before: { value: null }, after: { value: null },
                        filterChange: { before: this.filterState.effective(sheetId), after: state }, stamp, ...(beforeStamp ? { beforeStamp } : {}) });
                } else {
                    const value = p.value as unknown as WorkbookCellOperationValue, { sheetId, row, column } = value;
                    const before = await this.getCell(sheetId, row, column);
                    const prior = this.engine.tiles.get(op.chunkId)?.clocks.get(tileOffset(row, column));
                    this.checkProposalStamp(op, value);
                    edits.set("cell:" + cellKey(sheetId, row, column), { ...value, before, after: value.cell, stamp,
                        ...(prior ? { beforeStamp: { actor: prior.actor, seq: prior.seq } } : {}) });
                }
            }
            for (const [chunkId, hunkIds] of chunks) ops.push({
                opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId,
                branchId: "main", actorKind: this.options.actorKind ?? "human", payload: { kind: "suggestion-status", branchId: branch, hunkIds, status: accept ? "accepted" : "rejected" },
            });
            await this.acceptOperations(ops);
        } catch (error) {
            if (this.publishedSequence <= sequence) { this.sequence = sequence; this.clock = clock; }
            throw error;
        }
        // Withdrawing one's own draft retains the existing local undo stack.
        if (record && (accept || selected.some(op => op.opId.actor !== this.options.actorId))) {
            this.undoSteps.push(accept ? [...edits.values()] : [{ rejected: selected, sheetId: "", row: 0, column: 0, before: { value: null }, after: { value: null } }]);
            this.redoSteps.length = 0;
        }
    }
    async revertAgentRun(agentRunId: string): Promise<void> { return this.mutate(() => this.revertAgentRunNow(agentRunId)); }
    private async revertAgentRunNow(agentRunId: string): Promise<void> {
        const selected = new Map<string, Edit>();
        for (const edit of this.agentEdits.get(agentRunId) ?? []) {
            const id = edit.rangePlan ? "range:" + edit.rangePlan.target : edit.catalogChange ? "catalog" : edit.filterChange ? "filter:" + edit.sheetId : "cell:" + cellKey(edit.sheetId, edit.row, edit.column);
            const first = selected.get(id) ?? edit;
            const before = edit.stamp && this.retiredAgentStyles?.has(this.stampKey(edit.stamp.opId)) ? { ...first.before, styleId: 0 } : first.before;
            selected.set(id, { ...edit, before, ...(edit.filterChange && first.filterChange ? { filterChange: { before: first.filterChange.before, after: edit.filterChange.after } } : {}) });
        }
        await this.compensateBatch([...selected.values()], false);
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
                const tileIdentity = /\.t(\d+)\.(\d+)$/.exec(id);
                await this.options.store.commitChunkSnapshot(id, encodeWorkbookTile(createColumnarTile(tileIdentity ? Number(tileIdentity[1]) : (location.row ?? 0) >>> 8, tileIdentity ? Number(tileIdentity[2]) : (location.column ?? 0) >>> 5)), 0);
                await this.options.store.writeChunkDelta(id, encodeOpLogFrame(ops));
            }
            else
                await this.options.store.writeChunkDelta(id, encodeOpLogFrame(ops));
            this.pending.delete(id);
            if (this.pendingCellTiles.delete(id)) this.pendingTileGeneration++;
        }
        // A shift can evict an unflushed source or introduce a destination
        // without a snapshot. Neither membership depends on viewport residency.
        const rangeChunks = this.journal.chunks;
        const ids = new Map(this.engine.shared.sheets.map(sheet => [sheet.sheetId, new Set<string>()]));
        for (const id of Object.keys(this.manifest.chunkIndex)) ids.get(id.slice(0, id.lastIndexOf(".t")))?.add(id);
        for (const id of this.journal.tileIds()) ids.get(id.slice(0, id.lastIndexOf(".t")))?.add(id);
        const workbook = { ...this.engine.shared, calculatedResults: this.formulas.savedResults(),
            ...(rangeChunks.length ? { rangeChunks } : {}), axisSizes: [...this.axisSizes.values()],
            sheets: this.engine.shared.sheets.map(sheet => ({ ...this.filterState.snapshotSheet(sheet), tileIds: [...ids.get(sheet.sheetId)!] })),
            strings: this.engine.strings.snapshot(), styles: this.engine.styles.snapshot(), formulaIndex: this.formulas.formulaIndex(),
            filterOverrides: this.filterState.snapshot() };
        if (this.overlays.size) {
            const origins: WorkbookProposalOrigin[] = [], indexes = new Map<WorkbookProposalOrigin, number>();
            const records: { hunkId: string; chunkId: string; origin: number }[] = [];
            for (const group of this.overlays.values()) for (const [hunkId, op] of group) {
                const source = this.origins.get(hunkId)!;
                let origin = indexes.get(source);
                if (origin === undefined) { origin = origins.length; indexes.set(source, origin); origins.push(source); }
                records.push({ hunkId, chunkId: op.chunkId, origin });
            }
            workbook.pendingStructure = { origins, records };
        } else delete workbook.pendingStructure;
        if (this.retiredAgentStyles?.size) workbook.retiredAgentStyles = [...this.retiredAgentStyles];
        else delete workbook.retiredAgentStyles;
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
        this.restoredIdentities.clear(); this.restoredCellIdentities.clear();
        this.listeners.clear();
        this.presenceListeners.clear();
        this.formulas?.dispose();
        this.engine?.retire();
        this.engine?.tiles.clear();
        this.clean.clear();
        this.journal.dispose();
        this.ruleStats.clear();
        this.origins.clear();
    }
    private check(): void {
        if (this.disposed)
            throw new Error("Workbook session disposed.");
    }
}
export function createWorkbookKernelSession(options: WorkbookKernelSessionOptions): WorkbookKernelSession { return options.clientOptions?.inlineFallback ? new WorkbookKernelSession(options) : createWorkbookWorkerSession(options, options.clientOptions ?? {}); }
export function readWorkbookStyles(tokens: ChunkStyleTokens): WorkbookSharedData {
    const extension = tokens.workbook;
    if (!extension || extension.format !== "doffi-workbook-chunks" || extension.version !== 1)
        throw new Error("Missing workbook shared semantics.");
    const data = extension.data;
    if (!data || typeof data !== "object" || Array.isArray(data))
        throw new Error("Missing workbook styles.");
    const shared = data as unknown as WorkbookSharedData;
    if (!Array.isArray(shared.sheets) || !shared.sheets.length || !Array.isArray(shared.strings) || shared.strings[0] !== "" || !Array.isArray(shared.styles) || !["1900", "1904"].includes(shared.dateSystem))
        throw new Error("Invalid workbook styles.");
    for (const sheet of shared.sheets)
        if (!sheet || typeof sheet.sheetId !== "string" || !Array.isArray(sheet.tileIds) || !Number.isInteger(sheet.rowCount) || sheet.rowCount < 0 || sheet.rowCount > 1048576 || !Number.isInteger(sheet.columnCount) || sheet.columnCount < 0 || sheet.columnCount > 16384)
            throw new Error("Invalid workbook sheet.");
    validateAxisShifts(shared.axisEdits ?? []);
    return shared;
}
function ownOperation(op: OpEnvelope): OpEnvelope {
    const payload = op.payload.kind === "map-set" && op.payload.key === "cells" ? (() => { const value = op.payload.value as { readonly sheetId: string; readonly cells: readonly (readonly KernelValue[])[] }; return { ...op.payload, value: { ...value, cells: value.cells.map(tuple => [...tuple]) } }; })() : op.payload.kind === "map-set" ? { ...op.payload, value: ownWorkbookRecord(op.payload.value) } : op.payload.kind === "suggestion-status" ? { ...op.payload, hunkIds: [...op.payload.hunkIds], ...(op.payload.acceptedOps ? { acceptedOps: op.payload.acceptedOps.map(value => ({ ...value, opId: { ...value.opId } })) } : {}) } : op.payload;
    return { ...op, opId: { ...op.opId }, payload, ...(op.condition ? { condition: ownWorkbookRecord(op.condition as unknown as KernelValue) as unknown as NonNullable<OpEnvelope["condition"]> } : {}) };
}

/** Catalog snapshots own their mutable named-style leaves without serialization. */
function cloneCellStyles(model: WorkbookCellStyles): WorkbookCellStyles {
    return { definitions: model.definitions.map(definition => ({ ...definition, apply: { ...definition.apply } })), names: model.names.map(name => ({ ...name })), bindings: model.bindings.map(binding => ({ ...binding, apply: { ...binding.apply } })) };
}
/** Direct name dependencies and structured-reference owners only. No
 * catalog serialization, recursive equality or unrelated cell hydration. */
function changedBindings(previous: WorkbookSharedData, catalog: WorkbookCatalog): Set<string> {
    const changed = new Set<string>();
    type Name = import("../../contracts/workbook.js").WorkbookDefinedName;
    if (catalog.definedNames !== previous.definedNames) {
        const prior = new Map(((previous.definedNames ?? []) as unknown as Name[]).map(item => [item.nameId, item]));
        for (const name of catalog.definedNames as unknown as Name[]) {
            const old = prior.get(name.nameId);
            if (!old || old.name !== name.name || old.expression !== name.expression || old.sheetId !== name.sheetId ||
                old.origin.row !== name.origin.row || old.origin.column !== name.origin.column) {
                changed.add(name.name.toUpperCase());
                if (old) changed.add(old.name.toUpperCase());
            }
            prior.delete(name.nameId);
        }
        for (const missing of prior.values()) changed.add(missing.name.toUpperCase());
    }
    let tablesChanged = false;
    for (const sheet of catalog.sheets) {
        const old = previous.sheets.find(item => item.sheetId === sheet.sheetId);
        if (old && sheet.metadata === old.metadata && sheet.tableVersions === old.tableVersions) continue;
        const prior = new Map((old ? workbookSheetMetadata(old).tables ?? [] : []).map(table => [table.tableId, table]));
        for (const table of workbookSheetMetadata(sheet).tables ?? []) {
            const oldTable = prior.get(table.tableId);
            if (!oldTable || oldTable.name !== table.name || sheet.tableVersions?.[table.tableId] !== old?.tableVersions?.[table.tableId]) {
                tablesChanged = true;
                changed.add(table.name.toUpperCase());
                if (oldTable) changed.add(oldTable.name.toUpperCase());
            }
            prior.delete(table.tableId);
        }
        for (const table of prior.values()) { tablesChanged = true; changed.add(table.name.toUpperCase()); }
    }
    if (tablesChanged) changed.add("[");
    if (changed.size) {
        const names = catalog.definedNames as unknown as Name[];
        for (let size = 0; size !== changed.size;) {
            size = changed.size;
            for (const item of names) {
                if (changed.has(item.name.toUpperCase())) continue;
                const expression = item.expression.toUpperCase();
                for (const token of changed) if (expression.includes(token)) { changed.add(item.name.toUpperCase()); break; }
            }
        }
    }
    return changed;
}
