import { DocumentError } from "../errors.js";
import type { ColumnarTile, WorkbookCell, WorkbookCellValue } from "./types.js";
import type { RangeTask } from "./range-task.js";
import { createWorkbookScalarKernel, type ScalarResolved } from "../workbook/scalar.js";
import { createFormulaTemplatePool, parseFormula, type FormulaExpression } from "../workbook/formula.js";
import { WorkbookDependencyIndex } from "../workbook/dependency-index.js";
import { workbookExpressionDependencies } from "../workbook/expression-dependencies.js";
import { workbookReferences } from "../workbook/reference.js";
import { createWorkbookNumberFormatter } from "../workbook/number-formatter.js";
import type { WorkbookReferenceArea, WorkbookReferenceLocation } from "../workbook/reference.js";
import type { WorkbookDependencyEntry } from "../workbook/dependency-index.js";
import type { LegacyWorkbookModel, LegacyWorkbookSnapshot, LegacyWorkbookCell } from "../runtime.js";
import type { WorkbookMetadata, WorkbookSheet, WorkbookValue } from "../contracts/workbook.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { CellValueType, workbookTileId } from "./types.js";
import type { WorkbookSharedData } from "./types.js";
import { readTileCell, tileOffset } from "./tile.js";
export interface RangeFormulaUpdate {
    readonly at: WorkbookReferenceLocation;
    readonly expression?: string;
    readonly result?: { readonly value: WorkbookCellValue; readonly error: boolean };
}
interface PreparedUpdate extends RangeFormulaUpdate {
    readonly templateId?: number;
}
interface Formula {
    readonly templateId?: number;
    readonly at: WorkbookReferenceLocation;
    readonly expression: string;
    readonly ast: FormulaExpression;
    readonly areas: WorkbookReferenceArea[];
}
interface Projection {
    readonly tiles: ReadonlyMap<string, ColumnarTile>;
    readonly overrides: Map<string, Formula | null>;
    readonly additions?: WorkbookDependencyIndex;
}
class PendingFormula {
    constructor(readonly at: WorkbookReferenceLocation, readonly expression: string) {}
}
function scalarValue({ value, error }: WorkbookCell): WorkbookValue {
    if (value === null) return { type: "blank" };
    if (error) return { type: "error", value: value as Extract<WorkbookValue, { type: "error" }>["value"] };
    if (typeof value === "number") return { type: "number", value };
    if (typeof value === "boolean") return { type: "boolean", value };
    return { type: "text", value };
}
const key = (at: WorkbookReferenceLocation): string => `${at.sheetId}\0${at.row}\0${at.column}`;
/** The existing scalar grammar/functions, dependency rectangles, date and locale rules
 * read through a columnar model adapter. No HTML package/cell tree is built. */
export class WorkbookFormulaBridge {
    private readonly calculated = new Map<string, RangeFormulaUpdate>();
    private readonly changed = new Map<string, WorkbookReferenceLocation>();
    private readonly changesByTile = new Map<string, Set<number>>();
    tileChanges(id: string): ReadonlySet<number> | undefined { return this.changesByTile.get(id); }
    readonly templates = createFormulaTemplatePool();
    readonly formatter: ReturnType<typeof createWorkbookNumberFormatter>;
    private readonly formulas = new Map<string, Formula>();
    private readonly volatile = new Set<string>();
    private dependencies = new WorkbookDependencyIndex([], () => { });
    private dirtyIndex = true;
    private topology = 0;
    get topologyRevision(): number { return this.topology; }
    private locations = new WorkbookDependencyIndex([], () => { });
    private readonly visibilityDependent = new Set<string>();
    private dirtyFilterDependencies = false;
    readonly model: LegacyWorkbookModel;
    private metadata!: WorkbookMetadata;
    constructor(readonly store: ColumnarWorkbookStore, hostLocale?: string, names = store.shared.definedNames, sheets = store.shared.sheets) {
        const metadata: WorkbookMetadata = { dateSystem: store.shared.dateSystem, calculationMode: "auto", activeSheetId: store.shared.sheets[0]?.sheetId ?? "sheet-1", numberFormats: (store.shared.numberFormats ?? []) as WorkbookMetadata["numberFormats"], ...(names ? { names: names as WorkbookMetadata["names"] } : {}), sheets: sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: (sheet.defaultRowHeight ?? 20) * .75, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...(sheet.metadata ?? {}) as Partial<WorkbookSheet> })) };
        this.metadata = metadata;
        let cachedSnapshot: LegacyWorkbookSnapshot | undefined, cachedRevision = -1, cachedTiles = -1, cachedEvictions = -1;
        // Scalar source metadata changes with the revision, but loaded Tile identities
        // do not. Keep their descriptors instead of rebuilding this object graph on
        // every cell edit or visibility change.
        let chunks: LegacyWorkbookSnapshot["manifest"]["chunks"] = [];
        const descriptorById = new Map<string, LegacyWorkbookSnapshot["manifest"]["chunks"][number]>();
        const sourceDigest = "0".repeat(64);
        const snapshot = (): LegacyWorkbookSnapshot => {
            if (cachedSnapshot && cachedRevision === store.revision && cachedTiles === store.tiles.size && cachedEvictions === store.evictionVersion)
                return cachedSnapshot;
            cachedRevision = store.revision;
            if (cachedTiles !== store.tiles.size || cachedEvictions !== store.evictionVersion) {
                cachedEvictions = store.evictionVersion;
                const next: LegacyWorkbookSnapshot["manifest"]["chunks"][number][] = [];
                for (const [id, tile] of store.tiles) {
                    let descriptor = descriptorById.get(id);
                    if (!descriptor) {
                        const sheet = store.shared.sheets.find(s => workbookTileId(s.sheetId, tile.tileRow, tile.tileCol) === id)!;
                        descriptor = { sheetId: sheet.sheetId, row: tile.tileRow * 256, column: tile.tileCol * 32, path: `chunks/${id}.html`, sha256: sourceDigest };
                        descriptorById.set(id, descriptor);
                    }
                    next.push(descriptor);
                }
                chunks = next;
                cachedTiles = store.tiles.size;
            }
            return cachedSnapshot = ({ manifest: { format: "doffi", formatVersion: 1, documentId: "columnar-formula", kind: "workbook", revision: store.revision, chunks, styles: [], metadata: "metadata.json", annotations: "annotations.json", assets: [] }, styles: [], annotations: [], metadata: { ...(store.shared.locale ? { locale: store.shared.locale } : {}), workbook: metadata } });
        };
        const getCell = (sheetId: string, row: number, column: number): LegacyWorkbookCell | undefined =>
            this.scalarCell(sheetId, row, column, store.getCell(sheetId, row, column));
        this.model = { kind: "workbook", snapshot, getNode: () => undefined, getAsset: () => undefined, getCell, readWindow: query => {
                const result: LegacyWorkbookCell[] = [];
                for (let row = query.row; row < query.row + query.rows; row++)
                    for (let column = query.column; column < query.column + query.columns; column++) {
                        const cell = getCell(query.sheetId, row, column);
                        if (cell)
                            result.push(cell);
                    }
                return result;
            }, resolveReference: (expression, origin) => workbookReferences(metadata).resolve(expression, origin), serialize: () => { throw new Error("Columnar formula adapter has no HTML serialization."); } };
        for (const formula of store.shared.formulaIndex ?? [])
            this.register({ sheetId: formula.sheetId, row: formula.row, column: formula.column }, formula.expression);
        this.ensureIndex();
        this.formatter = createWorkbookNumberFormatter({ dateSystem: store.shared.dateSystem, ...(hostLocale ? { hostLocale } : {}), ...(store.shared.locale ? { documentLocale: store.shared.locale } : {}) });
    }
    /** Evaluate an input in isolation, including custom validation formulas
     * referring to the proposed value. The live columnar cell is never mutated. */
    withCandidate(sheetId:string,row:number,column:number,input:WorkbookCell):LegacyWorkbookModel {
        const value=this.scalarCell(sheetId,row,column,input), base=this.model;
        // Checking a single candidate must not trigger the color-scale or
        // icon statistics for the entire column under the active cell.
        const snapshot=():LegacyWorkbookSnapshot=>{
            const source=base.snapshot(), book=source.metadata.workbook;
            const sheets=book.sheets.map(sheet=>sheet.sheetId===sheetId ? {...sheet,conditionalRules:[]} : sheet);
            return {...source,metadata:{...source.metadata,workbook:{...book,sheets}}};
        };
        return {...base,snapshot,getCell:(id,r,c)=>id===sheetId && r===row && c===column?value:base.getCell(id,r,c),
            readWindow: query=>{
                const items=base.readWindow(query);
                if (query.sheetId!==sheetId||row<query.row||row>=query.row+query.rows||column<query.column||column>=query.column+query.columns) return items;
                const result=items.filter(c=>c.row!==row||c.column!==column);
                if(value)result.push(value);
                return result;
            }};
    }
    private scalarCell(sheetId: string, row: number, column: number, cell: WorkbookCell): LegacyWorkbookCell | undefined {
            if (cell.value === null && cell.formula === undefined)
                return undefined;
            const value = scalarValue(cell);
            const style = this.store.styles.get(cell.styleId ?? 0) as { cssClass?: string; numberFormatId?: string } | null;
            return { sheetId, row, column, value, html: "", text: cell.value === null ? "" : String(cell.value), ...(cell.formula ? { formula: { expression: cell.formula, cacheState: "stale" } } : {}), ...(style?.cssClass ? { cssClass: style.cssClass } : {}), ...(style?.numberFormatId ? { formatId: style.numberFormatId } : {}) };
    }
    /** Evaluate a range transaction against its private tile projection. A
     * shared parsed template can be used at every relative origin. Cached
     * results enter the live tiles only in publishRange, after conflict checks. */
    async prepareRange(tiles: ReadonlyMap<string, ColumnarTile>, locations: readonly WorkbookReferenceLocation[],
        task: RangeTask, load?: (areas: WorkbookReferenceArea[]) => Promise<void>): Promise<PreparedUpdate[]> {
        if (!locations.length) return [];
        this.ensureIndex();
        // A sort or fill may introduce, remove or rewrite formulas before the
        // live index is published. Overlay only the changed expressions and
        // index newly occupied coordinates for rectangle queries.
        const targets = new Map<string, WorkbookReferenceLocation>();
        const overrides = new Map<string, Formula | null>(), added: WorkbookDependencyEntry[] = [];
        const inspect = (at: WorkbookReferenceLocation, id: string): void => {
            const tile = tiles.get(workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5));
            if (!tile) return;
            const offset = tileOffset(at.row, at.column);
            const expression = tile.types[offset] === CellValueType.Formula ? this.store.strings.get(tile.formulaAstIds![offset]!) : undefined;
            const previous = this.formulas.get(id);
            if (expression === previous?.expression) return;
            if (!expression) { overrides.set(id, null); return; }
            const templateId = this.templates.intern(expression, at);
            const ast = this.templates.get(templateId)!, areas: WorkbookReferenceArea[] = [];
            workbookExpressionDependencies(this.model, ast, at, () => {}, area => areas.push(area));
            overrides.set(id, { at, expression, templateId, ast, areas });
            if (!previous) added.push({ owner: id, area: { sheetId: at.sheetId, from: at, to: at } });
        };
        for (const at of locations) {
            const id = key(at);
            if (targets.has(id)) continue;
            targets.set(id, at);
            if (targets.size % 128 === 0) await task.checkpoint();
            inspect(at, id);
        }
        for (const [id, tile] of tiles) {
            const sheetId = id.slice(0, id.lastIndexOf(".t"));
            for (const offset of tile.cachedValues?.keys() ?? []) {
                const at = { sheetId, row: tile.tileRow * 256 + offset % 256, column: tile.tileCol * 32 + (offset >>> 8) };
                const owner = key(at);
                if (!targets.has(owner)) inspect(at, owner);
            }
        }
        const projection: Projection = { tiles, overrides, ...(added.length ? { additions: new WorkbookDependencyIndex(added, () => {}) } : {}) };
        if (load) {
            // A relocated relative reference can bind a previously cold chain
            // in another sheet. Use the staged expressions before evaluating.
            const inputs: WorkbookReferenceArea[] = [];
            const rewritten = new Set<string>();
            for (const [id, formula] of overrides) if (formula && targets.has(id)) rewritten.add(id);
            this.addUpstream(rewritten, inputs, undefined, projection);
            await load(inputs);
            await task.checkpoint();
            this.ensureIndex();
        }
        const snapshot = this.model.snapshot(), chunks = snapshot.manifest.chunks.slice();
        const known = new Set(chunks.map(chunk => workbookTileId(chunk.sheetId, chunk.row >>> 8, chunk.column >>> 5)));
        for (const [id, tile] of tiles) if (!known.has(id)) {
            chunks.push({ sheetId: id.slice(0, id.lastIndexOf(".t")), row: tile.tileRow * 256, column: tile.tileCol * 32,
                path: "chunks/" + id + ".html", sha256: "0".repeat(64) });
        }
        const getCell = (sheetId: string, row: number, column: number) => {
            const tile = tiles.get(workbookTileId(sheetId, row >>> 8, column >>> 5));
            return tile ? this.scalarCell(sheetId, row, column, readTileCell(tile, tileOffset(row, column), this.store.strings))
                : this.model.getCell(sheetId, row, column);
        };
        const model: LegacyWorkbookModel = {
            ...this.model, snapshot: () => ({ ...snapshot, manifest: { ...snapshot.manifest, chunks } }), getCell,
            readWindow: query => {
                const cells = [];
                for (let row = query.row; row < query.row + query.rows; row++)
                    for (let column = query.column; column < query.column + query.columns; column++) {
                        const cell = getCell(query.sheetId, row, column);
                        if (cell) cells.push(cell);
                    }
                return cells;
            },
        };
        // Even a dependency outside these tiles may be downstream of a staged
        // input. Do not mix published results with this speculative graph.
        return this.prepareBatch(model, targets, task, new Map(), projection);
    }
    private formula(id: string, projection?: Projection): Formula | null | undefined {
        if (projection?.overrides.has(id)) return projection.overrides.get(id);
        const formula = this.formulas.get(id);
        if (formula && projection?.tiles.size) {
            // A removed non-target formula has no cachedValues entry to scan.
            const { sheetId, row, column } = formula.at;
            const tile = projection.tiles.get(workbookTileId(sheetId, row >>> 8, column >>> 5));
            if (tile && tile.types[tileOffset(row, column)] !== CellValueType.Formula) return null;
        }
        return formula;
    }
    private *prerequisites(formula: Formula, projection?: Projection): Generator<string> {
        for (const area of formula.areas) {
            yield* this.locations.query(area, () => {});
            if (projection?.additions) yield* projection.additions.query(area, () => {});
        }
    }
    /** Postorder the entire uncached closure, including ancestors outside the
     * requested coordinates. Keep one cursor per level, never a JS call stack
     * or an expanded array of all edges of a rectangular dependency. */
    private *ordered(roots: Iterable<string>, calculated: Map<string, ScalarResolved>, projection?: Projection,
        reuse = false): Generator<Formula> {
        const seen = new Set<string>(), stack: { formula: Formula; inputs: Generator<string> }[] = [];
        const enter = (id: string): void => {
            if (seen.has(id) || calculated.has(id)) return;
            seen.add(id);
            const formula = this.formula(id, projection);
            if (!formula) return;
            const cached = reuse && !this.volatile.has(id) ? this.calculated.get(id) : undefined;
            if (cached?.result && cached.expression === formula.expression) {
                calculated.set(id, scalarValue(cached.result));
                return;
            }
            stack.push({ formula, inputs: this.prerequisites(formula, projection) });
        };
        for (const id of roots) {
            enter(id);
            while (stack.length) {
                const frame = stack[stack.length - 1]!, next = frame.inputs.next();
                if (!next.done) enter(next.value);
                else { stack.pop(); yield frame.formula; }
            }
        }
    }
    /** A static back edge may be short-circuited (e.g. IF). Only a repeated
     * actual read is circular. Suspend and resume the caller iteratively on
     * such an unresolved edge, preserving the scalar kernel's depth budget. */
    private *evaluate(model: LegacyWorkbookModel, order: Iterable<Formula>, calculated: Map<string, ScalarResolved>): Generator<Formula> {
        const active = new Set<string>(), stack: Formula[] = [];
        const evaluator = createWorkbookScalarKernel(model, {}, {}, { cachedCell: (at, cell) => {
            const id = key(at), value = calculated.get(id);
            if (value) return value;
            if (active.has(id)) return { kind: "unavailable", reason: "circular-reference" };
            throw new PendingFormula(at, cell.formula!.expression);
        } });
        try {
            for (const root of order) {
                if (calculated.has(key(root.at))) continue;
                stack.push(root);
                while (stack.length) {
                    const formula = stack[stack.length - 1]!, id = key(formula.at);
                    active.add(id);
                    try {
                        const result = evaluator.evaluateExpression(formula.ast, formula.at, {}, formula.expression.length);
                        calculated.set(id, result.kind === "value" ? result.value : {
                            kind: "unavailable", reason: result.reason, ...(result.functionName ? { functionName: result.functionName } : {}),
                        });
                    } catch (error) {
                        if (!(error instanceof PendingFormula)) throw error;
                        const { at, expression } = error;
                        stack.push({ at, expression, ast: parseFormula(expression, at), areas: [] });
                        continue;
                    }
                    active.delete(id);
                    stack.pop();
                    yield formula;
                }
            }
        } finally { evaluator.dispose(); }
    }
    private async prepareBatch(model: LegacyWorkbookModel, targets: Map<string, WorkbookReferenceLocation>, task: RangeTask,
        calculated: Map<string, ScalarResolved>, projection?: Projection): Promise<PreparedUpdate[]> {
        const order = this.ordered(targets.keys(), calculated, projection);
        let count = 0;
        for (const _formula of this.evaluate(model, order, calculated))
            if (++count % 128 === 0) await task.checkpoint();
        const updates: PreparedUpdate[] = [];
        for (const [id, at] of targets) {
            const formula = this.formula(id, projection);
            const expression = formula?.expression;
            if (!expression) { updates.push({ at }); continue; }
            const value = calculated.get(id)!;
            // Range plans and explicit recalculation are still reversible
            // here. Never throw after publishing an ordinary edit: its
            // unavailable cache is cleared for native Excel to recalculate.
            if (!("type" in value) && value.reason === "circular-reference" && this.store.shared.iterationEnabled)
                throw new DocumentError("UnsupportedFeature", "Iterative calculation of circular references is not supported.");
            const update = formula.templateId === undefined ? { at, expression } : { at, expression, templateId: formula.templateId };
            if (!("type" in value)) { updates.push(update); continue; }
            updates.push({ ...update, result: { value: value.type === "blank" ? 0 : value.value, error: value.type === "error" } });
        }
        return updates;
    }
    /** An explicit recalculation starts from source even if a previous
     * result was persisted. Share only values computed during this call. */
    async prepareRecalculation(targets: readonly WorkbookReferenceLocation[], task: RangeTask,
        load: (areas: WorkbookReferenceArea[]) => Promise<void>): Promise<RangeFormulaUpdate[]> {
        this.ensureIndex();
        const requested = new Set(targets.map(key)), ordered: WorkbookReferenceLocation[] = [];
        const calculated = new Map<string, ScalarResolved>(), updates: RangeFormulaUpdate[] = [];
        for (const formula of this.ordered(requested, calculated))
            if (requested.has(key(formula.at))) ordered.push(formula.at);
        for (let i = 0; i < ordered.length; i += 128) {
            const batch = new Map(ordered.slice(i, i + 128).map(at => [key(at), at]));
            const areas = [...batch.values()].map(at => ({ sheetId: at.sheetId, from: at, to: at }));
            this.addUpstream(new Set(batch.keys()), areas, calculated);
            await load(areas);
            await task.checkpoint();
            updates.push(...await this.prepareBatch(this.model, batch, task, calculated));
        }
        return updates;
    }
    /** Keep only the scalar projections of recalculated cells. Cold tiles
     * can be evicted without losing an updated cache on export or reload. */
    restoreResults(updates: readonly RangeFormulaUpdate[]): void {
        for (const entry of updates) {
            if (entry.expression && this.formulas.get(key(entry.at))?.expression === entry.expression)
                this.cacheResult(entry);
        }
    }
    results(): readonly RangeFormulaUpdate[] { return [...this.calculated.values()]; }
    private cacheResult(entry: RangeFormulaUpdate): void {
        const { at, result } = entry;
        if (!result) return;
        const id = workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5);
        this.calculated.set(key(at), entry);
        this.changed.set(key(at), at);
        let offsets = this.changesByTile.get(id);
        if (!offsets) this.changesByTile.set(id, offsets = new Set());
        const offset = tileOffset(at.row, at.column);
        offsets.add(offset);
        const tile = this.store.tiles.get(id);
        if (tile) this.applyCached(tile, offset, result);
    }
    private applyCached(tile: ColumnarTile, offset: number, result: NonNullable<RangeFormulaUpdate["result"]>): void {
        if (!tile.cachedValues || tile.types[offset] !== CellValueType.Formula) return;
        tile.cachedValues.set(offset, result.value);
        if (result.error) (tile.cachedErrors ??= new Set()).add(offset);
        else tile.cachedErrors?.delete(offset);
    }
    private clearPublishedValue(at: WorkbookReferenceLocation): void {
        const id = workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5), offset = tileOffset(at.row, at.column);
        // A previously published formula has two projections. Clear the
        // resident value as well, leaving untouched imported caches alone.
        const tile = this.store.tiles.get(id);
        if (tile && this.changesByTile.get(id)?.has(offset)) this.applyCached(tile, offset, { value: null, error: false });
    }
    projectResults(id: string, tile: ColumnarTile): void {
        const offsets = this.changesByTile.get(id);
        if (!offsets || !tile.formulaAstIds) return;
        const sheetId = id.slice(0, id.lastIndexOf(".t"));
        for (const offset of offsets) {
            const at = { sheetId, row: tile.tileRow * 256 + offset % 256, column: tile.tileCol * 32 + (offset >>> 8) };
            const current = this.calculated.get(key(at));
            if (current?.result && tile.types[offset] === CellValueType.Formula &&
                current.expression === this.store.strings.get(tile.formulaAstIds[offset]!)) this.applyCached(tile, offset, current.result);
        }
    }
    publishRange(updates: readonly PreparedUpdate[]): void {
        for (const { templateId, ...entry } of updates) {
            this.register(entry.at, entry.expression, templateId);
            if (entry.result) this.cacheResult(entry);
            else {
                this.calculated.delete(key(entry.at));
                this.clearPublishedValue(entry.at);
            }
        }
    }
    updateNumberFormats(numberFormats: WorkbookSharedData["numberFormats"]): void {
        this.metadata.numberFormats = (numberFormats ?? []) as WorkbookMetadata["numberFormats"];
    }
    registerTile(sheetId: string, tileId: string): void {
        const tile = this.store.tiles.get(tileId);
        if (!tile?.formulaAstIds)
            return;
        this.projectResults(tileId, tile);
        for (let index = 0; index < tile.types.length; index++)
            if (tile.types[index] === CellValueType.Formula)
                this.register({ sheetId, row: tile.tileRow * 256 + index % 256, column: tile.tileCol * 32 + Math.floor(index / 256) }, this.store.strings.get(tile.formulaAstIds[index]!));
    }
    register(at: WorkbookReferenceLocation, expression?: string, preparedTemplate?: number): void {
        const id = key(at), previous = this.formulas.get(id)?.expression;
        if (previous === expression)
            return;
        this.calculated.delete(id);
        if (expression === undefined)
            this.formulas.delete(id);
        else {
            const templateId = preparedTemplate ?? this.templates.intern(expression, at);
            this.formulas.set(id, { at, expression, ast: this.templates.get(templateId)!, areas: [] });
        }
        this.topology++;
        this.dirtyIndex = true;
    }
    private collectDependencies(owner: string): void {
        const formula = this.formulas.get(owner)!;
        formula.areas.length = 0;
        this.visibilityDependent.delete(owner);
        workbookExpressionDependencies(this.model, formula.ast, formula.at, () => { }, area => formula.areas.push(area), name => {
            // The visitor also reports calls reached through defined names.
            if (name === "SUBTOTAL" || name === "AGGREGATE")
                this.visibilityDependent.add(owner);
            if (/^(TODAY|NOW|RAND|RANDARRAY|RANDBETWEEN|OFFSET|INDIRECT|CELL|INFO)$/.test(name))
                this.volatile.add(owner);
        });
    }
    private ensureIndex(): void {
        if (!this.dirtyIndex && !this.dirtyFilterDependencies)
            return;
        if (this.dirtyIndex) {
            const points: WorkbookDependencyEntry[] = [];
            this.volatile.clear();
            this.visibilityDependent.clear();
            for (const [owner, formula] of this.formulas) {
                this.collectDependencies(owner);
                points.push({ owner, area: { sheetId: formula.at.sheetId, from: formula.at, to: formula.at } });
            }
            this.locations = new WorkbookDependencyIndex(points, () => { });
        }
        else {
            // Filtering can change SUBTOTAL criterion references, not formula
            // coordinates or the dependency rectangles of ordinary formulas.
            for (const owner of [...this.visibilityDependent])
                this.collectDependencies(owner);
        }
        const entries: WorkbookDependencyEntry[] = [];
        for (const [owner, { areas }] of this.formulas)
            for (const area of areas)
                entries.push({ area, owner });
        this.dependencies = new WorkbookDependencyIndex(entries, () => { });
        // Dependents of volatile expressions are themselves context-sensitive.
        for (const id of this.volatile) {
            const { at } = this.formulas.get(id)!;
            for (const owner of this.dependencies.query({ sheetId: at.sheetId, from: at, to: at }, () => {}))
                this.volatile.add(owner);
        }
        this.dirtyIndex = false;
        this.dirtyFilterDependencies = false;
    }
    /** Collect the downstream closure during the same walk that determines
     * which upstream inputs must be resident for range evaluation. */
    rangeInputs(areas: readonly WorkbookReferenceArea[]) {
        const targets: WorkbookReferenceLocation[] = [];
        const dependencies = this.requiredAreas([...this.dependentLocations(areas), ...this.formulaLocations(areas)], "recalculate", targets);
        return { targets, dependencies };
    }
    requiredAreas(changes: readonly WorkbookReferenceLocation[], mode: "recalculate" | "upstream" = "recalculate",
        targets?: WorkbookReferenceLocation[]): WorkbookReferenceArea[] {
        this.ensureIndex();
        const queue = [...changes], selected = new Set<string>(), areas: WorkbookReferenceArea[] = [];
        for (let i = 0; i < queue.length; i++) {
            const at = queue[i]!, own = key(at), owners = mode === "upstream" ? [] : [...this.dependencies.query({ sheetId: at.sheetId, from: at, to: at }, () => { })];
            if (this.formulas.has(own))
                owners.push(own);
            for (const owner of owners) {
                if (selected.has(owner))
                    continue;
                selected.add(owner);
                const formula = this.formulas.get(owner)!;
                areas.push({ sheetId: formula.at.sheetId, from: formula.at, to: formula.at });
                queue.push(formula.at);
                targets?.push(formula.at);
            }
        }
        this.addUpstream(selected, areas);
        return areas;
    }
    private addUpstream(selected: Set<string>, areas: WorkbookReferenceArea[], calculated?: ReadonlyMap<string, ScalarResolved>, projection?: Projection): void {
        const dependencies = [...selected];
        for (let i = 0; i < dependencies.length; i++) {
            const formula = this.formula(dependencies[i]!, projection);
            if (!formula) continue;
            for (const area of formula.areas) areas.push(area);
            for (const child of this.prerequisites(formula, projection))
                if (!selected.has(child) && !calculated?.has(child)) {
                    selected.add(child);
                    dependencies.push(child);
                }
        }
    }
    candidateAreas(cells: readonly {
        sheetId: string;
        row: number;
        column: number;
        cell: import("./types.js").WorkbookCell;
    }[]): WorkbookReferenceArea[] {
        const areas = this.requiredAreas(cells.map(value => ({ sheetId: value.sheetId, row: value.row, column: value.column })));
        // requiredAreas already covers all current downstream targets and
        // their inputs. Only new expressions may introduce additional inputs.
        // Walk those ancestors together instead of rediscovering the entire
        // chain once for each intersecting formula.
        const inputs: WorkbookReferenceArea[] = [];
        for (const value of cells)
            if (value.cell.formula)
                workbookExpressionDependencies(this.model, parseFormula(value.cell.formula, value), { sheetId: value.sheetId, row: value.row, column: value.column }, () => { }, area => inputs.push(area));
        if (!inputs.length) return areas;
        const owners = new Set<string>();
        for (const area of inputs)
            for (const owner of this.locations.query(area, () => {})) owners.add(owner);
        this.addUpstream(owners, inputs);
        return areas.concat(inputs);
    }
    dependentLocations(areas: readonly WorkbookReferenceArea[]): WorkbookReferenceLocation[] {
        this.ensureIndex();
        const owners = new Set<string>();
        for (const area of areas) for (const owner of this.dependencies.query(area, () => {})) owners.add(owner);
        return [...owners].map(owner => this.formulas.get(owner)!.at);
    }
    formulaLocations(areas: readonly WorkbookReferenceArea[]): WorkbookReferenceLocation[] {
        this.ensureIndex();
        const owners = new Set<string>();
        for (const area of areas) for (const owner of this.locations.query(area, () => {})) owners.add(owner);
        return [...owners].map(owner => this.formulas.get(owner)!.at);
    }
    formulaIndex() { return [...this.formulas.values()].map(({ at, expression }) => ({ ...at, expression })); }
    recalculate(changes: readonly WorkbookReferenceLocation[]): readonly WorkbookReferenceLocation[] {
        // A decision-only batch has no cell dependencies to discover.
        if (!changes.length) return [];
        this.ensureIndex();
        const affected = new Set<string>(), queue = [...changes];
        for (let i = 0; i < queue.length; i++) {
            const at = queue[i]!;
            if (this.formulas.has(key(at)))
                affected.add(key(at));
            for (const owner of this.dependencies.query({ sheetId: at.sheetId, from: at, to: at }, () => { }))
                if (!affected.has(owner)) {
                    affected.add(owner);
                    queue.push(this.formulas.get(owner)!.at);
                }
        }
        if (affected.size === 0)
            return [];
        // Invalidate the whole closure before visiting its first edge. A
        // newly introduced cycle must not read a previous result.
        for (const id of affected) this.calculated.delete(id);
        const calculated = new Map<string, ScalarResolved>(), result: WorkbookReferenceLocation[] = [];
        const order = this.ordered(affected, calculated, undefined, true);
        for (const formula of this.evaluate(this.model, order, calculated)) {
            const id = key(formula.at);
            if (!affected.has(id)) continue;
            const value = calculated.get(id)!;
            if (!("type" in value)) {
                this.clearPublishedValue(formula.at);
                continue;
            }
            this.cacheResult({ at: formula.at, expression: formula.expression, result: {
                value: value.type === "blank" ? null : value.value, error: value.type === "error",
            } });
            result.push(formula.at);
        }
        return result;
    }
    updateAutoFilter(sheetId: string, filter: import("../contracts/workbook.js").WorkbookAutoFilter | null): void {
        const sheet = this.metadata.sheets.find(sheet => sheet.sheetId === sheetId);
        if (!sheet)
            throw new Error("Unknown filter sheet.");
        if (filter)
            sheet.autoFilter = filter;
        else
            delete sheet.autoFilter;
        this.dirtyFilterDependencies = this.visibilityDependent.size > 0;
    }
    recalculateFilterChanges(): readonly WorkbookReferenceLocation[] {
        this.ensureIndex();
        if (this.visibilityDependent.size === 0)
            return [];
        return this.recalculate([...this.visibilityDependent].map(owner => this.formulas.get(owner)!.at));
    }
    changedCells(): readonly WorkbookReferenceLocation[] { return [...this.changed.values()].map(value => ({ ...value })); }
    dispose(): void { this.formatter.dispose(); this.formulas.clear(); }
}
