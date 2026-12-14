import type { ColumnarTile, WorkbookV3Cell, WorkbookCellValue } from "./types.js";
import type { RangeTask } from "./range-task.js";
import { createWorkbookScalarKernel } from "../workbook/scalar.js";
import { createFormulaTemplatePool, parseFormula } from "../workbook/formula.js";
import { WorkbookDependencyIndex } from "../workbook/dependency-index.js";
import { workbookExpressionDependencies } from "../workbook/expression-dependencies.js";
import { workbookReferences } from "../workbook/reference.js";
import { createWorkbookNumberFormatter } from "../workbook/number-formatter.js";
import type { WorkbookReferenceArea, WorkbookReferenceLocation } from "../workbook/reference.js";
import type { WorkbookDependencyEntry } from "../workbook/dependency-index.js";
import type { WorkbookModel, WorkbookSnapshot, WorkbookCell } from "../runtime.js";
import type { WorkbookMetadata, WorkbookSheet, WorkbookValue } from "../contracts/workbook.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { CellValueType, workbookTileId } from "./types.js";
import type { WorkbookV3SharedData } from "./types.js";
import { readTileCell, tileOffset } from "./tile.js";
export interface RangeFormulaUpdate {
    readonly at: WorkbookReferenceLocation;
    readonly expression?: string;
    readonly result?: { readonly value: WorkbookCellValue; readonly error: boolean };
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
    private readonly formulas = new Map<string, {
        at: WorkbookReferenceLocation;
        expression: string;
        templateId: number;
    }>();
    private dependencies = new WorkbookDependencyIndex([], () => { });
    private dirtyIndex = true;
    private topology = 0;
    get topologyRevision(): number { return this.topology; }
    private locations = new WorkbookDependencyIndex([], () => { });
    private readonly dependencyAreas = new Map<string, WorkbookReferenceArea[]>();
    private readonly visibilityDependent = new Set<string>();
    private dirtyFilterDependencies = false;
    readonly model: WorkbookModel;
    private metadata!: WorkbookMetadata;
    constructor(readonly store: ColumnarWorkbookStore, hostLocale?: string, names = store.shared.definedNames, sheets = store.shared.sheets) {
        const metadata: WorkbookMetadata = { dateSystem: store.shared.dateSystem, calculationMode: "auto", activeSheetId: store.shared.sheets[0]?.sheetId ?? "sheet-1", numberFormats: (store.shared.numberFormats ?? []) as WorkbookMetadata["numberFormats"], ...(names ? { names: names as WorkbookMetadata["names"] } : {}), sheets: sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: (sheet.defaultRowHeight ?? 20) * .75, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...(sheet.metadata ?? {}) as Partial<WorkbookSheet> })) };
        this.metadata = metadata;
        let cachedSnapshot: WorkbookSnapshot | undefined, cachedRevision = -1, cachedTiles = -1, cachedEvictions = -1;
        // Scalar source metadata changes with the revision, but loaded Tile identities
        // do not. Keep their descriptors instead of rebuilding this object graph on
        // every cell edit or visibility change.
        let chunks: WorkbookSnapshot["manifest"]["chunks"] = [];
        const descriptorById = new Map<string, WorkbookSnapshot["manifest"]["chunks"][number]>();
        const sourceDigest = "0".repeat(64);
        const snapshot = (): WorkbookSnapshot => {
            if (cachedSnapshot && cachedRevision === store.revision && cachedTiles === store.tiles.size && cachedEvictions === store.evictionVersion)
                return cachedSnapshot;
            cachedRevision = store.revision;
            if (cachedTiles !== store.tiles.size || cachedEvictions !== store.evictionVersion) {
                cachedEvictions = store.evictionVersion;
                const next: WorkbookSnapshot["manifest"]["chunks"][number][] = [];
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
        const getCell = (sheetId: string, row: number, column: number): WorkbookCell | undefined =>
            this.scalarCell(sheetId, row, column, store.getCell(sheetId, row, column));
        this.model = { kind: "workbook", snapshot, getNode: () => undefined, getAsset: () => undefined, getCell, readWindow: query => {
                const result: WorkbookCell[] = [];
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
    withCandidate(sheetId:string,row:number,column:number,input:WorkbookV3Cell):WorkbookModel {
        const value=this.scalarCell(sheetId,row,column,input), base=this.model;
        // Checking a single candidate must not trigger the color-scale or
        // icon statistics for the entire column under the active cell.
        const snapshot=():WorkbookSnapshot=>{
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
    private scalarCell(sheetId: string, row: number, column: number, cell: WorkbookV3Cell): WorkbookCell | undefined {
            if (cell.value === null && cell.formula === undefined)
                return undefined;
            const value: WorkbookValue = cell.value === null ? { type: "blank" } : cell.error ? { type: "error", value: cell.value as "#REF!" } : typeof cell.value === "number" ? { type: "number", value: cell.value } : typeof cell.value === "boolean" ? { type: "boolean", value: cell.value } : { type: "text", value: cell.value };
            const style = this.store.styles.get(cell.styleId ?? 0) as { cssClass?: string; numberFormatId?: string } | null;
            return { sheetId, row, column, value, html: "", text: cell.value === null ? "" : String(cell.value), ...(cell.formula ? { formula: { expression: cell.formula, cacheState: "stale" } } : {}), ...(style?.cssClass ? { cssClass: style.cssClass } : {}), ...(style?.numberFormatId ? { formatId: style.numberFormatId } : {}) };
    }
    /** Evaluate a range transaction against its private tile projection. A
     * shared parsed template can be used at every relative origin. Cached
     * results enter the live tiles only in publishRange, after conflict checks. */
    async prepareRange(tiles: ReadonlyMap<string, ColumnarTile>, locations: readonly WorkbookReferenceLocation[],
        task: RangeTask): Promise<RangeFormulaUpdate[]> {
        const updates: RangeFormulaUpdate[] = [];
        if (!locations.length) return updates;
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
        const model: WorkbookModel = {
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
        const calculated = new Map<string, import("../workbook/scalar.js").ScalarResolved>();
        const evaluator = createWorkbookScalarKernel(model, {}, {}, { cachedCell: at => calculated.get(key(at)) });
        const seen = new Set<string>();
        try {
            for (const at of locations) {
                const id = key(at);
                if (seen.has(id)) continue;
                seen.add(id);
                if (seen.size % 128 === 0) await task.checkpoint();
                const formula = this.formulas.get(id), expression = getCell(at.sheetId, at.row, at.column)?.formula?.expression;
                if (!expression) { updates.push({ at }); continue; }
                const ast = formula?.expression === expression ? this.templates.get(formula.templateId)! : parseFormula(expression, at);
                const evaluated = evaluator.evaluateExpression(ast, at, {}, expression.length);
                if (evaluated.kind !== "value") { updates.push({ at, expression }); continue; }
                calculated.set(id, evaluated.value);
                updates.push({ at, expression, result: { value: evaluated.value.type === "blank" ? 0 : evaluated.value.value,
                    error: evaluated.value.type === "error" } });
            }
        } finally { evaluator.dispose(); }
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
    publishRange(updates: readonly RangeFormulaUpdate[]): void {
        for (const entry of updates) {
            this.register(entry.at, entry.expression);
            this.cacheResult(entry);
        }
    }
    updateNumberFormats(numberFormats: WorkbookV3SharedData["numberFormats"]): void {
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
    register(at: WorkbookReferenceLocation, expression?: string): void {
        const id = key(at), previous = this.formulas.get(id)?.expression;
        if (previous === expression)
            return;
        this.calculated.delete(id);
        if (expression === undefined)
            this.formulas.delete(id);
        else {
            const templateId = this.templates.intern(expression, at);
            this.formulas.set(id, { at, expression, templateId });
        }
        this.topology++;
        this.dirtyIndex = true;
    }
    private collectDependencies(owner: string): void {
        const formula = this.formulas.get(owner)!, areas: WorkbookReferenceArea[] = [];
        this.visibilityDependent.delete(owner);
        workbookExpressionDependencies(this.model, this.templates.get(formula.templateId)!, formula.at, () => { }, area => areas.push(area), name => {
            // The visitor also reports calls reached through defined names.
            if (name === "SUBTOTAL" || name === "AGGREGATE")
                this.visibilityDependent.add(owner);
        });
        this.dependencyAreas.set(owner, areas);
    }
    private ensureIndex(): void {
        if (!this.dirtyIndex && !this.dirtyFilterDependencies)
            return;
        if (this.dirtyIndex) {
            const points: WorkbookDependencyEntry[] = [];
            this.dependencyAreas.clear();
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
        for (const [owner, areas] of this.dependencyAreas)
            for (const area of areas)
                entries.push({ area, owner });
        this.dependencies = new WorkbookDependencyIndex(entries, () => { });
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
        const dependencies = [...selected];
        for (let i = 0; i < dependencies.length; i++) {
            const owner = dependencies[i]!;
            for (const area of this.dependencyAreas.get(owner) ?? []) {
                areas.push(area);
                for (const child of this.locations.query(area, () => { }))
                    if (!selected.has(child)) {
                        selected.add(child);
                        dependencies.push(child);
                    }
            }
        }
        return areas;
    }
    candidateAreas(cells: readonly {
        sheetId: string;
        row: number;
        column: number;
        cell: import("./types.js").WorkbookV3Cell;
    }[]): WorkbookReferenceArea[] {
        const areas = this.requiredAreas(cells.map(value => ({ sheetId: value.sheetId, row: value.row, column: value.column })));
        for (const value of cells)
            if (value.cell.formula)
                workbookExpressionDependencies(this.model, parseFormula(value.cell.formula, value), { sheetId: value.sheetId, row: value.row, column: value.column }, () => { }, area => areas.push(area));
        const seen = new Set<string>();
        for (let i = 0; i < areas.length; i++)
            for (const owner of this.locations.query(areas[i]!, () => { }))
                if (!seen.has(owner)) {
                    seen.add(owner);
                    const formula = this.formulas.get(owner)!;
                    areas.push(...this.requiredAreas([formula.at]));
                }
        return areas;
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
        const order: string[] = [], visiting = new Set<string>(), visited = new Set<string>();
        // Iterative topological ordering avoids a JS/deep formula stack for long chains.
        for (const root of affected) {
            const stack: {
                id: string;
                leave: boolean;
            }[] = [{ id: root, leave: false }];
            while (stack.length) {
                const current = stack.pop()!;
                if (current.leave) {
                    visiting.delete(current.id);
                    if (!visited.has(current.id)) {
                        visited.add(current.id);
                        order.push(current.id);
                    }
                    continue;
                }
                if (visited.has(current.id) || visiting.has(current.id))
                    continue;
                visiting.add(current.id);
                stack.push({ id: current.id, leave: true });
                for (const area of this.dependencyAreas.get(current.id) ?? [])
                    for (const dependency of this.locations.query(area, () => { }))
                        if (affected.has(dependency) && !visited.has(dependency))
                            stack.push({ id: dependency, leave: false });
            }
        }
        const calculated = new Map<string, import("../workbook/scalar.js").ScalarResolved>(), evaluator = createWorkbookScalarKernel(this.model, {}, {}, { cachedCell: at => calculated.get(key(at)) }), result: WorkbookReferenceLocation[] = [];
        try {
            for (const id of order) {
                const formula = this.formulas.get(id)!, evaluated = evaluator.cell(formula.at);
                if (evaluated.kind !== "value")
                    continue;
                calculated.set(id, evaluated.value);
                this.cacheResult({ at: formula.at, expression: formula.expression, result: {
                    value: evaluated.value.type === "blank" ? null : evaluated.value.value, error: evaluated.value.type === "error",
                } });
                result.push(formula.at);
            }
        }
        finally {
            evaluator.dispose();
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
