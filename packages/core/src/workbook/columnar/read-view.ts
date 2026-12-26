import type { WorkbookFormulaSource, WorkbookMetadata, WorkbookValue } from "../../contracts/workbook.js";
import { checkLimit, freeze, invalid, isDeeplyFrozen } from "../../document/validation.js";
import { DocumentError } from "../../errors.js";
import type { DeepReadonly } from "../../runtime.js";
import { DEFAULT_WORKBOOK_READ_LIMITS, MAX_SHEET_COLUMNS, MAX_SHEET_ROWS } from "../limits.js";
import type { WorkbookDisplayCell, WorkbookReadView, WorkbookRegion } from "../read-view.js";
import { workbookReferences, type WorkbookReferenceArea, type WorkbookReferenceLocation } from "../reference.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { FilterRows } from "./bitset.js";
import { SessionColumnarStore } from "./session-store.js";
import { ownWorkbookRecord } from "./owned-record.js";
import { workbookSheetMetadata } from "./structure.js";
import { readTileCell, tileOffset } from "./tile.js";
import { CellValueType, TILE_COLS, TILE_ROWS, checkWorkbookCell, checkWorkbookCoordinate, workbookTileId } from "./types.js";
import type { ColumnarTile, WorkbookCell, WorkbookSharedData, WorkbookViewport } from "./types.js";

interface SheetIndex {
  readonly resident: readonly WorkbookRegion[];
  readonly coldRows: ReadonlyMap<number, readonly number[]>;
}

const compare = (a: WorkbookRegion, b: WorkbookRegion) => a.tileRow - b.tileRow || a.tileCol - b.tileCol;

type Directory = SessionColumnarStore["activeDirectory"];

function* indexedTiles(store: ColumnarWorkbookStore, directory?: Directory) {
  if (!directory) {
    for (const sheet of store.shared.sheets) yield* sheet.tileIds;
    return;
  }
  const { chunks, journal, pendingCellTiles } = directory;
  yield* Object.keys(chunks);
  for (const id of pendingCellTiles) if (!Object.hasOwn(chunks, id)) yield id;
  // A saved descriptor may still mention a destination deactivated by undo.
  // Only the journal can account for such a nonphysical tile. Otherwise
  // keep a missing indexed source cold so it cannot become implicit zero.
  for (const sheet of store.shared.sheets) for (const id of sheet.tileIds)
    if (!Object.hasOwn(chunks, id) && !pendingCellTiles.has(id) && !journal.has(id)) yield id;
  for (const id of journal.tileIds()) if (!Object.hasOwn(chunks, id) && !pendingCellTiles.has(id)) yield id;
}

function buildIndex(store: ColumnarWorkbookStore, indexed: Iterable<string>, tiles?: ReadonlyMap<string, ColumnarTile>,
  previous?: ReadonlyMap<string, SheetIndex>): ReadonlyMap<string, SheetIndex> {
  const sheets = new Map(store.shared.sheets.map(({ sheetId }) =>
    [sheetId, { resident: new Array<WorkbookRegion>(), coldRows: new Map<number, number[]>() }]));
  const known = new Map<string, WorkbookRegion>();
  if (previous) for (const sheet of previous.values()) for (const region of sheet.resident) known.set(region.id, region);
  function add(id: string, tile?: ColumnarTile): void {
    const at = id.lastIndexOf(".t"), sheet = sheets.get(id.slice(0, at));
    if (!sheet) return; // A catalog change can retire a sheet before its tiles.
    if (tile) {
      sheet.resident.push(known.get(id) ?? Object.freeze({ id, tileRow: tile.tileRow, tileCol: tile.tileCol }));
    } else {
      const [tileRow, tileCol] = id.slice(at + 2).split(".").map(Number);
      if (tileRow === undefined || tileCol === undefined || !Number.isInteger(tileRow) || !Number.isInteger(tileCol)
        || tileRow < 0 || tileRow >= MAX_SHEET_ROWS / TILE_ROWS || tileCol < 0 || tileCol >= MAX_SHEET_COLUMNS / TILE_COLS
        || workbookTileId(id.slice(0, at), tileRow, tileCol) !== id)
        invalid("Invalid indexed workbook tile.");
      const rows = sheet.coldRows.get(tileCol);
      if (rows) rows.push(tileRow);
      else sheet.coldRows.set(tileCol, [tileRow]);
    }
  }
  for (const id of indexed) if (!store.tiles.has(id) && !tiles?.has(id)) add(id);
  for (const [id, tile] of store.tiles) add(id, tile);
  if (tiles) for (const [id, tile] of tiles) if (!store.tiles.has(id)) add(id, tile);
  for (const sheet of sheets.values()) {
    Object.freeze(sheet.resident.sort(compare));
    for (const rows of sheet.coldRows.values()) Object.freeze(rows.sort((a, b) => a - b));
  }
  return sheets;
}

/** Owned by one reader, never a global registry. Cell edits don't invalidate
 * the geometry index. Private transaction tiles never enter the shared index. */
export class WorkbookReadIndex {
  private previous?: ReadonlyMap<string, SheetIndex>;
  private shared?: WorkbookSharedData;
  private size = -1;
  private evictions = -1;

  private chunks: Directory["chunks"] | undefined;
  private journal: Directory["journal"] | undefined;
  private generation: number | undefined;
  private pendingTileGeneration: number | undefined;

  assertLoaded(areas: readonly WorkbookReferenceArea[]): void {
    const index = this.capture();
    for (const { sheetId, from, to } of areas) {
      const sheet = index.get(sheetId) ?? invalid("Unknown worksheet.");
      requireLoaded(sheet, from.row >>> 8, to.row >>> 8, from.column >>> 5, to.column >>> 5);
    }
  }

  constructor(readonly store: ColumnarWorkbookStore) {}

  capture(tiles?: ReadonlyMap<string, ColumnarTile>): ReadonlyMap<string, SheetIndex> {
    const store = this.store;
    const directory = store instanceof SessionColumnarStore ? store.activeDirectory : undefined;
    if (tiles) return buildIndex(store, indexedTiles(store, directory), tiles, this.previous);
    const journal = directory?.journal;
    // Staging creates a new journal whose numerical generation may equal
    // the previous one. Opening a package can also populate it in place.
    if (!this.previous || this.size !== store.tiles.size || this.evictions !== store.evictionVersion || this.shared !== store.shared
      || this.chunks !== directory?.chunks || this.journal !== journal || this.generation !== journal?.generation
      || this.pendingTileGeneration !== directory?.pendingTileGeneration) {
      this.previous = buildIndex(store, indexedTiles(store, directory), undefined, this.previous);
      this.chunks = directory?.chunks;
      this.journal = journal;
      this.generation = journal?.generation;
      this.pendingTileGeneration = directory?.pendingTileGeneration;
      this.size = store.tiles.size;
      this.evictions = store.evictionVersion;
      this.shared = store.shared;
    }
    return this.previous;
  }
}

export function workbookScalarValue({ value, error }: WorkbookCell): WorkbookValue {
  if (value === null) return { type: "blank" };
  if (error) return { type: "error", value: value as Extract<WorkbookValue, { type: "error" }>["value"] };
  if (typeof value === "number") return { type: "number", value };
  if (typeof value === "boolean") return { type: "boolean", value };
  return { type: "text", value };
}

interface ReadOptions {
  readonly documentId?: string;
  readonly workbook?: DeepReadonly<WorkbookMetadata>;
  readonly topologyRevision?: () => number;
  readonly index?: WorkbookReadIndex;
  readonly references?: WorkbookReadView["references"];
  readonly publication?: () => number;
  /** Exclusive transaction-owned projection. Its owner must finish reading before publication. */
  readonly tiles?: ReadonlyMap<string, ColumnarTile>;
  readonly cacheState?: (at: WorkbookReferenceLocation, cell: WorkbookCell) => WorkbookFormulaSource["cacheState"];
  /** Imported runs require affirmative provenance from the loaded session. */
  readonly untouched?: (id: string, row: number, column: number) => boolean;
}

/** A read lease expired. Range tasks distinguish this from a write conflict
 * before retrying a private projection. */
export class WorkbookReadConflict extends DocumentError {
  constructor() { super("RevisionConflict", "The workbook changed during a read."); }
}

function unavailable(): never {
  throw new DocumentError("AssetUnavailable", "An indexed worksheet tile has not been loaded.");
}

function checkArea({ from, to }: WorkbookReferenceArea): void {
  checkWorkbookCoordinate(from.row, from.column);
  checkWorkbookCoordinate(to.row, to.column);
  if (to.row < from.row || to.column < from.column) invalid("Invalid workbook area.");
}

// A sparse A:A query must not inspect thousands of unrelated cold tiles.
// The column index also lets a partial read fail before yielding a prefix.
function requireLoaded(index: SheetIndex, top: number, bottom: number, left: number, right: number): void {
  if (!index.coldRows.size) return;
  for (let column = left; column <= right; column++) {
    const rows = index.coldRows.get(column);
    if (!rows) continue;
    let lo = 0, hi = rows.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (rows[mid]! < top) lo = mid + 1;
      else hi = mid;
    }
    if (lo < rows.length && rows[lo]! <= bottom) unavailable();
  }
}

function* selectTiles(index: SheetIndex, area: WorkbookReferenceArea, get: (id: string) => ColumnarTile | undefined) {
  const { sheetId, from, to } = area;
  const top = from.row >>> 8, bottom = to.row >>> 8, left = from.column >>> 5, right = to.column >>> 5;
  requireLoaded(index, top, bottom, left, right);
  if ((bottom - top + 1) * (right - left + 1) <= index.resident.length) {
    for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
      const tile = get(workbookTileId(sheetId, row, col));
      if (tile) yield tile;
    }
  } else {
    const inside = ({ tileRow, tileCol }: WorkbookRegion) =>
      tileRow >= top && tileRow <= bottom && tileCol >= left && tileCol <= right;
    for (const region of index.resident) if (inside(region)) yield get(region.id) ?? unavailable();
  }
}

// Tile planes are column-major. Hold at most one horizontal band and walk
// across its columns before moving down a row. Never decode an implicit blank.
function* bandCells(tiles: ColumnarTile[], area: WorkbookReferenceArea, display: boolean, formulas: boolean,
  decode: (tile: ColumnarTile, offset: number, row: number, column: number) => WorkbookDisplayCell) {
  const start = tiles[0]!.tileRow * TILE_ROWS;
  const end = Math.min(start + TILE_ROWS - 1, area.to.row);
  for (let row = Math.max(start, area.from.row); row <= end; row++) {
    for (const tile of tiles) {
      const left = tile.tileCol * TILE_COLS, right = Math.min(left + TILE_COLS - 1, area.to.column);
      let column = Math.max(left, area.from.column);
      for (let offset = tileOffset(row, column); column <= right; column++, offset += TILE_ROWS) {
        const type = tile.types[offset];
        if (formulas ? type !== CellValueType.Formula : type === CellValueType.Blank && !(display && tile.styleIds[offset])) continue;
        yield decode(tile, offset, row, column);
      }
    }
  }
}

export function workbookReadMetadata(shared: WorkbookSharedData): DeepReadonly<WorkbookMetadata> {
  return freeze(ownWorkbookRecord({
    dateSystem: shared.dateSystem, calculationMode: "auto", activeSheetId: shared.sheets[0]!.sheetId,
    numberFormats: (shared.numberFormats ?? []) as WorkbookMetadata["numberFormats"],
    ...(shared.definedNames ? { names: shared.definedNames as NonNullable<WorkbookMetadata["names"]> } : {}),
    sheets: shared.sheets.map(workbookSheetMetadata),
  }));
}

export function createWorkbookReferenceResolver(store: ColumnarWorkbookStore) {
  const references = workbookReferences(workbookReadMetadata(store.shared));
  return references.resolve.bind(references);
}

export function createWorkbookReadView(store: ColumnarWorkbookStore, options: ReadOptions = {}): WorkbookReadView {
  const { shared, revision, evictionVersion } = store;
  const directory = store instanceof SessionColumnarStore ? store.activeDirectory : undefined;
  const { tiles, untouched } = options;
  const formulas = directory?.formulas;
  const topology = options.topologyRevision ?? (() => formulas?.topologyRevision ?? 0);
  const published = options.publication ?? (() => formulas?.publicationRevision);
  const cacheState = options.cacheState ?? formulas?.cacheState.bind(formulas);
  const size = store.tiles.size, topologyRevision = topology(), publication = published();
  const source = options.index ?? new WorkbookReadIndex(store);
  if (source.store !== store) throw new DocumentError("RevisionConflict", "A workbook index belongs to another store.");
  const index = source.capture(tiles);
  const journal = directory?.journal, generation = journal?.generation, chunks = directory?.chunks;
  const pendingTileGeneration = directory?.pendingTileGeneration;
  const input = options.workbook ?? formulas?.workbook ?? workbookReadMetadata(shared);
  const workbook = isDeeplyFrozen(input) ? input : freeze(ownWorkbookRecord(input));
  const rich = untouched && shared.richTextCells?.length ? new Map(shared.richTextCells.map(cell =>
    [cell.sheetId + "\0" + cell.row + "\0" + cell.column, freeze(ownWorkbookRecord(cell))])) : undefined;
  // A derived bitmap can change during filter publication without a cell edit.
  const filters = new Map([...store.filteredRows].map(([id, bits]) => [id, bits instanceof FilterRows ? bits.snapshot() : bits.words.slice()]));
  // Range evaluation can yield to a cold viewport. Hold the admitted tile
  // references until publication, even when the live cache retires a band.
  const resident = tiles ? new Map(store.tiles) : store.tiles;
  function assertCurrent(): void {
    if (publication !== published() || shared !== store.shared || revision !== store.revision || topologyRevision !== topology()
      || !tiles && (size !== store.tiles.size || evictionVersion !== store.evictionVersion)
      || tiles && store instanceof SessionColumnarStore && store.activeDirectory !== directory
      || pendingTileGeneration !== directory?.pendingTileGeneration
      || directory && (directory.journal !== journal || journal?.generation !== generation || directory.chunks !== chunks))
      throw new WorkbookReadConflict();
  }
  function sheet(id: string): SheetIndex {
    assertCurrent();
    return index.get(id) ?? invalid("Unknown worksheet.");
  }
  function tileFor(id: string): ColumnarTile | undefined {
    return tiles?.get(id) ?? resident.get(id);
  }
  function project(sheetId: string, row: number, column: number, cell: WorkbookCell, candidate = false): WorkbookDisplayCell {
    const style = store.styles.get(cell.styleId ?? 0) as { cssClass?: string; numberFormatId?: string } | null;
    const at = { sheetId, row, column };
    const saved = !candidate && !tiles && rich?.get(sheetId + "\0" + row + "\0" + column);
    const runs = saved && saved.text === cell.value && untouched!(workbookTileId(sheetId, row >>> 8, column >>> 5), row, column)
      ? saved.runs : undefined;
    return { ...at, value: workbookScalarValue(cell), text: cell.value === null ? "" : String(cell.value),
      ...(cell.formula ? { formula: { expression: cell.formula, cacheState: candidate ? "stale" :
        cacheState?.(at, cell) ?? (cell.value === null ? "unavailable" : "imported") } } : {}),
      ...(style?.cssClass ? { cssClass: style.cssClass } : {}),
      ...(style?.numberFormatId ? { formatId: style.numberFormatId } : {}), ...(runs ? { runs } : {}) };
  }
  function getCell(id: string, row: number, column: number): WorkbookDisplayCell | undefined {
    checkWorkbookCoordinate(row, column);
    const tileRow = row >>> 8, tileCol = column >>> 5;
    requireLoaded(sheet(id), tileRow, tileRow, tileCol, tileCol);
    const tile = tileFor(workbookTileId(id, tileRow, tileCol)), offset = tileOffset(row, column);
    if (!tile || tile.types[offset] === CellValueType.Blank && !tile.styleIds[offset]) return;
    return project(id, row, column, readTileCell(tile, offset, store.strings));
  }
  function* cells(area: WorkbookReferenceArea, display: boolean, formulas: boolean) {
    checkArea(area);
    const target = sheet(area.sheetId), band: ColumnarTile[] = [];
    const decode = (tile: ColumnarTile, offset: number, row: number, column: number) => {
      assertCurrent();
      return project(area.sheetId, row, column, readTileCell(tile, offset, store.strings));
    };
    for (const tile of selectTiles(target, area, tileFor)) {
      if (formulas && !tile.formulaAstIds) continue;
      if (band.length && band[0]!.tileRow !== tile.tileRow) {
        yield* bandCells(band, area, display, formulas, decode);
        band.length = 0;
      }
      band.push(tile);
    }
    if (band.length) yield* bandCells(band, area, display, formulas, decode);
    assertCurrent();
  }
  function makeView(metadata: DeepReadonly<WorkbookMetadata>, point: WorkbookReadView["getCell"], scan: typeof cells): WorkbookReadView {
    const view: WorkbookReadView = {
      documentId: options.documentId ?? "workbook", revision, topologyRevision, owner: Object.freeze({}),
      residency: Object.freeze({ size, evictionVersion }), workbook: metadata, references: options.references ?? workbookReferences(workbook),
      ...(shared.locale ? { locale: shared.locale } : {}), assertCurrent,
      regions: id => sheet(id).resident, getCell: point,
      storedCells: area => scan(area, false, false), displayCells: area => scan(area, true, false),
      readWindow({ sheetId, row, column, rows, columns }: WorkbookViewport) {
        if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) || rows < 1 || columns < 1) invalid("Invalid workbook window.");
        checkLimit(rows * columns, DEFAULT_WORKBOOK_READ_LIMITS.maxWindowCells);
        return [...scan({ sheetId, from: { row, column }, to: { row: row + rows - 1, column: column + columns - 1 } }, true, false)];
      },
      *formulaCells() {
        for (const { sheetId } of metadata.sheets) {
          const area = { sheetId, from: { row: 0, column: 0 }, to: { row: MAX_SHEET_ROWS - 1, column: MAX_SHEET_COLUMNS - 1 } };
          for (const cell of scan(area, false, true))
            yield { sheetId, row: cell.row, column: cell.column, expression: cell.formula!.expression };
        }
      },
      manuallyHidden(id, row) {
        sheet(id);
        checkWorkbookCoordinate(row, 0);
        const hidden = store.hiddenRows.get(id)!;
        return row < hidden.length && hidden.get(row);
      },
      filtered(id, row) {
        sheet(id);
        checkWorkbookCoordinate(row, 0);
        return !!(filters.get(id)![row >>> 5]! & (1 << (row & 31)));
      },
      withCandidate(id, row, column, cell) {
        checkWorkbookCoordinate(row, column);
        // The surrounding range and point reads share the same admission rule.
        requireLoaded(sheet(id), row >>> 8, row >>> 8, column >>> 5, column >>> 5);
        checkWorkbookCell(cell);
        const value = cell.value !== null || cell.formula || cell.styleId ? freeze(project(id, row, column, cell, true)) : undefined;
        const sheets = metadata.sheets.map(s => s.sheetId === id ? Object.freeze({ ...s, conditionalRules: Object.freeze([]) }) : s);
        return makeView(Object.freeze({ ...metadata, sheets: Object.freeze(sheets) }), (s, r, c) => {
          assertCurrent();
          return s === id && r === row && c === column ? value : point(s, r, c);
        }, function* (area, display, formulas) {
          const hit = area.sheetId === id && row >= area.from.row && row <= area.to.row && column >= area.from.column && column <= area.to.column;
          let insert = hit && value && (formulas ? !!value.formula : display || value.value.type !== "blank" || !!value.formula);
          for (const current of scan(area, display, formulas)) {
            if (hit) {
              const order = current.row - row || current.column - column;
              if (insert && order >= 0) { yield value!; assertCurrent(); insert = false; }
              if (!order) continue;
            }
            yield current;
          }
          assertCurrent();
          if (insert) { yield value!; assertCurrent(); }
        });
      },
    };
    return Object.freeze(view);
  }
  return makeView(workbook, getCell, cells);
}
