import { decodeWorkbookTile, encodeWorkbookTile, DocumentError } from "@doffi/core";
import type { ColumnarWorkbookStore, WorkbookV3PackageStore, WorkbookV3Sheet, DocumentReadLimits, WorkbookV3Cell, WorkbookV3AxisSize, WorkbookV3FilterState, WorkbookKernelSession } from "@doffi/core";
import { deflateSync, inflateSync } from "fflate/browser";
import { SaxesParser } from "saxes";
import { inflatePart, type DeferredZipPart } from "../document-zip.js";
import { encodeUtf8 } from "../ooxml/codecs.js";
import { decodeXmlWindows } from "../ooxml/xml-stream.js";
import { zipLimit } from "../zip-format.js";
import { patchWorksheetCells } from "./patch.js";
import { patchWorksheetAxisSizes } from "./axis-patch.js";
import { patchWorksheetFilter } from "./filter-patch.js";

/** Scratch belongs to one import, never to the destination package. Untrusted
 * data can't publish a partial manifest before the final XML and CRC checks. */
export interface TileScratch {
  put(id: string, bytes: Uint8Array): Promise<void>;
  take(id: string): Promise<Uint8Array>;
  commit(id: string): Promise<void>;
}

export function localScratch(store: WorkbookV3PackageStore): TileScratch {
  const pending = new Map<string, Uint8Array>();
  const take = async (id: string) => {
    const frame = pending.get(id);
    if (!frame) throw new Error("Missing provisional worksheet tile.");
    pending.delete(id);
    return inflateSync(frame);
  };
  return {
    async put(id, bytes) { pending.set(id, deflateSync(bytes, {level: 1})); },
    take,
    async commit(id) { await store.commitChunkSnapshot(id, await take(id), 0); }
  };
}

export class TileWriter {
  readonly ids: Set<string> = new Set();
  private readonly ready = new Map<string, Uint8Array>();
  private band = -1;
  constructor(private readonly engine: ColumnarWorkbookStore, private readonly scratch: TileScratch) {}
  visit(row: number): void {
    if (this.band === row >>> 8) return;
    this.seal();
    this.band = row >>> 8;
  }
  seal(): void {
    for (const [id, tile] of this.engine.tiles) {
      this.ids.add(id);
      this.ready.set(id, encodeWorkbookTile(tile));
    }
    this.engine.tiles.clear();
  }
  async drain(): Promise<void> {
    for (const [id, frame] of this.ready) await this.scratch.put(id, frame);
    this.ready.clear();
  }
  async restore(id: string): Promise<void> {
    if (this.ids.has(id)) this.engine.tiles.set(id, decodeWorkbookTile(await this.scratch.take(id)));
  }
}

interface RowIndex {
  start: number;
  bands: { band: number; end: number; first: number }[];
}
export interface NativeRowStream extends RowIndex {
  segments: {sha256:string; byteLength:number}[];
  byteLength: number;
  size: number;
  method: number;
  crc: number;
}
export interface StreamingSheet extends WorkbookV3Sheet {
  readonly nativeRows?: NativeRowStream;
  /** Packed 20-bit row / 14-bit column addresses, only for native shared groups. */
  readonly sharedFormulaGroups?: readonly (readonly number[])[];
}

/** SAX positions refer to decoded UTF-16 units. Keep only the worksheet
 * header, trailer and one end offset per group of 256 rows. */
export class WorksheetWindows {
  private base = 0;
  private pending = "";
  private prefix = "";
  readonly index: RowIndex = { start: 0, bands: [] };
  constructor(private readonly writer: TileWriter, private readonly maxMetadata: number) {}
  observe(text: string): void { this.pending += text; }
  data(end: number): void {
    this.prefix = this.pending.slice(0, end);
    this.index.start = end;
  }
  row(row: number, end: number): void {
    const bands = this.index.bands, previous = bands[bands.length - 1];
    if (previous?.band === row >>> 8) previous.end = end;
    else bands.push({ band: row >>> 8, first: row, end });
  }
  async drain(): Promise<void> {
    const bands = this.index.bands;
    const through = bands[bands.length - 1]?.end ?? this.index.start;
    if (through > this.base) {
      this.pending = this.pending.slice(through - this.base);
      this.base = through;
    }
    zipLimit(this.prefix.length + this.pending.length, this.maxMetadata);
    await this.writer.drain();
  }
  skeleton(): Uint8Array {
    return encodeUtf8(this.prefix.replace(/(<\?xml[^>]*encoding\s*=\s*["'])utf-16(?:le|be)?/i, "$1UTF-8") + this.pending);
  }
}

function dataStart(xml: string): number {
  let end = -1, depth = 0;
  const parser = new SaxesParser({xmlns:true});
  parser.on("doctype", () => { throw new Error("Invalid worksheet DTD."); });
  parser.on("opentag", tag => {
    if (++depth === 2 && tag.local === "sheetData" && !tag.isSelfClosing) end = parser.position;
  });
  parser.on("closetag", () => { depth--; });
  parser.write(xml).close();
  if (end < 0) throw new Error("Missing native row stream.");
  return end;
}

function* rowWindows(part: DeferredZipPart, index: RowIndex, limits: DocumentReadLimits) {
  const windows = decodeXmlWindows({byteLength: part.entry.size, chunks: () => inflatePart(part, limits)});
  let base = 0, buffer = "", previousBand = -1;
  function through(end: number): string {
    if (!Number.isSafeInteger(end) || end <= base || end > part.entry.size)
      throw new DocumentError("InvalidDocument", "Invalid native worksheet offsets.");
    zipLimit(end - base, 32 * 1024 * 1024);
    while (base + buffer.length < end) {
      const next = windows.next();
      if (next.done) throw new Error("Truncated worksheet stream.");
      buffer += next.value.text;
    }
    const text = buffer.slice(0, end - base);
    buffer = buffer.slice(end - base);
    base = end;
    return text;
  }
  through(index.start);
  for (const {band, end, first} of index.bands) {
    if (!Number.isInteger(band) || band <= previousBand || band > 4095 || !Number.isInteger(first) || first >>> 8 !== band)
      throw new Error("Invalid worksheet stream index.");
    previousBand = band;
    yield {band, first, rows: through(end)};
  }
  // Finish CRC, byte budget and decoder checks even though the trailer was
  // already projected into the metadata part on import.
  for (const _ of windows) { /* exhaust */ }
}

/** An axis edit can move rows across tile boundaries. Emit only complete
 * destination bands, preserving native row attributes and unrelated children. */
function* rewrittenRows(source: ReturnType<typeof rowWindows>, options: StreamOutput, head:string, tail:string): ReturnType<typeof rowWindows> {
  if (!options.rewriteRows) { yield* source; return; }
  let band = -1, pieces:string[] = [], first = 0;
  for (const native of source) {
    const xml = options.rewriteRows(options.sheet.nativePart!,head + native.rows + tail,native.first);
    const parser = new SaxesParser({xmlns:true});
    let depth = 0, start = -1, row = native.first - 1;
    const completed: {band:number; first:number; rows:string}[] = [];
    parser.on("opentag",tag=>{
      if (++depth !== 3 || tag.local !== "row") return;
      start = xml.lastIndexOf("<",parser.position-1);
      row = tag.attributes.r ? Number(tag.attributes.r.value)-1 : row+1;
      const next = row >>> 8;
      if (next !== band) {
        if (next < band) throw new Error("Non-monotone worksheet transformation.");
        if (pieces.length) completed.push({band,first,rows:pieces.join("")});
        pieces=[]; band=next; first=row;
      }
    });
    parser.on("closetag",tag=>{
      if (depth-- === 3 && tag.local === "row" && start>=0) { pieces.push(xml.slice(start,parser.position)); start=-1; }
    });
    parser.write(xml).close();
    yield* completed;
  }
  if (pieces.length) yield {band,first,rows:pieces.join("")};
}

interface StreamOutput {
  rewriteRows: ((part:string,xml:string,first:number)=>string) | undefined;
  calculated: readonly {row:number;column:number}[];
  store: WorkbookV3PackageStore;
  sheet: WorkbookV3Sheet;
  index: NativeRowStream;
  session: WorkbookKernelSession;
  source: string;
  limits: DocumentReadLimits;
  maxZipBytes: number;
  touched: ReadonlySet<string> | undefined;
  sizes: readonly WorkbookV3AxisSize[];
  filter: WorkbookV3FilterState | undefined;
  onEdits(count: number): void;
  check(): void;
}
export async function* streamPatchedSheet(options: StreamOutput): AsyncGenerator<Uint8Array> {
  const {store, sheet, index, limits, session, filter} = options;
  if (!Number.isSafeInteger(index.size) || !Number.isSafeInteger(index.byteLength) || index.size < 1 || index.byteLength < 1)
    throw new Error("Invalid worksheet stream size.");
  zipLimit(index.size, limits.maxFileBytes);
  zipLimit(index.byteLength, options.maxZipBytes);
  const compressed = new Uint8Array(index.byteLength);
  let offset = 0;
  for (const ref of index.segments) {
    if (!Number.isSafeInteger(ref.byteLength) || ref.byteLength <= 0 || ref.byteLength > 1024 * 1024 || offset + ref.byteLength > compressed.length)
      throw new Error("Invalid worksheet segment.");
    const bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
    if (bytes.length !== ref.byteLength) throw new Error("Incomplete worksheet segment.");
    compressed.set(bytes,offset);
    offset+=bytes.length;
  }
  if (offset !== compressed.length) throw new Error("Incomplete worksheet stream.");
  const source = {compressed, entry: {path: sheet.nativePart!, method: index.method, size: index.size, compressedSize: index.byteLength, crc: index.crc, dataOffset: 0, directory: false}};
  const filtered = (row: number) => session.store.filteredRows.get(sheet.sheetId)!.get(row);
  const hidden = (row: number) => session.store.hiddenRows.get(sheet.sheetId)!.get(row);
  let skeleton = patchWorksheetAxisSizes(options.source, options.sizes.filter(x => x.axis === "column"), col => session.store.measurementColumnWidths.get(sheet.sheetId)!.get(col));
  if (filter) skeleton = patchWorksheetFilter(skeleton, filter, filtered, hidden, 0);
  const start = dataStart(skeleton), head = skeleton.slice(0, start), tail = skeleton.slice(start);
  yield encodeUtf8(head);
  const ids = new Map<number, string[]>();
  for (const id of sheet.tileIds) {
    if (options.touched && !options.touched.has(id)) continue;
    const band = Number(id.slice(sheet.sheetId.length + 2).split(".")[0]);
    if (!Number.isInteger(band) || band < 0 || band > 4095) throw new Error("Invalid worksheet band.");
    if (!ids.has(band)) ids.set(band, []);
    ids.get(band)!.push(id);
  }
  const extraCells = new Map<number,{row:number; column:number}[]>();
  for (const cell of options.calculated) {
    const band = cell.row >>> 8;
    if (!extraCells.has(band)) extraCells.set(band,[]);
    extraCells.get(band)!.push(cell);
  }
  const windows = rewrittenRows(rowWindows(source,index,limits), options, head,tail);
  let current = windows.next();
  const last = Math.max(Math.ceil(sheet.rowCount / 256), (index.bands[index.bands.length - 1]?.band ?? 0) + 1);
  for (let band = 0; band < last; band++) {
    options.check();
    const native = !current.done && current.value.band === band ? current.value : undefined;
    const edits = new Map<string, WorkbookV3Cell>();
    const tiles = ids.get(band) ?? [];
    if (tiles.length) {
      await session.ensureChunksLoaded(tiles);
      for (const id of tiles) {
        const tile = session.store.tiles.get(id)!;
        for (const offset of session.changedTileCells(id)) {
          const row = tile.tileRow * 256 + offset % 256, column = tile.tileCol * 32 + Math.floor(offset / 256);
          edits.set(row + "." + column, session.store.getCell(sheet.sheetId, row, column));
        }
      }
      for (const {row,column} of extraCells.get(band) ?? [])
        edits.set(row + "." + column,session.store.getCell(sheet.sheetId,row,column));
      session.releaseCleanTiles();
    }
    options.onEdits(edits.size);
    let rows = native?.rows ?? "";
    const sizes = options.sizes.filter(size => size.axis === "row" && size.index >>> 8 === band);
    if (edits.size || sizes.length || filter) {
      const first = native?.first ?? band * 256;
      let xml = head + rows + tail;
      if (edits.size) xml = patchWorksheetCells(xml, edits, first);
      if (filter) xml = patchWorksheetFilter(xml, filter, filtered, hidden, Math.min(sheet.rowCount, (band+1)*256), band*256, first);
      if (sizes.length) xml = patchWorksheetAxisSizes(xml, sizes, undefined, first);
      rows = xml.slice(head.length, xml.length - tail.length);
    }
    if (rows) yield encodeUtf8(rows);
    if (native) current = windows.next();
  }
  if (!current.done) throw new Error("Unconsumed worksheet rows.");
  yield encodeUtf8(tail);
}
