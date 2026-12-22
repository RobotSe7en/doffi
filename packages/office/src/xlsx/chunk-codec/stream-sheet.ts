import { CellValueType, decodeWorkbookTile, encodeWorkbookTile, DocumentError, type ColumnarTile } from "@doffi/core";
import type { ColumnarWorkbookStore, WorkbookPackageStore, WorkbookSheetDescriptor, DocumentReadLimits, WorkbookCell, WorkbookV3AxisSize, WorkbookFilterState, WorkbookKernelSession } from "@doffi/core";
import { deflateSync, inflateSync, Inflate } from "fflate/browser";
import { SaxesParser } from "saxes";
import { createXmlStreamDecoder, encodeUtf8 } from "../../ooxml/codecs.js";
import { invalidZip, updateCrc32, zipLimit } from "../../zip-format.js";
import { DenseRowReader } from "../scan.js";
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

export function localScratch(store: WorkbookPackageStore): TileScratch {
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
export interface StreamingSheet extends WorkbookSheetDescriptor {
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

function dataStart(xml: string): { start: number; descentNamespace: string | undefined } {
  let descentNamespace: string | undefined;
  let end = -1, depth = 0;
  const parser = new SaxesParser({xmlns:true});
  parser.on("doctype", () => { throw new Error("Invalid worksheet DTD."); });
  parser.on("opentag", tag => {
    if (++depth === 2 && tag.local === "sheetData" && !tag.isSelfClosing) {
      end = parser.position;
      descentNamespace = parser.resolve("x14ac");
    }
  });
  parser.on("closetag", () => { depth--; });
  parser.write(xml).close();
  if (end < 0) throw new Error("Missing native row stream.");
  return { start: end, descentNamespace };
}

// Narrow platform types keep the Office package usable without DOM typings.
interface RawInflater {
  readable: { pipeTo(target: unknown): Promise<void> };
  writable: { getWriter(): {
    write(bytes: Uint8Array): Promise<void>;
    close(): Promise<void>;
    abort(): Promise<void>;
  } };
}

/** On supported hosts a native stream reuses its DEFLATE window, especially
 * at the end of a part where the remaining byte budget forces tiny pushes. */
function nativeInflater(accept: (bytes: Uint8Array) => void) {
  const { DecompressionStream, WritableStream } = globalThis as unknown as {
    DecompressionStream?: new (format: "deflate-raw") => RawInflater;
    WritableStream?: new (sink: {write: typeof accept}) => unknown;
  };
  if (!DecompressionStream || !WritableStream) return;
  let inflater: RawInflater;
  try { inflater = new DecompressionStream("deflate-raw"); }
  catch { return; } // Older implementations only support gzip and zlib.
  const writer = inflater.writable.getWriter();
  const drained = inflater.readable.pipeTo(new WritableStream({ write: accept }));
  // The readable side may reject before the pending write observes failure.
  // Always join both sides, including cancellation by the export consumer.
  const joined = drained.then(() => undefined, (error: unknown) => ({ error }));
  return { writer, joined };
}

/** Read one native CAS segment at a time. Keep a single inflater/decoder
 * across segment boundaries (including split UTF-16 units), and validate the
 * full size and CRC even though the trailer lives in the metadata skeleton. */
async function* rowWindows({ index, store, check }: StreamOutput) {
  if (index.method !== 0 && index.method !== 8) invalidZip();
  let offset = 0, written = 0, crc = 0xffffffff, buffer = "", base = 0, next = -1, previousBand = -1;
  let decoder: ReturnType<typeof createXmlStreamDecoder> | undefined, leading: number | undefined;
  function accept(chunk: Uint8Array): void {
    if (!chunk.length) return;
    written += chunk.length;
    if (written > index.size) invalidZip();
    crc = updateCrc32(chunk, crc);
    if (!decoder) {
      if (leading !== undefined) {
        const combined = new Uint8Array(chunk.length + 1);
        combined[0] = leading;
        combined.set(chunk, 1);
        chunk = combined;
      } else if (chunk.length === 1) { leading = chunk[0]; return; }
      decoder = createXmlStreamDecoder(chunk[0] === 0xff && chunk[1] === 0xfe ? "utf-16le"
        : chunk[0] === 0xfe && chunk[1] === 0xff ? "utf-16be" : "utf-8");
    }
    buffer += decoder.decode(chunk, {stream:true});
  }
  const native = index.method === 8 ? nativeInflater(accept) : undefined;
  const inflater = index.method === 8 && !native ? new Inflate(accept) : undefined;
  let complete = false;
  try {
    for (const ref of index.segments) {
      check();
      if (!Number.isSafeInteger(ref.byteLength) || ref.byteLength <= 0 || ref.byteLength > 1024 * 1024 || offset + ref.byteLength > index.byteLength)
        throw new Error("Invalid worksheet segment.");
      const bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
      if (bytes.length !== ref.byteLength) throw new Error("Incomplete worksheet segment.");
      // Match inflatePart's residual size bound (1032 output bytes per input byte).
      for (let i = 0; i < bytes.length;) {
        const step = index.method === 8 ? Math.max(128, Math.min(4096, Math.floor((index.size - written) / 1032))) : 65536;
        const piece = bytes.subarray(i, i + step);
        i += piece.length;
        offset += piece.length;
        if (native) {
          await native.writer.write(piece);
          if (offset === index.byteLength) {
            await native.writer.close();
            const failure = await native.joined;
            if (failure) throw failure.error;
            complete = true;
          }
        } else if (inflater) inflater.push(piece, offset === index.byteLength);
        else accept(piece);
        while (next < index.bands.length) {
          const item = index.bands[next], end = item ? item.end : index.start;
          if (!Number.isSafeInteger(end) || end <= base || end > index.size)
            throw new DocumentError("InvalidDocument", "Invalid native worksheet offsets.");
          zipLimit(end - base, 32 * 1024 * 1024);
          if (base + buffer.length < end) break;
          if (item) {
            const {band, first} = item;
            if (!Number.isInteger(band) || band <= previousBand || band > 4095 || !Number.isInteger(first) || first >>> 8 !== band)
              throw new Error("Invalid worksheet stream index.");
            previousBand = band;
            yield { band, first, rows: buffer.slice(0, end - base) };
          }
          buffer = buffer.slice(end - base);
          base = end;
          next++;
        }
        if (next === index.bands.length) buffer = "";
      }
    }
  } finally {
    if (native && !complete) await Promise.allSettled([native.writer.abort(), native.joined]);
  }
  if (!decoder || offset !== index.byteLength || written !== index.size || next !== index.bands.length ||
      ((crc ^ 0xffffffff) >>> 0) !== index.crc) invalidZip();
  decoder.decode();
}

/** An axis edit can move rows across tile boundaries. Emit only complete
 * destination bands, preserving native row attributes and unrelated children. */
async function* rewrittenRows(source: ReturnType<typeof rowWindows>, options: StreamOutput, head:string, tail:string): ReturnType<typeof rowWindows> {
  if (!options.rewriteRows) { yield* source; return; }
  let band = -1, pieces:string[] = [], first = 0;
  for await (const native of source) {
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
  store: WorkbookPackageStore;
  sheet: WorkbookSheetDescriptor;
  index: NativeRowStream;
  session: WorkbookKernelSession;
  plainStrings: ReadonlyMap<string, number>;
  source: string;
  limits: DocumentReadLimits;
  maxZipBytes: number;
  touched: ReadonlySet<string> | undefined;
  sizes: readonly WorkbookV3AxisSize[];
  filter: WorkbookFilterState | undefined;
  onEdits(count: number): void;
  check(): void;
}
/** A changed dense band needs no per-cell XML trees or string-keyed edit
 * map. Require the same complete grammar as import, including coordinates.
 * On any residual, sparse insertion, formula or unknown value the original
 * patcher handles the entire band. No output escapes before this succeeds. */
function denseBand(rows: string, tile: ColumnarTile, id: string, options: StreamOutput, reader: DenseRowReader,
    changed: Uint8Array, descentNamespace: string | undefined, extra: readonly {row: number; column: number}[] | undefined): { rows: string; count: number } | undefined {
  if (tile.tileCol !== 0) return;
  changed.fill(0);
  let count = 0;
  for (const at of options.session.changedTileCells(id)) { changed[at] = 1; count++; }
  if (count < 256) return;
  for (const { row, column } of extra ?? []) {
    if (column >= 32) return;
    const at = column * 256 + (row & 255);
    if (!changed[at]) { changed[at] = 1; count++; }
  }
  let start = 0, previous = -1, emitted = 0;
  const output: string[] = [];
  while (start < rows.length) {
    const close = rows.indexOf("</row>", start);
    if (close < 0 || !reader.parse(rows, start, close + 6, descentNamespace) || reader.count > 32 ||
        reader.row >>> 8 !== tile.tileRow || reader.row <= previous) return;
    previous = reader.row;
    let row = rows.slice(start, reader.ends[0]);
    for (let col = 0, at = reader.row & 255; col < reader.count; col++, at += 256) {
      if (!changed[at]) {
        row += rows.slice(reader.ends[col], reader.ends[col + 1]);
        continue;
      }
      const type = tile.types[at]!, style = tile.styleIds[at]!;
      const pool = options.session.store.strings;
      let formula = "";
      const value = type === CellValueType.Number ? tile.numbers[at] : type === CellValueType.String ?
        options.plainStrings.get(pool.get(tile.stringIds[at]!)) : tile.cachedValues?.get(at);
      if (typeof value !== "number") return;
      if (type === CellValueType.Formula) {
        if (col !== reader.count - 1 || !reader.formula || reader.formula !== pool.get(tile.formulaAstIds![at]!)) return;
        formula = "<f>" + reader.formula.slice(1) + "</f>";
      }
      // Preserve the native coordinate, rewriting only the payload attributes.
      const opening = reader.ends[col]!;
      row += rows.slice(opening, rows.indexOf('"', opening + 6) + 1) +
        (style ? ' s="' + style + '"' : '') + (type === CellValueType.String ? ' t="s"' : '') + '>' + formula + '<v>' + value + '</v></c>';
      emitted++;
    }
    output.push(row + "</row>");
    start = close + 6;
  }
  return emitted === count ? { rows: output.join(""), count } : undefined;
}

export async function* streamPatchedSheet(options: StreamOutput): AsyncGenerator<Uint8Array> {
  const {sheet, index, limits, session, filter} = options;
  if (!Number.isSafeInteger(index.size) || !Number.isSafeInteger(index.byteLength) || index.size < 1 || index.byteLength < 1)
    throw new Error("Invalid worksheet stream size.");
  zipLimit(index.size, limits.maxFileBytes);
  zipLimit(index.byteLength, options.maxZipBytes);
  const filtered = (row: number) => session.store.filteredRows.get(sheet.sheetId)!.get(row);
  const hidden = (row: number) => session.store.hiddenRows.get(sheet.sheetId)!.get(row);
  let skeleton = patchWorksheetAxisSizes(options.source, options.sizes.filter(x => x.axis === "column"), col => session.store.measurementColumnWidths.get(sheet.sheetId)!.get(col));
  if (filter) skeleton = patchWorksheetFilter(skeleton, filter, filtered, hidden, 0);
  const {start, descentNamespace} = dataStart(skeleton), head = skeleton.slice(0, start), tail = skeleton.slice(start);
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
  const windows = rewrittenRows(rowWindows(options), options, head,tail);
  try {
    let current = await windows.next();
    const reader = new DenseRowReader(), changed = new Uint8Array(8192);
    const last = Math.max(Math.ceil(sheet.rowCount / 256), (index.bands[index.bands.length - 1]?.band ?? 0) + 1);
    for (let band = 0; band < last; band++) {
      options.check();
      const native = !current.done && current.value.band === band ? current.value : undefined;
      const edits = new Map<string, WorkbookCell>();
      const tiles = ids.get(band) ?? [];
      let dense: ReturnType<typeof denseBand>;
      if (tiles.length) {
        await session.ensureChunksLoaded(tiles);
        if (native && tiles.length === 1 && !options.rewriteRows) {
          const id = tiles[0]!;
          dense = denseBand(native.rows, session.store.tiles.get(id)!, id, options, reader, changed, descentNamespace, extraCells.get(band));
        }
      }
      if (tiles.length && !dense) {
        for (const id of tiles) {
          const tile = session.store.tiles.get(id)!;
          for (const offset of session.changedTileCells(id)) {
            const row = tile.tileRow * 256 + offset % 256, column = tile.tileCol * 32 + Math.floor(offset / 256);
            const cell = session.store.getCell(sheet.sheetId, row, column);
            // Structural XML rewriting already removed cells outside the new
            // extent. Do not synthesize an empty row for a vacated tail.
            if ((row >= sheet.rowCount || column >= sheet.columnCount) && cell.value === null && !cell.styleId && !cell.formula) continue;
            edits.set(row + "." + column, cell);
          }
        }
        for (const {row,column} of extraCells.get(band) ?? [])
          edits.set(row + "." + column,session.store.getCell(sheet.sheetId,row,column));
      }
      if (tiles.length) session.releaseCleanTiles();
      options.onEdits(dense?.count ?? edits.size);
      let rows = dense?.rows ?? native?.rows ?? "";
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
      if (native) current = await windows.next();
    }
    if (!current.done) throw new Error("Unconsumed worksheet rows.");
  } finally { await windows.return(undefined); }
  yield encodeUtf8(tail);
}
