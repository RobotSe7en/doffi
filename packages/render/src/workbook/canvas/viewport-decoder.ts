import { DocumentError } from "@doffi/core";
import type { WorkbookCellValue } from "@doffi/core";

export interface WorkbookViewportCell {
  readonly type: number; readonly flags: number; readonly styleId: number; readonly value: WorkbookCellValue;
}
const utf8Decoder = new TextDecoder("utf-8", { fatal: true });
/** DataView reads the transferred backing store in place, including unaligned
 * byte slices. Only the encoded label table needs UTF-8 decoding. */
export class DecodedWorkbookViewport {
  readonly row: number; readonly column: number; readonly rows: number; readonly columns: number; readonly revision: number;
  readonly cells: Uint8Array;
  readonly labels: readonly string[];
  private readonly data: DataView;
  constructor(readonly frame: Uint8Array) {
    const fail = (): never => { throw new DocumentError("InvalidDocument", "Invalid DWV2 viewport frame."); };
    if (!(frame instanceof Uint8Array) || frame.length < 34 || frame[0] !== 68 || frame[1] !== 87 || frame[2] !== 86 || frame[3] !== 50) fail();
    this.data = new DataView(frame.buffer, frame.byteOffset, frame.byteLength);
    this.row = this.data.getUint32(4, true); this.column = this.data.getUint32(8, true);
    this.rows = this.data.getUint32(12, true); this.columns = this.data.getUint32(16, true); this.revision = this.data.getUint32(20, true);
    const count = this.rows * this.columns, end = 32 + count * 24, bytes = this.data.getUint32(24, true);
    if (count > 100000 || this.row + this.rows > 1048576 || this.column + this.columns > 16384 || end + bytes !== frame.length || bytes < 2) fail();
    this.cells = frame.subarray(32, end);
    let labels: unknown;
    try { labels = JSON.parse(utf8Decoder.decode(frame.subarray(end))); } catch { fail(); }
    if (!Array.isArray(labels) || labels.some(label => typeof label !== "string" || label.length > 32767)) fail();
    this.labels = labels as string[];
    for (let index = 0; index < count; index++) {
      const pos = 32 + index * 24, type = frame[pos]!;
      if (type > 4 || frame[pos + 1]! > 3 || (type === 2 || type === 4) && this.data.getUint32(pos + 16, true) >= this.labels.length || type === 1 && !Number.isFinite(this.data.getFloat64(pos + 8, true))) fail();
    }
  }
  at(row: number, column: number): WorkbookViewportCell | undefined {
    if (!Number.isInteger(row) || !Number.isInteger(column) || row < this.row || row >= this.row + this.rows || column < this.column || column >= this.column + this.columns) return undefined;
    const pos = 32 + ((row - this.row) * this.columns + column - this.column) * 24, type = this.frame[pos]!;
    return { type, flags: this.frame[pos + 1]!, styleId: this.data.getUint32(pos + 4, true), value: type === 0 ? null : type === 1 ? this.data.getFloat64(pos + 8, true) : type === 3 ? this.data.getFloat64(pos + 8, true) !== 0 : this.labels[this.data.getUint32(pos + 16, true)]! };
  }
}
export function decodeWorkbookViewport(frame: Uint8Array): DecodedWorkbookViewport { return new DecodedWorkbookViewport(frame); }
