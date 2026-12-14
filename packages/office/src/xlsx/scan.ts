import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits, WorkbookCoordinate } from "@doffi/core";
import { check, deleteXmlAttr, fail, S } from "../ooxml/xml.js";
import type { XmlBudget, XmlNode } from "../ooxml/xml.js";
import { streamXml, type XmlStreamBytes } from "../ooxml/xml-stream.js";
import type { ImportControl } from "../import-control.js";
import { address, attributes, integer, value } from "./values.js";
import { isFilterHiddenRow } from "./row-filter-extension.js";

const preserveWhitespaceTags = new Set([
  "t",
  "v",
  "f",
  "formula",
  "formula1",
  "formula2",
  "oddHeader",
  "oddFooter",
  "evenHeader",
  "evenFooter",
  "firstHeader",
  "firstFooter",
]);

export interface WorksheetScanOptions {
  readonly limits: DocumentReadLimits;
  readonly budget: XmlBudget;
  readonly maxRetainedNodes: number;
  readonly control: ImportControl;
  readonly sheetId: string;
  readonly pass: 0 | 1;
  readonly cell: (node: XmlNode, coordinate: WorkbookCoordinate) => void;
  readonly denseRow?: (record: DenseRowReader) => void;
  readonly richStrings?: ReadonlyMap<number, unknown>;
  readonly drain?: () => Promise<void>;
  readonly windows?: {
    observe(text: string): void;
    data(end: number): void;
    row(row: number, end: number): void;

  };
  readonly row?: (node: XmlNode, row: number, filterHidden: boolean) => void;
}

/** One cell record at a time, including very wide sparse rows. Missing native
 * coordinates are inferred in sequence; duplicate or reversed positions fail. */
export async function scanWorksheet(bytes: XmlStreamBytes, part: string, options: WorksheetScanOptions): Promise<XmlNode> {
  let root: XmlNode | undefined, data: XmlNode | undefined, rowNode: XmlNode | undefined, row = -1, column = -1;
  let cell: XmlNode | undefined, at: WorkbookCoordinate | undefined;
  const dense = options.denseRow && new DenseRowReader();
  return streamXml(bytes, part, {
    limits: options.limits, budget: options.budget, maxRetainedNodes: options.maxRetainedNodes,
    maxTextCodeUnits: 32767 * 7, control: options.control,
    progress: (completed, total) => ({ phase: "worksheet", completed: completed + options.pass * total, total: total * 2, sheetId: options.sheetId }),
    ignoreWhitespace: node => node.uri === S && !preserveWhitespaceTags.has(node.name),
    ...(options.windows ? {observe: (text: string) => options.windows!.observe(text)} : {}),
    ...(options.drain ? {drain:options.drain} : {}),
    ...(dense ? {records:{
      close: "</row>",
      consume(source: string, start: number, end: number, parent: XmlNode, position: number, retained: number) {
        if (parent !== data || parent.namespaces[""] !== S || !dense.parse(source, start, end, parent.namespaces.x14ac, options.richStrings)) return false;
        if (dense.row <= row || dense.row >= 1_048_576) fail(parent,"Invalid numeric row coordinate.");
        const formula = dense.formula !== undefined;
        options.budget.nodes += 1 + dense.count * 3 + (formula ? 2 : 0);
        if (options.budget.nodes > options.limits.maxNodes || retained + (formula ? 6 : 4) > options.maxRetainedNodes || options.limits.maxDepth < 5)
          throw new DocumentError("ResourceLimitExceeded","Numeric worksheet rows exceed the XML budget.");
        row = dense.row;
        options.denseRow!(dense);
        options.windows?.row(row,position);
        return true;
      }
    }} : {}),
    open(node, parent, end) {
      if (!parent) {
        if (node.uri !== S || node.name !== "worksheet") fail(node, "The worksheet root is invalid.");
        root = node;
      } else if (parent === root && node.uri === S && node.name === "sheetData") {
        if (data) fail(node, "A worksheet has duplicate cell tables.");
        attributes(node, []); data = node; options.windows?.data(end);
      } else if (parent === data && node.uri === S && node.name === "row") {
        const next = integer(node, "r", 1, 1_048_576, row + 2) - 1;
        if (next <= row) fail(node, "Worksheet rows must have unique increasing coordinates.");
        // Excel records the measured text descent as an extension. Preserve
        // its XML in the native stream but don't turn it into a row height.
        const descent = node.attrs.get(X14AC + " dyDescent");
        if (descent !== undefined) {
          if (!/^(?:[0-9]+(?:[.][0-9]*)?|[.][0-9]+)(?:[Ee][+-]?[0-9]+)?$/.test(descent) || !Number.isFinite(+descent))
            fail(node, "Invalid worksheet row descent.");
          deleteXmlAttr(node, X14AC + " dyDescent");
        }
        row = next; column = -1; rowNode = node;
      } else if (parent === rowNode && node.uri === S && node.name === "c") {
        const source = value(node, "r");
        if (source !== undefined && source.includes("$")) fail(node, "A native cell coordinate is invalid.");
        const coordinate = source === undefined ? { row, column: column + 1 } : address(source, node);
        if (coordinate.row !== row || coordinate.column <= column || coordinate.column >= 16384) fail(node, "Worksheet cells must have unique increasing coordinates in their row.");
        column = coordinate.column; cell = node; at = coordinate;
      } else if (node.uri === S && (node.name === "row" || node.name === "c" || node.name === "sheetData")) {
        fail(node, "A worksheet cell-table element is misplaced.");
      }
    },
    complete(node, parent, end) {
      if (node === cell) { options.cell(node, at!); cell = undefined; return false; }
      if (node === rowNode && parent === data) {
        const filterHidden = isFilterHiddenRow(node);
        options.row?.(node, row, filterHidden);
        options.windows?.row(row, end);
        rowNode = undefined;
        return false;
      }
      if (node === data) check(node, [], S);
      if (node === root && !data) fail(node, "A worksheet has no cell table.");
      return true;
    },
  });
}

const X14AC = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac";

/** Common contiguous numeric and shared-string cells. Parse the
 * complete grammar into reusable scratch before emitting anything. Unknown
 * syntax, escaped values, sparse coordinates and shared formulas use SAX. */
export class DenseRowReader {
  readonly styles: Uint32Array = new Uint32Array(16384);
  readonly shared: Uint8Array = new Uint8Array(16384);
  readonly values: Float64Array = new Float64Array(16384);
  private readonly rowStart = /<row r="([1-9][0-9]{0,6})"(?: spans="[1-9][0-9]{0,4}:[1-9][0-9]{0,4}")?(?: x14ac:dyDescent="([0-9]+(?:[.][0-9]+)?)")?>/y;
  private readonly cell = /<c r="([A-Z]{1,3})([1-9][0-9]{0,6})"(?: s="([0-9]{1,10})")?(?: t="(s|n)")?>(?:<f>([A-Za-z0-9_.$()+*\/-]{1,8191})<\/f>)?<v>(-?[0-9]+(?:\.[0-9]+)?(?:[Ee][+-]?[0-9]+)?)<\/v><\/c>/y;
  readonly ends: Uint32Array = new Uint32Array(16385);
  row = 0;
  count = 0;
  formula: string | undefined;
  parse(source: string, start: number, end: number, descentNamespace?: string, richStrings?: ReadonlyMap<number, unknown>): boolean {
    this.rowStart.lastIndex = start;
    const head = this.rowStart.exec(source);
    if (!head || head[2] !== undefined && (descentNamespace !== X14AC || !Number.isFinite(+head[2]))) return false;
    this.row = Number(head[1]) - 1;
    this.count = 0;
    this.formula = undefined;
    this.ends[0] = this.cell.lastIndex = this.rowStart.lastIndex;
    while (this.cell.lastIndex < end-6) {
      const item = this.cell.exec(source);
      if (!item || item[2] !== head[1] || this.count >= this.values.length) return false;
      let column = 0;
      const letters = item[1]!;
      for (let i=0;i<letters.length;i++) column = column * 26 + letters.charCodeAt(i) - 64;
      if (column !== this.count + 1) return false;
      const shared = item[4] === "s", style = item[3] ? Number(item[3]) : 0;
      if (item[5]) {
        if (shared || this.cell.lastIndex !== end-6) return false;
        this.formula = "=" + item[5];
      }
      const raw = item[6]!, number = Number(raw);
      if (style > 0xffff_ffff || raw.length > 32767 * 7 || !Number.isFinite(number) ||
          shared && (!/^[0-9]+$/.test(raw) || !Number.isSafeInteger(number) || richStrings?.has(number))) return false;
      this.styles[this.count] = style;
      this.shared[this.count] = shared ? 1 : 0;
      this.values[this.count++] = number;
      this.ends[this.count] = this.cell.lastIndex;
    }
    return this.count > 0 && this.cell.lastIndex === end-6;
  }
}
