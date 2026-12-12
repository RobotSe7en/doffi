import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits, WorkbookCoordinate } from "@doffi/core";
import { check, fail, S } from "../ooxml/xml.js";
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
  readonly numericRow?: (row: number, values: Float64Array, length: number, formula: string | undefined) => void;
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
  const dense = options.numericRow && new NumericRowReader();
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
        if (parent !== data || parent.namespaces[""] !== S || !dense.parse(source,start,end)) return false;
        if (dense.row <= row || dense.row >= 1_048_576) fail(parent,"Invalid numeric row coordinate.");
        const formula = dense.formula !== undefined;
        options.budget.nodes += 1 + dense.count * 3 + (formula ? 2 : 0);
        if (options.budget.nodes > options.limits.maxNodes || retained + (formula ? 6 : 4) > options.maxRetainedNodes || options.limits.maxDepth < 5)
          throw new DocumentError("ResourceLimitExceeded","Numeric worksheet rows exceed the XML budget.");
        row = dense.row;
        options.numericRow!(row,dense.values,dense.count,dense.formula);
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

/** Common native rows have contiguous, unstyled numeric cells. Parse the
 * complete grammar into reusable scratch before emitting anything. Unknown
 * syntax, escaped values, sparse coordinates and shared formulas use SAX. */
class NumericRowReader {
  readonly values = new Float64Array(16384);
  private readonly rowStart = /<row r="([1-9][0-9]{0,6})">/y;
  private readonly cell = /<c r="([A-Z]{1,3})([1-9][0-9]{0,6})">(?:<f>([A-Za-z0-9_.$()+*\/-]{1,8191})<\/f>)?<v>(-?[0-9]+(?:\.[0-9]+)?(?:[Ee][+-]?[0-9]+)?)<\/v><\/c>/y;
  row = 0;
  count = 0;
  formula: string | undefined;
  parse(source: string, start: number, end: number): boolean {
    this.rowStart.lastIndex = start;
    const head = this.rowStart.exec(source);
    if (!head) return false;
    this.row = Number(head[1]) - 1;
    this.count = 0;
    this.formula = undefined;
    this.cell.lastIndex = this.rowStart.lastIndex;
    while (this.cell.lastIndex < end-6) {
      const item = this.cell.exec(source);
      if (!item || item[2] !== head[1] || this.count >= this.values.length) return false;
      let column = 0;
      const letters = item[1]!;
      for (let i=0;i<letters.length;i++) column = column * 26 + letters.charCodeAt(i) - 64;
      if (column !== this.count + 1) return false;
      if (item[3]) {
        if (this.cell.lastIndex !== end-6) return false;
        this.formula = "=" + item[3];
      }
      const number = Number(item[4]);
      if (!Number.isFinite(number)) return false;
      this.values[this.count++] = number;
    }
    return this.count > 0 && this.cell.lastIndex === end-6;
  }
}
