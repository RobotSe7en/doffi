import { DocumentError, WorkbookErrorValueSchema } from "@doffi/core";
import type { SharedWorkbookFormulas, WorkbookCoordinate, WorkbookValue } from "@doffi/core";
import { check, fail, S, text, unsupported } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { attributes, boolean, finite, integer, one, range, spreadsheetText, textHtml, value } from "./values.js";
import { richString } from "./strings.js";
import type { RichTextStyles, SharedStrings } from "./strings.js";
import type { SheetStyles } from "./sheet.js";

const formulaAttrNames = ["t", "si", "ref", "ca", "aca", "bx"] as const;
const cellAttrNames = ["r", "s", "t", "cm", "vm", "ph"] as const;
const cellChildNames = ["f", "v", "is"] as const;

function parseFormulaElement(formula: XmlNode): { type: "normal" | "shared"; source: string } {
  attributes(formula, formulaAttrNames);
  const content = formula.content;
  for (let i = 0, len = content.length; i < len; i++) {
    if (typeof content[i] !== "string") fail(formula, "A formula must contain only text.");
  }
  if (boolean(formula, "bx")) unsupported(formula, "Cell formulas assigning defined names are not supported.");
  if (value(formula, "ca") !== undefined) boolean(formula, "ca");
  if (value(formula, "aca") !== undefined) boolean(formula, "aca");
  const type = value(formula, "t") ?? "normal";
  const source = text(formula);
  if (source.length + 1 > 8192) throw new DocumentError("ResourceLimitExceeded", "A native formula exceeds its source length budget.");
  if (type !== "normal" && type !== "shared") unsupported(formula, "Array and data-table formulas are not supported.");
  return { type, source };
}

/** First pass registers shared origins, including origins after followers. The
 * second pass resolves only after the entire group table has been validated. */
export function cellFormula(node: XmlNode, coordinate: WorkbookCoordinate, shared: SharedWorkbookFormulas, pass: 0 | 1): string | undefined {
  const formula = one(node, "f");
  if (!formula) return undefined;
  const { type, source } = parseFormulaElement(formula);
  if (type === "normal") {
    if (!source || value(formula, "si") !== undefined || value(formula, "ref") !== undefined) fail(formula, "A normal cell formula has invalid grouping attributes or empty content.");
    return "=" + source;
  }
  const id = integer(formula, "si"), reference = value(formula, "ref");
  if (pass === 0) {
    if (source) {
      if (!reference) fail(formula, "A shared formula origin has no range.");
      shared.define(id, coordinate, range(reference, formula), "=" + source);
    } else if (reference) fail(formula, "A shared formula follower declares an origin range.");
    return undefined;
  }
  return shared.resolve(id, coordinate);
}

/** Single-pass formula handler: defines & resolves in-order shared formulas immediately;
 * signals needsSecondPass only if a shared follower precedes its origin. */
export function cellFormulaSinglePass(
  node: XmlNode,
  coordinate: WorkbookCoordinate,
  shared: SharedWorkbookFormulas,
  definedShared: Set<number>,
): { expression: string | undefined; needsSecondPass: boolean } {
  const formula = one(node, "f");
  if (!formula) return { expression: undefined, needsSecondPass: false };
  const { type, source } = parseFormulaElement(formula);
  if (type === "normal") {
    if (!source || value(formula, "si") !== undefined || value(formula, "ref") !== undefined) fail(formula, "A normal cell formula has invalid grouping attributes or empty content.");
    return { expression: "=" + source, needsSecondPass: false };
  }
  const id = integer(formula, "si"), reference = value(formula, "ref");
  if (source) {
    if (!reference) fail(formula, "A shared formula origin has no range.");
    shared.define(id, coordinate, range(reference, formula), "=" + source);
    definedShared.add(id);
    return { expression: shared.resolve(id, coordinate), needsSecondPass: false };
  }
  if (reference) fail(formula, "A shared formula follower declares an origin range.");
  if (!definedShared.has(id)) return { expression: undefined, needsSecondPass: true };
  return { expression: shared.resolve(id, coordinate), needsSecondPass: false };
}

export interface CellSource { readonly html: string; readonly formula: boolean; readonly sharedString: boolean }

function readCellWithExpression(
  node: XmlNode,
  coordinate: WorkbookCoordinate,
  styles: SheetStyles & RichTextStyles,
  strings: SharedStrings,
  expression: string | undefined,
): CellSource {
  attributes(node, cellAttrNames);
  check(node, cellChildNames, S);
  if (
    (value(node, "cm") !== undefined && integer(node, "cm", 0, 0xffff_ffff, 0)) ||
    (value(node, "vm") !== undefined && integer(node, "vm", 0, 0xffff_ffff, 0)) ||
    (value(node, "ph") !== undefined && boolean(node, "ph"))
  ) {
    unsupported(node, "Cell metadata extensions and phonetic display are not supported.");
  }
  const raw = one(node, "v"), inline = one(node, "is"), type = value(node, "t") ?? "n";
  if (raw) {
    attributes(raw, []);
    const rc = raw.content;
    for (let i = 0, len = rc.length; i < len; i++) {
      if (typeof rc[i] !== "string") fail(raw, "A cell value must contain only text.");
    }
  }
  if ((inline && type !== "inlineStr") || (inline && raw) || (type === "inlineStr" && expression)) {
    fail(node, "A cell has incompatible value containers.");
  }
  let kind: WorkbookValue["type"] = "blank", literal: string | undefined, html = "", hasCache = false;
  const content = text(raw);
  if (type === "n") {
    if (raw && content.trim()) {
      kind = "number";
      literal = String(finite(content, node));
      html = literal;
      hasCache = true;
    }
  } else if (type === "s") {
    if (!raw || !/^\d+$/.test(content)) fail(node, "A shared string cell has an invalid index.");
    kind = "text";
    html = strings.get(Number(content), node).html;
    hasCache = true;
  } else if (type === "inlineStr") {
    if (raw) fail(node, "An inline string has a scalar value container.");
    if (inline) { kind = "text"; html = richString(inline, styles).html; hasCache = true; }
  } else if (type === "str") {
    if (raw) { kind = "text"; html = textHtml(spreadsheetText(content, node)); hasCache = true; }
  } else if (type === "b") {
    if (raw && content) {
      if (content !== "0" && content !== "1") fail(node, "A boolean cell must contain zero or one.");
      kind = "boolean"; literal = content === "1" ? "true" : "false"; html = content === "1" ? "TRUE" : "FALSE"; hasCache = true;
    }
  } else if (type === "e") {
    if (raw && content) {
      if (!WorkbookErrorValueSchema.safeParse(content).success) unsupported(node, "This native cell error value is not supported.");
      kind = "error"; literal = content; html = textHtml(content); hasCache = true;
    }
  } else {
    unsupported(node, "This native cell value type is not supported.");
  }
  const index = value(node, "s"), style = index === undefined ? undefined : styles.cell(integer(node, "s"), node);
  const attrs = ` data-column="${coordinate.column}" data-value-type="${kind}"`
    + (literal === undefined ? "" : ` data-value="${textHtml(literal)}"`)
    + (style ? ` class="${textHtml(style.cssClass)}" data-format-id="${textHtml(style.numberFormatId)}"` : "")
    + (expression === undefined ? "" : ` data-formula="${textHtml(expression)}" data-cache-state="${hasCache ? "imported" : "unavailable"}"`);
  return { html: `<td${attrs}>${html}</td>`, formula: expression !== undefined, sharedString: type === "s" };
}

export function readCell(node: XmlNode, coordinate: WorkbookCoordinate, styles: SheetStyles & RichTextStyles, strings: SharedStrings, shared: SharedWorkbookFormulas): CellSource {
  const expression = cellFormula(node, coordinate, shared, 1);
  return readCellWithExpression(node, coordinate, styles, strings, expression);
}

/** Single-pass cell read; returns undefined only if an unseen shared-formula follower requires a 2nd pass. */
export function readCellSinglePass(
  node: XmlNode,
  coordinate: WorkbookCoordinate,
  styles: SheetStyles & RichTextStyles,
  strings: SharedStrings,
  shared: SharedWorkbookFormulas,
  definedShared: Set<number>,
): CellSource | undefined {
  const formula = cellFormulaSinglePass(node, coordinate, shared, definedShared);
  if (formula.needsSecondPass) return undefined;
  return readCellWithExpression(node, coordinate, styles, strings, formula.expression);
}
