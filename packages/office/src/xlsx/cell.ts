import { DocumentError } from "@doffi/core";
import type { SharedWorkbookFormulas, WorkbookCoordinate } from "@doffi/core";
import { fail, text, unsupported } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { attributes, boolean, integer, one, range, value } from "./values.js";

const formulaAttrNames = ["t", "si", "ref", "ca", "aca", "bx"] as const;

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
