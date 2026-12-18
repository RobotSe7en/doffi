import { DocumentError } from "@doffi/core";
import type { WorkbookCoordinate, WorkbookRange } from "@doffi/core";
import { MAX_WORKSHEET_COLUMNS, MAX_WORKSHEET_ROWS, parseA1Address1Based } from "../ooxml/a1.js";
import { encodeUtf8 } from "../ooxml/codecs.js";
import { escapeHtml } from "../ooxml/html-utils.js";
import { attr, fail, S, text, unsupported } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";

export const value = (node: XmlNode | undefined, name: string): string | undefined => attr(node, name, "");
export function boolean(node: XmlNode | undefined, name: string, fallback = false): boolean {
  const raw = value(node, name); if (raw === undefined) return fallback;
  if (raw === "1" || raw === "true") return true;
  if (raw === "0" || raw === "false") return false;
  return fail(node!, "Invalid SpreadsheetML boolean.");
}
export function finite(raw: string, node: XmlNode): number {
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(raw.trim()) || !Number.isFinite(Number(raw))) fail(node, "Invalid SpreadsheetML numeric value.");
  return Number(raw);
}
export function number(node: XmlNode, name: string, fallback?: number): number {
  const raw = value(node, name); if (raw === undefined && fallback !== undefined) return fallback;
  if (raw === undefined) fail(node, "A SpreadsheetML numeric attribute is missing.");
  return finite(raw, node);
}
export function integer(node: XmlNode, name: string, minimum = 0, maximum = 0xffff_ffff, fallback?: number): number {
  const raw = value(node, name);
  if (raw !== undefined && !/^[+-]?\d+$/.test(raw.trim())) fail(node, "A SpreadsheetML integer has invalid lexical form.");
  const result = number(node, name, fallback);
  if (!Number.isSafeInteger(result) || result < minimum || result > maximum) fail(node, "A SpreadsheetML integer is outside its range.");
  return result;
}
export function one(node: XmlNode | undefined, name: string, uri: string = S): XmlNode | undefined {
  if (!node) return undefined;
  const content = node.content;
  let found: XmlNode | undefined;
  for (let i = 0, len = content.length; i < len; i++) {
    const item = content[i]!;
    if (typeof item !== "string" && item.uri === uri && item.name === name) {
      if (found !== undefined) fail(node, "A singleton SpreadsheetML element is duplicated.");
      found = item;
    }
  }
  return found;
}
export function attributes(node: XmlNode, names: readonly string[], namespace = ""): void {
  if (node.attrs.size === 0) return;
  const prefix = namespace + " ";
  const prefixLen = prefix.length;
  for (const key of node.attrs.keys()) {
    if (key.startsWith("http://www.w3.org/2000/xmlns/ ")) continue;
    if (!key.startsWith(prefix) || !names.includes(key.slice(prefixLen)))
      unsupported(node, "This SpreadsheetML attribute is not supported.");
  }
}
export function address(source: string, node: Pick<XmlNode, "part" | "name">): WorkbookCoordinate {
  const parsed = parseA1Address1Based(source);
  if (!parsed) fail(node, "Invalid worksheet cell address.");
  if (parsed.row > MAX_WORKSHEET_ROWS || parsed.column > MAX_WORKSHEET_COLUMNS) fail(node, "Worksheet address exceeds native bounds.");
  return { row: parsed.row - 1, column: parsed.column - 1 };
}
export function range(source: string, node: Pick<XmlNode, "part" | "name">): WorkbookRange {
  const parts = source.split(":"); if (parts.length > 2) fail(node, "Invalid worksheet range.");
  const from = address(parts[0]!, node), to = address(parts[1] ?? parts[0]!, node);
  if (from.row > to.row || from.column > to.column) fail(node, "Worksheet range endpoints must be ordered.");
  return { from, to };
}
/** Decode native UTF-16 escapes exactly once, including literal _xNNNN_ text. */
export function spreadsheetText(source: string, node: XmlNode, maximum = 32767): string {
  if (source.length > maximum * 7) throw new DocumentError("ResourceLimitExceeded", "Spreadsheet text exceeds its encoded budget.");
  const decoded = source.replace(/_x([\da-fA-F]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16)));
  if (decoded.length > maximum) throw new DocumentError("ResourceLimitExceeded", "Spreadsheet text exceeds its UTF-16 budget.");
  for (let index = 0; index < decoded.length; index++) {
    const code = decoded.charCodeAt(index);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next = decoded.charCodeAt(++index); if (!(next >= 0xdc00 && next <= 0xdfff)) fail(node, "Spreadsheet text contains an unpaired UTF-16 surrogate.");
    } else if (code >= 0xdc00 && code <= 0xdfff) fail(node, "Spreadsheet text contains an unpaired UTF-16 surrogate.");
    else if (code < 32 && ![9, 10, 13].includes(code) || code === 0xfffe || code === 0xffff) unsupported(node, "Spreadsheet text contains a character not representable in the document source.");
  }
  return decoded;
}
/** Preserve carriage returns through HTML parsing rather than normalizing them. */
export const textHtml = (source: string): string => escapeHtml(source);
export const nativeText = (node: XmlNode, maximum = 32767): string => spreadsheetText(text(node), node, maximum);
export const encode = (source: string): Uint8Array => encodeUtf8(source);

/** Native t="d" is a civil date. Never involve the host's local timezone.
 * Preserve fractional seconds and the gap for Excel's synthetic 1900-02-29. */
export function spreadsheetDate(raw: string, node: XmlNode, system: "1900" | "1904"): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})(?:T([01]\d|2[0-3]):([0-5]\d):([0-5]\d(?:\.\d+)?)Z?)?$/.exec(raw);
  if (!match) fail(node, "Invalid or unsupported SpreadsheetML date.");
  const [, y, m, d, hour, minute, second] = match;
  const year = Number(y), month = Number(m), day = Number(d);
  const utc = Date.UTC(year, month - 1, day);
  const fraction = (Number(hour ?? 0) * 3600 + Number(minute ?? 0) * 60 + Number(second ?? 0)) / 86400;
  if (system === "1900" && year === 1900 && month === 2 && day === 29) return 60 + fraction;
  if (year < 100 || month < 1 || month > 12 || new Date(utc).getUTCDate() !== day)
    fail(node, "Invalid SpreadsheetML calendar day.");
  const epoch = system === "1904" ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 31);
  return (utc - epoch) / 86400000 + (system === "1900" && utc >= Date.UTC(1900, 2, 1) ? 1 : 0) + fraction;
}
