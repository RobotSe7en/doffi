import { DocumentError, rewriteWorkbookFormula, projectWorkbookV3Preview } from "@doffi/core";
import type { DocumentReadLimits, WorkbookCoordinate, WorkbookDefinedName, WorkbookSheet, WorkbookTable, WorkbookV3Cell, WorkbookV3SharedData, WorkbookV3Sheet } from "@doffi/core";
import { SaxesParser } from "saxes";
import { patchNativeDrawingAnchors } from "./drawing-patch.js";
import { openOpcFiles } from "../ooxml/package.js";
import { relativePart, relationshipPartPath } from "../ooxml/opc-paths.js";
import { attr, child, deleteXmlAttr, elements, PKG, R, S, setXmlAttr, text, xml } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { serializeXml } from "../ooxml/serialize.js";
import { decodeUtf8, encodeUtf8 } from "../ooxml/codecs.js";
import { escapeXml, escapeXmlAttr } from "../ooxml/xml-escape.js";
import { address, rangeRef, xstring } from "../xlsx-export/xml.js";
import { autoFilter } from "../xlsx-export/tables.js";
import { readWorkbook } from "../xlsx/workbook.js";
import type { NativeSheet } from "../xlsx/workbook.js";

interface AxisEdit { readonly sheetId: string; readonly axis: "row" | "column"; readonly action: "insert" | "delete"; readonly index: number; readonly count: number; readonly sheetName?: string }
type StructuralShared = WorkbookV3SharedData;
interface Patch { readonly start: number; readonly end: number; readonly text: string }
const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const worksheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const drawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const excelNamespace = "urn:schemas-microsoft-com:office:excel";
const chartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
function invalid(message: string): never { throw new DocumentError("InvalidDocument", message); }
function shifted(index: number, edit: AxisEdit, clamp = false): number | undefined {
  if (edit.action === "delete" && index >= edit.index && index < edit.index + edit.count) return clamp ? edit.index : undefined;
  return index < edit.index ? index : index + (edit.action === "insert" ? edit.count : -edit.count);
}
function point(source: string): WorkbookCoordinate | undefined {
  const match = /^\$?([A-Z]+)\$?([1-9]\d*)$/i.exec(source); if (!match) return undefined;
  let column = 0; for (const character of match[1]!.toUpperCase()) column = column * 26 + character.charCodeAt(0) - 64;
  const row = Number(match[2]) - 1; return row < 1048576 && column <= 16384 ? { row, column: column - 1 } : undefined;
}
function movedRange(source: string, edit: AxisEdit): string | undefined {
  const split = source.split(":"), from = point(split[0]!), to = point(split[1] ?? split[0]!); if (!from || !to) return source;
  let first = shifted(from[edit.axis], edit), last = shifted(to[edit.axis], edit);
  if (edit.action === "delete") {
    if (from[edit.axis] >= edit.index && to[edit.axis] < edit.index + edit.count) return undefined;
    first ??= edit.index; last ??= edit.index - 1;
  }
  if (last !== undefined) last = Math.min(last, edit.axis === "row" ? 1048575 : 16383);
  if (first === undefined || last === undefined || first > last) return undefined;
  const one = address({ ...from, [edit.axis]: first }), two = address({ ...to, [edit.axis]: last }); return one === two ? one : one + ":" + two;
}
function applyPatches(source: string, patches: readonly Patch[]): string {
  const sorted = [...patches].sort((one, two) => one.start - two.start || two.end - one.end), accepted: Patch[] = [];
  for (const patch of sorted) {
    const previous = accepted[accepted.length - 1];
    if (previous && patch.start < previous.end) { if (patch.end <= previous.end) continue; invalid("Overlapping native structural patches."); }
    accepted.push(patch);
  }
  const output: string[] = []; let offset = 0;
  for (const patch of accepted) { output.push(source.slice(offset, patch.start), patch.text); offset = patch.end; }
  output.push(source.slice(offset)); return output.join("");
}
function setAttribute(head: string, name: string, value: string | undefined): string {
  const pattern = new RegExp("\\s+" + name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\s*=\\s*([\"'])[\\s\\S]*?\\1", "g");
  const stripped = head.replace(pattern, ""); return value === undefined ? stripped : stripped.replace(/\s*\/?>$/, end => ` ${name}="${escapeXmlAttr(value)}"` + end);
}
function node(name: string, uri: string, parent: XmlNode, attrs: Readonly<Record<string, string>>, content: (XmlNode | string)[] = []): XmlNode {
  return { name, uri, part: parent.part, namespaces: parent.namespaces, attrs: new Map(Object.entries(attrs).map(([key, value]) => [" " + key, value])), content };
}
function parser(source: string, limits: DocumentReadLimits): SaxesParser<{ xmlns: true; position: true }> {
  if (source.length > limits.maxFileBytes) throw new DocumentError("ResourceLimitExceeded", "Native structural XML exceeds its byte budget.");
  const result = new SaxesParser({ xmlns: true, position: true });
  result.on("doctype", () => invalid("DTD is forbidden in native structural XML.")); result.on("error", error => { throw error; }); return result;
}

/** Rewrite native coordinates without reserializing text, appearance, extensions
 * or relationship payloads. Formula grammar/references remain first-party. */
function patchCoordinates(source: string, owner: NativeSheet | undefined, edits: readonly AxisEdit[], names: readonly { from: string; to?: string }[], limits: DocumentReadLimits): string {
  let output = source, ownerName = owner?.name ?? names[0]?.from ?? "Sheet1";
  const changes: (AxisEdit | { readonly from: string; readonly to?: string })[] = [...edits, ...names];
  for (const change of changes) {
    const axis = "axis" in change ? change : undefined, rename = "from" in change ? change : undefined, local = axis?.sheetId === owner?.sheetId, patches: Patch[] = [];
    const stream = parser(output, limits), stack: { local: string; uri: string; start: number; openEnd: number; self: boolean; drop: boolean; text: string; origin: WorkbookCoordinate; attributes: Record<string, string> }[] = [];
    let row = -1, column = -1, nodes = 0;
    const rewrite = (expression: string, origin: WorkbookCoordinate): string => {
      const from = { ...origin, sheet: ownerName }, to = local && axis ? { ...from, [axis.axis]: shifted(from[axis.axis], axis, true)! } : from;
      const raw = expression.startsWith("=") ? expression : "=" + expression;
      return (axis ? rewriteWorkbookFormula(raw, from, to, { kind: "axis", sheet: axis.sheetName ?? axis.sheetId, axis: axis.axis, action: axis.action, index: axis.index, count: axis.count }) : rewriteWorkbookFormula(raw, from, from, rename!.to === undefined ? { kind: "deleteSheet", sheet: rename!.from } : { kind: "renameSheet", from: rename!.from, to: rename!.to })).slice(1);
    };
    stream.on("opentag", tag => {
      if (++nodes > limits.maxNodes || stack.length >= limits.maxDepth) throw new DocumentError("ResourceLimitExceeded", "Native structural XML exceeds its node budget.");
      const start = output.lastIndexOf("<", stream.position - 1), attrs = Object.fromEntries(Object.values(tag.attributes).map(attribute => [attribute.local, attribute.value]));
      const parent = stack[stack.length - 1];
      if (tag.uri === S && tag.local === "row") { row = attrs.r ? Number(attrs.r) - 1 : row + 1; column = -1; }
      const cell = tag.uri === S && tag.local === "c" ? point(attrs.r ?? "") ?? { row, column: column + 1 } : undefined;
      if (cell) column = cell.column;
      const origin = cell ?? point(attrs.r ?? "") ?? point((attrs.sqref ?? attrs.ref ?? "").split(/\s+/)[0]!.split(":")[0]!) ?? parent?.origin ?? { row: 0, column: 0 };
      const frame = { local: tag.local, uri: tag.uri, start, openEnd: stream.position, self: tag.isSelfClosing, drop: parent?.drop ?? false, text: "", origin, attributes: attrs }; stack.push(frame);
      if (frame.drop) return;
      let head = output.slice(start, stream.position);
      if (tag.uri === S && tag.local === "hyperlink" && attrs.location) head = setAttribute(head, "location", rewrite(attrs.location, origin));
      if (!local || !axis) { if (head !== output.slice(start, stream.position)) patches.push({ start, end: stream.position, text: head }); return; }
      if (tag.uri === S && tag.local === "row") {
        if (axis.axis === "row") { const next = shifted(row, axis); if (next === undefined) frame.drop = true; else head = setAttribute(head, "r", String(next + 1)); }
      }
      if (tag.uri === S && tag.local === "c" && cell) { const next = movedRange(address(cell), axis); if (next === undefined) frame.drop = true; else head = setAttribute(head, "r", next); }
      for (const attribute of Object.values(tag.attributes)) {
        if (!attribute.uri && ["ref", "sqref", "activeCell", "topLeftCell"].includes(attribute.local)) {
          const refs = attribute.value.split(/\s+/).map(reference => movedRange(reference, axis)).filter((value): value is string => value !== undefined);
          if (refs.length) head = setAttribute(head, attribute.name, refs.join(" "));
          else if (["mergeCell", "conditionalFormatting", "dataValidation", "hyperlink", "comment", "threadedComment", "sortCondition"].includes(tag.local)) frame.drop = true;
          else head = setAttribute(head, attribute.name, "A1");
        }
      }
      if (tag.uri === S && tag.local === "col" && axis.axis === "column") {
        const from = Number(attrs.min) - 1, to = Number(attrs.max) - 1;
        let first = shifted(from, axis), last = shifted(to, axis);
        if (axis.action === "delete") { if (from >= axis.index && to < axis.index + axis.count) frame.drop = true; first ??= axis.index; last ??= axis.index - 1; }
        if (last !== undefined) last = Math.min(last, 16383);
        if (!frame.drop && first !== undefined && last !== undefined && first <= last) { head = setAttribute(head, "min", String(first + 1)); head = setAttribute(head, "max", String(last + 1)); }
      }
      // Native filter columns are relative to the containing autoFilter's start.
      if (tag.uri === S && tag.local === "filterColumn" && axis.axis === "column" && parent?.attributes.ref) {
        const base = point(parent.attributes.ref.split(":")[0]!)?.column ?? 0, old = base + Number(attrs.colId), next = shifted(old, axis), newBase = point(movedRange(parent.attributes.ref, axis)?.split(":")[0] ?? "")?.column ?? base;
        if (next === undefined) frame.drop = true; else head = setAttribute(head, "colId", String(next - newBase));
      }
      if (head !== output.slice(start, stream.position)) patches.push({ start, end: stream.position, text: head });
    });
    stream.on("text", value => { const frame = stack[stack.length - 1]; if (frame) frame.text += value; });
    stream.on("cdata", value => { const frame = stack[stack.length - 1]; if (frame) frame.text += value; });
    stream.on("closetag", () => {
      const frame = stack.pop()!; if (frame.drop) { if (!stack.some(parent => parent.drop)) patches.push({ start: frame.start, end: stream.position, text: "" }); return; }
      const formula = (frame.uri === S && ["f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula"].includes(frame.local)) || frame.uri === chartNamespace && frame.local === "f" || frame.local === "f" && /microsoft\.com\/office\/excel/.test(frame.uri);
      const coordinate = local && axis && (((frame.uri === drawingNamespace || frame.uri.endsWith("/spreadsheetDrawing")) && frame.local === (axis.axis === "row" ? "row" : "col")) || (frame.uri === excelNamespace && frame.local === (axis.axis === "row" ? "Row" : "Column")));
      let replacement: string | undefined;
      if (formula && frame.text.trim()) {
        replacement = rewrite(frame.text, frame.origin);
      } else if (coordinate) replacement = String(shifted(Number(frame.text), axis!, true));
      else if (local && axis && frame.uri === excelNamespace && frame.local === "Anchor") {
        const parts = frame.text.split(",").map(value => value.trim());
        if (parts.length === 8) { for (const index of axis.axis === "row" ? [2, 6] : [0, 4]) parts[index] = String(shifted(Number(parts[index]), axis, true)); replacement = parts.join(", "); }
      } else if (local && axis && frame.local === "sqref" && /microsoft\.com\/office\/excel/.test(frame.uri)) {
        replacement = frame.text.split(/\s+/).map(reference => movedRange(reference, axis)).filter(Boolean).join(" ");
        if (!replacement) { const parent = [...stack].reverse().find(item => item.local === "conditionalFormatting"); if (parent) parent.drop = true; }
      }
      if (replacement !== undefined && replacement !== frame.text && !frame.self) patches.push({ start: frame.openEnd, end: output.lastIndexOf("</", stream.position - 1), text: escapeXml(replacement) });
    });
    stream.write(output).close(); output = applyPatches(output, patches);
    if (rename?.from === ownerName && rename.to !== undefined) ownerName = rename.to;
  }
  return changes.length ? refreshCounts(output, limits) : output;
}

function refreshCounts(source: string, limits: DocumentReadLimits): string {
  const names = new Map([["dataValidations", "dataValidation"], ["tableParts", "tablePart"], ["mergeCells", "mergeCell"], ["rowBreaks", "brk"], ["colBreaks", "brk"]]);
  const stream = parser(source, limits), patches: Patch[] = [], stack: { name: string; start: number; openEnd: number; count: number; manual: number }[] = [];
  stream.on("opentag", tag => {
    const parent = stack[stack.length - 1]; if (parent && names.get(parent.name) === tag.local) { parent.count++; if (tag.attributes.man?.value === "1" || tag.attributes.man?.value === "true") parent.manual++; }
    stack.push({ name: tag.local, start: source.lastIndexOf("<", stream.position - 1), openEnd: stream.position, count: 0, manual: 0 });
  });
  stream.on("closetag", () => {
    const frame = stack.pop()!; if (!names.has(frame.name)) return;
    if (!frame.count) patches.push({ start: frame.start, end: stream.position, text: "" });
    else {
      let head = setAttribute(source.slice(frame.start, frame.openEnd), "count", String(frame.count));
      if (frame.name === "rowBreaks" || frame.name === "colBreaks") head = setAttribute(head, "manualBreakCount", String(frame.manual));
      if (head !== source.slice(frame.start, frame.openEnd)) patches.push({ start: frame.start, end: frame.openEnd, text: head });
    }
  }); stream.write(source).close(); return applyPatches(source, patches);
}

const worksheetOrder = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];
function patchWorksheetMetadata(source: string, sheet: WorkbookV3Sheet, limits: DocumentReadLimits): string {
  const metadata = sheet.metadata as unknown as WorkbookSheet | undefined; if (!metadata) return source;
  const stream = parser(source, limits), slots: { name: string; start: number; end: number }[] = [];
  let depth = 0, prefix = "", rootHead = "", rootEnd = -1, slot: typeof slots[number] | undefined;
  stream.on("opentag", tag => { depth++; const start = source.lastIndexOf("<", stream.position - 1); if (depth === 1) { prefix = tag.prefix ? tag.prefix + ":" : ""; rootHead = source.slice(start, stream.position); } if (depth === 2) { slot = { name: tag.local, start, end: stream.position }; slots.push(slot); } });
  stream.on("closetag", () => { if (depth === 2 && slot) slot.end = stream.position; if (depth === 1) rootEnd = source.lastIndexOf("</", stream.position - 1); depth--; }); stream.write(source).close();
  const patches: Patch[] = [], replace = (name: string, written: string): void => {
    const old = slots.find(slot => slot.name === name);
    const at = slots.find(slot => worksheetOrder.indexOf(slot.name) > worksheetOrder.indexOf(name))?.start ?? rootEnd;
    patches.push({ start: old?.start ?? at, end: old?.end ?? at, text: written });
  };
  replace("autoFilter", metadata.autoFilter ? autoFilter(metadata.autoFilter).replace(/<(\/?)([A-Za-z][\w.-]*)/g, (_all, slash: string, name: string) => `<${slash}${prefix}${name}`) : "");
  replace("mergeCells", metadata.merges.length ? `<${prefix}mergeCells count="${metadata.merges.length}">${metadata.merges.map(range => `<${prefix}mergeCell ref="${rangeRef(range)}"/>`).join("")}</${prefix}mergeCells>` : "");
  const old = slots.find(slot => slot.name === "sheetViews");
  const wrapped = xml(encodeUtf8(rootHead + (old ? source.slice(old.start, old.end) : "") + `</${prefix}worksheet>`), "worksheet-views.xml", limits, { nodes: 0 });
  let views = child(wrapped, "sheetViews", S); if (!views) { views = node("sheetViews", S, wrapped, {}); wrapped.content.push(views); }
  let view = child(views, "sheetView", S); if (!view) { view = node("sheetView", S, views, { workbookViewId: "0" }); views.content.push(view); }
  view.content.splice(0, view.content.length, ...view.content.filter(item => typeof item === "string" || item.name !== "pane" || item.uri !== S));
  const frozen = metadata.frozen;
  if (frozen.rows || frozen.columns) {
    const activePane = frozen.rows && frozen.columns ? "bottomRight" : frozen.rows ? "bottomLeft" : "topRight";
    view.content.unshift(node("pane", S, view, { ...(frozen.rows ? { ySplit: String(frozen.rows) } : {}), ...(frozen.columns ? { xSplit: String(frozen.columns) } : {}), topLeftCell: address({ row: frozen.rows, column: frozen.columns }), activePane, state: "frozen" }));
    for (const selection of elements(view, "selection", S)) setXmlAttr(selection, " pane", activePane);
  } else for (const selection of elements(view, "selection", S)) deleteXmlAttr(selection, " pane");
  replace("sheetViews", serializeXml(views, undefined, S));
  return applyPatches(source, patches);
}

function replaceChild(parent: XmlNode, name: string, next: XmlNode | undefined): void {
  const index = parent.content.findIndex(item => typeof item !== "string" && item.uri === S && item.name === name);
  if (index >= 0) parent.content.splice(index, 1, ...(next ? [next] : []));
  else if (next) parent.content.push(next);
}
function patchTable(source: Uint8Array, table: WorkbookTable, limits: DocumentReadLimits): Uint8Array {
  if (table.columns.length !== table.range.to.column - table.range.from.column + 1) invalid("Current native table columns disagree with its range.");
  const root = xml(source, "native-table.xml", limits, { nodes: 0 }), columns = child(root, "tableColumns", S); if (!columns) invalid("Native table columns are missing.");
  const originals = new Map(elements(columns, "tableColumn", S).map(column => ["column-" + attr(column, "id", ""), column]));
  let maximum = Math.max(0, ...[...originals.values()].map(column => Number(attr(column, "id", ""))));
  setXmlAttr(root, " ref", rangeRef(table.range)); setXmlAttr(root, " displayName", xstring(table.name)); setXmlAttr(root, " name", xstring(table.objectName ?? table.name));
  setXmlAttr(root, " headerRowCount", table.header ? "1" : "0"); setXmlAttr(root, " totalsRowCount", table.totals ? "1" : "0");
  columns.content.splice(0, columns.content.length, ...table.columns.map(column => {
    const original = originals.get(column.columnId), next = original ?? node("tableColumn", S, columns, { id: String(++maximum) });
    setXmlAttr(next, " name", xstring(column.name)); setXmlAttr(next, " totalsRowFunction", column.totalFunction);
    if (column.totalLabel !== undefined) setXmlAttr(next, " totalsRowLabel", xstring(column.totalLabel)); else deleteXmlAttr(next, " totalsRowLabel");
    replaceChild(next, "calculatedColumnFormula", column.calculatedFormula ? node("calculatedColumnFormula", S, next, {}, [column.calculatedFormula.slice(1)]) : undefined);
    replaceChild(next, "totalsRowFormula", column.totalFormula ? node("totalsRowFormula", S, next, {}, [column.totalFormula.slice(1)]) : undefined);
    return next;
  })); setXmlAttr(columns, " count", String(table.columns.length));
  replaceChild(root, "autoFilter", table.autoFilter ? xml(encodeUtf8(autoFilter(table.autoFilter).replace("<autoFilter", `<autoFilter xmlns="${S}"`)), "table-filter.xml", limits, { nodes: 0 }) : undefined);
  return encodeUtf8(serializeXml(root));
}
function removeTableReferences(source: string, removed: ReadonlySet<string>, limits: DocumentReadLimits): string {
  if (!removed.size) return source;
  const stream = parser(source, limits), patches: Patch[] = []; let start = -1, openEnd = -1, count = 0, containerEnd = -1;
  const stack: number[] = [];
  stream.on("opentag", tag => { const at = source.lastIndexOf("<", stream.position - 1); stack.push(at); if (tag.uri === S && tag.local === "tableParts") { start = at; openEnd = stream.position; } if (tag.uri === S && tag.local === "tablePart") { const id = Object.values(tag.attributes).find(attribute => attribute.uri === R && attribute.local === "id")?.value; if (!id || !removed.has(id)) count++; } });
  stream.on("closetag", tag => { const at = stack.pop()!; if (tag.uri === S && tag.local === "tablePart") { const id = Object.values(tag.attributes).find(attribute => attribute.uri === R && attribute.local === "id")?.value; if (id && removed.has(id)) patches.push({ start: at, end: stream.position, text: "" }); } if (tag.uri === S && tag.local === "tableParts") containerEnd = stream.position; });
  stream.write(source).close(); if (start >= 0) patches.push(count ? { start, end: openEnd, text: setAttribute(source.slice(start, openEnd), "count", String(count)) } : { start, end: containerEnd, text: "" });
  return applyPatches(source, patches);
}
function reachableParts(files: ReadonlyMap<string, Uint8Array>, limits: DocumentReadLimits): Set<string> {
  const opc = openOpcFiles(files, { limits }, { nodes: 0 }), reachable = new Set<string>(["[Content_Types].xml", "_rels/.rels"]), pending = [""];
  while (pending.length) {
    const part = pending.pop()!, rels = relationshipPartPath(part); if (files.has(rels)) reachable.add(rels);
    for (const relation of opc.relationships(part).values()) if (!relation.external && !reachable.has(relation.target)) { reachable.add(relation.target); pending.push(relation.target); }
  }
  return reachable;
}

/** Returns export-local native paths; source catalog/bytes are never rewritten. */
export function patchWorkbookStructure(files: Map<string, Uint8Array>, value: WorkbookV3SharedData, limits: DocumentReadLimits): { readonly workbook: WorkbookV3SharedData; readonly changed: boolean; readonly sheetOrAxisChanged: boolean } {
  const shared = value as StructuralShared, opc = openOpcFiles(files, { limits }, { nodes: 0 }), native = readWorkbook(opc), root = opc.read(native.part), list = child(root, "sheets", S)!;
  const originalByPart = new Map(native.sheets.map(sheet => [sheet.part, sheet])), originals = elements(list, "sheet", S), oldRelationIds = new Set(originals.map(sheet => attr(sheet, "id", R)!));
  const changed = !!shared.catalogStamp || !!shared.axisEdits?.length || shared.sheets.length !== native.sheets.length || shared.sheets.some((sheet, index) => sheet.nativePart !== native.sheets[index]?.part || sheet.name !== native.sheets[index]?.name);
  const sheetOrAxisChanged = !!shared.axisEdits?.length || shared.sheets.length !== native.sheets.length || shared.sheets.some(sheet => !sheet.nativePart || !originalByPart.has(sheet.nativePart));
  if (!changed) return { workbook: value, changed: false, sheetOrAxisChanged };
  const relationshipPath = relationshipPartPath(native.part), relationships = opc.read(relationshipPath), types = opc.read("[Content_Types].xml"), gcCandidates = new Set<string>();
  const collect = (part: string): void => { if (gcCandidates.has(part)) return; gcCandidates.add(part); const rels = relationshipPartPath(part); if (files.has(rels)) gcCandidates.add(rels); for (const relation of opc.relationships(part).values()) if (!relation.external) collect(relation.target); };
  const currentParts = new Set(shared.sheets.flatMap(sheet => sheet.nativePart ? [sheet.nativePart] : []));
  for (const sheet of native.sheets) if (!currentParts.has(sheet.part)) collect(sheet.part);
  const deletedRelations = elements(relationships, "Relationship", PKG).filter(relation => oldRelationIds.has(attr(relation, "Id", "")!) || attr(relation, "Type", "") === R + "/calcChain");
  for (const relation of deletedRelations) if (attr(relation, "Type", "") === R + "/calcChain") { const id = attr(relation, "Id", "")!, source = opc.relationships(native.part).get(id); if (source && !source.external) collect(source.target); }
  relationships.content.splice(0, relationships.content.length, ...relationships.content.filter(item => typeof item === "string" || !deletedRelations.includes(item)));
  const usedIds = new Set(elements(relationships, "Relationship", PKG).map(relation => attr(relation, "Id", "")!));
  let serial = 0, maximumId = Math.max(...native.sheets.map(sheet => sheet.nativeId));
  const sheets = shared.sheets.map(sheet => {
    let part = sheet.nativePart;
    if (!part) { do { part = native.part.split("/").slice(0, -1).concat("worksheets", `doffi-sheet-${++serial}.xml`).join("/"); } while (files.has(part)); files.set(part, encodeUtf8(`<worksheet xmlns="${S}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="${(sheet.defaultRowHeight ?? 20) * .75}"/><sheetData><row r="${sheet.rowCount}"><c r="${address({ row: sheet.rowCount - 1, column: sheet.columnCount - 1 })}" s="0"/></row></sheetData></worksheet>`)); types.content.push(node("Override", CT, types, { PartName: "/" + part, ContentType: worksheetType })); }
    const original = originalByPart.get(part), oldNode = original ? originals[native.sheets.indexOf(original)]! : undefined;
    let relationId = oldNode ? attr(oldNode, "id", R)! : "";
    if (!relationId) do { relationId = "doffi-sheet-" + ++serial; } while (usedIds.has(relationId)); usedIds.add(relationId);
    const written = oldNode ?? node("sheet", S, list, { sheetId: String(++maximumId) });
    setXmlAttr(written, " name", xstring(sheet.name)); setXmlAttr(written, R + " id", relationId);
    const metadata = sheet.metadata as unknown as WorkbookSheet | undefined;
    if (metadata?.visibility && metadata.visibility !== "visible") setXmlAttr(written, " state", metadata.visibility); else deleteXmlAttr(written, " state");
    relationships.content.push(node("Relationship", PKG, relationships, { Id: relationId, Type: R + "/worksheet", Target: relativePart(native.part, part) }));
    return { sheet: { ...sheet, nativePart: part }, written, original };
  });
  list.content.splice(0, list.content.length, ...sheets.map(item => item.written));
  const oldToNew = new Map(native.sheets.flatMap((sheet, index) => { const next = sheets.findIndex(item => item.sheet.nativePart === sheet.part); return next >= 0 ? [[index, next] as const] : []; }));
  for (const view of elements(child(root, "bookViews", S), "workbookView", S)) for (const key of ["activeTab", "firstSheet"]) if (attr(view, key, "") !== undefined) setXmlAttr(view, " " + key, String(oldToNew.get(Number(attr(view, key, ""))) ?? 0));
  const names = native.sheets.flatMap(sheet => { const current = sheets.find(item => item.sheet.nativePart === sheet.part); return current?.sheet.name === sheet.name ? [] : [{ from: sheet.name, ...(current ? { to: current.sheet.name } : {}) }]; });
  // Temporary names avoid clobbering references during an actual name swap.
  const usedNames = new Set([...native.sheets.map(sheet => sheet.name.toLowerCase()), ...shared.sheets.map(sheet => sheet.name.toLowerCase())]); let renameSerial = 0;
  const temporary = names.filter(name => name.to !== undefined).map(name => { let temporary: string; do { temporary = "DoffiRename_" + ++renameSerial; } while (usedNames.has(temporary.toLowerCase())); usedNames.add(temporary.toLowerCase()); return { ...name, temporary }; });
  const renames = [...names.filter(name => name.to === undefined), ...temporary.map(name => ({ from: name.from, to: name.temporary })), ...temporary.map(name => ({ from: name.temporary, to: name.to! }))];
  const edits = (shared.axisEdits ?? []).map(edit => ({ ...edit, sheetName: native.sheets.find(sheet => sheet.sheetId === edit.sheetId || shared.sheets.find(value => value.sheetId === edit.sheetId)?.nativePart === sheet.part)?.name ?? shared.sheets.find(sheet => sheet.sheetId === edit.sheetId)?.name ?? edit.sheetId }));
  const definitions = child(root, "definedNames", S);
  if (definitions) {
    definitions.content.splice(0, definitions.content.length, ...elements(definitions, "definedName", S).filter(definition => {
      const name = attr(definition, "name", "") ?? "", scope = attr(definition, "localSheetId", "");
      if (!name.startsWith("_xlnm.")) return false;
      if (scope !== undefined) { const next = oldToNew.get(Number(scope)); if (next === undefined) return false; setXmlAttr(definition, " localSheetId", String(next)); }
      const owner = scope === undefined ? native.sheets[0] : native.sheets[Number(scope)];
      const wrapper = `<worksheet xmlns="${S}"><f>${escapeXml(text(definition))}</f></worksheet>`;
      const rewritten = xml(encodeUtf8(patchCoordinates(wrapper, owner, edits, renames, limits)), "defined-name.xml", limits, { nodes: 0 }); const expression = text(child(rewritten, "f", S));
      if (expression.includes("#REF!")) return false;
      definition.content.splice(0, definition.content.length, expression); return true;
    }));
  }
  let defined = definitions;
  const currentNames = shared.definedNames as unknown as readonly WorkbookDefinedName[] | undefined;
  if (currentNames?.length && !defined) { defined = node("definedNames", S, root, {}); const at = root.content.findIndex(item => typeof item !== "string" && item.name === "calcPr" && item.uri === S); root.content.splice(at < 0 ? root.content.length : at, 0, defined); }
  for (const name of currentNames ?? []) {
    const scope = name.sheetId === undefined ? undefined : sheets.findIndex(item => item.sheet.sheetId === name.sheetId); if (scope === -1) continue;
    defined!.content.push(node("definedName", S, defined!, { name: xstring(name.name), ...(scope !== undefined ? { localSheetId: String(scope) } : {}), ...(name.hidden ? { hidden: "1" } : {}), ...(name.description ? { comment: xstring(name.description) } : {}) }, [name.expression.replace(/^=/, "")]));
  }
  files.set(native.part, encodeUtf8(serializeXml(root))); files.set(relationshipPath, encodeUtf8(serializeXml(relationships)));
  const owners = new Map<string, NativeSheet>();
  const assign = (part: string, owner: NativeSheet): void => { if (owners.has(part)) return; owners.set(part, owner); for (const relation of opc.relationships(part).values()) if (!relation.external && /\.(?:xml|vml)$/i.test(relation.target)) assign(relation.target, owner); };
  native.sheets.forEach(sheet => { if (currentParts.has(sheet.part)) assign(sheet.part, sheet); });
  const preview = projectWorkbookV3Preview(shared, "native-export", 0, "");
  for (const [part, owner] of owners) {
    const source = files.get(part); if (!source) continue;
    const patched = patchCoordinates(decodeUtf8(source), owner, edits, renames, limits);
    const sheetId = shared.sheets.find(sheet => sheet.nativePart === owner.part)?.sheetId ?? owner.sheetId;
    files.set(part, encodeUtf8(edits.length ? patchNativeDrawingAnchors(patched, sheetId, preview.metadata.workbook, preview.annotations) : patched));
  }
  for (const { sheet } of sheets) {
    let source = decodeUtf8(files.get(sheet.nativePart)!);
    const removed = new Set<string>();
    for (const relation of opc.relationships(sheet.nativePart).values()) if (!relation.external && relation.type === R + "/table") {
      const raw = files.get(relation.target); if (!raw) invalid("Missing native table.");
      const original = opc.read(relation.target), id = "table-" + attr(original, "id", ""), table = (sheet.metadata as unknown as WorkbookSheet | undefined)?.tables?.find(table => table.tableId === id);
      if (table) files.set(relation.target, patchTable(raw, table, limits)); else { removed.add(relation.id); collect(relation.target); }
    }
    if (removed.size) {
      const relPath = relationshipPartPath(sheet.nativePart), rels = opc.read(relPath); rels.content.splice(0, rels.content.length, ...rels.content.filter(item => typeof item === "string" || !removed.has(attr(item, "Id", "") ?? ""))); files.set(relPath, encodeUtf8(serializeXml(rels))); source = removeTableReferences(source, removed, limits);
    }
    files.set(sheet.nativePart, encodeUtf8(patchWorksheetMetadata(source, sheet, limits)));
  }
  files.set("[Content_Types].xml", encodeUtf8(serializeXml(types)));
  const reachable = reachableParts(files, limits);
  for (const part of gcCandidates) if (!reachable.has(part)) files.delete(part);
  types.content.splice(0, types.content.length, ...types.content.filter(item => typeof item === "string" || item.name !== "Override" || files.has((attr(item, "PartName", "") ?? "").replace(/^\//, ""))));
  files.set("[Content_Types].xml", encodeUtf8(serializeXml(types)));
  return { workbook: { ...value, sheets: sheets.map(item => item.sheet) }, changed: true, sheetOrAxisChanged };
}

/** Parse native shared strings once per structural export, only when cell pruning needs them. */
export function readStructuralSharedStrings(files: ReadonlyMap<string, Uint8Array>, shared: WorkbookV3SharedData, limits: DocumentReadLimits): readonly string[] {
  const opc = openOpcFiles(files, { limits }, { nodes: 0 }), stringsPart = opc.related(shared.nativeWorkbookPart ?? opc.related("", "officeDocument")!, "sharedStrings"), strings: string[] = [];
  if (stringsPart) {
    const stream = parser(decodeUtf8(files.get(stringsPart)!), limits), stack: string[] = []; let current = "", phonetic = 0;
    stream.on("opentag", tag => { stack.push(tag.local); if (tag.local === "si") current = ""; if (tag.local === "rPh") phonetic++; });
    stream.on("text", value => { if (stack[stack.length - 1] === "t" && !phonetic) current += value; });
    stream.on("closetag", tag => { if (tag.local === "si") strings.push(current.replace(/_x([\da-fA-F]{4})_/g, (_all, hex: string) => String.fromCharCode(parseInt(hex, 16)))); if (tag.local === "rPh") phonetic--; stack.pop(); }); stream.write(decodeUtf8(files.get(stringsPart)!)).close();
  }
  return strings;
}
/** Keep rich strings, shared/array formula wrappers and native cell residuals
 * intact when the coordinate rewrite already produced the current cell. */
export function pruneUnchangedStructuralCells(source: string, edits: Map<string, WorkbookV3Cell>, strings: readonly string[], sheet: WorkbookV3Sheet, limits: DocumentReadLimits): void {
  if (!edits.size) return;
  const stream = parser(source, limits), stack: string[] = []; let current: { key: string; type: string; style: number; value: string; formula: string; inline: string } | undefined, row = -1, column = -1, phonetic = 0;
  stream.on("opentag", tag => {
    stack.push(tag.local);
    if (tag.uri !== S) return;
    if (tag.local === "row") { row = tag.attributes.r ? Number(tag.attributes.r.value) - 1 : row + 1; column = -1; }
    if (tag.local === "c") { const at = point(tag.attributes.r?.value ?? "") ?? { row, column: column + 1 }; column = at.column; current = { key: at.row + "." + at.column, type: tag.attributes.t?.value ?? "n", style: Number(tag.attributes.s?.value ?? 0), value: "", formula: "", inline: "" }; }
    if (tag.local === "rPh") phonetic++;
  });
  stream.on("text", value => { const name = stack[stack.length - 1]; if (!current) return; if (name === "v") current.value += value; else if (name === "f") current.formula += value; else if (name === "t" && !phonetic) current.inline += value; });
  stream.on("closetag", tag => {
    if (tag.uri === S && tag.local === "c" && current) {
      const cell = edits.get(current.key), nativeValue = current.type === "s" ? strings[Number(current.value)] : current.type === "inlineStr" ? current.inline.replace(/_x([\da-fA-F]{4})_/g, (_all, hex: string) => String.fromCharCode(parseInt(hex, 16))) : ["str", "e"].includes(current.type) ? current.value : current.type === "b" ? current.value === "1" : current.value.trim() ? Number(current.value) : null;
      if (cell && cell.value === nativeValue && (cell.styleId ?? 0) === current.style && !!cell.error === (current.type === "e") && (cell.formula ?? "") === (current.formula ? "=" + current.formula : "")) edits.delete(current.key);
      current = undefined;
    }
    if (tag.local === "rPh") phonetic--; stack.pop();
  }); stream.write(source).close();
  for (const [key, cell] of edits) { const [row, column] = key.split(".").map(Number); if (cell.value === null && !cell.formula && !cell.styleId && (row! >= sheet.rowCount || column! >= sheet.columnCount)) edits.delete(key); }
}
export function refreshStructuralSharedStringCount(files: Map<string, Uint8Array>, shared: WorkbookV3SharedData, limits: DocumentReadLimits): void {
  const opc = openOpcFiles(files, { limits }, { nodes: 0 }), part = opc.related(shared.nativeWorkbookPart ?? opc.related("", "officeDocument")!, "sharedStrings"); if (!part) return;
  let count = 0;
  for (const sheet of shared.sheets) { const bytes = sheet.nativePart ? files.get(sheet.nativePart) : undefined; if (!bytes) continue; const source = decodeUtf8(bytes), stream = parser(source, limits); stream.on("opentag", tag => { if (tag.uri === S && tag.local === "c" && tag.attributes.t?.value === "s") count++; }); stream.write(source).close(); }
  const source = decodeUtf8(files.get(part)!); let end = -1; const stream = parser(source, limits); stream.on("opentag", () => { if (end < 0) end = stream.position; }); stream.write(source).close();
  files.set(part, encodeUtf8(setAttribute(source.slice(0, end), "count", String(count)) + source.slice(end)));
}
