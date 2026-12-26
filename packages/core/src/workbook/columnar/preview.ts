import { ident, parse, walk } from "css-tree";
import { drawingSources } from "./drawing-transfer.js";
import { projectDrawingContent, applyChartEdit } from "./drawings.js";
import { projectCommentStories } from "./comment-projection.js";
import type { DeepReadonly } from "../../runtime.js";
import type { AssetDescriptor } from "../../contracts/document.js";
import type { WorkbookSheet, WorkbookMetadata, WorkbookObject, WorkbookDrawingMarker, WorkbookDrawingAnchor } from "../../contracts/workbook.js";
import type { Annotation } from "../../contracts/annotations.js";
import type { WorkbookSharedData } from "./types.js";
import { workbookSheetMetadata, workbookShiftIndex, workbookShiftRange } from "./structure.js";
import type { WorkbookAxisEdit } from "./structure.js";
import { AxisDimensions } from "../axis-dimensions.js";
import { excelColumnWidthPixels } from "./fenwick.js";
import { rewriteFormula } from "../formula-rewrite.js";

function overrideVisibility<T extends { from: number; to: number }>(runs: readonly T[], overrides: readonly T[]): T[] {
  const result: T[] = [], sorted = [...overrides].sort((a, b) => a.from - b.from);
  let index = 0;
  for (const run of runs) {
    while (index < sorted.length && sorted[index]!.from < run.from) result.push(sorted[index++]!);
    let from = run.from;
    while (index < sorted.length && sorted[index]!.from <= run.to) {
      const value = sorted[index++]!;
      if (from < value.from) result.push({ ...run, from, to: value.from - 1 });
      result.push({ ...run, ...value }); from = value.from + 1;
    }
    if (from <= run.to) result.push({ ...run, from });
  }
  while (index < sorted.length) result.push(sorted[index++]!);
  return result;
}

export function shiftWorkbookDrawingAnchor(anchor: WorkbookDrawingAnchor, edit: WorkbookAxisEdit, key: string): WorkbookDrawingAnchor {
  if (anchor.kind === "absolute") return anchor;
  const offset = edit.axis === "row" ? "offsetYPt" : "offsetXPt", offsets = edit.drawingOffsets?.[key];
  const move = (point: WorkbookDrawingMarker): WorkbookDrawingMarker => ({ ...point, [edit.axis]: Math.min(edit.axis === "row" ? 1048575 : 16383, workbookShiftIndex(point[edit.axis], edit) ?? edit.index) });
  if (anchor.kind === "one-cell") return { ...anchor, from: move(anchor.from) };
  const from = anchor.moveWithCells ? move(anchor.from) : { ...anchor.from };
  const to = anchor.sizeWithCells ? move(anchor.to) : { ...anchor.to, [edit.axis]: Math.max(0, Math.min(edit.axis === "row" ? 1048575 : 16383, anchor.to[edit.axis] + from[edit.axis] - anchor.from[edit.axis])) };
  if (offsets) { from[offset] = offsets.fromPt; to[offset] = offsets.toPt; }
  return { ...anchor, from, to };
}

/** Sparse transaction geometry uses the same source widths as the Worker.
 * It does not allocate full worksheet axes just to preserve two markers. */
export function workbookDrawingAxis(shared: WorkbookSharedData, sheetId: string, axis: "row" | "column", digitWidth: number): AxisDimensions {
  const source = shared.sheets.find(sheet => sheet.sheetId === sheetId)!, sheet = workbookSheetMetadata(source);
  const defaultSize = axis === "row" ? sheet.defaultRowsHidden ? 0 : (source.defaultRowHeight ?? 20) * .75 : (source.defaultColumnWidth ?? excelColumnWidthPixels(sheet.defaultColumnWidth, digitWidth, sheet.defaultColumnWidthUnit)) * .75;
  const runs = axis === "row" ? sheet.rowDimensions.map(run => ({ from: run.from, to: run.to, sizePt: (run.hidden ?? sheet.defaultRowsHidden) ? 0 : run.heightPt ?? defaultSize })) : sheet.columnDimensions.map(run => ({ from: run.from, to: run.to, sizePt: run.hidden ? 0 : run.width === undefined ? defaultSize : excelColumnWidthPixels(run.width, digitWidth) * .75 }));
  const overrides = (shared.axisSizes ?? []).filter(size => size.sheetId === sheetId && size.axis === axis && (size.pixels !== null || size.hidden !== undefined)).map(size => {
    const original = axis === "row" ? sheet.rowDimensions.find(run => run.from <= size.index && run.to >= size.index)?.heightPt ?? (source.defaultRowHeight ?? 20) * .75 : (() => { const run = sheet.columnDimensions.find(run => run.from <= size.index && run.to >= size.index); return run?.width === undefined ? (source.defaultColumnWidth ?? excelColumnWidthPixels(sheet.defaultColumnWidth, digitWidth, sheet.defaultColumnWidthUnit)) * .75 : excelColumnWidthPixels(run.width, digitWidth) * .75; })();
    return { from: size.index, to: size.index, sizePt: size.hidden === true ? 0 : size.pixels === null ? original : size.pixels * .75 };
  });
  return new AxisDimensions(axis === "row" ? 1048576 : 16384, defaultSize, overrideVisibility(runs, overrides));
}

/** Effective auxiliary data only. Cell values and filter masks stay in the read view. */
export interface WorkbookDisplayMetadata {
  readonly documentId: string;
  readonly revision: number;
  readonly locale?: string;
  readonly workbook: DeepReadonly<WorkbookMetadata>;
  readonly themeCss: string;
  readonly annotations: readonly DeepReadonly<Annotation>[];
  readonly assets: readonly DeepReadonly<AssetDescriptor>[];
  readonly contentHtml?: string;
}

/** An appearance-only catalog write leaves anchors, stories and drawings intact. */
export function workbookDisplayAppearance(shared: WorkbookSharedData): Pick<WorkbookMetadata, "cellStyles" | "numberFormats"> {
  return {
    ...(shared.cellStyles ? { cellStyles: shared.cellStyles } : {}),
    numberFormats: (shared.numberFormats ?? []) as unknown as WorkbookMetadata["numberFormats"],
  };
}

interface PrintDimensions {
  readonly measurementColumnWidths: ReadonlyMap<string, { get(index: number): number }>;
}

// Canvas gets physical positions from the session. Only print converts pixel
// overrides back to document units, retaining the width used to wrap hidden cells.
function printColumnWidth(print: PrintDimensions, sheetId: string, index: number, pixels: number): number {
  const width = pixels === 0 ? print.measurementColumnWidths.get(sheetId)!.get(index) : pixels;
  return Math.round(width / 7 * 256) / 256;
}

function displaySheets(shared: WorkbookSharedData, print?: PrintDimensions): WorkbookSheet[] {
  const overrides = new Map<string, { rows: WorkbookSheet["rowDimensions"]; columns: WorkbookSheet["columnDimensions"] }>();
  for (const { sheetId, axis, index, hidden, pixels } of shared.axisSizes ?? []) {
    // A reset restores the native dimension (including autoHeight). An
    // independent visibility edit can still apply to that same position.
    if (pixels === null && hidden === undefined) continue;
    let sizes = overrides.get(sheetId);
    if (!sizes) overrides.set(sheetId, sizes = { rows: [], columns: [] });
    const visibility = { from: index, to: index, hidden: hidden ?? pixels === 0 };
    if (axis === "row") {
      sizes.rows.push(print && pixels !== null ? { ...visibility, heightPt: pixels * .75, autoHeight: false } : visibility);
    } else {
      sizes.columns.push({ ...visibility, unit: "characters",
        ...(print && pixels !== null ? { width: printColumnWidth(print, sheetId, index, pixels) } : {}) });
    }
  }
  return shared.sheets.map(source => {
    const sheet = workbookSheetMetadata(source), sizes = overrides.get(sheet.sheetId);
    if (sizes?.rows.length) sheet.rowDimensions = overrideVisibility(sheet.rowDimensions, sizes.rows);
    if (sizes?.columns.length) sheet.columnDimensions = overrideVisibility(sheet.columnDimensions, sizes.columns);
    // AutoFilter criteria belong here, filtered rows do not. SUBTOTAL needs
    // the manual dimension flags independently of the computed filter mask.
    const filter = shared.filterOverrides?.[sheet.sheetId];
    if (filter) { if (filter.state.autoFilter) sheet.autoFilter = filter.state.autoFilter; else delete sheet.autoFilter; }
    return sheet;
  });
}

export function projectWorkbookDisplayMetadata(shared: WorkbookSharedData, documentId: string, revision: number,
  themeCss: string, print?: PrintDimensions): WorkbookDisplayMetadata {
  const native = shared.nativeMetadata as unknown as Partial<WorkbookMetadata> & { annotations?: Annotation[] } | undefined;
  const sourceSheets = shared.sourceSheets ?? shared.sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name }));
  const names = new Map(sourceSheets.map(sheet => [sheet.sheetId, sheet.name]));
  const currentNames = new Map(shared.sheets.map(sheet => [sheet.sheetId, sheet.name]));
  const renamed = sourceSheets.some(sheet => currentNames.get(sheet.sheetId) !== sheet.name);
  const occupied = new Set([...sourceSheets.map(sheet => sheet.name), ...currentNames.values()].map(name => name.toLowerCase()));
  const temporaryNames = new Map<string, string>();
  if (renamed) for (const [index, source] of sourceSheets.entries()) {
    let suffix = index, temporary = "__doffi_preview_" + suffix;
    while (occupied.has(temporary.toLowerCase())) temporary = "__doffi_preview_" + ++suffix;
    occupied.add(temporary.toLowerCase()); temporaryNames.set(source.sheetId, temporary);
  }
  const rewrite = (expression: string, owner: string): string => {
    let result = expression;
    let origin = { sheet: names.get(owner) ?? shared.sheets[0]!.name, row: 0, column: 0 };
    for (const edit of shared.axisEdits ?? []) result = rewriteFormula(result, origin, origin, { kind: "axis", sheet: names.get(edit.sheetId) ?? edit.sheetId, axis: edit.axis, action: edit.action, index: edit.index, count: edit.count });
    // Bind every original name to a private temporary name first. Renaming A
    // to B must not rewrite it a second time when the original B becomes A.
    if (renamed) {
      for (const source of sourceSheets) {
        const to = temporaryNames.get(source.sheetId)!, next = source.sheetId === owner ? { ...origin, sheet: to } : origin;
        result = rewriteFormula(result, origin, next, { kind: "renameSheet", from: source.name, to }); origin = next;
      }
      for (const source of sourceSheets) {
        const from = temporaryNames.get(source.sheetId)!, to = currentNames.get(source.sheetId), next = source.sheetId === owner && to ? { ...origin, sheet: to } : origin;
        result = rewriteFormula(result, origin, next, to ? { kind: "renameSheet", from, to } : { kind: "deleteSheet", sheet: from }); origin = next;
      }
    }
    return result;
  };
  const changes = new Map(shared.sheets.flatMap(sheet => (sheet.drawingChanges ?? []).map(change => [change.nodeId, change] as const)));
  const sources = drawingSources(native, shared.sheets);
  const objects = sources.objects.map(object => {
    const changed = changes.get(object.nodeId);
    let anchor = changed?.anchor ?? object.anchor;
    for (const edit of shared.axisEdits?.slice(changed?.anchor ? changed.axis : 0) ?? []) if (edit.sheetId === object.sheetId) anchor = shiftWorkbookDrawingAnchor(anchor, edit, "object:" + object.nodeId);
    return { ...object, anchor } as WorkbookObject;
  });
  const objectOverrides = new Map(shared.sheets.filter(sheet => sheet.objectHyperlinks).map(sheet => [sheet.sheetId, sheet.objectHyperlinks!]));
  const replaced = new Set([...sources.deleted, ...objects.filter(item => objectOverrides.has(item.sheetId)).map(item => item.nodeId)]);
  const objectHyperlinks = [...(native?.objectHyperlinks ?? []).filter(item => !replaced.has(item.nodeId)), ...[...objectOverrides.values()].flat()];
  const charts = sources.charts.map(chart => {
    const owner = objects.find(object => object.kind === "chart" && object.chartId === chart.chartId)?.sheetId ?? shared.sheets[0]!.sheetId;
    if (!renamed && !shared.axisEdits?.length) {
      const edit = changes.get(chart.nodeId)?.chart;
      return edit ? applyChartEdit(chart, edit) : chart;
    }
    const visit = (value: unknown): unknown => {
      if (Array.isArray(value)) return value.map(visit);
      if (!value || typeof value !== "object") return value;
      const entry = value as Record<string, unknown>;
      return Object.fromEntries(Object.entries(entry).map(([key, item]) => [key, ["cache", "points", "seriesStyles", "pointStyles"].includes(key) ? item : key === "expression" && typeof item === "string" ? rewrite(item, typeof entry.originSheetId === "string" ? entry.originSheetId : owner) : visit(item)]));
    };
    const updated = visit(chart) as typeof chart;
    const edit = changes.get(chart.nodeId)?.chart;
    return edit ? applyChartEdit(updated, edit) : updated;
  });
  const { annotations: sourceAnnotations = [], ...metadata } = native ?? {};
  const annotations = sourceAnnotations.map(annotation => {
    if (annotation.anchor.kind !== "cells") return annotation;
    let ranges = annotation.anchor.ranges;
    for (const edit of shared.axisEdits ?? []) if (edit.sheetId === annotation.anchor.sheetId) ranges = ranges.flatMap(range => { const moved = workbookShiftRange(range, edit); return moved ? [moved] : []; });
    return { ...annotation, anchor: { ...annotation.anchor, ranges }, ...(!ranges.length ? { status: "needs_reanchor" as const } : {}) };
  });
  const noteSheets = new Map(sourceAnnotations.flatMap(annotation => annotation.anchor.kind === "cells" ? [[annotation.annotationId, annotation.anchor.sheetId] as const] : []));
  const comments = (native?.comments ?? []).map(comment => {
    if (comment.format !== "classic") return comment;
    const shift = (anchor: WorkbookDrawingAnchor, key: string): WorkbookDrawingAnchor => {
      for (const edit of shared.axisEdits ?? []) if (edit.sheetId === noteSheets.get(comment.annotationId)) anchor = shiftWorkbookDrawingAnchor(anchor, edit, key + comment.annotationId);
      return anchor;
    };
    return { ...comment, ...(comment.box ? { box: { ...comment.box, anchor: shift(comment.box.anchor, "comment:") } } : {}), ...(comment.commentPrBox ? { commentPrBox: { ...comment.commentPrBox, anchor: shift(comment.commentPrBox.anchor, "commentPr:") } } : {}) };
  });
  const sheets = displaySheets(shared, print);
  const current = projectCommentStories(shared, documentId, revision, annotations, comments, metadata);
  const contentHtml = projectDrawingContent(current?.html ?? shared.auxiliaryContent, shared.sheets, changes, sources.charts, sources.deleted);
  const workbook: WorkbookMetadata = {
    calculationMode: "auto", activeSheetId: sheets[0]!.sheetId, ...metadata, dateSystem: shared.dateSystem,
    ...workbookDisplayAppearance(shared),
    names: (shared.definedNames ?? []) as unknown as WorkbookMetadata["names"],
    sheets, objects, objectHyperlinks, charts, comments: current?.comments ?? comments,
    ...(current ? { stories: current.stories, commentAuthors: current.commentAuthors } : {}),
  };
  if (print) {
    if (!sheets.some(sheet => sheet.sheetId === workbook.activeSheetId)) workbook.activeSheetId = sheets[0]!.sheetId;
    if (!workbook.themeCssClass && /\.xlsx-theme\s*\{/.test(themeCss)) workbook.themeCssClass = "xlsx-theme";
    if (!shared.numberFormats) workbook.numberFormats = [{ formatId: "general", code: "General" }];
    themeCss ||= ".cell-default{font-family:serif;font-size:11pt}";
  }
  return {
    documentId, revision, ...(shared.locale ? { locale: shared.locale } : {}), workbook, themeCss,
    annotations: current?.annotations ?? annotations,
    assets: Object.entries(shared.assets ?? {}).map(([path, { sha256, mimeType }]) => ({ path, sha256, mimeType })),
    ...(contentHtml ? { contentHtml } : {}),
  };
}

/** Drawing sources can be projected after a theme edit. */
export function workbookDrawingClasses(themeCss: string): ReadonlySet<string> {
  const classes = new Set<string>();
  walk(parse(themeCss), node => { if (node.type === "ClassSelector") classes.add(ident.decode(node.name)); });
  return classes;
}
