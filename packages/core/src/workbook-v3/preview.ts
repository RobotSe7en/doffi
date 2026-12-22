import { drawingSources } from "./drawing-transfer.js";
import { projectDrawingContent, applyChartEdit } from "./drawings.js";
import { projectCommentStories } from "./comment-projection.js";
import type { LegacyWorkbookSnapshot } from "../runtime.js";
import type { WorkbookMetadata, WorkbookObject, WorkbookDrawingMarker, WorkbookDrawingAnchor } from "../contracts/workbook.js";
import type { Annotation } from "../contracts/annotations.js";
import type { WorkbookSharedData } from "./types.js";
import { workbookV3SheetMetadata, workbookV3ShiftIndex, workbookV3ShiftRange } from "./structure.js";
import type { WorkbookV3AxisEdit } from "./structure.js";
import { AxisDimensions } from "../workbook/axis-dimensions.js";
import { excelColumnWidthPixels } from "./fenwick.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";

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
  result.push(...sorted.slice(index));
  return result;
}

export function shiftWorkbookV3DrawingAnchor(anchor: WorkbookDrawingAnchor, edit: WorkbookV3AxisEdit, key: string): WorkbookDrawingAnchor {
  if (anchor.kind === "absolute") return anchor;
  const offset = edit.axis === "row" ? "offsetYPt" : "offsetXPt", offsets = edit.drawingOffsets?.[key];
  const move = (point: WorkbookDrawingMarker): WorkbookDrawingMarker => ({ ...point, [edit.axis]: Math.min(edit.axis === "row" ? 1048575 : 16383, workbookV3ShiftIndex(point[edit.axis], edit) ?? edit.index) });
  if (anchor.kind === "one-cell") return { ...anchor, from: move(anchor.from) };
  const from = anchor.moveWithCells ? move(anchor.from) : { ...anchor.from };
  const to = anchor.sizeWithCells ? move(anchor.to) : { ...anchor.to, [edit.axis]: Math.max(0, Math.min(edit.axis === "row" ? 1048575 : 16383, anchor.to[edit.axis] + from[edit.axis] - anchor.from[edit.axis])) };
  if (offsets) { from[offset] = offsets.fromPt; to[offset] = offsets.toPt; }
  return { ...anchor, from, to };
}

/** Sparse transaction geometry uses the same source widths as the Worker.
 * It does not allocate full worksheet axes just to preserve two markers. */
export function workbookV3DrawingAxis(shared: WorkbookSharedData, sheetId: string, axis: "row" | "column", digitWidth: number): AxisDimensions {
  const source = shared.sheets.find(sheet => sheet.sheetId === sheetId)!, sheet = workbookV3SheetMetadata(source);
  const defaultSize = axis === "row" ? sheet.defaultRowsHidden ? 0 : (source.defaultRowHeight ?? 20) * .75 : (source.defaultColumnWidth ?? excelColumnWidthPixels(sheet.defaultColumnWidth, digitWidth, sheet.defaultColumnWidthUnit)) * .75;
  const runs = axis === "row" ? sheet.rowDimensions.map(run => ({ from: run.from, to: run.to, sizePt: (run.hidden ?? sheet.defaultRowsHidden) ? 0 : run.heightPt ?? defaultSize })) : sheet.columnDimensions.map(run => ({ from: run.from, to: run.to, sizePt: run.hidden ? 0 : run.width === undefined ? defaultSize : excelColumnWidthPixels(run.width, digitWidth) * .75 }));
  const overrides = (shared.axisSizes ?? []).filter(size => size.sheetId === sheetId && size.axis === axis && (size.pixels !== null || size.hidden !== undefined)).map(size => {
    const original = axis === "row" ? sheet.rowDimensions.find(run => run.from <= size.index && run.to >= size.index)?.heightPt ?? (source.defaultRowHeight ?? 20) * .75 : (() => { const run = sheet.columnDimensions.find(run => run.from <= size.index && run.to >= size.index); return run?.width === undefined ? (source.defaultColumnWidth ?? excelColumnWidthPixels(sheet.defaultColumnWidth, digitWidth, sheet.defaultColumnWidthUnit)) * .75 : excelColumnWidthPixels(run.width, digitWidth) * .75; })();
    return { from: size.index, to: size.index, sizePt: size.hidden === true ? 0 : size.pixels === null ? original : size.pixels * .75 };
  });
  return new AxisDimensions(axis === "row" ? 1048576 : 16384, defaultSize, overrideVisibility(runs, overrides));
}

/** A transient read projection for shared Office painters. It contains no cell
 * HTML, owns no session and cannot be serialized as a second document source. */
export function projectWorkbookV3Preview(shared: WorkbookSharedData, documentId: string, revision: number, themeCss: string): LegacyWorkbookSnapshot {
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
    for (const edit of shared.axisEdits?.slice(changed?.anchor ? changed.axis : 0) ?? []) if (edit.sheetId === object.sheetId) anchor = shiftWorkbookV3DrawingAnchor(anchor, edit, "object:" + object.nodeId);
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
    for (const edit of shared.axisEdits ?? []) if (edit.sheetId === annotation.anchor.sheetId) ranges = ranges.flatMap(range => { const moved = workbookV3ShiftRange(range, edit); return moved ? [moved] : []; });
    return { ...annotation, anchor: { ...annotation.anchor, ranges }, ...(!ranges.length ? { status: "needs_reanchor" as const } : {}) };
  });
  const noteSheets = new Map(sourceAnnotations.flatMap(annotation => annotation.anchor.kind === "cells" ? [[annotation.annotationId, annotation.anchor.sheetId] as const] : []));
  const comments = (native?.comments ?? []).map(comment => {
    if (comment.format !== "classic") return comment;
    const shift = (anchor: WorkbookDrawingAnchor, key: string): WorkbookDrawingAnchor => {
      for (const edit of shared.axisEdits ?? []) if (edit.sheetId === noteSheets.get(comment.annotationId)) anchor = shiftWorkbookV3DrawingAnchor(anchor, edit, key + comment.annotationId);
      return anchor;
    };
    return { ...comment, ...(comment.box ? { box: { ...comment.box, anchor: shift(comment.box.anchor, "comment:") } } : {}), ...(comment.commentPrBox ? { commentPrBox: { ...comment.commentPrBox, anchor: shift(comment.commentPrBox.anchor, "commentPr:") } } : {}) };
  });
  const sheets = shared.sheets.map(workbookV3SheetMetadata);
  const sizes = new Map<string, NonNullable<WorkbookSharedData["axisSizes"]>[number][]>();
  for (const size of shared.axisSizes ?? []) {
    if (size.pixels === null && size.hidden === undefined) continue;
    const values = sizes.get(size.sheetId) ?? []; values.push(size); sizes.set(size.sheetId, values);
  }
  for (const sheet of sheets) {
    const values = sizes.get(sheet.sheetId) ?? [];
    sheet.rowDimensions = overrideVisibility(sheet.rowDimensions, values.filter(size => size.axis === "row").map(size => ({ from: size.index, to: size.index, hidden: size.hidden ?? size.pixels === 0 })));
    sheet.columnDimensions = overrideVisibility(sheet.columnDimensions, values.filter(size => size.axis === "column").map(size => ({ from: size.index, to: size.index, unit: "characters" as const, hidden: size.hidden ?? size.pixels === 0 })));
    const filter = shared.filterOverrides?.[sheet.sheetId];
    if (filter) { if (filter.state.autoFilter) sheet.autoFilter = filter.state.autoFilter; else delete sheet.autoFilter; }
  }
  const current = projectCommentStories(shared, documentId, revision, annotations, comments, metadata);
  const auxiliaryContent = projectDrawingContent(current?.html ?? shared.auxiliaryContent, shared.sheets, changes, sources.charts, sources.deleted);
  return {
    manifest: { format: "doffi", formatVersion: 1, kind: "workbook", documentId, revision, chunks: [], styles: ["styles/theme.css"], metadata: "metadata.json", annotations: "annotations.json", assets: Object.entries(shared.assets ?? {}).map(([path, asset]) => ({ path, sha256: asset.sha256, mimeType: asset.mimeType })), ...(auxiliaryContent ? { content: "content.html" } : {}) },
    metadata: { ...(shared.locale ? { locale: shared.locale } : {}), workbook: { calculationMode: "auto", activeSheetId: shared.sheets[0]!.sheetId, ...metadata, dateSystem: shared.dateSystem, ...(shared.cellStyles ? { cellStyles: shared.cellStyles } : {}), numberFormats: (shared.numberFormats ?? []) as unknown as WorkbookMetadata["numberFormats"], names: (shared.definedNames ?? []) as unknown as WorkbookMetadata["names"], sheets, objects, objectHyperlinks, charts, comments: current?.comments ?? comments,
      ...(current ? { stories: current.stories, commentAuthors: current.commentAuthors } : {}) } },
    styles: [{ path: "styles/theme.css", css: themeCss }], annotations: current?.annotations ?? annotations,
    ...(auxiliaryContent ? { content: { path: "content.html", html: auxiliaryContent } } : {}),
  };
}
