import type { WorkbookSnapshot } from "../runtime.js";
import type { WorkbookMetadata, WorkbookObject, WorkbookDrawingMarker } from "../contracts/workbook.js";
import type { Annotation } from "../contracts/annotations.js";
import type { WorkbookV3SharedData } from "./types.js";
import { workbookV3SheetMetadata, workbookV3ShiftIndex } from "./structure.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";

function overrideVisibility<T extends { from: number; to: number }>(runs: readonly T[], value: T): T[] {
  const index = value.from;
  const current = runs.find(run => run.from <= index && run.to >= index);
  const result = runs.flatMap(run => run.to < index || run.from > index ? [run] : [
    ...(run.from < index ? [{ ...run, to: index - 1 }] : []), ...(run.to > index ? [{ ...run, from: index + 1 }] : []),
  ]);
  result.push({ ...current, ...value });
  return result.sort((a, b) => a.from - b.from);
}

/** A transient read projection for shared Office painters. It contains no cell
 * HTML, owns no session and cannot be serialized as a second document source. */
export function projectWorkbookV3Preview(shared: WorkbookV3SharedData, documentId: string, revision: number, themeCss: string): WorkbookSnapshot {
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
  const objects = (native?.objects ?? []).map(object => {
    let anchor = object.anchor;
    for (const edit of shared.axisEdits ?? []) if (edit.sheetId === object.sheetId && anchor.kind !== "absolute") {
      const move = (point: WorkbookDrawingMarker) => ({ ...point, [edit.axis]: Math.min(edit.axis === "row" ? 1048575 : 16383, workbookV3ShiftIndex(point[edit.axis], edit) ?? edit.index) });
      anchor = { ...anchor, from: move(anchor.from), ...(anchor.kind === "two-cell" ? { to: move(anchor.to) } : {}) };
    }
    return { ...object, anchor } as WorkbookObject;
  });
  const charts = (native?.charts ?? []).map(chart => {
    const owner = objects.find(object => object.kind === "chart" && object.chartId === chart.chartId)?.sheetId ?? shared.sheets[0]!.sheetId;
    const visit = (value: unknown): unknown => {
      if (Array.isArray(value)) return value.map(visit);
      if (!value || typeof value !== "object") return value;
      const entry = value as Record<string, unknown>;
      return Object.fromEntries(Object.entries(entry).map(([key, item]) => [key, key === "expression" && typeof item === "string" ? rewrite(item, typeof entry.originSheetId === "string" ? entry.originSheetId : owner) : visit(item)]));
    };
    return visit(chart) as typeof chart;
  });
  const { annotations = [], ...metadata } = native ?? {};
  const sheets = shared.sheets.map(workbookV3SheetMetadata);
  for (const size of shared.axisSizes ?? []) {
    const sheet = sheets.find(sheet => sheet.sheetId === size.sheetId);
    if (!sheet || size.pixels === null) continue;
    if (size.axis === "row") sheet.rowDimensions = overrideVisibility(sheet.rowDimensions, { from: size.index, to: size.index, hidden: size.pixels === 0 });
    else sheet.columnDimensions = overrideVisibility(sheet.columnDimensions, { from: size.index, to: size.index, unit: "characters", hidden: size.pixels === 0 });
  }
  return {
    manifest: { format: "doffi", formatVersion: 1, kind: "workbook", documentId, revision, chunks: [], styles: ["styles/theme.css"], metadata: "metadata.json", annotations: "annotations.json", assets: Object.entries(shared.assets ?? {}).map(([path, asset]) => ({ path, sha256: asset.sha256, mimeType: asset.mimeType })), ...(shared.auxiliaryContent ? { content: "content.html" } : {}) },
    metadata: { ...(shared.locale ? { locale: shared.locale } : {}), workbook: { calculationMode: "auto", activeSheetId: shared.sheets[0]!.sheetId, ...metadata, dateSystem: shared.dateSystem, numberFormats: (shared.numberFormats ?? []) as unknown as WorkbookMetadata["numberFormats"], names: (shared.definedNames ?? []) as unknown as WorkbookMetadata["names"], sheets, objects, charts } },
    styles: [{ path: "styles/theme.css", css: themeCss }], annotations,
    ...(shared.auxiliaryContent ? { content: { path: "content.html", html: shared.auxiliaryContent } } : {}),
  };
}
