import { DocumentError } from "../errors.js";
import type { WorkbookChangeImpact } from "./change-impact.js";
import { workbookCalculationSource, type WorkbookCalculationResult } from "./calculation.js";
import { parseCalculationCellKey } from "./calculation-source.js";
import { printReadView } from "./source.js";
import type { ScalarResolved } from "./scalar.js";
import type { ChangeMapping, DocumentNodeChange, LegacyWorkbookModel, WorkbookRangeChange } from "../runtime.js";
import { freeze, invalid } from "../document/validation.js";
import { readonlyMap, samePlainValue } from "../internal/plain.js";
import { workbookSource } from "./source.js";
import { CHUNK_COLUMNS, CHUNK_ROWS, decodeWorkbookCell } from "./chunk-index.js";

interface WorkbookSourceDiff {
  readonly changes: readonly DocumentNodeChange[];
  readonly affectedNodeIds: readonly string[];
  readonly affectedSheetIds: readonly string[];
  readonly changedRanges: readonly WorkbookRangeChange[];
  readonly changedAnnotationIds: readonly string[];
  readonly mapping: ChangeMapping;
}
const EMPTY_NODES_MAP = readonlyMap(new Map<string, string | null>());
const EMPTY_WORKBOOK_DIFF: WorkbookSourceDiff = freeze({
  changes: [],
  affectedNodeIds: [],
  affectedSheetIds: [],
  changedRanges: [],
  changedAnnotationIds: [],
  mapping: { nodes: EMPTY_NODES_MAP, textEdits: [], workbook: [] },
});
const comparisons = new WeakMap<LegacyWorkbookModel, WeakMap<LegacyWorkbookModel, WorkbookSourceDiff>>();
const calculationImpacts = new WeakMap<WorkbookSourceDiff, readonly WorkbookRangeChange[]>();
export function workbookCalculationChanges(before: LegacyWorkbookModel, after: LegacyWorkbookModel): readonly WorkbookRangeChange[] {
  const diff = compareWorkbooks(before, after);
  return calculationImpacts.get(diff) ?? diff.changedRanges;
}
export function compareWorkbooks(before: LegacyWorkbookModel, after: LegacyWorkbookModel, mapping?: ChangeMapping): WorkbookSourceDiff {
  const steps = compareWorkbookSteps(before, after, mapping);
  for (;;) { const next = steps.next(); if (next.done) return next.value ?? invalid("Workbook comparison did not complete."); }
}
export function* compareWorkbookSteps(before: LegacyWorkbookModel, after: LegacyWorkbookModel, mapping?: ChangeMapping): Generator<{ completed: number; total: number }, WorkbookSourceDiff | undefined> {
  if (before === after) {
    return mapping === undefined
      ? EMPTY_WORKBOOK_DIFF
      : freeze({
          ...EMPTY_WORKBOOK_DIFF,
          mapping: { nodes: EMPTY_NODES_MAP, textEdits: mapping.textEdits, workbook: mapping.workbook ?? [] },
        });
  }
  const known = comparisons.get(before)?.get(after);
  if (known) return mapping === undefined ? known : freeze({ ...known, mapping: { nodes: known.mapping.nodes, textEdits: mapping.textEdits, workbook: mapping.workbook ?? [] } });
  const previous = workbookSource(before)!, next = workbookSource(after)!;
  const changedRanges: WorkbookRangeChange[] = [], calculationRanges: WorkbookRangeChange[] = [], sheets = new Set<string>();
  function appendRange(ranges: WorkbookRangeChange[], sheetId: string, row: number, column: number): void {
    const last = ranges.at(-1);
    if (last?.sheetId === sheetId && last.range.from.row === row && last.range.to.column + 1 === column)
      ranges[ranges.length - 1] = { sheetId, range: { from: last.range.from, to: { row, column } } };
    else ranges.push({ sheetId, range: { from: { row, column }, to: { row, column } } });
  }
  const oldDescriptors = new Map(before.snapshot().manifest.chunks.map(chunk => [chunk.path, chunk]));
  const newDescriptors = new Map(after.snapshot().manifest.chunks.map(chunk => [chunk.path, chunk]));
  const paths = new Set([...oldDescriptors.keys(), ...newDescriptors.keys()]);
  let completed = 0;
  for (const path of paths) {
    const old = oldDescriptors.get(path), current = newDescriptors.get(path);
    if (previous.files.get(path) === next.files.get(path) && old?.sheetId === current?.sheetId && old?.row === current?.row && old?.column === current?.column) continue;
    // Each immutable chunk is read at its own position. A stable resource path
    // does not imply a stable worksheet or coordinate after a host replacement.
    const oldCells = new Map(old && previous.chunks.get(path)?.readWindow({ ...old, rows: CHUNK_ROWS, columns: CHUNK_COLUMNS }).map(cell => [cell.row * 16_384 + cell.column, cell.html]));
    const newCells = new Map(current && next.chunks.get(path)?.readWindow({ ...current, rows: CHUNK_ROWS, columns: CHUNK_COLUMNS }).map(cell => [cell.row * 16_384 + cell.column, cell.html]));
    for (const sheetId of new Set([...(old ? [old.sheetId] : []), ...(current ? [current.sheetId] : [])])) {
      const left = old?.sheetId === sheetId ? oldCells : new Map<number, string>(), right = current?.sheetId === sheetId ? newCells : new Map<number, string>();
      for (const key of [...new Set([...left.keys(), ...right.keys()])].sort((a, b) => a - b)) {
        const before = left.get(key), after = right.get(key);
        if (before === after) continue;
        const row = Math.floor(key / 16_384), column = key % 16_384;
        appendRange(changedRanges, sheetId, row, column);
        if (before === undefined || after === undefined || inputsDiffer(before, after))
          appendRange(calculationRanges, sheetId, row, column);
        sheets.add(sheetId);
      }
    }
    yield { completed: ++completed, total: 0 };
  }
  const a = before.snapshot(), b = after.snapshot();
  if (a.metadata !== b.metadata) {
    const wbA = a.metadata.workbook, wbB = b.metadata.workbook;
    const sheetsA = new Map(wbA.sheets.map(sheet => [sheet.sheetId, sheet]));
    const sheetsB = new Map(wbB.sheets.map(sheet => [sheet.sheetId, sheet]));
    for (const [id, sheetA] of sheetsA) {
      if (!samePlainValue(sheetA, sheetsB.get(id))) sheets.add(id);
    }
    for (const id of sheetsB.keys()) {
      if (!sheetsA.has(id)) sheets.add(id);
    }
    const globalsEqual = (): boolean => {
      if (a.metadata.locale !== b.metadata.locale) return false;
      const recA = wbA as unknown as Record<string, unknown>;
      const recB = wbB as unknown as Record<string, unknown>;
      for (const key of Object.keys(recA)) {
        if (key === "sheets" || recA[key] === undefined) continue;
        if (!Object.hasOwn(recB, key) || recB[key] === undefined || !samePlainValue(recA[key], recB[key])) return false;
      }
      for (const key of Object.keys(recB)) {
        if (key === "sheets" || recB[key] === undefined) continue;
        if (!Object.hasOwn(recA, key) || recA[key] === undefined) return false;
      }
      return true;
    };
    if (!globalsEqual() || (a.styles !== b.styles && !samePlainValue(a.styles, b.styles))) {
      for (const sheet of wbA.sheets) sheets.add(sheet.sheetId);
      for (const sheet of wbB.sheets) sheets.add(sheet.sheetId);
    }
  } else if (a.styles !== b.styles && !samePlainValue(a.styles, b.styles)) {
    for (const sheet of a.metadata.workbook.sheets) sheets.add(sheet.sheetId);
    for (const sheet of b.metadata.workbook.sheets) sheets.add(sheet.sheetId);
  }
  const nodes = new Map<string, string | null>(), changes: DocumentNodeChange[] = [], affected = new Set<string>();
  if (previous.content !== next.content) {
    const contentOwners = ([[a, previous.content], [b, next.content]] as const).map(([snapshot, html]) => ({ html,
      owners: new Map([...(snapshot.metadata.workbook.objects ?? []), ...(snapshot.metadata.workbook.stories ?? [])].map(owner => ["nodeId" in owner ? owner.nodeId : owner.rootNodeId, owner.sheetId])) }));
    for (const id of new Set([...(previous.content?.nodeIds() ?? []), ...(next.content?.nodeIds() ?? [])])) {
      const left = previous.content?.signature(id), right = next.content?.signature(id); if (left === right) continue;
      changes.push({ nodeId: id, kind: left === undefined ? "added" : right === undefined ? "removed" : "modified" });
      if (left !== undefined) nodes.set(id, right === undefined ? null : id);
      for (const html of [previous.content, next.content]) for (let node: string | null = id; node !== null; node = html?.peekNode(node)?.parentNodeId ?? null) affected.add(node);
      for (const { html, owners } of contentOwners) {
        for (let node: string | null = id; node !== null; node = html?.peekNode(node)?.parentNodeId ?? null) if (owners.has(node)) { sheets.add(owners.get(node)!); break; }
      }
    }
  }
  const changedAnnotationIds: string[] = [];
  if (a.annotations !== b.annotations) {
    const leftAnnotations = new Map(a.annotations.map(item => [item.annotationId, item]));
    const rightAnnotations = new Map(b.annotations.map(item => [item.annotationId, item]));
    for (const [id, prev] of leftAnnotations) {
      const nextItem = rightAnnotations.get(id);
      if (!nextItem || !samePlainValue(prev, nextItem)) {
        changedAnnotationIds.push(id);
        if (prev.anchor.kind === "cells") sheets.add(prev.anchor.sheetId);
        if (nextItem?.anchor.kind === "cells") sheets.add(nextItem.anchor.sheetId);
      }
    }
    for (const [id, nextItem] of rightAnnotations) {
      if (!leftAnnotations.has(id)) {
        changedAnnotationIds.push(id);
        if (nextItem.anchor.kind === "cells") sheets.add(nextItem.anchor.sheetId);
      }
    }
  }
  const result = freeze({ changes, affectedNodeIds: [...affected], affectedSheetIds: [...sheets], changedRanges, changedAnnotationIds,
    mapping: { nodes: readonlyMap(nodes), textEdits: mapping?.textEdits ?? [], workbook: mapping?.workbook ?? [] } });
  let values = comparisons.get(before); if (!values) { values = new WeakMap(); comparisons.set(before, values); }
  const cached = mapping === undefined ? result : freeze({ ...result, mapping: { nodes: result.mapping.nodes, textEdits: [], workbook: [] } });
  calculationImpacts.set(cached, freeze(calculationRanges));
  values.set(after, cached);
  return result;
}
function inputsDiffer(before: string, after: string): boolean {
  const a = decodeWorkbookCell(before), b = decodeWorkbookCell(after);
  return a.value.type !== b.value.type ||
    !Object.is("value" in a.value ? a.value.value : undefined, "value" in b.value ? b.value.value : undefined) ||
    a.formula?.expression !== b.formula?.expression || a.formula?.cacheState !== b.formula?.cacheState;
}

function sameValue(a: ScalarResolved | undefined, b: ScalarResolved | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  if ("type" in a) return "type" in b && a.type === b.type && (a.type === "blank" || "value" in b && Object.is(a.value, b.value));
  return !("type" in b) && a.reason === b.reason && a.functionName === b.functionName;
}
/** Compare actual immutable models and optional completed batches. Imported
 * caches cannot stand in for a missing batch. Equal revision numbers do not
 * replace the private model/batch ownership checks. */
export function readWorkbookChangeImpact(previous: LegacyWorkbookModel, model: LegacyWorkbookModel, previousCalculation?: WorkbookCalculationResult, calculation?: WorkbookCalculationResult): WorkbookChangeImpact {
  if (!workbookSource(previous) || !workbookSource(model)) throw new DocumentError("InvalidOperation", "Workbook change impact requires validated first-party models.");
  const before = previous.snapshot().manifest, after = model.snapshot().manifest;
  if (before.documentId !== after.documentId) throw new DocumentError("RevisionConflict", "Workbook change impact cannot switch document identity.");
  const left = previousCalculation === undefined ? undefined : workbookCalculationSource(printReadView(previous), previousCalculation).values;
  const right = calculation === undefined ? undefined : workbookCalculationSource(printReadView(model), calculation).values;
  const points = new Map<string, { sheetId: string; row: number; column: number }>();
  if (left !== right) {
    const changed = new Set<string>();
    if (left) for (const [key, value] of left) if (!right || !sameValue(value, right.get(key))) changed.add(key);
    if (right) for (const key of right.keys()) if (!left?.has(key)) changed.add(key);
    // These keys were created by the registered first-party calculator. Parse
    // only actual changes, instead of rebuilding every unchanged coordinate.
    for (const key of changed) {
      points.set(key, parseCalculationCellKey(key));
    }
  }
  const sheets = new Map<string, number>();
  for (const sheet of [...model.snapshot().metadata.workbook.sheets, ...previous.snapshot().metadata.workbook.sheets]) if (!sheets.has(sheet.sheetId)) sheets.set(sheet.sheetId, sheets.size);
  const calculatedRanges: WorkbookRangeChange[] = [];
  for (const cell of [...points.values()].sort((a, b) => sheets.get(a.sheetId)! - sheets.get(b.sheetId)! || a.row - b.row || a.column - b.column)) {
    const last = calculatedRanges.at(-1);
    if (last?.sheetId === cell.sheetId && last.range.from.row === cell.row && last.range.to.column + 1 === cell.column) {
      calculatedRanges[calculatedRanges.length - 1] = { sheetId: cell.sheetId, range: { from: last.range.from, to: { row: cell.row, column: cell.column } } };
    } else calculatedRanges.push({ sheetId: cell.sheetId, range: { from: { row: cell.row, column: cell.column }, to: { row: cell.row, column: cell.column } } });
  }
  return freeze({ documentId: after.documentId, fromRevision: before.revision, revision: after.revision,
    sourceRanges: compareWorkbooks(previous, model).changedRanges, calculatedRanges });
}
