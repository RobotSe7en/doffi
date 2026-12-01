import type { ChangeMapping, DocumentNodeChange, WorkbookModel, WorkbookRangeChange } from "../runtime.js";
import { freeze, invalid } from "../document/validation.js";
import { readonlyMap, sameBytes, samePlainValue } from "../internal/plain.js";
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
const comparisons = new WeakMap<WorkbookModel, WeakMap<WorkbookModel, WorkbookSourceDiff>>();
const calculationImpacts = new WeakMap<WorkbookSourceDiff, readonly WorkbookRangeChange[]>();
export function workbookCalculationChanges(before: WorkbookModel, after: WorkbookModel): readonly WorkbookRangeChange[] {
  const diff = compareWorkbooks(before, after);
  return calculationImpacts.get(diff) ?? diff.changedRanges;
}
export function compareWorkbooks(before: WorkbookModel, after: WorkbookModel, mapping?: ChangeMapping): WorkbookSourceDiff {
  const steps = compareWorkbookSteps(before, after, mapping);
  for (;;) { const next = steps.next(); if (next.done) return next.value ?? invalid("Workbook comparison did not complete."); }
}
export function* compareWorkbookSteps(before: WorkbookModel, after: WorkbookModel, mapping?: ChangeMapping): Generator<{ completed: number; total: number }, WorkbookSourceDiff | undefined> {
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
export function sameWorkbookSource(before: WorkbookModel, after: WorkbookModel): boolean {
  if (before === after) return true;
  return sameWorkbookFiles(before, workbookSource(after)!.files);
}
export function sameWorkbookFiles(before: WorkbookModel, right: import("../runtime.js").DocumentPackage): boolean {
  const left = workbookSource(before)!.files;
  if (left.size !== right.size) return false;
  for (const [path, bytes] of left) {
    if (!sameBytes(bytes, right.get(path))) return false;
  }
  return true;
}
export function retainedWorkbookBytes(models: Iterable<WorkbookModel>): number {
  const buffers = new Set<Uint8Array>(); let total = 0;
  for (const model of models) for (const bytes of workbookSource(model)!.files.values()) if (!buffers.has(bytes)) { buffers.add(bytes); total += bytes.byteLength; }
  return total;
}
