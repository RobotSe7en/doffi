import { DocumentError } from "@doffi/core";
import type { WorkbookCoordinate, WorkbookKernelSession, WorkbookResolvedVisualRule, WorkbookVisualRuleReadResponse } from "@doffi/core";
import { createWorkbookPrintVisualReader, type WorkbookResolvedValues } from "@doffi/core/internal";
import type { LayoutDiagnostic, RenderOptions, WorkbookPrintedPage } from "../contracts.js";
import { paintWorkbookPrintVisuals, type WorkbookPrintOverlays } from "./canvas/print-visuals.js";

export type WorkbookVisualOutput = Pick<RenderOptions, "format" | "pageIndex" | "maxPixels" | "scale">;

/** Repeated titles share a rule read but each painted instance is charged
 * against the remaining surface budget by the overlay compositor. */
export async function paintPrintRules(session: WorkbookKernelSession, values: WorkbookResolvedValues, themeCss: string,
  pages: readonly HTMLElement[], printed: readonly WorkbookPrintedPage[], output: WorkbookVisualOutput, maxNodes: number,
  signal: AbortSignal, diagnostics: LayoutDiagnostic[]): Promise<() => void> {
  const { format = "pdf", pageIndex, maxPixels = 64 * 1024 * 1024 } = output;
  const scale = format === "png" ? output.scale ?? 1 : 1;
  if (!Number.isSafeInteger(maxPixels) || maxPixels < 1 || !["pdf", "png"].includes(format) ||
    pageIndex !== undefined && (!Number.isSafeInteger(pageIndex) || pageIndex < 0))
    throw new DocumentError("InvalidOperation", "Invalid workbook visual output settings.");
  let remaining = maxPixels;
  const enabled = new Set(session.getStyles().workbook.visualRules!.map(rule => rule.sheetId));
  for (const { index, rect } of printed) {
    if (format === "pdf" || pageIndex === undefined || pageIndex === index)
      remaining -= Math.ceil(rect.width * 96 / 72 * scale) * Math.ceil(rect.height * 96 / 72 * scale);
  }
  if (remaining <= 0) throw new DocumentError("ResourceLimitExceeded", "Workbook output leaves no pixel budget for native visuals.");
  function* coordinates() {
    for (const { index, sheetId } of printed) if (enabled.has(sheetId)) {
      for (const cell of pages[index]!.shadowRoot!.querySelectorAll<HTMLElement>('[data-office-view="workbook-cell"]'))
        yield { sheetId, row: Number(cell.dataset.row), column: Number(cell.dataset.column) };
    }
  }
  const sheets = await resolvePrintRules(session, values, coordinates(), maxNodes, signal);
  for (const sheet of sheets) for (const issue of sheet.issues)
    diagnostics.push({ code: "NativeFormatting", message: issue.reason, nodeId: issue.ruleId });
  return paintWorkbookPrintVisuals(pages[0]!.ownerDocument, { sheets, themeCss, maxPixels: remaining, maxNodes, scale });
}

export async function resolvePrintRules(session: WorkbookKernelSession, values: WorkbookResolvedValues,
  printed: Iterable<WorkbookCoordinate & { sheetId: string }>, maxNodes: number, signal: AbortSignal): Promise<WorkbookPrintOverlays["sheets"]> {
  if (signal.aborted) throw new DocumentError("OperationCancelled", "Workbook printing was cancelled.");
  const sheets: WorkbookPrintOverlays["sheets"][number][] = [];
  const grouped = new Map<string, Map<number, WorkbookCoordinate>>();
  let count = 0;
  for (const { sheetId, row, column } of printed) {
    let coordinates = grouped.get(sheetId);
    if (!coordinates) grouped.set(sheetId, coordinates = new Map());
    const key = row * 16384 + column;
    if (coordinates.has(key)) continue;
    if (++count > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook visual coordinates exceed the print budget.");
    coordinates.set(key, { row, column });
  }
  const readWorkbookVisualRules = createWorkbookPrintVisualReader(session.store, values, signal);
  for (const [sheetId, coordinates] of grouped) {
    const points = [...coordinates.values()], rules = new Map<string, WorkbookResolvedVisualRule>();
    const cells: WorkbookPrintOverlays["sheets"][number]["cells"][number][] = [];
    const issues: WorkbookVisualRuleReadResponse["issues"][number][] = [];
    for (let offset = 0; offset < points.length; offset += 4096) {
      const batch = await readWorkbookVisualRules(sheetId, points.slice(offset, offset + 4096));
      for (const rule of batch.rules) rules.set(rule.ruleId, rule);
      for (const point of batch.cells) cells.push({ ...point, value: values.number(sheetId, point.row, point.column)! });
      for (const issue of batch.issues) {
        if (issue.row === undefined && issues.some(old => old.ruleId === issue.ruleId && old.reason === issue.reason)) continue;
        issues.push(issue);
      }
    }
    sheets.push({ sheetId, rules: [...rules.values()], cells, issues });
  }
  return sheets;
}
