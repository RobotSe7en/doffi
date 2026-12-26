import { DocumentError } from "@doffi/core";
import type { WorkbookCoordinate, WorkbookKernelSession, WorkbookResolvedVisualRule, WorkbookVisualRuleReadResponse } from "@doffi/core";
import { createWorkbookPrintVisualReader, type WorkbookResolvedValues } from "@doffi/core/internal";
import type { BrowserWorkbookVisualPayload, LayoutDiagnostic, RenderOptions, WorkbookPrintedPage } from "../contracts.js";
import { paintWorkbookPrintVisuals } from "./canvas/print-visuals.js";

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
  const sheets: BrowserWorkbookVisualPayload["sheets"][number][] = [];
  const enabled = new Set(session.getStyles().workbook.visualRules!.map(rule => rule.sheetId));
  const grouped = new Map<string, Map<number, WorkbookCoordinate>>();
  for (const { index, rect, sheetId } of printed) {
    if (format === "pdf" || pageIndex === undefined || pageIndex === index)
      remaining -= Math.ceil(rect.width * 96 / 72 * scale) * Math.ceil(rect.height * 96 / 72 * scale);
    if (!enabled.has(sheetId)) continue;
    let coordinates = grouped.get(sheetId);
    if (!coordinates) grouped.set(sheetId, coordinates = new Map());
    for (const cell of pages[index]!.shadowRoot!.querySelectorAll<HTMLElement>('[data-office-view="workbook-cell"]')) {
      const row = Number(cell.dataset.row), column = Number(cell.dataset.column);
      coordinates.set(row * 16384 + column, { row, column });
    }
  }
  if (remaining <= 0) throw new DocumentError("ResourceLimitExceeded", "Workbook output leaves no pixel budget for native visuals.");
  const readWorkbookVisualRules = createWorkbookPrintVisualReader(session.store, values, signal);
  for (const [sheetId, coordinates] of grouped) {
    const points = [...coordinates.values()], rules = new Map<string, WorkbookResolvedVisualRule>();
    const cells: BrowserWorkbookVisualPayload["sheets"][number]["cells"][number][] = [];
    const issues: WorkbookVisualRuleReadResponse["issues"][number][] = [];
    for (let offset = 0; offset < points.length; offset += 4096) {
      const batch = await readWorkbookVisualRules(sheetId, points.slice(offset, offset + 4096));
      for (const rule of batch.rules) rules.set(rule.ruleId, rule);
      for (const point of batch.cells) cells.push({ ...point, value: values.number(sheetId, point.row, point.column)! });
      for (const issue of batch.issues) {
        if (issue.row === undefined && issues.some(old => old.ruleId === issue.ruleId && old.reason === issue.reason)) continue;
        issues.push(issue);
        diagnostics.push({ code: "NativeFormatting", message: issue.reason, nodeId: issue.ruleId });
      }
    }
    sheets.push({ sheetId, rules: [...rules.values()], cells, issues });
  }
  return paintWorkbookPrintVisuals(pages[0]!.ownerDocument, { sheets, themeCss, maxPixels: remaining, maxNodes, scale });
}
