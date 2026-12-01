import { DocumentError } from "@doffi/core";
import type { DeepReadonly, DocumentSelection, WorkbookRange } from "@doffi/core";
import type { WorkbookPreview } from "@doffi/render";
import type { TextFormatState } from "../text-format-state.js";
import type { EditorCommandRegistry } from "../commands.js";
import type { WorkbookEditorUi } from "./editor-ui.js";
import type { WorkbookFindQuery } from "./find-contracts.js";
import type { WorkbookControlsHost } from "./controls-host.js";
import { workbookValidationInputKey } from "./validation-confirmation.js";
import type { WorkbookEditorOptions } from "./editor-contracts.js";
import { createWorkbookDrawingControls } from "./drawing-controls.js";
import { createWorkbookCommentControls } from "./comment-controls.js";
import { createWorkbookNameControls } from "./names-controls.js";
import { createWorkbookWorksheetControls } from "./worksheet-controls.js";
import { createWorkbookHyperlinkControls } from "./hyperlink-controls.js";
import { createWorkbookTableControls } from "./table-controls.js";
import { createWorkbookTableStyleControls } from "./table-style-controls.js";
import { createWorkbookFilterControls } from "./filter-controls.js";
import { createWorkbookRulesControls } from "./rules-controls.js";

export function formatWorkbookErrorMessage(problem: Error): string {
  if (problem instanceof DocumentError && problem.code === "RevisionConflict")
    return "文档已变化。当前输入已保留，请先复制输入或取消后重新选择。";
  if (
    problem instanceof DocumentError &&
    problem.details.some((detail) => detail.code === "merge-covered-content")
  )
    return "合并范围包含其他内容。若确认删除，请使用“合并并清除覆盖内容”。";
  return problem.message;
}

export function formatWorkbookRangeAddress(range: DeepReadonly<WorkbookRange>): string {
  const cell = (point: WorkbookRange["from"]): string => {
    let column = point.column + 1,
      name = "";
    while (column) {
      column--;
      name = String.fromCharCode(65 + (column % 26)) + name;
      column = Math.floor(column / 26);
    }
    return name + (point.row + 1);
  };
  return (
    cell(range.from) +
    (range.from.row === range.to.row && range.from.column === range.to.column
      ? ""
      : ":" + cell(range.to))
  );
}

export function readWorkbookFormatState(
  preview: WorkbookPreview | undefined,
  selected: DocumentSelection | undefined,
  enabled: boolean,
): TextFormatState {
  if (!selected || selected.anchor.kind !== "cells") return { enabled: false };
  let style: Readonly<Record<string, string>> | undefined;
  try {
    style = preview?.cellTextStyle(selected.anchor.ranges[0]!.from);
  } catch {
    /* A replacement has no accepted style yet. */
  }
  if (!style) return { enabled };
  const size = parseFloat(style["font-size"] ?? "") * 0.75;
  return {
    enabled,
    bold: style["font-weight"] === "bold" || Number(style["font-weight"]) >= 600,
    italic: style["font-style"] === "italic",
    underline:
      !["", "none"].includes(style["--office-font-underline"] ?? "") ||
      (style["text-decoration-line"] ?? "").includes("underline"),
    ...(style["--office-number-format-code"]
      ? { numberFormatCode: style["--office-number-format-code"] }
      : { numberFormatBuiltinId: Number(style["--office-number-format-builtin"] || 0) }),
    ...(Number.isFinite(size) ? { fontSize: Math.round(size * 100) / 100 } : {}),
    numberPreview: style["--office-cell-preview"] ?? "",
    fontFamily: style["--office-font-east-asia"] || style["font-family"] || "",
    color: style["color"] ?? "",
    alignment: style["--office-cell-horizontal"] || style["text-align"] || "",
  };
}

export function buildWorkbookFindQuery(
  ui: WorkbookEditorUi,
  selected: DocumentSelection | undefined,
  sheetId: string,
  selectionScope: { current: WorkbookFindQuery["scope"] },
): WorkbookFindQuery {
  const scope = ui.findScope.value;
  if (scope === "selection" && selected?.anchor.kind !== "cells")
    throw new DocumentError("InvalidOperation", "请先选择查找区域。");
  const anchor = selected?.anchor;
  if (scope === "selection") {
    selectionScope.current ??=
      anchor?.kind === "cells"
        ? anchor.ranges.map((range) => ({ sheetId: anchor.sheetId, range }))
        : [];
  }
  return {
    text: ui.find.value,
    field: ui.findField.value as NonNullable<WorkbookFindQuery["field"]>,
    matchCase: ui.matchCase.checked,
    entireCell: ui.entireCell.checked,
    ...(scope === "workbook"
      ? {}
      : {
          scope:
            scope === "selection"
              ? selectionScope.current!
              : [
                  {
                    sheetId,
                    range: { from: { row: 0, column: 0 }, to: { row: 1_048_575, column: 16383 } },
                  },
                ],
        }),
  };
}

export function createWorkbookValidationContext(params: {
  readonly getManifest: () => { readonly documentId: string; readonly revision: number };
  readonly getInputState: () => Parameters<typeof workbookValidationInputKey>[0];
  readonly checkActive: () => void;
  readonly confirm: WorkbookEditorOptions["confirmValidationWarnings"];
  readonly draftKey?: string | undefined;
  readonly signal?: AbortSignal | undefined;
}): {
  readonly documentId: string;
  readonly baseRevision: number;
  readonly confirm: WorkbookEditorOptions["confirmValidationWarnings"];
  assertCurrent(): void;
} {
  const expectedDraft =
    params.draftKey ?? (params.confirm ? workbookValidationInputKey(params.getInputState()) : undefined);
  const { documentId, revision: baseRevision } = params.getManifest();
  return {
    documentId,
    baseRevision,
    confirm: params.confirm,
    assertCurrent(): void {
      params.checkActive();
      const current = params.getManifest();
      if (current.documentId !== documentId || current.revision !== baseRevision)
        throw new DocumentError("RevisionConflict", "Workbook changed during validation confirmation.");
      if (
        params.signal?.aborted ||
        (expectedDraft !== undefined &&
          workbookValidationInputKey(params.getInputState()) !== expectedDraft)
      )
        throw new DocumentError(
          "OperationCancelled",
          "Workbook input changed during validation confirmation.",
        );
    },
  };
}

export interface WorkbookAuxiliaryPanelEntry {
  readonly id: string;
  readonly element: HTMLDetailsElement;
  refresh(): void;
  hasPendingInput(): boolean;
}

export interface WorkbookAuxiliaryPanelGroup {
  readonly entries: readonly WorkbookAuxiliaryPanelEntry[];
  refresh(force?: boolean): void;
  hasPendingInput(): boolean;
  registerCommands(
    registry: EditorCommandRegistry,
    ui: WorkbookEditorUi,
    formatState: () => TextFormatState,
    canOpen: () => boolean,
  ): void;
}

/** Creates the 9 auxiliary workbook `<details>` panels with lazy open-state
 * refresh gating: closed panels defer DOM rebuilds until opened via `<summary>`
 * or a ribbon command. */
export function createWorkbookAuxiliaryPanels(
  doc: Document,
  parent: ParentNode,
  host: WorkbookControlsHost,
): WorkbookAuxiliaryPanelGroup {
  const entries: readonly WorkbookAuxiliaryPanelEntry[] = [
    { id: "drawings", ...createWorkbookDrawingControls(doc, parent, host) },
    { id: "comments", ...createWorkbookCommentControls(doc, parent, host) },
    { id: "names", ...createWorkbookNameControls(doc, parent, host) },
    { id: "worksheets", ...createWorkbookWorksheetControls(doc, parent, host) },
    { id: "hyperlinks", ...createWorkbookHyperlinkControls(doc, parent, host) },
    { id: "tables", ...createWorkbookTableControls(doc, parent, host) },
    { id: "tableStyles", ...createWorkbookTableStyleControls(doc, parent, host) },
    { id: "filters", ...createWorkbookFilterControls(doc, parent, host) },
    { id: "rules", ...createWorkbookRulesControls(doc, parent, host) },
  ];
  const dirty = new Set<WorkbookAuxiliaryPanelEntry>(entries);

  const flushEntry = (entry: WorkbookAuxiliaryPanelEntry): void => {
    dirty.delete(entry);
    entry.refresh();
  };

  for (const entry of entries) {
    entry.element.addEventListener(
      "toggle",
      () => {
        if (entry.element.open && dirty.has(entry)) flushEntry(entry);
      },
      { signal: host.signal },
    );
    entry.element.querySelector("summary")?.addEventListener(
      "click",
      () => {
        if (!entry.element.open && dirty.has(entry)) flushEntry(entry);
      },
      { signal: host.signal },
    );
  }

  return {
    entries,
    refresh(force = false): void {
      for (const entry of entries) {
        if (force || entry.element.open || entry.hasPendingInput()) {
          flushEntry(entry);
        } else {
          dirty.add(entry);
        }
      }
    },
    hasPendingInput(): boolean {
      return entries.some((entry) => entry.hasPendingInput());
    },
    registerCommands(registry, ui, formatState, canOpen): void {
      registry.register(
        "formatCells",
        ui.format.element.querySelector("summary")?.textContent ?? "formatCells",
        () => {
          ui.format.open(formatState());
        },
        canOpen,
      );
      for (const entry of entries) {
        const panel = entry.element;
        registry.register(
          entry.id,
          panel.querySelector("summary")?.textContent ?? entry.id,
          () => {
            panel.dataset.officePanel = entry.id;
            panel.open = true;
            if (dirty.has(entry)) flushEntry(entry);
            panel.scrollIntoView({ block: "nearest" });
            panel
              .querySelector<HTMLElement>("input:not(:disabled),select:not(:disabled),textarea:not(:disabled)")
              ?.focus();
          },
          canOpen,
        );
      }
      for (const id of ["find", "replace"] as const) {
        registry.register(
          id,
          id === "find" ? "查找" : "替换",
          () => {
            ui.element.style.setProperty("--doffi-workbook-search", "flex");
            ui.find.focus();
            ui.find.select();
          },
          () => !ui.find.disabled,
        );
      }
    },
  };
}
