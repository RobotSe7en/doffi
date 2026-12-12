import { useRef, useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import { OfficeMenu } from "../OfficeMenu.js";
import { OfficeIcon } from "../icons.js";
import { OfficeDialog } from "../OfficeDialog.js";
import { WorkbookDataDialog } from "./WorkbookDataDialog.js";
import { WorkbookFormatDialog } from "./WorkbookFormatDialog.js";
import { WorkbookStyleDialog } from "./WorkbookStyleDialog.js";
import { WorkbookSheetDialog } from "./WorkbookSheetDialog.js";
import { WorkbookFillSeriesDialog } from "./WorkbookFillSeriesDialog.js";
import {
  WorkbookController,
  workbookSelectionKey,
} from "./workbook-controller.js";
export interface WorkbookPanelProps {
  readonly controller: WorkbookController;
}
function busy(c: WorkbookController): boolean {
  return !!c.config().busy || !c.initialized || !!c.registry.queue.pending;
}
function execute(c: WorkbookController, id: string): void {
  void c.executeCommand(id).catch(c.report);
}
export function WorkbookFormulaBar({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const disabled = busy(c) || c.mode !== "edit";
  return (
    <div
      className="wb-book-formula"
      aria-label="工作表公式编辑"
      data-doffi-workbook-formula=""
    >
      <input
        className="wb-book-name"
        aria-label="名称框"
        value={c.addressText}
        disabled={busy(c) || c.composing || c.state.composing}
        onFocus={() => {
          c.addressFocused = true;
        }}
        onChange={(event) => {
          c.addressText = event.currentTarget.value;
          c.notify();
        }}
        onBlur={() => {
          c.addressFocused = false;
          c.addressText = c.state.address;
          c.notify();
        }}
        onKeyDown={(event) => {
          if (event.nativeEvent.isComposing || c.composing) return;
          if (event.key === "Enter") {
            event.preventDefault();
            c.navigate(c.addressText);
          } else if (event.key === "Escape") {
            event.preventDefault();
            c.addressText = c.state.address;
            c.addressFocused = false;
            c.focusGrid();
            c.notify();
          }
        }}
      />
      <button
        type="button"
        aria-label="取消公式"
        disabled={disabled || c.composing || c.state.composing}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => c.cancelDraft()}
      >
        ×
      </button>
      <button
        type="button"
        aria-label="确认公式"
        disabled={disabled || c.composing || c.state.composing}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => c.commitFormula()}
      >
        ✓
      </button>
      <span className="wb-book-fx" aria-hidden="true">
        ƒx
      </span>
      <input
        className="wb-book-input"
        aria-label="公式栏"
        spellCheck={false}
        autoComplete="off"
        value={c.formulaText}
        disabled={disabled}
        onFocus={() => {
          c.formulaFocused = true;
        }}
        onChange={(event) => c.setFormula(event.currentTarget.value)}
        onCompositionStart={() => {
          c.formulaComposing = true;
          c.refresh();
        }}
        onCompositionEnd={(event) => {
          c.formulaComposing = false;
          c.setFormula(event.currentTarget.value);
          c.refresh();
        }}
        onBlur={(event) => {
          c.formulaFocused = false;
          const target = event.relatedTarget as HTMLElement | null;
          if (
            target?.closest("[data-workbook-v3-editor]") &&
            !target.hasAttribute("data-workbook-floating-editor") &&
            c.draft
          )
            c.commitFormula();
        }}
        onKeyDown={(event) => {
          if (event.nativeEvent.isComposing || c.composing) return;
          if (event.key === "Enter") {
            event.preventDefault();
            if (!c.draft) c.setFormula(event.currentTarget.value);
            c.commitFormula();
          } else if (event.key === "Escape") {
            event.preventDefault();
            c.cancelDraft();
          }
        }}
      />
    </div>
  );
}
export function WorkbookSheetBar({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const [menu, setMenu] = useState<{ x: number; y: number } | undefined>();
  const run = (id: string): void => { setMenu(undefined); execute(c, id); };
  const visible = c.state.sheets.filter(
      (sheet) =>
        !["hidden", "veryHidden"].includes(
          (sheet.metadata as unknown as { visibility?: string })?.visibility ??
            "visible",
        ),
    ),
    disabled = busy(c) || c.mode !== "edit";
  return (
    <div
      className="wb-book-sheets"
      data-doffi-workbook-sheets=""
      onContextMenu={(event) => {
        event.preventDefault();
        setMenu({ x: event.clientX, y: event.clientY });
      }}
      onKeyDown={(event) => {
        if (event.key === "F10" && event.shiftKey) {
          event.preventDefault();
          const r = event.currentTarget.getBoundingClientRect();
          setMenu({ x: r.left + 8, y: r.top });
        }
      }}
    >
      <div className="wb-book-sheet-tabs" role="tablist" aria-label="工作表">
        {visible.map((sheet, index) => (
          <button
            key={sheet.sheetId}
            type="button"
            role="tab"
            id={(c.element?.id ?? "workbook") + "-sheet-" + index}
            data-sheet-id={sheet.sheetId}
            aria-selected={sheet.sheetId === c.state.activeSheetId}
            tabIndex={sheet.sheetId === c.state.activeSheetId ? 0 : -1}
            disabled={busy(c) || c.composing || c.state.composing}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => {
              void c
                .run(() => c.editor.setSheet(sheet.sheetId))
                .catch(c.report);
            }}
            onKeyDown={(event) => {
              if (
                !["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)
              )
                return;
              event.preventDefault();
              const next =
                visible[
                  event.key === "Home"
                    ? 0
                    : event.key === "End"
                      ? visible.length - 1
                      : (index +
                          (event.key === "ArrowRight" ? 1 : -1) +
                          visible.length) %
                        visible.length
                ];
              if (next)
                void c
                  .run(async () => {
                    await c.editor.setSheet(next.sheetId);
                    c.element
                      ?.querySelector<HTMLElement>(
                        '[data-sheet-id="' + next.sheetId + '"]',
                      )
                      ?.focus();
                  })
                  .catch(c.report);
            }}
          >
            {sheet.name}
          </button>
        ))}
      </div>
      {menu && (
        <OfficeMenu
          open
          position={menu}
          onClose={() => setMenu(undefined)}
          label="工作表操作"
        >
          <button
            type="button"
            disabled={disabled || c.state.editing || c.composing}
            onClick={() => run("add-sheet")}
          >
            新增工作表
          </button>
          <input
            className="wb-book-sheet-name"
            aria-label="工作表名称"
            maxLength={31}
            value={c.sheetName}
            disabled={disabled || c.state.editing || c.composing}
            onChange={(event) => {
              c.sheetName = event.currentTarget.value;
              c.refresh();
            }}
            onKeyDown={(event) => {
              if (event.key === "Enter" && !event.nativeEvent.isComposing) {
                event.preventDefault();
                run("rename-sheet");
              } else if (event.key === "Escape") {
                event.preventDefault();
                c.sheetName =
                  c.state.sheets.find(
                    (sheet) => sheet.sheetId === c.state.activeSheetId,
                  )?.name ?? "";
                c.focusGrid();
                c.notify();
              }
            }}
          />
          <button
            type="button"
            disabled={
              !c.commands().find((command) => command.id === "rename-sheet")
                ?.enabled
            }
            onClick={() => run("rename-sheet")}
          >
            重命名工作表
          </button>
          <button
            type="button"
            disabled={disabled || c.state.editing || c.composing}
            onClick={() => run("rename-sheet-dialog")}
          >
            重命名…
          </button>
          <button
            type="button"
            disabled={disabled || c.state.editing || c.state.sheets.length <= 1}
            onClick={() => run("delete-sheet")}
          >
            删除工作表
          </button>
          <button
            type="button"
            data-command-id="sheet-manager"
            disabled={
              !c.commands().find((command) => command.id === "sheet-manager")
                ?.enabled
            }
            onClick={() => run("sheet-manager")}
          >
            工作表管理…
          </button>
        </OfficeMenu>
      )}
    </div>
  );
}
export function WorkbookReviewBar({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const branchRef = useRef<HTMLSelectElement | null>(null),
    runRef = useRef<HTMLSelectElement | null>(null),
    operations = c.session.suggestions(),
    branches = Array.from(new Set(operations.map((op) => op.branchId))),
    selected = c.state.selection,
    from = {
      row: Math.min(selected.from.row, selected.to.row),
      column: Math.min(selected.from.column, selected.to.column),
    },
    to = {
      row: Math.max(selected.from.row, selected.to.row),
      column: Math.max(selected.from.column, selected.to.column),
    },
    hunk = operations.find((op) => {
      if (op.payload.kind !== "map-set" || op.payload.key !== "cell")
        return false;
      const value = op.payload.value as unknown as {
        sheetId: string;
        row: number;
        column: number;
      };
      return (
        value.sheetId === c.state.activeSheetId &&
        value.row >= from.row &&
        value.row <= to.row &&
        value.column >= from.column &&
        value.column <= to.column
      );
    }),
    runs = Array.from(
      new Set([
        ...c.agentRuns,
        ...operations.flatMap((op) => (op.agentRunId ? [op.agentRunId] : [])),
      ]),
    ),
    disabled = busy(c) || c.mode !== "edit";
  return (
    <div
      className="wb-book-review"
      data-doffi-workbook-review=""
      aria-label="建议与 Agent 审阅"
      hidden={!branches.length && !runs.length}
    >
      {!!branches.length && (
        <>
          <select
            ref={branchRef}
            aria-label="建议分支"
            defaultValue={branches[0]}
            disabled={busy(c)}
          >
            {branches.map((branch) => (
              <option key={branch} value={branch}>
                {branch}
              </option>
            ))}
          </select>
          <button
            type="button"
            disabled={disabled}
            onClick={() => {
              void c
                .run(() =>
                  c.editor.reviewBranch(
                    branchRef.current!.value as `sug:${string}`,
                    true,
                  ),
                )
                .catch(c.report);
            }}
          >
            接受整支
          </button>
          <button
            type="button"
            disabled={disabled}
            onClick={() => {
              void c
                .run(() =>
                  c.editor.reviewBranch(
                    branchRef.current!.value as `sug:${string}`,
                    false,
                  ),
                )
                .catch(c.report);
            }}
          >
            拒绝整支
          </button>
          {hunk && (
            <>
              <button
                type="button"
                disabled={disabled}
                onClick={() => {
                  void c
                    .run(() =>
                      c.editor.reviewBranch(
                        hunk.branchId as `sug:${string}`,
                        true,
                        `${hunk.opId.actor}:${hunk.opId.seq}`,
                      ),
                    )
                    .catch(c.report);
                }}
              >
                接受当前格
              </button>
              <button
                type="button"
                disabled={disabled}
                onClick={() => {
                  void c
                    .run(() =>
                      c.editor.reviewBranch(
                        hunk.branchId as `sug:${string}`,
                        false,
                        `${hunk.opId.actor}:${hunk.opId.seq}`,
                      ),
                    )
                    .catch(c.report);
                }}
              >
                拒绝当前格
              </button>
            </>
          )}
        </>
      )}
      {!!runs.length && (
        <>
          <select
            ref={runRef}
            aria-label="撤回 Agent 任务ID"
            defaultValue={runs[0]}
          >
            {runs.map((run) => (
              <option key={run} value={run}>
                {run}
              </option>
            ))}
          </select>
          <button
            type="button"
            disabled={disabled}
            onClick={() => {
              const id = runRef.current!.value;
              void c
                .run(async () => {
                  await c.editor.revertAgentRun(id);
                  c.agentRuns = c.agentRuns.filter((run) => run !== id);
                  c.notify();
                })
                .catch(c.report);
            }}
          >
            撤回任务
          </button>
        </>
      )}
    </div>
  );
}
export function WorkbookDiagnostics({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const messages = [...c.fontMessages, ...c.previewMessages];
  return (
    <details
      className="wb-book-diagnostics"
      data-doffi-workbook-diagnostics=""
      hidden={!messages.length}
    >
      <summary>对象预览提示（{messages.length}）</summary>
      <div>
        {messages.map((message) => (
          <p key={message}>{message}</p>
        ))}
      </div>
    </details>
  );
}
export function WorkbookFindPanel({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const count = c.matches.length
    ? `${c.matchIndex + 1} / ${c.matches.length}${c.matches.length === 2000 ? "（最多 2000 项）" : ""}`
    : "无匹配";
  return (
    <aside
      className="wb-book-find"
      aria-label="工作表查找面板"
      hidden={!c.findOpen}
    >
      <div className="wb-book-find-heading">
        <strong>查找和替换</strong>
        <button
          type="button"
          aria-label="关闭查找"
          onClick={() => {
            c.stopSearch();
            c.findOpen = false;
            c.focusGrid();
            c.notify();
          }}
        >
          ×
        </button>
      </div>
      <div className="wb-book-find-options">
        <select aria-label="查找范围" value={c.searchScope} onChange={event => {
          c.searchScope = event.currentTarget.value === "sheet" ? "sheet" : "workbook";
          c.clearMatches(); c.notify();
        }}>
          <option value="sheet">当前工作表</option>
          <option value="workbook">整个工作簿</option>
        </select>
        <select aria-label="查找位置" value={c.searchIn} onChange={event => {
          c.searchIn = event.currentTarget.value === "values" ? "values" : "formulas";
          c.clearMatches(); c.notify();
        }}>
          <option value="values">值</option>
          <option value="formulas">公式</option>
        </select>
        <label><input type="checkbox" checked={c.wholeCell} onChange={event => {
          c.wholeCell = event.currentTarget.checked; c.clearMatches(); c.notify();
        }} />单元格匹配</label>
      </div>
      <form
        onSubmit={(event) => {
          event.preventDefault();
          c.search();
        }}
      >
        <input
          aria-label="工作表查找"
          placeholder="输入查找内容"
          value={c.query}
          onChange={(event) => {
            c.query = event.currentTarget.value;
            c.clearMatches();
            c.notify();
          }}
        />
        <button type="submit" disabled={!c.query || c.searching}>
          {c.searching ? "处理中…" : "查找"}
        </button>
      </form>
      <div className="wb-book-find-options">
        <label>
          <input
            type="checkbox"
            checked={c.caseSensitive}
            onChange={(event) => {
              c.caseSensitive = event.currentTarget.checked;
              c.clearMatches();
              c.notify();
            }}
          />
          区分大小写
        </label>
        <span aria-live="polite">{count}</span>
        <button
          type="button"
          aria-label="上一个匹配"
          disabled={!c.matches.length || busy(c)}
          onClick={() =>
            c.goMatch((c.matchIndex + c.matches.length - 1) % c.matches.length)
          }
        >
          ↑
        </button>
        <button
          type="button"
          aria-label="下一个匹配"
          disabled={!c.matches.length || busy(c)}
          onClick={() => c.goMatch((c.matchIndex + 1) % c.matches.length)}
        >
          ↓
        </button>
        <button
          type="button"
          disabled={!c.searching}
          onClick={() => {
            c.stopSearch();
            c.notify();
          }}
        >
          停止
        </button>
      </div>
      {c.mode === "edit" && <>
        <div className="wb-book-find-options">
          <input aria-label="替换为" placeholder="替换为" value={c.replacement} onChange={event => {
            c.replacement = event.currentTarget.value; c.replaced = undefined; c.notify();
          }} />
          <button type="button" disabled={!c.matches.length || c.searching || busy(c)} onClick={() => c.replace(false)}>替换</button>
          <button type="button" disabled={!c.query || c.searching || busy(c)} onClick={() => c.replace(true)}>全部替换</button>
        </div>
        {c.replaced !== undefined && <p role="status">已替换 {c.replaced} 个单元格</p>}
      </>}
      <div className="wb-book-find-results">
        {c.matches.slice(0, 8).map((match, index) => (
          <button
            key={index}
            type="button"
            aria-pressed={index === c.matchIndex}
            disabled={busy(c)}
            onClick={() => c.goMatch(index)}
          >
            <b>{c.searchScope === "workbook" ? (c.state.sheets.find(sheet => sheet.sheetId === match.sheetId)?.name ?? match.sheetId) + "!" : ""}{match.address}</b>
            <span>{match.text.slice(0, 60)}</span>
          </button>
        ))}
      </div>
    </aside>
  );
}
export function WorkbookStatus({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const zoom = Math.round(c.editor.surface.zoom * 100);
  const setZoom = (percent: number): void => {
    c.editor.surface.setZoom(Math.max(25, Math.min(400, percent)) / 100);
    c.notify();
  };
  const number = (value: number | undefined): string =>
      value === undefined
        ? "—"
        : value.toLocaleString("zh-CN", { maximumFractionDigits: 6 }),
    summary = c.state.summary,
    sheet = c.state.sheets.find(
      (sheet) => sheet.sheetId === c.state.activeSheetId,
    );
  return (
    <>
      <span className="wb-status-summary">
        <span>就绪</span>
        <span className="wb-visually-hidden">
          {c.mode === "edit" ? "编辑" : "查看"} · 选区 {c.state.address} ·{" "}
          {number(sheet?.rowCount)} 行 × {number(sheet?.columnCount)} 列
        </span>
      </span>
      <span
        className="wb-book-statistics wb-visually-hidden"
        aria-live="polite"
      >
        {summary.truncated
          ? `统计已截断 · 选区共 ${number(summary.totalCells)} 格（统计上限 1024 格）`
          : `计数 ${number(summary.count)} 数值 ${number(summary.numericCount)} 求和 ${number(summary.sum)} 均值 ${number(summary.average)} 最小 ${number(summary.min)} 最大 ${number(summary.max)}`}
      </span>
      <span className="wb-status-controls">
        <button type="button" aria-label="普通视图" aria-pressed="true">
          <OfficeIcon name="grid" size={14} />
        </button>
        <button
          type="button"
          aria-label="缩小"
          disabled={busy(c) || zoom <= 25}
          onClick={() => setZoom(zoom - 25)}
        >
          −
        </button>
        <input
          type="range"
          aria-label="工作簿缩放"
          min={25}
          max={400}
          value={zoom}
          disabled={busy(c)}
          onChange={(event) => setZoom(Number(event.currentTarget.value))}
        />
        <button type="button" aria-label="放大" disabled={busy(c) || zoom >= 400} onClick={() => setZoom(zoom + 25)}>
          ＋
        </button>
        <span className="wb-zoom-number">{zoom}%</span>
      </span>
    </>
  );
}
export function WorkbookDialogs({
  controller: c,
}: WorkbookPanelProps): ReactElement {
  const format = c.formatDialog;
  return (
    <>
      {format && (
        <WorkbookFormatDialog
          open
          state={format.state}
          shared={c.session.getStyles().workbook}
          fonts={c.config().fonts ?? []}
          missingFonts={[...c.missingFonts, ...(c.config().missingFonts ?? [])]}
          tab={format.tab}
          {...(format.state.sampleValue === undefined
            ? {}
            : { sample: format.state.sampleValue })}
          selectionKey={() => workbookSelectionKey(c.state)}
          restoreFocus={() => c.focusGrid()}
          onClose={() => {
            c.formatDialog = null;
            c.notify();
          }}
          apply={(properties, code) =>
            c.run(async () => {
              if (format.revision !== c.session.previewRevision)
                throw new DocumentError(
                  "RevisionConflict",
                  "单元格格式对话框的来源已变化，请关闭后重新读取。",
                );
              await c.loadFonts(properties);
              await c.session.formatRanges(
                format.ranges,
                properties,
                code === undefined ? {} : { numberFormatCode: code },
              );
            })
          }
        />
      )}
      <WorkbookStyleDialog
        open={!!c.styleDialog}
        session={c.session}
        {...(c.state.format ? { state: c.state.format } : {})}
        {...(c.styleDialog?.name ? { existingName: c.styleDialog.name } : {})}
        fonts={c.config().fonts ?? []}
        missingFonts={[...c.missingFonts, ...(c.config().missingFonts ?? [])]}
        loadFonts={(properties) => c.loadFonts(properties)}
        run={c.run}
        restoreFocus={() => c.focusGrid()}
        onClose={() => {
          c.styleDialog = null;
          c.notify();
        }}
      />
      <WorkbookSheetDialog
        open={c.sheetDialog}
        session={c.session}
        editor={c.editor}
        run={c.run}
        onClose={() => {
          c.sheetDialog = false;
          c.notify();
        }}
      />
      <WorkbookFillSeriesDialog
        open={c.seriesDialog}
        session={c.session}
        editor={c.editor}
        run={c.run}
        format={c.fillFormat}
        onClose={() => {
          c.seriesDialog = false;
          c.notify();
        }}
      />
      {c.dataDialog && <WorkbookDataDialog controller={c} />}
      {c.zoomDialog && <ZoomDialog controller={c} />}
      {c.axisDialog && <AxisDialog controller={c} />}
      {c.renameDialog && <RenameDialog controller={c} />}
    </>
  );
}
function ZoomDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [percent, setPercent] = useState(String(Math.round(c.editor.surface.zoom * 100)));
  return (
    <OfficeDialog open title="缩放" width="320px"
      onClose={() => { c.zoomDialog = false; c.notify(); }}
      onSubmit={() => c.editor.surface.setZoom(Number(percent) / 100)}
    >
      <label>缩放比例（%）
        <input type="number" min={25} max={400} required value={percent}
          onChange={event => setPercent(event.currentTarget.value)} />
      </label>
    </OfficeDialog>
  );
}

function AxisDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const source = c.axisDialog!,
    label = source.axis === "row" ? "行高" : "列宽",
    [value, setValue] = useState(source.value),
    max = source.axis === "row" ? 409 / 0.75 : 1785;
  return (
    <OfficeDialog
      open
      title={"设置" + label}
      selectionKey={() => workbookSelectionKey(c.state)}
      restoreFocus={(_submitted, changed) => {
        if (!changed) c.focusGrid();
      }}
      onClose={() => {
        c.axisDialog = null;
        c.notify();
      }}
      onSubmit={async () => {
        if (
          !value.trim() ||
          !Number.isFinite(Number(value)) ||
          Number(value) < 0 ||
          Number(value) > max
        )
          throw new DocumentError(
            "InvalidOperation",
            "请输入有效的" + label + "。",
          );
        await c.run(async () => {
          if (c.state.activeSheetId !== source.sheetId)
            throw new DocumentError(
              "RevisionConflict",
              "对话框所在工作表已切换。",
            );
          const later = c.editor.selection;
          if (later !== source.selection) c.editor.select(source.selection);
          const submitted = c.editor.selection;
          try {
            await c.editor.setSelectedAxisSize(source.axis, Number(value));
          } finally {
            if (
              !c.disposed &&
              c.editor.selection === submitted &&
              later !== submitted
            )
              c.editor.select(later);
          }
        });
      }}
    >
      <label>
        {label}（像素）
        <input
          type="number"
          min={0}
          max={max}
          step="any"
          aria-label={label}
          value={value}
          onChange={(event) => setValue(event.currentTarget.value)}
        />
      </label>
    </OfficeDialog>
  );
}
function RenameDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const source = c.renameDialog!,
    [name, setName] = useState(source.name);
  return (
    <OfficeDialog
      open
      title="重命名工作表"
      onClose={() => {
        c.renameDialog = null;
        c.notify();
      }}
      selectionKey={() => workbookSelectionKey(c.state)}
      restoreFocus={(_submitted, changed) => {
        if (!changed) c.focusGrid();
      }}
      onSubmit={async () => {
        if (!name.trim())
          throw new DocumentError("InvalidOperation", "请输入工作表名称。");
        await c.run(() => c.editor.renameSheet(name, source.sheetId));
      }}
    >
      <label>
        工作表名称
        <input
          aria-label="工作表名称"
          value={name}
          maxLength={31}
          onChange={(event) => setName(event.currentTarget.value)}
        />
      </label>
    </OfficeDialog>
  );
}
