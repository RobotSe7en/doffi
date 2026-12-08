import type { WorkbookV3EditorState } from "@doffi/editor";
const number = (value: number | undefined): string => value === undefined ? "—" : value.toLocaleString("zh-CN", { maximumFractionDigits: 6 });
export function WorkbookStatusBar({ state }: { readonly state: WorkbookV3EditorState | undefined }) {
  const summary = state?.summary, sheet = state?.sheets.find(item => item.sheetId === state.activeSheetId);
  return <footer className="workbook-wb-status" aria-label="工作簿状态栏">
    <span className="workbook-wb-mode"><i />{state?.mode === "edit" ? "编辑" : "查看"}</span><span>选区 {state?.address ?? "A1"}</span>
    <div className="workbook-wb-statistics" aria-live="polite">{summary?.truncated ? <span>统计已截断 · 选区共 {number(summary.totalCells)} 格（统计上限 1024 格）</span> : <><span>计数 {number(summary?.count)}</span><span>数值 {number(summary?.numericCount)}</span><span>求和 {number(summary?.sum)}</span><span>均值 {number(summary?.average)}</span><span>最小 {number(summary?.min)}</span><span>最大 {number(summary?.max)}</span></>}</div>
    <span className="workbook-wb-grid-size" aria-label="工作表尺寸">{number(sheet?.rowCount)} 行 × {number(sheet?.columnCount)} 列</span>
  </footer>;
}
