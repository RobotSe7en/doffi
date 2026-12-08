import type { WordV3EditorState } from "@doffi/editor";

export function WordStatusBar({ state, zoom, disabled, onZoom }: {
  readonly state: WordV3EditorState | undefined;
  readonly zoom: number;
  readonly disabled: boolean;
  readonly onZoom: (factor: number) => void;
}) {
  const percent = Math.round(zoom * 100), options = [...new Set([50, 75, 100, 125, 150, 200, percent])].sort((a, b) => a - b);
  return <footer className="word-wb-status" aria-label="Word 状态栏">
    <span>{state ? `第 ${state.pageIndex + 1} / ${state.pageCount} 页` : "正在分页…"}</span>
    <span>{state?.mode === "edit" ? "编辑" : "查看"}</span>
    {state?.inTable && <span>表格 · 第 {state.inTable.row + 1} 行，第 {state.inTable.col + 1} 列</span>}
    <span className="word-wb-status-counts">修订 {state?.counts.revisions ?? 0}<span aria-hidden="true"> · </span>批注 {state?.counts.annotations ?? 0}</span>
    <label>缩放 <select aria-label="Word 缩放" value={percent} disabled={disabled} onChange={event => onZoom(Number(event.currentTarget.value) / 100)}>{options.map(value => <option key={value} value={value}>{value}%</option>)}</select></label>
  </footer>;
}
