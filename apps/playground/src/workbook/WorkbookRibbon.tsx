import { useEffect, useState } from "react";
import type { WorkbookV3Editor, WorkbookV3EditorState } from "@doffi/editor";
import type { KernelValue } from "@doffi/core";

export type WorkbookWorkbenchAction = (action: () => Promise<unknown>, options?: { readonly commitInput?: boolean }) => void;
interface Props {
  readonly editor: WorkbookV3Editor | undefined; readonly state: WorkbookV3EditorState | undefined; readonly busy: boolean;
  readonly styles: readonly KernelValue[]; readonly styleLabels?: readonly string[]; readonly activeStyle: number;
  readonly run: WorkbookWorkbenchAction; readonly onFind: () => void; readonly onCopy: (cut: boolean) => void; readonly onPaste: () => void; readonly hasClipboard: boolean;
}
export function WorkbookRibbon({ editor, state, busy, styles, styleLabels, activeStyle, run, onFind, onCopy, onPaste, hasClipboard }: Props) {
  const [style, setStyle] = useState<number | undefined>(undefined), [rowHeight, setRowHeight] = useState("20"), [columnWidth, setColumnWidth] = useState("72"), [filter, setFilter] = useState("");
  useEffect(() => setStyle(undefined), [activeStyle, state?.address, state?.activeSheetId]);
  const disabled = busy || state?.mode !== "edit" || !editor;
  return <div className="workbook-wb-ribbon" role="toolbar" aria-label="工作簿功能区">
    <div className="workbook-wb-group"><div className="workbook-wb-controls">
      <button disabled={disabled || !state?.canUndo} onClick={() => run(() => editor!.undo())}>撤销</button><button disabled={disabled || !state?.canRedo} onClick={() => run(() => editor!.redo())}>重做</button>
      <button disabled={busy || !editor} onClick={() => onCopy(false)}>复制</button><button disabled={disabled} onClick={() => onCopy(true)}>剪切</button><button title="粘贴本工作簿中复制的单元格；外部内容可使用 Ctrl/Cmd+V" disabled={disabled || !hasClipboard} onClick={onPaste}>粘贴</button>
    </div><span className="workbook-wb-caption">剪贴板与历史</span></div>
    <div className="workbook-wb-group"><div className="workbook-wb-controls">
      <label className="workbook-wb-label">样式<select aria-label="工作簿样式" value={style ?? activeStyle} disabled={disabled} onChange={event => setStyle(Number(event.currentTarget.value))}>{styles.map((_, id) => <option key={id} value={id}>{styleLabels?.[id] ?? (id === 0 ? "默认样式" : "样式 " + id)}</option>)}</select></label>
      <button disabled={disabled || !styles.length} onClick={() => run(() => editor!.applyStyleToSelection(style ?? activeStyle))}>应用样式</button>
      <button disabled={disabled} onClick={() => run(() => editor!.mergeSelection())}>合并单元格</button><button disabled={disabled} onClick={() => run(() => editor!.unmergeSelection())}>取消合并</button>
    </div><span className="workbook-wb-caption">单元格</span></div>
    <div className="workbook-wb-group"><div className="workbook-wb-controls">
      <button disabled={disabled} onClick={() => run(() => editor!.insertRows())}>插入行</button><button disabled={disabled} onClick={() => run(() => editor!.deleteRows())}>删除行</button><button disabled={disabled} onClick={() => run(() => editor!.insertColumns())}>插入列</button><button disabled={disabled} onClick={() => run(() => editor!.deleteColumns())}>删除列</button>
      <label className="workbook-wb-label">行高<input aria-label="行高" type="number" min="0" max={409 / .75} step="1" value={rowHeight} disabled={disabled} onChange={event => setRowHeight(event.currentTarget.value)} /></label><button disabled={disabled} onClick={() => run(async () => { if (!rowHeight.trim()) throw new Error("请输入行高。"); await editor!.setSelectedAxisSize("row", Number(rowHeight)); })}>设置行高</button>
      <label className="workbook-wb-label">列宽<input aria-label="列宽" type="number" min="0" max="1785" step="1" value={columnWidth} disabled={disabled} onChange={event => setColumnWidth(event.currentTarget.value)} /></label><button disabled={disabled} onClick={() => run(async () => { if (!columnWidth.trim()) throw new Error("请输入列宽。"); await editor!.setSelectedAxisSize("column", Number(columnWidth)); })}>设置列宽</button>
    </div><span className="workbook-wb-caption">行与列 · 像素</span></div>
    <div className="workbook-wb-group"><div className="workbook-wb-controls">
      <button disabled={disabled} onClick={() => run(() => editor!.sortSelection(false))}>升序排序</button><button disabled={disabled} onClick={() => run(() => editor!.sortSelection(true))}>降序排序</button>
      <input className="workbook-wb-filter" aria-label="筛选值" placeholder="留空使用活动格" value={filter} disabled={disabled} onChange={event => setFilter(event.currentTarget.value)} /><button disabled={disabled} onClick={() => run(() => editor!.filterByActiveColumn(filter === "" ? undefined : filter))}>按活动列筛选</button><button disabled={disabled} onClick={() => run(() => editor!.clearActiveFilter())}>清除筛选</button>
      <button disabled={disabled} onClick={() => run(() => editor!.setFreezeAtActiveCell())}>冻结窗格</button><button disabled={disabled} onClick={() => run(() => editor!.clearFreeze())}>取消冻结</button><button disabled={busy || !editor} onClick={onFind}>查找</button>
    </div><span className="workbook-wb-caption">数据与视图</span></div>
  </div>;
}
