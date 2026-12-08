import { useEffect, useState } from "react";
import type { WorkbookV3Editor, WorkbookV3EditorState } from "@doffi/editor";
import type { WorkbookWorkbenchAction } from "./WorkbookRibbon.js";
interface Props { readonly editor: WorkbookV3Editor | undefined; readonly state: WorkbookV3EditorState | undefined; readonly busy: boolean; readonly run: WorkbookWorkbenchAction }
export function SheetTabsBar({ editor, state, busy, run }: Props) {
  const active = state?.sheets.find(sheet => sheet.sheetId === state.activeSheetId), [name, setName] = useState("");
  useEffect(() => setName(active?.name ?? ""), [active?.sheetId, active?.name]);
  const disabled = busy || !editor || state?.mode !== "edit";
  return <div className="workbook-wb-sheets">
    <div className="workbook-wb-tabs" role="tablist" aria-label="工作表">{state?.sheets.map(sheet => <button role="tab" aria-selected={sheet.sheetId === state.activeSheetId} key={sheet.sheetId} disabled={busy} onClick={() => run(() => editor!.setSheet(sheet.sheetId))}>{sheet.name}</button>)}</div>
    <button disabled={disabled} onClick={() => run(() => editor!.addSheet())}>新增工作表</button>
    <input aria-label="工作表名称" value={name} disabled={disabled} onChange={event => setName(event.currentTarget.value)} onKeyDown={event => { if (event.key === "Enter") { event.preventDefault(); run(() => editor!.renameSheet(name)); } }} />
    <button disabled={disabled || name === active?.name || !name.trim()} onClick={() => run(() => editor!.renameSheet(name))}>重命名工作表</button><button disabled={disabled || (state?.sheets.length ?? 0) <= 1} onClick={() => run(() => editor!.deleteSheet())}>删除工作表</button>
  </div>;
}
