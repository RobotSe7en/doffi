import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { WorkbookClearOptions, WorkbookPasteOptions } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";

const clearOptions = [
  ["contents", "内容与公式"], ["formats", "单元格格式"], ["comments", "批注与备注"],
  ["conditional", "条件格式规则"], ["validations", "数据验证"], ["tables", "完整选中的智能表"], ["hyperlinks", "超链接"],
] as const;
const modes = [
  ["all", "全部"], ["values", "值"], ["formulas", "公式与常量"], ["formats", "格式"],
  ["comments", "批注与备注"], ["rules", "条件格式规则"], ["validations", "数据验证"],
] as const;
export function WorkbookTransferDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [clear] = useState(c.transferDialog === "clear");
  const [target] = useState(() => ({ sheetId: c.state.activeSheetId, address: c.state.address }));
  const [parts, setParts] = useState<WorkbookClearOptions>({ contents: true });
  const [paste, setPaste] = useState<WorkbookPasteOptions>({ mode: "all", names: false, tables: true, comments: true, drawings: true });
  const close = () => { c.transferDialog = undefined; c.notify(); };
  const submit = () => c.run(async () => {
    if (target.sheetId !== c.state.activeSheetId || target.address !== c.state.address)
      throw new DocumentError("RevisionConflict", "选区已更改，请重新打开对话框。");
    if (clear) {
      if (!Object.values(parts).some(Boolean)) throw new DocumentError("InvalidOperation", "请至少选择一个清除项目。");
      await c.editor.clearSelection(parts);
    } else await c.paste(paste);
  });
  return <OfficeDialog open title={clear ? "清除选项" : "选择性粘贴"} width="390px" onClose={close}
    restoreFocus={() => c.focusGrid()} onSubmit={submit} submitLabel={clear ? "清除" : "粘贴"}>
    <div style={{ display: "grid", gap: 12 }}>
      <strong>{target.address}</strong>
      {clear ? clearOptions.map(([key, label]) =>
        <label key={key}><input type="checkbox" checked={!!parts[key]} onChange={e => setParts({ ...parts, [key]: e.currentTarget.checked })} /> {label}</label>) :
        <>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
            {modes.map(([mode, label]) => <label key={mode}><input type="radio" name="paste-mode" checked={paste.mode === mode}
              onChange={() => setPaste({ ...paste, mode })} /> {label}</label>)}
          </div>
          {paste.mode === "all" && <fieldset style={{ display: "grid", gap: 7 }}>
            <legend>同一工作簿内同时复制</legend>
            {([["names", "区域名称"], ["tables", "完整选中的智能表"], ["drawings", "锚定在选区内的绘图"], ["comments", "批注与备注"]] as const).map(([key, label]) =>
              <label key={key}><input type="checkbox" checked={!!paste[key]} onChange={e => setPaste({ ...paste, [key]: e.currentTarget.checked })} /> {label}</label>)}
          </fieldset>}
          <label><input type="checkbox" checked={!!paste.skipBlanks} onChange={e => setPaste({ ...paste, skipBlanks: e.currentTarget.checked })} /> 跳过空单元格</label>
        </>}
    </div>
  </OfficeDialog>;
}
