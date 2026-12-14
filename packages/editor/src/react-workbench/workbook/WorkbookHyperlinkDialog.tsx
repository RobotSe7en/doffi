import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError, workbookLinkAt } from "@doffi/core";
import type { WorkbookLink, WorkbookMetadata } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";
import { rangeText } from "./workbook-ranges.js";

function fields(link: WorkbookLink | undefined) {
  return { url: link?.url ?? "", location: link?.location ?? "", tooltip: link?.tooltip ?? "",
    display: link && "display" in link ? link.display ?? "" : "" };
}
export function WorkbookHyperlinkDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [selection] = useState(() => c.editor.selectionRanges()[0]!);
  const [shared] = useState(() => c.session.getStyles().workbook);
  const [nodeId, setNodeId] = useState(c.linkDialog?.nodeId ?? "");
  const sheetId = selection.sheetId, read = (id: string) => workbookLinkAt(shared, sheetId, id ? { nodeId: id } : selection.from);
  const [source, setSource] = useState(() => read(nodeId));
  const [input, setInput] = useState(() => fields(source));
  const [remove, setRemove] = useState(false);
  const [follow, setFollow] = useState(c.mode !== "edit");
  const close = () => { c.linkDialog = undefined; c.notify(); };
  const objects = (shared.nativeMetadata as unknown as Partial<WorkbookMetadata>)?.objects?.filter(item => item.sheetId === sheetId) ?? [];
  const choose = (id: string) => {
    const next = read(id);
    setNodeId(id); setSource(next); setInput(fields(next)); setRemove(false); setFollow(c.mode !== "edit");
  };
  const submit = () => c.run(async () => {
    if (sheetId !== c.state.activeSheetId || rangeText(c.editor.selectionRanges()[0]!) !== rangeText(selection))
      throw new DocumentError("RevisionConflict", "选区已更改，请重新打开对话框。");
    if (follow) return c.editor.followHyperlink(nodeId || undefined);
    if (c.mode !== "edit") throw new DocumentError("InvalidOperation", "当前为只读模式。");
    const url = input.url.trim(), location = input.location.trim().replace(/^#/, "");
    if (!remove && !url && !location) throw new DocumentError("InvalidOperation", "请输入网页地址或工作簿中的目标位置。");
    const link = { ...(url ? { url } : {}), ...(location ? { location } : {}), ...(input.tooltip ? { tooltip: input.tooltip } : {}) };
    if (nodeId) {
      if (!remove && location && url) throw new DocumentError("InvalidOperation", "绘图链接只能使用一种目标。");
      const previous = source && "nodeId" in source ? { url: source.url, tooltip: source.tooltip, location: source.location } : null;
      await c.session.editHyperlink(sheetId, { kind: "object", nodeId, previous, ...(remove ? {} : { link }) });
    } else {
      const { range, ...previous } = source && "range" in source ? source : { range: { from: selection.from, to: selection.to } };
      await c.session.editHyperlink(sheetId, { kind: "cell", range, previous: source ? previous : null,
        ...(remove ? {} : { link: { ...link, ...(input.display ? { display: input.display } : {}) } }) });
    }
  });
  const disabled = remove || follow || c.mode !== "edit";
  return <OfficeDialog open title="超链接" width="450px" onClose={close} restoreFocus={() => c.focusGrid()}
    onSubmit={submit} submitLabel={follow ? "打开链接" : remove ? "删除链接" : "保存链接"}>
    <div style={{ display: "grid", gap: 10 }}>
      <label>链接对象 <select value={nodeId} onChange={e => choose(e.currentTarget.value)}>
        <option value="">单元格 {rangeText(selection)}</option>
        {objects.map(item => <option key={item.nodeId} value={item.nodeId}>{item.name ?? item.nodeId}</option>)}
      </select></label>
      {(["url", "location", "tooltip", "display"] as const).map(key => nodeId && key === "display" ? null :
        <label key={key}>{({ url: "网页或邮件地址", location: "目标位置", tooltip: "屏幕提示", display: "显示文本" })[key]}
          <input style={{ width: "100%" }} value={input[key]} disabled={disabled}
            placeholder={key === "url" ? "https://…" : key === "location" ? "Sheet1!A1 或区域名称" : ""}
            onChange={e => setInput({ ...input, [key]: e.currentTarget.value })} />
        </label>)}
      {source && c.mode === "edit" && <label><input type="checkbox" checked={remove} disabled={follow}
        onChange={e => setRemove(e.currentTarget.checked)} /> 删除现有链接</label>}
      {source && c.mode === "edit" && <label><input type="checkbox" checked={follow} disabled={remove || !c.config().onOpenHyperlink}
        onChange={e => setFollow(e.currentTarget.checked)} /> 经宿主授权打开现有链接</label>}
      {!c.config().onOpenHyperlink && <small>宿主尚未启用链接跳转。</small>}
    </div>
  </OfficeDialog>;
}
