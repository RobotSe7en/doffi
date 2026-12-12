import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { WorkbookDefinedName, WorkbookRange } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";
import type { WorkbookController } from "./workbook-controller.js";
import { rangeText } from "./workbook-ranges.js";

const functions = [
  ["SUM", "求和", "数值或引用区域"], ["AVERAGE", "平均值", "数值或引用区域"],
  ["COUNT", "数字个数", "数值或引用区域"], ["COUNTA", "非空单元格个数", "引用区域"],
  ["MAX", "最大值", "数值或引用区域"], ["MIN", "最小值", "数值或引用区域"],
  ["ROUND", "四舍五入", "数值, 小数位数"], ["IF", "条件判断", "条件, 为真时的值, 为假时的值"],
  ["SUMIF", "条件求和", "条件区域, 条件, 求和区域"], ["COUNTIF", "条件计数", "区域, 条件"],
  ["SUBTOTAL", "分类汇总", "函数编号, 引用区域"], ["VLOOKUP", "纵向查找", "查找值, 区域, 列序号, 匹配方式"],
] as const;

function absolute(area: WorkbookRange): string {
  return rangeText(area).replace(/([A-Z]+)(\d+)/g, (_full, col: string, row: string) => "$" + col + "$" + row);
}

export function WorkbookFormulaDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [sheet] = useState(() => c.state.sheets.find(item => item.sheetId === c.state.activeSheetId)!);
  const [revision] = useState(c.session.previewRevision);
  const [range] = useState(() => c.editor.selectionRanges()[0]!);
  const [mode] = useState(c.formulaDialog);
  const [names] = useState(() => (c.session.getStyles().workbook.definedNames ?? []) as unknown as WorkbookDefinedName[]);
  const [nameId, setId] = useState(mode === "names" ? names[0]?.nameId ?? "" : "");
  const source = names.find(item => item.nameId === nameId);
  const reference = "='" + sheet.name.replace(/'/g, "''") + "'!" + absolute(range);
  const [name, setName] = useState(source?.name ?? "");
  const [definition, setDefinition] = useState(source?.expression ?? reference);
  const [scope, setScope] = useState(source?.sheetId ?? "");
  const [description, setDescription] = useState(source?.description ?? "");
  const [remove, setRemove] = useState(false);
  const [fn, setFn] = useState<string>("SUM");
  const [parameters, setParameters] = useState(range.from.row > 0 ?
    rangeText({ from: { row: 0, column: range.from.column }, to: { row: range.from.row - 1, column: range.from.column } }) : "");
  const close = () => { c.formulaDialog = undefined; c.notify(); };
  const choose = (value: string) => {
    const item = names.find(entry => entry.nameId === value);
    setId(value); setName(item?.name ?? ""); setScope(item?.sheetId ?? "");
    setDefinition(item?.expression ?? reference); setDescription(item?.description ?? ""); setRemove(false);
  };
  const submit = () => c.run(async () => {
    if (c.session.previewRevision !== revision || c.state.activeSheetId !== sheet.sheetId)
      throw new DocumentError("RevisionConflict", "工作表已更改，请重新打开对话框。");
    if (mode === "insert") await c.editor.commitFormulaInput("=" + fn + "(" + parameters + ")");
    else if (mode === "use") {
      if (!source) throw new DocumentError("InvalidOperation", "请选择要引用的名称。");
      const local = source.sheetId ? c.state.sheets.find(item => item.sheetId === source.sheetId) : undefined;
      const shadowed = !local && names.some(item => item.sheetId === sheet.sheetId && item.name.toUpperCase() === source.name.toUpperCase());
      await c.editor.commitFormulaInput("=" + (local ? "'" + local.name.replace(/'/g, "''") + "'!" : shadowed ? "[0]!" : "") + source.name);
    } else if (remove && source) await c.session.editDefinedName({ kind: "delete", nameId });
    else await c.session.editDefinedName({ kind: "define", definition: {
      ...(source ? { nameId, hidden: !!source.hidden } : {}), name, expression: definition, origin: source?.origin ?? range.from,
      ...(scope ? { sheetId: scope } : {}), ...(description ? { description } : {}),
    } });
  });
  return (
    <OfficeDialog open title={mode === "insert" ? "插入函数" : mode === "use" ? "在公式中使用" : "名称管理器"}
      width="480px" onClose={close} restoreFocus={() => c.focusGrid()} onSubmit={submit} submitLabel={remove ? "删除名称" : "确定"}>
      <div style={{ display: "grid", gap: 12 }}>
        {mode === "insert" ? <>
          <label>函数 <select aria-label="函数" value={fn} onChange={event => setFn(event.currentTarget.value)}>
            {functions.map(([id, label]) => <option value={id} key={id}>{id}　{label}</option>)}
          </select></label>
          <label>参数 <input aria-label="函数参数" value={parameters} onChange={event => setParameters(event.currentTarget.value)}
            placeholder={functions.find(item => item[0] === fn)?.[2]} /></label>
          <output>{"=" + fn + "(" + parameters + ")"}</output>
        </> : <>
          <label>已定义名称 <select aria-label="已定义名称" value={nameId} onChange={event => choose(event.currentTarget.value)}>
            <option value="">{mode === "use" ? "请选择名称" : "新建名称"}</option>
            {names.map(item => <option key={item.nameId} value={item.nameId}>{item.name}　{c.state.sheets.find(owner => owner.sheetId === item.sheetId)?.name ?? "工作簿"}</option>)}
          </select></label>
          {mode !== "use" && <>
            <label>名称 <input aria-label="名称" value={name} disabled={remove} onChange={event => setName(event.currentTarget.value)} /></label>
            <label>作用域 <select aria-label="作用域" value={scope} disabled={remove} onChange={event => setScope(event.currentTarget.value)}>
              <option value="">工作簿</option>
              {c.state.sheets.map(item => <option key={item.sheetId} value={item.sheetId}>{item.name}</option>)}
            </select></label>
            <label>备注 <input aria-label="备注" value={description} disabled={remove} onChange={event => setDescription(event.currentTarget.value)} /></label>
            {source && <label><input type="checkbox" checked={remove} onChange={event => setRemove(event.currentTarget.checked)} />删除这个名称</label>}
          </>}
          <label>引用位置 <input style={{ width: "100%" }} aria-label="引用位置" value={definition} readOnly={mode === "use"} disabled={remove}
            onChange={event => setDefinition(event.currentTarget.value)} /></label>
        </>}
      </div>
    </OfficeDialog>
  );
}

/** A multi-cell selection writes its aggregate adjacent to the data. At an
 * empty cell prefer the contiguous column above, falling back to the left. */
export async function autoSum(c: WorkbookController): Promise<void> {
  const selection = c.editor.selectionRanges()[0]!;
  const { sheetId, from, to } = selection;
  let area: WorkbookRange = selection;
  let target = { ...to };
  if (from.row !== to.row) target = { row: to.row + 1, column: from.column };
  else if (from.column !== to.column) target.column++;
  else {
    const numeric = async (row: number, column: number) => row >= 0 && column >= 0 && typeof (await c.session.getCell(sheetId, row, column)).value === "number";
    const above = await numeric(from.row - 1, from.column);
    if (!above && !await numeric(from.row, from.column - 1)) throw new DocumentError("InvalidOperation", "请选择要汇总的连续数字区域。");
    const last = { row: from.row - Number(above), column: from.column - Number(!above) };
    let first = last;
    if (await numeric(last.row - Number(above), last.column - Number(!above)))
      first = await c.session.findCellEdge(sheetId, last.row, last.column, above ? -1 : 0, above ? 0 : -1);
    area = { from: first, to: last };
  }
  const old = await c.session.getCell(sheetId, target.row, target.column);
  if (old.value !== null || old.formula) throw new DocumentError("InvalidOperation", "求和结果需要一个空白目标单元格。");
  await c.session.setCell(sheetId, target.row, target.column, { ...old, value: null, formula: "=SUM(" + rangeText(area) + ")" });
  c.editor.select({ from: target, to: target });
  await c.editor.surface.scrollToCell(target.row, target.column);
}
