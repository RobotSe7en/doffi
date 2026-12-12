import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError, workbookV3SheetMetadata } from "@doffi/core";
import type { WorkbookTableEdit, WorkbookTableColumn } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";
import { parseRange, rangeText } from "./workbook-ranges.js";

const functions: readonly [WorkbookTableColumn["totalFunction"], string][] = [
  ["none", "无"], ["sum", "求和"], ["average", "平均值"], ["count", "计数"], ["countNums", "计数数值"],
  ["min", "最小值"], ["max", "最大值"], ["stdDev", "标准偏差"], ["var", "方差"], ["custom", "自定义公式"],
];
const styles = ([["Light", "浅色", 21], ["Medium", "中等", 28], ["Dark", "深色", 11]] as const).flatMap(([key, name, count]) =>
  Array.from({ length: count }, (_, i) => ({ value: "TableStyle" + key + (i + 1), label: name + " " + (i + 1) })));
type Column = NonNullable<Extract<WorkbookTableEdit, { kind: "create" }>["columns"]>[number];

export function WorkbookTableDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [snapshot] = useState(() => {
    const selected = c.editor.selectionRanges()[0]!;
    const sheet = c.state.sheets.find(item => item.sheetId === selected.sheetId)!;
    const table = workbookV3SheetMetadata(sheet).tables?.find(t => selected.from.row >= t.range.from.row && selected.from.row <= t.range.to.row &&
      selected.from.column >= t.range.from.column && selected.from.column <= t.range.to.column);
    return { sheet, table, selected };
  });
  const { sheet, table, selected } = snapshot;
  const [name, setName] = useState(table?.name ?? "");
  const [address, setAddress] = useState(rangeText(table?.range ?? selected));
  const [style, setStyle] = useState(table?.style?.kind === "builtin" ? table.style.name : table?.style ? "" : "TableStyleMedium2");
  const [options, setOptions] = useState({
    header: table?.header ?? true, filter: table ? !!table.autoFilter : true, totals: table?.totals ?? false,
    showFirstColumn: !!table?.showFirstColumn, showLastColumn: !!table?.showLastColumn,
    rowStripes: table?.rowStripes ?? true, columnStripes: !!table?.columnStripes,
  });
  const [convert, setConvert] = useState(false);
  const [index, setIndex] = useState(0);
  const [columns, setColumns] = useState<ReadonlyMap<number, Column>>(new Map());
  const prior = table?.columns[index], column = columns.get(index);
  const func = column?.totalFunction ?? prior?.totalFunction ?? "none";
  const update = (input: Omit<Column, "index">) => setColumns(new Map(columns).set(index, { index, ...column, ...input }));
  const close = () => { c.tableDialog = false; c.notify(); };
  const submit = () => c.run(async () => {
    if (c.state.activeSheetId !== sheet.sheetId) throw new DocumentError("RevisionConflict", "工作表已切换。");
    const version = table ? sheet.tableVersions?.[table.tableId] ?? null : null;
    if (table && convert) {
      await c.session.editTable(sheet.sheetId, { kind: "convert", tableId: table.tableId, version });
      return;
    }
    const range = parseRange(address);
    if (options.totals !== !!table?.totals) range.to.row += options.totals ? 1 : -1;
    const config = { ...options, range, ...(name.trim() ? { name: name.trim() } : {}), columns: [...columns.values()],
      ...(style ? { style: { kind: "builtin" as const, name: style } } : {}) };
    await c.session.editTable(sheet.sheetId, table ? { kind: "update", tableId: table.tableId, version, ...config } : { kind: "create", ...config });
  });
  let width = 0;
  try { const area = parseRange(address); width = area.to.column - area.from.column + 1; } catch { /* Validate when submitting. */ }
  return <OfficeDialog open title={table ? "管理智能表" : "创建智能表"} width="530px" onClose={close}
    restoreFocus={() => c.focusGrid()} onSubmit={submit} submitLabel={convert ? "转换为区域" : "确定"}>
    <div style={{ display: "grid", gap: 11 }}>
      {table && <label><input type="checkbox" checked={convert} onChange={event => setConvert(event.currentTarget.checked)} /> 转换为普通区域并保留数据</label>}
      <fieldset disabled={convert} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
        <label>表名称 <input style={{ width: "100%" }} value={name} placeholder="自动命名" onChange={e => setName(e.currentTarget.value)} /></label>
        <label>表格区域 <input value={address} style={{ width: "100%" }} onChange={e => setAddress(e.currentTarget.value)} /></label>
        <label style={{ gridColumn: "1/-1" }}>表格样式 <select value={style} onChange={e => setStyle(e.currentTarget.value)}>
          {table?.style?.kind === "custom" && <option value="">保留原自定义样式</option>}
          {styles.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
        </select></label>
        {([["header", "标题行"], ["filter", "筛选按钮"], ["totals", "汇总行"], ["showFirstColumn", "第一列"],
          ["showLastColumn", "最后一列"], ["rowStripes", "镶边行"], ["columnStripes", "镶边列"]] as const).map(([key, title]) =>
          <label key={key}><input type="checkbox" checked={options[key]} disabled={key === "filter" && !options.header}
            onChange={e => setOptions({ ...options, [key]: e.currentTarget.checked })} /> {title}</label>)}
      </fieldset>
      <fieldset disabled={convert || width < 1} style={{ display: "grid", gap: 8 }}>
        <legend>列设置</legend>
        <label>列序号 <input aria-label="列序号" type="number" min={1} max={width} value={index + 1}
          onChange={e => setIndex(Math.max(0, Math.min(width - 1, Number(e.currentTarget.value) - 1)))} /> / {Math.max(width, 0)}</label>
        <label>列标题 <input value={column?.name ?? prior?.name ?? ""} placeholder="使用首行文本"
          onChange={e => update({ name: e.currentTarget.value })} /></label>
        <label>计算列公式 <input value={column?.calculatedFormula === undefined ? prior?.calculatedFormula ?? "" : column.calculatedFormula ?? ""}
          placeholder="=[@数量]*[@单价]" onChange={e => update({ calculatedFormula: e.currentTarget.value || null })} /></label>
        {options.totals && <>
          <label>汇总方式 <select value={func} onChange={e => update({ totalFunction: e.currentTarget.value as typeof func })}>
            {functions.map(([value, label]) => <option key={value} value={value}>{label}</option>)}
          </select></label>
          {func === "custom" && <label>汇总公式 <input value={column?.totalFormula ?? prior?.totalFormula ?? ""} onChange={e => update({ totalFormula: e.currentTarget.value })} /></label>}
          {func === "none" && <label>汇总标签 <input value={column?.totalLabel ?? prior?.totalLabel ?? ""} onChange={e => update({ totalLabel: e.currentTarget.value })} /></label>}
        </>}
      </fieldset>
    </div>
  </OfficeDialog>;
}
