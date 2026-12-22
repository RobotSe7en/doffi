import { useId, useState } from "react";
import type { ReactElement } from "react";
import { DocumentError, workbookV3SheetMetadata } from "@doffi/core";
import type { WorkbookAutoFilter, WorkbookFilterCriterion, WorkbookRange, WorkbookTable } from "@doffi/core";
import { WorkbookV3CellAddress } from "../../editors/workbook/state.js";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";
import { parseRange, rangeText } from "./workbook-ranges.js";

type Comparison = Extract<WorkbookFilterCriterion, { kind: "custom" }>["tests"][number]["operator"];
type Operator = Comparison | "contains" | "values" | "top" | "bottom" | "aboveAverage" | "belowAverage" | "clear";
const operators: Record<Operator, string> = {
  values: "显示值", equal: "等于", notEqual: "不等于", contains: "包含",
  lessThan: "小于", lessThanOrEqual: "小于等于", greaterThan: "大于", greaterThanOrEqual: "大于等于",
  top: "前 N 项", bottom: "后 N 项", aboveAverage: "高于平均值", belowAverage: "低于平均值", clear: "清除此列筛选",
};
function rule(operator: Operator, input: string, blank: boolean): WorkbookFilterCriterion | undefined {
  switch (operator) {
    case "clear": return undefined;
    case "values": return { kind: "values", values: input.split(/\r?\n/).filter(Boolean), dates: [], blank };
    case "top":
    case "bottom": return { kind: "top", top: operator === "top", percent: false, count: Number(input) };
    case "aboveAverage":
    case "belowAverage": return { kind: "dynamic", type: operator };
    case "contains": return { kind: "custom", and: false, tests: [{ operator: "equal", value: "*" + input.replace(/[~?*]/g, c => "~" + c) + "*" }] };
    default: return { kind: "custom", and: false, tests: [{ operator, value: input }] };
  }
}
function columnName(column: number): string { return WorkbookV3CellAddress(0, column).slice(0, -1); }
function defaultRange(table: WorkbookTable): WorkbookRange {
  return { from: table.range.from, to: { ...table.range.to, row: table.range.to.row - Number(table.totals) } };
}
export function WorkbookDataDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const columnsId = useId();
  const [snapshot] = useState(() => {
    const selected = c.editor.selectionRanges()[0]!, sheet = c.state.sheets.find(item => item.sheetId === selected.sheetId)!;
    const metadata = workbookV3SheetMetadata(sheet);
    const cell = c.state.selection.to;
    const tables = metadata.tables ?? [];
    const current = tables.find(t => cell.row >= t.range.from.row && cell.row <= t.range.to.row &&
      cell.column >= t.range.from.column && cell.column <= t.range.to.column);
    const range = selected.from.row !== selected.to.row ? selected :
      (c.dataDialog === "filter" && c.worksheetFilter?.range) || { from: { row: 0, column: 0 }, to: { row: sheet.rowCount - 1, column: sheet.columnCount - 1 } };
    return { range, sheet, current, tables, column: cell.column, sort: c.dataDialog === "sort", revision: c.session.previewRevision };
  });
  const [tableId, setTable] = useState(snapshot.current?.tableId ?? "");
  const [scope, setScope] = useState(rangeText(snapshot.range));
  const [header, setHeader] = useState(false);
  const [keys, setKeys] = useState([{ column: columnName(snapshot.column), descending: false }]);
  const [operator, setOperator] = useState<Operator>("values");
  const [input, setInput] = useState(String(c.cell?.value ?? ""));
  const [blank, setBlank] = useState(false);
  const table = snapshot.tables.find(t => t.tableId === tableId);
  const existing = table ? table.autoFilter : c.worksheetFilter;
  const onClose = () => { c.dataDialog = undefined; c.notify(); };
  const submit = () => c.run(async () => {
    if (snapshot.revision !== c.session.previewRevision) throw new DocumentError("RevisionConflict", "数据区域已更改，请重新选择。");
    const area = table ? defaultRange(table) : parseRange(scope);
    const { sheetId } = snapshot.sheet;
    const columns = keys.map(key => {
      const column = parseRange(key.column.trim() + "1").from.column;
      if (column < area.from.column || column > area.to.column)
        throw new DocumentError("InvalidOperation", "所选列在数据区域之外。");
      return { column, descending: key.descending };
    });
    if (new Set(columns.map(key => key.column)).size !== columns.length)
      throw new DocumentError("InvalidOperation", "每一列只能作为一次排序条件。");
    if (snapshot.sort) {
      const from = { ...area.from, row: area.from.row + Number(table?.header ?? header) };
      if (area.to.row <= from.row) throw new DocumentError("InvalidOperation", "至少需要两行数据。");
      await c.session.sortRange({ sheetId, from, to: area.to }, columns);
    } else {
      const column = columns[0]!.column;
      const criterion = rule(operator, input, blank);
      const filter: WorkbookAutoFilter = { range: area, columns: [...(existing?.columns ?? [])].filter(item =>
        item.column >= area.from.column && item.column <= area.to.column && item.column !== column) };
      if (criterion) filter.columns.push({ column, criterion, hiddenButton: false, showButton: true });
      filter.columns.sort((a, b) => a.column - b.column);
      await c.session.applyFilter(sheetId, filter, tableId || undefined);
    }
    c.editor.surface.invalidate();
    await c.editor.surface.settled();
  });
  return (
    <OfficeDialog open title={snapshot.sort ? "自定义排序" : "条件筛选"} onClose={onClose} onSubmit={submit}
      restoreFocus={() => c.focusGrid()} width="500px">
      <div style={{ display: "grid", gap: 12 }}>
        {snapshot.tables.length > 0 && <label>区域类型
          <select aria-label="区域类型" value={tableId} onChange={event => {
            const id = event.currentTarget.value;
            const target = snapshot.tables.find(t => t.tableId === id);
            setKeys([{ column: columnName(target?.range.from.column ?? snapshot.column), descending: false }]);
            setTable(id);
          }}>
            <option value="">工作表区域</option>
            {snapshot.tables.map(item => <option key={item.tableId} value={item.tableId}>{item.name}</option>)}
          </select>
        </label>}
        <label>数据区域 <input aria-label="数据区域" value={table ? rangeText(defaultRange(table)) : scope}
          readOnly={!!table} onChange={event => setScope(event.currentTarget.value)} /></label>
        {snapshot.sort && <label><input type="checkbox" disabled={!!table} checked={table?.header ?? header}
          onChange={event => setHeader(event.currentTarget.checked)} />数据包含标题</label>}
        {keys.map((key, index) => <div key={index} style={{ display: "flex", alignItems: "center", gap: 8 }}>
          <label>{snapshot.sort ? index ? "次要关键字" : "主要关键字" : "筛选列"}
            <input aria-label={"列 " + (index + 1)} value={key.column} list={columnsId} size={6}
              onChange={event => setKeys(keys.map((k, i) => i === index ? { ...k, column: event.currentTarget.value } : k))} />
          </label>
          {snapshot.sort ? <>
            <select aria-label={"顺序 " + (index + 1)} value={key.descending ? "desc" : "asc"} onChange={event =>
              setKeys(keys.map((k, i) => i === index ? { ...k, descending: event.currentTarget.value === "desc" } : k))}>
              <option value="asc">升序</option><option value="desc">降序</option>
            </select>
            <button type="button" disabled={!index} onClick={() => {
              const next = keys.slice(); next[index] = next[index - 1]!; next[index - 1] = key; setKeys(next);
            }}>上移</button>
            <button type="button" disabled={keys.length === 1} onClick={() => setKeys(keys.filter(k => k !== key))}>删除</button>
          </> : <select aria-label="筛选方式" value={operator} onChange={event => setOperator(event.currentTarget.value as Operator)}>
            {Object.entries(operators).map(([id, label]) => <option key={id} value={id}>{label}</option>)}
          </select>}
        </div>)}
        <datalist id={columnsId}>
          {Array.from({ length: Math.min(100, table?.columns.length ?? snapshot.sheet.columnCount) }, (_, i) =>
            <option key={i} value={columnName((table?.range.from.column ?? 0) + i)}>{table?.columns[i]?.name}</option>)}
        </datalist>
        {snapshot.sort ? <button type="button" disabled={keys.length >= 64} onClick={() => {
          const base = table?.range.from.column ?? snapshot.range.from.column;
          const next = Array.from({ length: keys.length + 1 }, (_, i) => columnName(Math.min(16383, base + i))).find(col => !keys.some(k => k.column === col));
          setKeys([...keys, { column: next ?? "", descending: false }]);
        }}>添加条件</button> : operator === "values" ? <>
          <label>显示值，每行一项 <textarea aria-label="显示值" value={input} onChange={event => setInput(event.currentTarget.value)} /></label>
          <label><input type="checkbox" checked={blank} onChange={event => setBlank(event.currentTarget.checked)} />包含空白</label>
        </> : !["clear", "aboveAverage", "belowAverage"].includes(operator) &&
          <label>比较值 <input aria-label="比较值" value={input} onChange={event => setInput(event.currentTarget.value)} /></label>}
      </div>
    </OfficeDialog>
  );
}
