import { useState, type ReactElement } from "react";
import { DocumentError, type WordNodeView } from "@doffi/core";
import { evaluateWordTableFormulaFromNode } from "@doffi/render";
import { wordV3TableCells } from "../../editors/word/state.js";
import type { WorkbenchCommandSpec } from "../command-registry.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { wordOptions, WordField, WordFlag } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

type Props = { runtime: WordWorkbenchRuntime };
const sides = ["top", "right", "bottom", "left"] as const;
const names = ["上", "右", "下", "左"];
const css = (n: WordNodeView, key: string, fallback = ""): string => String(n.properties["css:" + key] ?? fallback);

const tableGrids = new WeakMap<WordNodeView, ReturnType<typeof wordV3TableCells>>();
function tableGrid(table: WordNodeView) {
  let grid = tableGrids.get(table);
  if (!grid) {
    grid = wordV3TableCells(table);
    tableGrids.set(table, grid);
  }
  return grid;
}
function current(r: WordWorkbenchRuntime) {
  const cell = r.state.inTable;
  if (!cell) throw new DocumentError("InvalidOperation", "请先选择表格单元格。");
  const view = r.editor.session.getChunk(cell.chunkId)!,
    table = view.nodes.get(cell.tableId)!,
    node = view.nodes.get(cell.cellNodeId)!,
    grid = tableGrid(table),
    row = grid.rows[cell.row]!;
  return { cell, table, node, grid, row };
}
function isHeader(row: WordNodeView): boolean {
  const direct = row.attributes["data-word-repeat-header"] ?? row.attributes["data-word-tbl-header"];
  return direct !== undefined ? direct === "true" || direct === "1" : css(row, "--word-row-repeat-header") === "1";
}
export function wordTableSpecs(r: WordWorkbenchRuntime): readonly WorkbenchCommandSpec[] {
  const e = r.editor,
    enabled = () => !!r.state.inTable;
  const dialog = (id: string, label: string, slot = id): WorkbenchCommandSpec => ({
    id,
    label,
    editing: true,
    enabled,
    run: () => r.openDialog(slot),
  });
  return [
    dialog("table-properties", "属性"),
    dialog("table-sort", "排序"),
    dialog("table-autofit", "自动调整", "table-properties"),
    dialog("table-formula", "公式"),
    {
      id: "draw-table",
      label: "绘制表格",
      editing: true,
      enabled: () => !!r.state.selection,
      active: () => r.drawTableActive,
      run: () => {
        r.tableEraserActive = false;
        r.drawTableActive = !r.drawTableActive;
        if (r.drawTableActive) e.canvas.stage.focus({ preventScroll: true });
        r.refresh();
      },
    },
    {
      id: "erase-table",
      label: "擦除",
      editing: true,
      enabled,
      active: () => r.tableEraserActive,
      run: () => {
        r.drawTableActive = false;
        r.tableEraserActive = !r.tableEraserActive;
        if (r.tableEraserActive) e.canvas.stage.focus({ preventScroll: true });
        r.refresh();
      },
    },
    {
      id: "table-repeat-header",
      label: "重复标题行",
      editing: true,
      enabled,
      active: () => {
        const cell = r.state.inTable,
          table = cell && e.session.getChunk(cell.chunkId)?.nodes.get(cell.tableId);
        const row = table && tableGrid(table).rows[cell!.row];
        return !!row && isHeader(row);
      },
      run: () =>
        e.run(async () => {
          const { row, cell, grid } = current(r),
            on = !isHeader(row);
          // Word repeats a contiguous prefix. Enabling row N includes the
          // preceding rows, disabling it ends the repeated prefix there.
          const rows = on ? grid.rows.slice(0, cell.row + 1) : grid.rows.slice(cell.row).filter(isHeader);
          await e.session.formatNodes(
            rows.map((row) => ({
              target: { chunkId: cell.chunkId, nodeId: row.nodeId },
              properties: { "--word-row-repeat-header": on ? "1" : "0" },
            })),
          );
        }),
    },
    ...(["delete", "split-table", "distribute-rows", "distribute-columns", "to-text"] as const).map(
      (action, index) => ({
        id: "table-" + action,
        label: ["删除表格", "拆分表格", "分布行", "分布列", "转换为文本"][index]!,
        editing: true,
        enabled,
        run: () =>
          e.run(async () => {
            const { cell } = current(r),
              target = { chunkId: cell.chunkId, nodeId: cell.tableId };
            if (action === "delete") await e.session.removeNode(target);
            else if (action === "split-table") await e.session.splitTable(target, cell.row);
            else if (action === "distribute-rows") await e.session.distributeTableRows(target);
            else if (action === "distribute-columns") await e.session.distributeTableColumns(target);
            else await e.session.tableToText(target);
          }),
      }),
    ),
  ];
}

// An ordinary interior stroke removes the boundary and merges its two
// neighbours. Shift removes just their shared border. A stroke on the outer
// edge never destroys content, including cells spanning multiple rows.
export function installTableEraser(r: WordWorkbenchRuntime): () => void {
  const e = r.editor,
    stage = e.canvas.stage;
  const onDown = (event: PointerEvent) => {
    if (
      !r.tableEraserActive ||
      !e.editable ||
      event.button !== 0 ||
      e.getState().composing ||
      !(event.target instanceof Element)
    )
      return;
    // The normal resize grips cover precisely these edges. Hit-test the
    // cell painted under the grip while the eraser owns pointer input.
    const selector = "td[data-node-id],th[data-node-id]";
    const td =
        event.target.closest<HTMLElement>(selector) ??
        (stage.getRootNode() as ShadowRoot)
          .elementsFromPoint(event.clientX, event.clientY)
          .map((element) => element.closest<HTMLElement>(selector))
          .find((cell) => cell && stage.contains(cell)),
      tableId = td?.closest<HTMLElement>("table")?.dataset.nodeId,
      chunkId = td?.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
    if (!td || !chunkId || !tableId) return;
    const rect = td.getBoundingClientRect(),
      distance = [
        event.clientY - rect.top,
        rect.right - event.clientX,
        rect.bottom - event.clientY,
        event.clientX - rect.left,
      ].map(Math.abs);
    const nearest = Math.min(...distance);
    if (nearest > 9) return;
    const index = distance.indexOf(nearest),
      side = sides[index]!,
      other = sides[(index + 2) % 4]!,
      id = td.dataset.nodeId,
      onlyBorder = event.shiftKey;
    event.preventDefault();
    event.stopImmediatePropagation();
    void r
      .tableAction(() =>
        e.run(async () => {
          const table = e.session.getChunk(chunkId)?.nodes.get(tableId);
          if (!table) return;
          const grid = tableGrid(table),
            source = grid.cells.find((c) => c.node.nodeId === id);
          if (!source) return;
          const horizontal = index % 2 === 0;
          const left = source.col,
            top = source.row,
            bottom = top + source.rowSpan,
            right = left + source.colSpan;
          const adjacent = grid.cells.filter((c) =>
            horizontal
              ? (index === 0 ? c.row + c.rowSpan === top : c.row === bottom) &&
                c.col < right &&
                c.col + c.colSpan > left
              : (index === 3 ? c.col + c.colSpan === left : c.col === right) &&
                c.row < bottom &&
                c.row + c.rowSpan > top,
          );
          const peer = adjacent[0];
          if (
            !onlyBorder &&
            peer &&
            adjacent.length === 1 &&
            (horizontal
              ? peer.col === left && peer.colSpan === source.colSpan
              : peer.row === top && peer.rowSpan === source.rowSpan)
          ) {
            await e.session.mergeTableCells(
              { chunkId, nodeId: tableId },
              Math.min(top, peer.row),
              Math.min(left, peer.col),
              Math.max(bottom, peer.row + peer.rowSpan) - 1,
              Math.max(right, peer.col + peer.colSpan) - 1,
            );
          } else {
            const remove = (node: WordNodeView, name: string) => ({
              target: { chunkId, nodeId: node.nodeId },
              properties: { ["border-" + name]: "0pt none #000000" },
            });
            await e.session.formatNodes([
              remove(source.node, side),
              ...adjacent.map((cell) => remove(cell.node, other)),
            ]);
          }
        }),
      )
      .catch((error) => r.report(error));
  };
  stage.addEventListener("pointerdown", onDown, true);
  return () => stage.removeEventListener("pointerdown", onDown, true);
}

export function TableFormulaDialog({ runtime: r }: Props): ReactElement {
  const { table, cell } = current(r);
  const [formula, setFormula] = useState(cell.row > 0 ? "=SUM(ABOVE)" : "=SUM(LEFT)"),
    [picture, setPicture] = useState("");
  const code = formula.trim() + (picture ? ' \\# "' + picture + '"' : "");
  let result = "";
  if (/^=\s*\S/.test(code) && code.length <= 2048) {
    try {
      result = evaluateWordTableFormulaFromNode(code, table, cell.cellNodeId);
    } catch {
      result = "";
    }
  }
  const submit = async () => {
    if (!result || /^!|^#/.test(result)) throw new DocumentError("InvalidOperation", "请检查公式和单元格引用。");
    const point = wordParityPoint(r);
    await r.editor.session.insertField(point, point.offset, code, result);
  };
  return (
    <WordDialogFrame runtime={r} slot="table-formula" title="表格公式" onSubmit={submit}>
      <WordField label="公式" value={formula} onChange={setFormula} required />
      <WordField
        label="粘贴函数"
        value=""
        onChange={(v) => {
          if (v) setFormula("=" + v + "(" + (cell.row ? "ABOVE" : "LEFT") + ")");
        }}
      >
        {wordOptions(
          ["", "SUM", "AVERAGE", "COUNT", "MAX", "MIN", "PRODUCT", "ROUND", "IF", "INT", "ABS", "MOD"].map((f) => [
            f,
            f || "选择函数",
          ]),
        )}
      </WordField>
      <WordField label="数字格式" value={picture} onChange={setPicture}>
        {wordOptions(["", "0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%"].map((v) => [v, v || "常规"]))}
      </WordField>
      <output aria-label="计算结果">{result || "请检查公式"}</output>
    </WordDialogFrame>
  );
}

type Style = Record<string, string | null>;
export function TablePropertiesDialog({ runtime: r }: Props): ReactElement {
  const { cell, table, node, row, grid } = current(r);
  const [tab, setTab] = useState(0);
  const [tableChanges, setTableChanges] = useState<Style>({}),
    [rowChanges, setRowChanges] = useState<Style>({}),
    [cellChanges, setCellChanges] = useState<Style>({});
  const [widths, setWidths] = useState<string[]>();
  const columns =
    widths ??
    (table.properties.grid as readonly number[] | undefined)?.map(String) ??
    Array<string>(grid.columns).fill("72");
  const t = (key: string, fallback = "") => tableChanges[key] ?? css(table, key, fallback);
  const c = (key: string, fallback = "") => cellChanges[key] ?? css(node, key, fallback);
  const h = (key: string, fallback = "") => (key in rowChanges ? (rowChanges[key] ?? "") : css(row, key, fallback));
  const floating = t("--word-table-floating") === "1";
  const align = t("margin-left") === "auto" ? (t("margin-right") === "auto" ? "center" : "right") : "left";
  const [line, setLine] = useState("solid"),
    [weight, setWeight] = useState("1"),
    [color, setColor] = useState("#000000");
  const [edges, setEdges] = useState<string[]>([]);
  const applyLine = (edge: string, checked: boolean) => {
    const chosen = checked ? [...edges, edge] : edges.filter((item) => item !== edge);
    setEdges(chosen);
  };
  const border = (line === "none" ? "0" : weight) + "pt " + line + " " + color;
  const updateBorders = async () => {
    const props = Object.fromEntries(edges.map((key) => [key, border]));
    await r.editor.session.formatNodes([
      {
        target: { chunkId: cell.chunkId, nodeId: table.nodeId },
        properties: tableChanges,
        ...(widths ? { columnWidths: widths.map(Number) } : {}),
      },
      { target: { chunkId: cell.chunkId, nodeId: node.nodeId }, properties: { ...cellChanges, ...props } },
      { target: { chunkId: cell.chunkId, nodeId: row.nodeId }, properties: rowChanges },
    ]);
  };
  return (
    <WordDialogFrame
      runtime={r}
      slot="table-properties"
      title="表格属性"
      activeTab={tab}
      onTabChange={setTab}
      onSubmit={updateBorders}
      tabs={[
        {
          label: "表格",
          content: (
            <div role="region" aria-label="表格设置">
              <WordField
                label="表格布局算法"
                value={t("table-layout", "fixed")}
                onChange={(v) => setTableChanges({ ...tableChanges, "table-layout": v })}
              >
                {wordOptions([
                  ["fixed", "固定列宽"],
                  ["auto", "根据内容自动调整"],
                ])}
              </WordField>
              <WordField
                label="表格宽度"
                value={t("width", "100%")}
                onChange={(v) => setTableChanges({ ...tableChanges, width: v })}
              />
              <WordField
                label="表格对齐"
                value={align}
                onChange={(v) =>
                  setTableChanges({
                    ...tableChanges,
                    "margin-left": v === "left" ? "0pt" : "auto",
                    "margin-right": v === "center" ? "auto" : "0pt",
                    ...(floating ? { "--word-table-position-x-align": v } : {}),
                  })
                }
              >
                {wordOptions([
                  ["left", "左对齐"],
                  ["center", "居中"],
                  ["right", "右对齐"],
                ])}
              </WordField>
              <WordField
                label="文字环绕"
                value={floating ? "1" : "0"}
                onChange={(v) =>
                  setTableChanges({
                    ...tableChanges,
                    "--word-table-floating": v,
                    ...(v === "1"
                      ? {
                          "--word-table-position-x-align": align,
                          "--word-table-position-h-anchor": "margin",
                          "--word-table-position-v-anchor": "text",
                        }
                      : {}),
                  })
                }
              >
                {wordOptions([
                  ["0", "无"],
                  ["1", "环绕"],
                ])}
              </WordField>
              {floating &&
                sides.map((side, i) => {
                  const key = "--word-table-position-" + side + "-distance";
                  return (
                    <WordField
                      key={key}
                      label={"距正文" + names[i] + "方"}
                      value={t(key, "0pt")}
                      onChange={(v) => setTableChanges({ ...tableChanges, [key]: v })}
                    />
                  );
                })}
            </div>
          ),
        },
        {
          label: "行",
          content: (
            <>
              <WordField
                label="行高"
                value={h("height")}
                onChange={(v) => setRowChanges({ ...rowChanges, height: v || null })}
              />
              <WordField
                label="行高值是"
                value={h("--word-row-height-rule", "atLeast")}
                onChange={(v) => setRowChanges({ ...rowChanges, "--word-row-height-rule": v })}
              >
                {wordOptions([
                  ["atLeast", "最小值"],
                  ["exact", "固定值"],
                ])}
              </WordField>
              <WordFlag
                label="禁止跨页断行"
                checked={["avoid", "avoid-page"].includes(h("break-inside"))}
                onChange={(v) => setRowChanges({ ...rowChanges, "break-inside": v ? "avoid" : "auto" })}
              />
            </>
          ),
        },
        {
          label: "列",
          content: (
            <div role="group" aria-label="列宽">
              {columns.map((value, i) => (
                <WordField
                  label={"第 " + (i + 1) + " 列宽度 (pt)"}
                  value={value}
                  key={i}
                  type="number"
                  step="any"
                  min={0.05}
                  required
                  onChange={(v) => setWidths(columns.map((w, j) => (j === i ? v : w)))}
                />
              ))}
            </div>
          ),
        },
        {
          label: "单元格",
          content: (
            <div role="region" aria-label="单元格设置">
              <WordField
                label="单元格垂直对齐"
                value={c("vertical-align", "top")}
                onChange={(v) => setCellChanges({ ...cellChanges, "vertical-align": v })}
              >
                {wordOptions([
                  ["top", "顶端"],
                  ["middle", "居中"],
                  ["bottom", "底端"],
                ])}
              </WordField>
              <WordField
                label="单元格文字方向"
                value={c("--word-cell-text-direction", node.attributes["data-word-text-direction"] ?? "lrTb")}
                onChange={(v) => setCellChanges({ ...cellChanges, "--word-cell-text-direction": v })}
              >
                {wordOptions([
                  ["lrTb", "横排"],
                  ["tbRl", "垂直从右到左"],
                  ["btLr", "垂直从左到右"],
                ])}
              </WordField>
              <div role="group" aria-label="单元格九宫格对齐">
                {["top", "middle", "bottom"].flatMap((vertical) =>
                  ["left", "center", "right"].map((horizontal) => (
                    <button
                      key={vertical + horizontal}
                      type="button"
                      aria-label={vertical + " " + horizontal}
                      onClick={() =>
                        setCellChanges({ ...cellChanges, "vertical-align": vertical, "text-align": horizontal })
                      }
                    >
                      {vertical + " " + horizontal}
                    </button>
                  )),
                )}
              </div>
              {sides.map((side, i) => (
                <WordField
                  key={side}
                  label={"单元格" + names[i] + "边距"}
                  value={c("padding-" + side, c("padding", "0pt"))}
                  onChange={(v) => setCellChanges({ ...cellChanges, ["padding-" + side]: v })}
                />
              ))}
            </div>
          ),
        },
        {
          label: "边框和底纹",
          content: (
            <>
              <WordField label="边框线型" value={line} onChange={setLine}>
                {wordOptions([
                  ["solid", "单实线"],
                  ["double", "双实线"],
                  ["dashed", "虚线"],
                  ["dotted", "点线"],
                  ["none", "无边框"],
                ])}
              </WordField>
              <WordField
                label="边框粗细 (pt)"
                value={weight}
                type="number"
                min={0.25}
                max={12}
                step=".25"
                onChange={setWeight}
              />
              <WordField label="边框颜色" type="color" value={color} onChange={setColor} />
              <div role="group" aria-label="应用边框">
                {[...sides.map((s) => "border-" + s), "--word-border-tl2br", "--word-border-tr2bl"].map((key, i) => (
                  <WordFlag
                    key={key}
                    label={i < 4 ? names[i] + "框线" : i === 4 ? "左上至右下斜线" : "右上至左下斜线"}
                    checked={edges.includes(key)}
                    onChange={(v) => applyLine(key, v)}
                  />
                ))}
              </div>
              <WordField
                label="单元格底纹"
                type="color"
                value={c("background-color", "#ffffff")}
                onChange={(v) => setCellChanges({ ...cellChanges, "background-color": v })}
              />
              <button
                type="button"
                onClick={() => setCellChanges({ ...cellChanges, "background-color": "transparent" })}
              >
                清除底纹
              </button>
            </>
          ),
        },
      ]}
    />
  );
}
