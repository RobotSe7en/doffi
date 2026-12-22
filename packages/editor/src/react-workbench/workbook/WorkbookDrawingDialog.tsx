import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import { projectWorkbookV3Preview } from "@doffi/core/internal";
import type { WorkbookDrawingEdit, WorkbookChartEdit } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";

const sides = ["left", "top", "right", "bottom"] as const;
const grid = { display: "grid", gridTemplateColumns: "1fr 1fr", gap: 9 };
function vector(value: { readonly expression?: string } | { readonly kind: "literal" } | undefined): string {
  return value && "expression" in value ? value.expression?.slice(1) ?? "" : "";
}

export function WorkbookDrawingDialog({ controller: c }: WorkbookPanelProps): ReactElement {
  const [snapshot] = useState(() => {
    const { workbook, themeCss } = c.session.getStyles();
    const preview = projectWorkbookV3Preview(workbook, c.session.getManifest().documentId, c.session.previewRevision, themeCss);
    const sheetId = c.state.activeSheetId, nodeId = c.drawingDialog!;
    const object = preview.metadata.workbook.objects?.find(o => o.sheetId === sheetId && o.nodeId === nodeId);
    const previous = workbook.sheets.find(s => s.sheetId === sheetId)?.drawingChanges?.find(d => d.nodeId === nodeId);
    const chart = preview.metadata.workbook.charts?.find(item => item.nodeId === nodeId);
    const story = c.editor.element.ownerDocument.createElement("template");
    story.innerHTML = preview.content?.html ?? "";
    const nodes = [...story.content.querySelectorAll<HTMLElement>("[data-node-id]")];
    const body = nodes.find(n => n.dataset.nodeId === nodeId);
    const title = nodes.find(n => n.dataset.nodeId === chart?.titleNodeId)?.textContent ?? "";
    const rotation = body?.getAttribute("data-office-rotation") ?? "0";
    const crop = Object.fromEntries(sides.map(key => [key, 100 * Number(body?.getAttribute("data-office-crop-" + key) ?? 0)]));
    return { sheetId, nodeId, object, chart, previous, title, rotation, crop };
  });
  const { sheetId, nodeId, object, chart, previous } = snapshot;
  const [input, setInput] = useState<Record<string, string>>({});
  const [index, setIndex] = useState(0);
  const current = chart?.series[index];
  const field = (key: string, label: string, initial: string | number = "", numeric = false, disabled = false) =>
    <label>{label} <input style={{ width: "100%" }} value={input[key] ?? initial} disabled={disabled}
      type={numeric ? "number" : "text"} step={numeric ? "any" : undefined}
      onChange={e => setInput({ ...input, [key]: e.currentTarget.value })} /></label>;
  const list = (key: string, label: string, initial: string, choices: Record<string, string>) =>
    <label>{label} <select style={{ width: "100%" }} value={input[key] ?? initial}
      onChange={e => setInput({ ...input, [key]: e.currentTarget.value })}>
      {Object.entries(choices).map(([value, text]) => <option key={value} value={value}>{text}</option>)}
    </select></label>;
  const close = () => { c.drawingDialog = undefined; c.notify(); };
  const submit = () => c.run(async () => {
    if (!object || c.state.activeSheetId !== sheetId || c.mode !== "edit" || c.selectedObject !== nodeId)
      throw new DocumentError("RevisionConflict", "绘图所在的工作表或选区已改变。");
    const edit: WorkbookDrawingEdit = { nodeId, previous: previous?.version ?? null };
    const numeric = (key: string) => Number(input[key] ?? 0);
    if (input.rotation !== undefined) edit.rotation = numeric("rotation");
    if (input.lineWidth !== undefined) edit.lineWidth = numeric("lineWidth");
    if (input.fill) edit.fill = input.fill;
    if (input.line) edit.line = input.line;
    if (input.layer) edit.layer = input.layer as WorkbookDrawingEdit["layer"];
    if (["dx", "dy", "dw", "dh"].some(key => input[key]))
      edit.motion = { dxPt: numeric("dx"), dyPt: numeric("dy"), dwPt: numeric("dw"), dhPt: numeric("dh") };
    if (sides.some(key => input[key] !== undefined)) {
      const crop = (key: string) => Number(input[key] ?? snapshot.crop[key]) / 100;
      edit.crop = { left: crop("left"), top: crop("top"), right: crop("right"), bottom: crop("bottom") };
    }
    if (chart) {
      const patch: WorkbookChartEdit = {};
      if (input.kind) patch.kind = input.kind as WorkbookChartEdit["kind"];
      if (input.legend) patch.legend = input.legend as WorkbookChartEdit["legend"];
      if (input.title !== undefined) patch.title = input.title;
      for (const key of ["minimum", "maximum", "majorUnit"] as const)
        if (input[key] !== undefined) patch[key] = input[key] === "" ? null : numeric(key);
      for (const key of ["showCategoryAxis", "showValueAxis", "showLabels"] as const)
        if (input[key] !== undefined) patch[key] = input[key] === "true";
      const expression = (value: string) => "=" + value.trim().replace(/^=/, "");
      if (input.categories !== undefined) patch.categories = expression(input.categories);
      const series: NonNullable<WorkbookChartEdit["series"]> = [];
      chart.series.forEach((_, at) => {
        const label = input["label" + at], values = input["values" + at];
        if (label !== undefined || values !== undefined)
          series.push({ index: at, ...(label !== undefined ? { label } : {}), ...(values !== undefined ? { expression: expression(values) } : {}) });
      });
      if (series.length) patch.series = series;
      if (Object.keys(patch).length) edit.chart = patch;
    }
    if (Object.keys(edit).length > 2) await c.session.editDrawing(sheetId, edit);
  });
  const locks = object?.locks;
  return <OfficeDialog open title={chart ? "设置图表格式" : "设置对象格式"} width="530px"
    onClose={close} restoreFocus={() => c.focusGrid()} onSubmit={submit}>
    <div style={{ display: "grid", gap: 10, maxHeight: "60vh", overflow: "auto" }}>
      <fieldset style={grid}><legend>{object?.name ?? "大小和位置"}</legend>
        {field("dx", "水平移动 (磅)", 0, true, locks?.noMove)}
        {field("dy", "垂直移动 (磅)", 0, true, locks?.noMove)}
        {field("dw", "宽度增量 (磅)", 0, true, locks?.noResize)}
        {field("dh", "高度增量 (磅)", 0, true, locks?.noResize)}
        {field("rotation", "旋转角度", snapshot.rotation, true, locks?.noRot)}
        {list("layer", "排列", "", { "": "保持层次", front: "置于顶层", forward: "上移一层", backward: "下移一层", back: "置于底层" })}
      </fieldset>
      <fieldset style={grid}><legend>外观</legend>
        {field("fill", "填充颜色", previous?.fill)}
        {field("line", "轮廓颜色", previous?.line)}
        {field("lineWidth", "轮廓宽度 (磅)", previous?.lineWidth, true)}
        <small>颜色可填 #RRGGBB，输入 none 可取消填充或轮廓。</small>
      </fieldset>
      {object?.kind === "image" && <fieldset style={grid}><legend>裁剪</legend>
        {sides.map((key, i) => <div key={key}>{field(key, ["左", "上", "右", "下"][i] + "侧裁剪 (%)", snapshot.crop[key], true, locks?.noCrop)}</div>)}
      </fieldset>}
      {chart && <><fieldset style={grid}><legend>图表</legend>
        {field("title", "图表标题", snapshot.title)}
        {list("kind", "图表类型", chart.kind, { column: "柱形图", line: "折线图", pie: "饼图" })}
        {list("legend", "图例位置", chart.legend, { none: "无", top: "顶部", bottom: "底部", left: "左侧", right: "右侧" })}
        {field("categories", "分类标签区域", vector(chart.categories))}
        <label>数据系列 <select value={index} onChange={e => setIndex(Number(e.currentTarget.value))}>
          {chart.series.map((s, i) => <option key={s.seriesId} value={i}>{s.name?.kind === "text" ? s.name.text : "系列 " + (i + 1)}</option>)}
        </select></label>
        {field("label" + index, "系列名称", current?.name?.kind === "text" ? current.name.text : "")}
        {field("values" + index, "系列值区域", vector(current?.values))}
      </fieldset>
      <fieldset style={grid}><legend>坐标轴和标签</legend>
        {field("minimum", "纵轴最小值", chart.minimum, true)}
        {field("maximum", "纵轴最大值", chart.maximum, true)}
        {field("majorUnit", "主要单位", chart.majorUnit, true)}
        {([["showValueAxis", "显示纵轴"], ["showCategoryAxis", "显示横轴"], ["showLabels", "显示数据标签"]] as const)
          .map(([key, label]) => <label key={key}><input type="checkbox" checked={(input[key] ?? String(chart[key] ?? true)) === "true"}
            onChange={e => setInput({ ...input, [key]: String(e.currentTarget.checked) })} />{label}</label>)}
      </fieldset></>}
    </div>
  </OfficeDialog>;
}
