import { useEffect, useRef, useState, type ReactElement } from "react";
import {
  DocumentError,
  WordChartPropertiesSchema,
  type EditableChart,
  type WordChart,
  type DeepReadonly,
} from "@doffi/core";
import { renderWordChart } from "@doffi/render";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { wordOptions, WordField, WordFlag } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

type Series = EditableChart["series"][number];
type AxisKey = keyof NonNullable<EditableChart["axes"]>;
type Axis = NonNullable<NonNullable<EditableChart["axes"]>[AxisKey]>;
const kinds = [
  ["column", "柱形图"],
  ["line", "折线图"],
  ["pie", "饼图"],
  ["bar", "条形图"],
  ["area", "面积图"],
  ["doughnut", "圆环图"],
  ["scatter", "散点图"],
  ["combo", "组合图"],
] as const;
const rowsPerPage = 16;
const colors = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
const num = (s: string): number | null => (s.trim() ? Number(s) : null);
const set = <T extends object>(value: T, patch: Partial<T>): T => {
  const next = { ...value, ...patch };
  for (const key of Object.keys(patch) as (keyof T)[]) if (next[key] === undefined) delete next[key];
  return next;
};
function newSeries(chart: EditableChart, index: number): Series {
  let serial = index + 1;
  const ids = new Set(chart.series.map((s) => s.seriesId));
  while (ids.has("series" + serial)) serial++;
  return {
    seriesId: "series" + serial,
    name: "系列 " + (index + 1),
    values: chart.categories.map((_, i) => (i + 1) * (index + 1)),
    color: colors[index % colors.length]!,
    ...(chart.kind === "scatter" ? { xValues: chart.categories.map((_, i) => i + 1), marker: "circle" as const } : {}),
    ...(chart.kind === "combo"
      ? {
          kind: index ? ("line" as const) : ("column" as const),
          axis: index ? ("secondary" as const) : ("primary" as const),
        }
      : {}),
  };
}
export function initialWordChart(source?: DeepReadonly<WordChart>): EditableChart {
  if (source) {
    const { native: _graph, ...properties } = source;
    return WordChartPropertiesSchema.parse(properties);
  }
  const chart: EditableChart = {
    kind: "column",
    legend: "bottom",
    showLabels: false,
    title: "图表标题",
    categories: ["分类 1", "分类 2", "分类 3"],
    series: [],
  };
  return { ...chart, series: [newSeries(chart, 0)] };
}

function switchKind(chart: EditableChart, kind: EditableChart["kind"]): EditableChart {
  const next: EditableChart = {
    ...chart,
    kind,
    series: chart.series.map((item, index) => {
      const { kind: _kind, axis: _axis, xValues, ...common } = item;
      if (kind === "scatter")
        return {
          ...common,
          xValues: xValues ?? chart.categories.map((_, i) => i + 1),
          marker: item.marker ?? "circle",
        };
      if (kind === "combo")
        return { ...common, kind: index ? "line" : "column", axis: index ? "secondary" : "primary" };
      return common;
    }),
  };
  if (kind === "combo" && next.series.length === 1) next.series.push(newSeries(next, 1));
  if (kind !== "scatter") delete next.scatterStyle;
  if (kind !== "combo") {
    delete next.secondaryMinimum;
    delete next.secondaryMaximum;
    delete next.secondaryMajorUnit;
    delete next.secondaryXMinimum;
    delete next.secondaryXMaximum;
    delete next.secondaryXMajorUnit;
  }
  if (kind !== "combo" && next.axes) {
    next.axes = { ...next.axes };
    delete next.axes.secondaryCategory;
    delete next.axes.secondaryValue;
  }
  return next;
}
function WordChartPreview({ chart }: { chart: EditableChart }): ReactElement {
  const host = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const node = host.current;
    if (!node) return;
    let nodes = 0;
    try {
      if (chart.categories.length * chart.series.length > 10000) throw new Error();
      const svg = renderWordChart(node, chart, 440, 240, "dialog-preview", (count) => {
        if ((nodes += count) > 10000) throw new Error();
      });
      svg.removeAttribute("aria-label");
      svg.setAttribute("aria-hidden", "true");
      node.replaceChildren(svg);
    } catch {
      node.textContent = "当前图表无法预览。";
    }
  }, [chart]);
  return <div ref={host} role="img" aria-label="图表预览" style={{ maxWidth: "100%", width: 440, height: 240 }} />;
}

const labelOptions = [
  ["value", "数值"],
  ["category", "分类名称"],
  ["series", "系列名称"],
  ["percent", "百分比"],
] as const;
type StyleKey = "textStyle" | "titleStyle" | "legendStyle" | "labelStyle" | "axis";
export function WordChartFields({
  chart,
  onChange,
}: {
  chart: EditableChart;
  onChange: (chart: EditableChart) => void;
}): ReactElement {
  const [index, select] = useState(0),
    [page, setPage] = useState(0),
    [axisKey, setAxisKey] = useState<AxisKey>("value");
  const series = chart.series[index]!,
    combo = chart.kind === "combo",
    kind = combo ? series.kind : chart.kind,
    scatter = kind === "scatter";
  const categoryCount = chart.categories.length,
    first = Math.min(page * rowsPerPage, Math.floor((categoryCount - 1) / rowsPerPage) * rowsPerPage);
  const axis = chart.axes?.[axisKey] ?? {};
  const patch = (value: Partial<EditableChart>) => onChange(set(chart, value));
  const patchSeries = (value: Partial<Series>) =>
    patch({ series: chart.series.map((s, i) => (i === index ? set(s, value) : s)) });
  const patchAxis = (value: Partial<Axis>) => patch({ axes: { ...chart.axes, [axisKey]: set(axis, value) } });
  const [styleKey, selectStyle] = useState<StyleKey>("textStyle");
  const style = (styleKey === "axis" ? axis.textStyle : chart[styleKey]) ?? {};
  const patchText = (changes: NonNullable<EditableChart["textStyle"]>) => {
    const next = set(style, changes);
    if (styleKey === "axis") patchAxis({ textStyle: next });
    else patch({ [styleKey]: next });
  };
  const labels = chart.labelContents ?? ["value"];
  const axisFields = {
    value: ["minimum", "maximum", "majorUnit"],
    category: ["xMinimum", "xMaximum", "xMajorUnit"],
    secondaryValue: ["secondaryMinimum", "secondaryMaximum", "secondaryMajorUnit"],
    secondaryCategory: ["secondaryXMinimum", "secondaryXMaximum", "secondaryXMajorUnit"],
  } as const;
  const addCategory = () => {
    patch({
      categories: [...chart.categories, "分类 " + (categoryCount + 1)],
      series: chart.series.map((s) => ({
        ...s,
        values: [...s.values, null],
        ...(s.xValues ? { xValues: [...s.xValues, categoryCount + 1] } : {}),
      })),
    });
    setPage(Math.floor(categoryCount / rowsPerPage));
  };
  const removeCategory = (position: number) => {
    const omit = <T,>(items: T[]): T[] => items.filter((_, i) => i !== position);
    patch({
      categories: omit(chart.categories),
      series: chart.series.map((s) => ({
        ...s,
        values: omit(s.values),
        ...(s.xValues ? { xValues: omit(s.xValues) } : {}),
        ...(s.pointColors ? { pointColors: omit(s.pointColors) } : {}),
      })),
    });
  };
  const seriesType = (v: string) => {
    const updated = { ...series, kind: v as NonNullable<Series["kind"]> };
    if (v === "scatter") updated.xValues ??= chart.categories.map((_, i) => i + 1);
    else delete updated.xValues;
    patch({ series: chart.series.map((s, i) => (i === index ? updated : s)) });
  };
  const circular = chart.kind === "pie" || chart.kind === "doughnut";
  return (
    <div style={{ maxHeight: "60vh", overflow: "auto", padding: 8 }}>
      <WordField
        label="图表类型"
        value={chart.kind}
        onChange={(v) => {
          onChange(switchKind(chart, v as EditableChart["kind"]));
          setAxisKey("value");
        }}
      >
        {wordOptions(kinds.map(([id, name]) => [id, name]))}
      </WordField>
      <WordField label="图表标题" value={chart.title ?? ""} onChange={(title) => patch({ title })} />
      <WordField
        label="图例位置"
        value={chart.legend}
        onChange={(v) => patch({ legend: v as EditableChart["legend"] })}
      >
        {wordOptions([
          ["none", "无"],
          ["left", "左侧"],
          ["right", "右侧"],
          ["top", "顶部"],
          ["bottom", "底部"],
        ])}
      </WordField>
      <WordFlag
        label="显示数据标签"
        checked={chart.showLabels}
        onChange={(showLabels) =>
          patch({ showLabels, ...(showLabels && !labels.length ? { labelContents: ["value"] } : {}) })
        }
      />
      {chart.showLabels && (
        <fieldset>
          <legend>数据标签内容</legend>
          {labelOptions.map(([id, title]) => (
            <WordFlag
              key={id}
              label={"标签显示" + title}
              checked={labels.includes(id)}
              onChange={(show) => {
                const content = show ? [...labels, id] : labels.filter((item) => item !== id);
                patch({ labelContents: content, showLabels: content.length > 0 });
              }}
            />
          ))}
        </fieldset>
      )}
      <WordChartPreview chart={chart} />
      <fieldset>
        <legend>系列和分类</legend>
        <WordField label="选择系列" value={String(index)} onChange={(v) => select(Number(v))}>
          {wordOptions(chart.series.map((s, i) => [String(i), s.name || "系列 " + (i + 1)]))}
        </WordField>
        <button
          type="button"
          onClick={() => {
            patch({ series: [...chart.series, newSeries(chart, chart.series.length)] });
            select(chart.series.length);
          }}
        >
          添加系列
        </button>
        <button
          type="button"
          disabled={chart.series.length === 1}
          onClick={() => {
            patch({ series: chart.series.filter((_, i) => i !== index) });
            select(Math.max(0, index - 1));
          }}
        >
          删除系列
        </button>
        <WordField label="系列名称" value={series.name} onChange={(name) => patchSeries({ name })} />
        {combo && (
          <>
            <WordField label="系列类型" value={series.kind ?? "column"} onChange={seriesType}>
              {wordOptions(
                kinds
                  .filter(([id]) => id !== "combo" && id !== "pie" && id !== "doughnut")
                  .map(([id, name]) => [id, name]),
              )}
            </WordField>
            <WordField
              label="系列坐标轴"
              value={series.axis ?? "primary"}
              onChange={(v) => patchSeries({ axis: v as NonNullable<Series["axis"]> })}
            >
              {wordOptions([
                ["primary", "主坐标轴"],
                ["secondary", "次坐标轴"],
              ])}
            </WordField>
          </>
        )}
        <WordField
          label="系列颜色"
          type="color"
          value={series.color ?? colors[index % colors.length]!}
          onChange={(color) => patchSeries({ color })}
        />
        {(scatter || kind === "line") && (
          <>
            <WordField
              label="数据标记"
              value={series.marker ?? "auto"}
              onChange={(v) => patchSeries({ marker: v as NonNullable<Series["marker"]> })}
            >
              {wordOptions(
                ["auto", "none", "circle", "square", "diamond", "triangle", "x", "plus", "star", "dot", "dash"].map(
                  (v) => [v, v],
                ),
              )}
            </WordField>
            <WordField
              label="标记大小"
              type="number"
              min={2}
              max={72}
              value={String(series.markerSize ?? 5)}
              onChange={(v) => patchSeries({ markerSize: Number(v) })}
            />
            <WordFlag label="平滑线" checked={series.smooth ?? false} onChange={(smooth) => patchSeries({ smooth })} />
            <WordFlag
              label="显示线条"
              checked={series.lineVisible ?? true}
              onChange={(lineVisible) => patchSeries({ lineVisible })}
            />
          </>
        )}
        <table>
          <thead>
            <tr>
              <th>分类</th>
              {scatter && <th>X 值</th>}
              <th>数值</th>
              <th>颜色</th>
              <th>操作</th>
            </tr>
          </thead>
          <tbody>
            {chart.categories.slice(first, first + rowsPerPage).map((name, offset) => {
              const i = first + offset,
                n = i + 1;
              const edit = (key: "values" | "xValues", value: string) => {
                const items = [...series[key]!];
                items[i] = num(value);
                patchSeries({ [key]: items });
              };
              return (
                <tr key={i}>
                  <td>
                    <input
                      aria-label={"分类 " + n}
                      value={name}
                      onChange={(event) =>
                        patch({ categories: chart.categories.map((c, j) => (j === i ? event.target.value : c)) })
                      }
                    />
                  </td>
                  {scatter && (
                    <td>
                      <input
                        aria-label={"X 值 " + n}
                        type="number"
                        step="any"
                        style={{ width: 80 }}
                        value={series.xValues?.[i] ?? ""}
                        onChange={(event) => edit("xValues", event.target.value)}
                      />
                    </td>
                  )}
                  <td>
                    <input
                      aria-label={"数值 " + n}
                      type="number"
                      step="any"
                      style={{ width: 80 }}
                      value={series.values[i] ?? ""}
                      onChange={(event) => edit("values", event.target.value)}
                    />
                  </td>
                  <td>
                    <input
                      aria-label={"数据点颜色 " + n}
                      type="color"
                      value={series.pointColors?.[i] ?? series.color ?? colors[i % colors.length]!}
                      onChange={(event) =>
                        patchSeries({
                          pointColors: chart.categories.map((_, j) =>
                            i === j ? event.target.value : (series.pointColors?.[j] ?? null),
                          ),
                        })
                      }
                    />
                  </td>
                  <td>
                    <button
                      type="button"
                      aria-label={"删除分类 " + n}
                      disabled={categoryCount === 1}
                      onClick={() => removeCategory(i)}
                    >
                      删除
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        <button type="button" onClick={addCategory}>
          添加分类
        </button>
        {categoryCount > rowsPerPage && (
          <>
            <button type="button" disabled={!first} onClick={() => setPage(first / rowsPerPage - 1)}>
              上一页
            </button>
            <button
              type="button"
              disabled={first + rowsPerPage >= categoryCount}
              onClick={() => setPage(first / rowsPerPage + 1)}
            >
              下一页
            </button>
          </>
        )}
      </fieldset>
      {!circular && (
        <fieldset>
          <legend>坐标轴</legend>
          <WordField label="编辑坐标轴" value={axisKey} onChange={(v) => setAxisKey(v as AxisKey)}>
            {wordOptions(
              combo
                ? [
                    ["category", "主横轴"],
                    ["value", "主纵轴"],
                    ["secondaryCategory", "次横轴"],
                    ["secondaryValue", "次纵轴"],
                  ]
                : [
                    ["category", "横轴"],
                    ["value", "纵轴"],
                  ],
            )}
          </WordField>
          <WordField
            label="坐标轴位置"
            value={axis.position ?? ""}
            onChange={(v) => patchAxis({ position: (v || undefined) as Axis["position"] })}
          >
            {wordOptions([
              ["", "自动"],
              ["l", "左"],
              ["r", "右"],
              ["t", "上"],
              ["b", "下"],
            ])}
          </WordField>
          <WordField
            label="坐标轴刻度位置"
            value={axis.crossBetween ?? "between"}
            onChange={(v) => patchAxis({ crossBetween: v as NonNullable<Axis["crossBetween"]> })}
          >
            {wordOptions([
              ["between", "刻度线之间"],
              ["midCat", "刻度线上"],
            ])}
          </WordField>
          <WordField label="坐标轴标题" value={axis.title ?? ""} onChange={(title) => patchAxis({ title })} />
          <WordFlag label="显示坐标轴" checked={axis.visible ?? true} onChange={(visible) => patchAxis({ visible })} />
          <WordFlag label="逆序刻度" checked={axis.reverse ?? false} onChange={(reverse) => patchAxis({ reverse })} />
          <WordFlag
            label="主要网格线"
            checked={axis.majorGridlines ?? false}
            onChange={(majorGridlines) => patchAxis({ majorGridlines })}
          />
          {axisFields[axisKey].map((key, i) => (
            <WordField
              key={key}
              label={["最小值", "最大值", "主要单位"][i]!}
              type="number"
              step="any"
              value={String(chart[key] ?? "")}
              onChange={(v) => patch({ [key]: num(v) ?? undefined })}
            />
          ))}
          <WordField
            label="轴数字格式"
            value={axis.numberFormat ?? ""}
            onChange={(numberFormat) => patchAxis({ numberFormat })}
          />
          <WordField
            label="轴标签位置"
            value={axis.labelPosition ?? "nextTo"}
            onChange={(v) => patchAxis({ labelPosition: v as NonNullable<Axis["labelPosition"]> })}
          >
            {wordOptions([
              ["nextTo", "紧挨坐标轴"],
              ["low", "低"],
              ["high", "高"],
              ["none", "无"],
            ])}
          </WordField>
          <WordField
            label="坐标轴交叉"
            value={axis.crosses ?? "autoZero"}
            onChange={(v) => patchAxis({ crosses: v as NonNullable<Axis["crosses"]>, crossesAt: undefined })}
          >
            {wordOptions([
              ["autoZero", "自动"],
              ["min", "最小值"],
              ["max", "最大值"],
            ])}
          </WordField>
          <WordField
            label="交叉值"
            type="number"
            step="any"
            value={String(axis.crossesAt ?? "")}
            onChange={(v) => patchAxis({ crossesAt: num(v) ?? undefined, crosses: undefined })}
          />
        </fieldset>
      )}
      <fieldset>
        <legend>图表文字</legend>
        <WordField label="文字位置" value={styleKey} onChange={(v) => selectStyle(v as StyleKey)}>
          {wordOptions([
            ["textStyle", "所有文字"],
            ["titleStyle", "标题"],
            ["legendStyle", "图例"],
            ["labelStyle", "数据标签"],
            ["axis", "当前坐标轴"],
          ])}
        </WordField>
        <WordField
          label="文字字体"
          value={style.fonts?.eastAsia ?? style.fonts?.ascii ?? ""}
          onChange={(v) => patchText({ fonts: v ? { ascii: v, eastAsia: v, hAnsi: v, cs: v } : undefined })}
        />
        <WordField
          label="文字大小 (pt)"
          type="number"
          step="any"
          min={1}
          max={4000}
          value={String(style.fontSize ?? "")}
          onChange={(v) => patchText({ fontSize: num(v) ?? undefined })}
        />
        <WordField
          label="文字颜色"
          type="color"
          value={style.color && style.color !== "auto" ? style.color : "#000000"}
          onChange={(color) => patchText({ color })}
        />
        <WordFlag label="文字加粗" checked={style.bold ?? false} onChange={(bold) => patchText({ bold })} />
        <WordFlag label="文字倾斜" checked={style.italic ?? false} onChange={(italic) => patchText({ italic })} />
      </fieldset>
      <fieldset>
        <legend>图表选项</legend>
        <WordField
          label="数字格式"
          value={chart.numberFormat ?? ""}
          onChange={(numberFormat) => patch({ numberFormat })}
        />
        <WordField
          label="空单元格显示为"
          value={chart.blankAs ?? "gap"}
          onChange={(v) => patch({ blankAs: v as NonNullable<EditableChart["blankAs"]> })}
        >
          {wordOptions([
            ["gap", "空距"],
            ["zero", "零值"],
            ["span", "直线连接"],
          ])}
        </WordField>
        {chart.kind === "scatter" && (
          <WordField
            label="散点图样式"
            value={chart.scatterStyle ?? "marker"}
            onChange={(v) => patch({ scatterStyle: v as NonNullable<EditableChart["scatterStyle"]> })}
          >
            {wordOptions(["marker", "line", "lineMarker", "smooth", "smoothMarker"].map((v) => [v, v]))}
          </WordField>
        )}
        {circular && (
          <WordField
            label="第一扇区角度"
            type="number"
            min={0}
            max={360}
            value={String(chart.firstSliceAngle ?? 0)}
            onChange={(v) => patch({ firstSliceAngle: Number(v) })}
          />
        )}
        {chart.kind === "doughnut" && (
          <WordField
            label="圆环内径 (%)"
            type="number"
            min={10}
            max={90}
            value={String(chart.holeSize ?? 50)}
            onChange={(v) => patch({ holeSize: Number(v) })}
          />
        )}
        {(kind === "column" || kind === "bar") && (
          <>
            <WordField
              label="分组"
              value={chart.grouping ?? "clustered"}
              onChange={(v) => patch({ grouping: v as NonNullable<EditableChart["grouping"]> })}
            >
              {wordOptions([
                ["standard", "标准"],
                ["clustered", "簇状"],
                ["stacked", "堆积"],
                ["percentStacked", "百分比堆积"],
              ])}
            </WordField>
            <WordField
              label="间隙宽度 (%)"
              type="number"
              min={0}
              max={500}
              value={String(chart.gapWidth ?? 150)}
              onChange={(v) => patch({ gapWidth: Number(v) })}
            />
            <WordField
              label="系列重叠 (%)"
              type="number"
              min={-100}
              max={100}
              value={String(chart.overlap ?? 0)}
              onChange={(v) => patch({ overlap: Number(v) })}
            />
          </>
        )}
      </fieldset>
    </div>
  );
}

export function WordChartDialog({ runtime: r }: { runtime: WordWorkbenchRuntime }): ReactElement {
  const [chart, change] = useState<EditableChart>(() => initialWordChart());
  const insert = async () => {
    const p = wordParityPoint(r);
    if (!chart.series.length) throw new DocumentError("InvalidOperation", "图表需要数据系列。");
    const id = await r.editor.session.insertWordDrawing(p, p.offset, {
      geometry: { x: 0, y: 0, width: 324, height: 210, rotation: 0, flipH: false, flipV: false },
      layout: { mode: "inline" },
      object: { kind: "chart", chart },
    });
    r.drawing.select([id]);
  };
  return (
    <WordDialogFrame runtime={r} slot="insert-chart" title="插入图表" onSubmit={insert}>
      <WordChartFields chart={chart} onChange={change} />
    </WordDialogFrame>
  );
}
