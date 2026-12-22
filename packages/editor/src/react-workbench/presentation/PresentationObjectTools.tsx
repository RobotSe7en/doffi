import { pictureCrop } from "../../editors/presentation/picture.js";
import { useRef, type ReactElement } from "react";
import type {
  PresentationChart,
  PresentationTableCellEdit,
  PresentationListOptions,
  SlideChunkView,
} from "@doffi/core";
import type { PresentationRuntime } from "./presentation-runtime.js";

interface Props {
  readonly runtime: PresentationRuntime;
  readonly view: SlideChunkView;
  readonly nodeId: string;
  readonly disabled: boolean;
}

export function PresentationObjectTools({ runtime, view, nodeId, disabled }: Props): ReactElement | null {
  const ref = useRef<HTMLFieldSetElement>(null),
    object = view.objects.find((o) => o.nodeId === nodeId);
  if (!object) return null;
  const { chunkId } = view,
    target = { nodeId, chunkId },
    { session } = runtime.editor;
  const field = (name: string) => ref.current!.querySelector<HTMLInputElement>('[name="' + name + '"]')!;
  const val = (name: string) => field(name).value;
  const num = (name: string) => field(name).valueAsNumber;
  const check = (name: string) => field(name).checked;
  const choices = (name: string, label: string, values: readonly string[], initial?: string) => (
    <label>
      {label}
      <select name={name} defaultValue={initial}>
        {values.map((v) => (
          <option key={v}>{v}</option>
        ))}
      </select>
    </label>
  );
  const number = (name: string, label: string, initial: number, min = 0, max?: number) => (
    <label>
      {label}
      <input type="number" step="any" min={min} max={max} name={name} defaultValue={initial} />
    </label>
  );
  const color = (name: string, label: string, initial = "#4472c4") => (
    <label>
      {label}
      <input type="color" name={name} defaultValue={initial} />
    </label>
  );
  const toggle = (name: string, label: string, initial = false) => (
    <label>
      <input type="checkbox" name={name} defaultChecked={initial} />
      {label}
    </label>
  );
  const action = (label: string, work: () => Promise<unknown>) => (
    <button type="button" onClick={() => void runtime.run(work).catch(runtime.report)}>
      {label}
    </button>
  );
  const direction = () =>
    (["horizontal", "vertical", "vertical270"] as const)[
      field("direction").value === "横排" ? 0 : val("direction") === "竖排" ? 1 : 2
    ]!;
  const dash = () => val("dash") as "solid" | "dot" | "dash" | "dashDot" | "lgDash";
  const connector = (endpoint: "start" | "end") => {
    if (object.kind !== "connector") return null;
    const start = endpoint === "start",
      label = start ? "起点" : "终点";
    return (
      <div>
        <label>
          {label}
          <select name={endpoint} defaultValue={(start ? object.startNodeId : object.endNodeId) ?? ""}>
            <option value="">自由端点</option>
            {view.objects
              .filter((o) => o.nodeId !== nodeId && o.kind !== "connector")
              .map((o) => (
                <option key={o.nodeId} value={o.nodeId}>
                  {o.name ?? o.nodeId}
                </option>
              ))}
          </select>
        </label>
        {number(endpoint + "Site", "连接点编号", (start ? object.startSite : object.endSite) ?? 0)}
        {action("更新" + label, () =>
          !val(endpoint)
            ? session.unbindConnector(target, endpoint)
            : session.bindConnector(
                target,
                start
                  ? { startNodeId: val(endpoint), startSite: num("startSite") }
                  : { endNodeId: val(endpoint), endSite: num("endSite") },
              ),
        )}
      </div>
    );
  };
  const cell = runtime.state?.activeTableCell,
    row = cell?.row ?? 0,
    column = cell?.column ?? 0;
  const rowNode = cell?.tableNodeId === nodeId && view.nodes.get(cell.cellNodeId)?.parentId;
  const rowStyle = rowNode ? view.nodes.get(rowNode)?.attributes.style : undefined;
  const rowHeight = Number(/(?:^|;)\s*height:\s*([\d.]+)pt/.exec(rowStyle ?? "")?.[1] ?? 36);
  const picture = object.kind === "image" ? pictureCrop(view.nodes.get(nodeId)!) : undefined;
  const chart =
    object.kind === "chart"
      ? (view.records.charts as unknown as PresentationChart[]).find((c) => c.chartId === object.chartId)
      : undefined;
  const stroke = () => ({ color: val("line"), width: num("width"), dash: dash() });
  return (
    <fieldset disabled={disabled} ref={ref} style={{ minWidth: 0, border: 0, margin: 0, padding: 0 }}>
      {(object.kind === "text" || object.kind === "geometry") && (
        <details>
          <summary>文本框与列表</summary>
          {choices(
            "direction",
            "文字方向",
            ["横排", "竖排", "旋转 270°"],
            object.text?.direction === "vertical"
              ? "竖排"
              : object.text?.direction === "vertical270"
                ? "旋转 270°"
                : "横排",
          )}
          {number("columns", "分栏数", object.text?.columns ?? 1, 1, 16)}
          {number("gap", "栏间距 (pt)", object.text?.columnSpacing ?? 0)}
          {action("应用文本布局", () =>
            session.setTextBoxProperties(target, {
              direction: direction(),
              columns: num("columns"),
              columnSpacing: num("gap"),
            }),
          )}
          {choices("list", "列表", ["编号", "项目符号", "无"])}
          {choices("numbering", "编号格式", [
            "arabicPeriod",
            "arabicParenR",
            "arabicParenBoth",
            "romanUcPeriod",
            "romanLcPeriod",
            "alphaUcPeriod",
            "alphaLcPeriod",
            "arabicPlain",
          ])}
          {choices("symbol", "项目符号", ["•", "◦", "◆", "✓", "–"])}
          {number("start", "起始编号", 1, 1, 32767)}
          {number("level", "列表级别", 1, 1, 9)}
          {number("indent", "左缩进 (pt)", 18)}
          {number("hanging", "悬挂 (pt)", 12)}
          {action("应用列表格式", () =>
            session.applyAtomicEdits([
              {
                kind: "setParagraphList",
                target,
                paragraphIndices: "all",
                listKind: val("list") === "编号" ? "number" : val("list") === "项目符号" ? "bullet" : "none",
                level: num("level") - 1,
                listOptions: {
                  numbering: val("numbering") as NonNullable<PresentationListOptions["numbering"]>,
                  bullet: val("symbol"),
                  start: num("start"),
                  indent: num("indent"),
                  hanging: num("hanging"),
                },
              },
            ]),
          )}
        </details>
      )}
      {object.kind === "connector" && (
        <details open>
          <summary>端点绑定</summary>
          {connector("start")}
          {connector("end")}
          {action("解绑两端", () => session.unbindConnector(target, "both"))}
        </details>
      )}
      {picture && (
        <details key={[picture.left, picture.top, picture.right, picture.bottom].join(",")}>
          <summary>裁剪与相对缩放</summary>
          {number("left", "左裁剪 (%)", picture.left * 100, 0, 99)}
          {number("top", "上裁剪 (%)", picture.top * 100, 0, 99)}
          {number("right", "右裁剪 (%)", picture.right * 100, 0, 99)}
          {number("bottom", "下裁剪 (%)", picture.bottom * 100, 0, 99)}
          {number("sx", "宽度比例 (%)", 100, 1, 10000)}
          {number("sy", "高度比例 (%)", 100, 1, 10000)}
          {action("应用图片格式", () =>
            session.setAppearance(target, {
              crop: {
                left: num("left") / 100,
                top: num("top") / 100,
                right: num("right") / 100,
                bottom: num("bottom") / 100,
              },
              scale: { x: num("sx") / 100, y: num("sy") / 100 },
            }),
          )}
        </details>
      )}
      {["text", "geometry", "connector"].includes(object.kind) && (
        <details>
          <summary>填充、线条与阴影</summary>
          {choices("paint", "填充类型", ["纯色", "渐变", "主题色", "无填充"])}
          {color("solid", "起始色")}
          {color("endColor", "终点色", "#ffffff")}
          {number("angle", "渐变角度", 90, -360, 360)}
          {number("opacity", "透明度 (%)", 0, 0, 100)}
          {choices("theme", "关联主题", [
            "accent1",
            "accent2",
            "accent3",
            "accent4",
            "accent5",
            "accent6",
            "dk1",
            "lt1",
          ])}
          {action("应用填充", () => {
            const opacity = 1 - num("opacity") / 100;
            return session.setAppearance(target, {
              fill:
                val("paint") === "无填充"
                  ? { kind: "none" }
                  : val("paint") === "渐变"
                    ? {
                        kind: "gradient",
                        angle: num("angle"),
                        stops: [
                          { position: 0, color: val("solid"), opacity },
                          { position: 1, color: val("endColor"), opacity },
                        ],
                      }
                    : {
                        kind: "solid",
                        color: val("paint") === "主题色" ? "theme:" + val("theme") : val("solid"),
                        opacity,
                      },
            });
          })}
          {color("line", "线条颜色")}
          {number("width", "线宽 (pt)", 1)}
          {choices("dash", "虚线", ["solid", "dot", "dash", "dashDot", "lgDash"])}
          {toggle("themedLine", "线条使用关联主题色")}
          {number("alpha", "线条透明度 (%)", 0, 0, 100)}
          {action("应用线条", () =>
            session.setAppearance(target, {
              stroke: {
                ...stroke(),
                color: check("themedLine") ? "theme:" + val("theme") : val("line"),
                opacity: 1 - num("alpha") / 100,
              },
            }),
          )}
          {action("无轮廓", () => session.setAppearance(target, { stroke: null }))}
          {color("shadow", "阴影颜色", "#000000")}
          {number("distance", "距离 (pt)", 4)}
          {number("blur", "模糊 (pt)", 3)}
          {number("bearing", "阴影角度", 45, -360, 360)}
          {number("shadowAlpha", "阴影透明度 (%)", 55, 0, 100)}
          {action("应用阴影", () =>
            session.setAppearance(target, {
              shadow: {
                color: val("shadow"),
                opacity: 1 - num("shadowAlpha") / 100,
                direction: num("bearing"),
                distance: num("distance"),
                blur: num("blur"),
              },
            }),
          )}
          {action("移除阴影", () => session.setAppearance(target, { shadow: null }))}
        </details>
      )}
      {object.kind === "table" && (
        <details>
          <summary>单元格与表格样式</summary>
          <p>
            第 {row + 1} 行，第 {column + 1} 列
          </p>
          {number("colWidth", "列宽 (pt)", object.grid[column]!, 1)}
          {number("rowHeight", "行高 (pt)", rowHeight, 1)}
          {action("应用行列尺寸", () =>
            session.setTableCellProperties(target, row, column, {
              width: num("colWidth"),
              height: num("rowHeight"),
            }),
          )}
          {choices("direction", "文字方向", ["横排", "竖排", "旋转 270°"])}
          {choices("align", "水平对齐", ["left", "center", "right", "justify"])}
          {choices("vertical", "垂直对齐", ["top", "middle", "bottom"])}
          {action("应用单元格对齐", () =>
            session.setTableCellProperties(target, row, column, {
              direction: direction(),
              align: val("align") as NonNullable<PresentationTableCellEdit["align"]>,
              vertical: val("vertical") as NonNullable<PresentationTableCellEdit["vertical"]>,
            }),
          )}
          {color("fill", "底纹", "#edf2fb")}
          {action("单元格填充", () =>
            session.setTableCellProperties(target, row, column, { fill: { kind: "solid", color: val("fill") } }),
          )}
          {action("表格填充", () =>
            session.setTableCellProperties(target, row, column, {
              tableFill: { kind: "solid", color: val("fill") },
            }),
          )}
          {color("line", "边框颜色")}
          {number("width", "边框宽度 (pt)", 1)}
          {choices("dash", "边框线型", ["solid", "dot", "dash", "dashDot", "lgDash"])}
          {choices("edge", "边框位置", ["四周", "左上至右下", "左下至右上", "清除斜线"])}
          {action("应用边框", () =>
            session.setTableCellProperties(target, row, column, {
              borders:
                val("edge") === "四周"
                  ? { top: stroke(), left: stroke(), bottom: stroke(), right: stroke() }
                  : val("edge") === "清除斜线"
                    ? { down: null, up: null }
                    : val("edge") === "左上至右下"
                      ? { down: stroke() }
                      : { up: stroke() },
            }),
          )}
          {toggle("firstRow", "标题行")}
          {toggle("lastRow", "汇总行")}
          {toggle("firstCol", "第一列")}
          {toggle("lastCol", "最后一列")}
          {toggle("bandRow", "镶边行")}
          {toggle("bandCol", "镶边列")}
          {action("应用表格样式", () =>
            session.setTableCellProperties(target, row, column, {
              options: {
                firstRow: check("firstRow"),
                lastRow: check("lastRow"),
                firstCol: check("firstCol"),
                lastCol: check("lastCol"),
                bandRow: check("bandRow"),
                bandCol: check("bandCol"),
              },
            }),
          )}
        </details>
      )}
      {chart && (
        <details>
          <summary>图表设计和坐标轴</summary>
          <label>
            图表标题
            <input
              name="chartTitle"
              defaultValue={view.nodes.get(chart.titleNodeId ?? "")?.text ?? chart.title ?? ""}
            />
          </label>
          {choices("kind", "图表类型", ["column", "line", "pie"], chart.kind)}
          {choices("legend", "图例位置", ["none", "left", "right", "top", "bottom"], chart.legend)}
          {toggle("labels", "显示数据标签", chart.showLabels)}
          {toggle("x", "显示分类轴", chart.showCategoryAxis !== false)}
          {toggle("y", "显示数值轴", chart.showValueAxis !== false)}
          {toggle("grid", "显示网格线", chart.showMajorGridlines ?? !!chart.gridCssClass)}
          {toggle("reverseX", "逆序分类", chart.reverseCategories)}
          {toggle("reverseY", "逆序数值", chart.reverseValues)}
          {toggle("valueLabel", "标签包含数值", chart.labelContents?.includes("value") ?? true)}
          {toggle("categoryLabel", "标签包含分类", chart.labelContents?.includes("category"))}
          {toggle("seriesLabel", "标签包含系列", chart.labelContents?.includes("series"))}
          {(["minimum", "maximum", "majorUnit"] as const).map((key, i) => (
            <label key={key}>
              {["最小值", "最大值", "主要单位"][i]}
              <input name={key} type="number" step="any" defaultValue={chart[key]} placeholder="自动" />
            </label>
          ))}
          {number("gap", "间隙宽度", chart.gapWidth ?? 150, 0, 500)}
          {number("slice", "第一扇区角度", chart.firstSliceAngle ?? 0, 0, 360)}
          {action("应用图表设计", () =>
            session.setChartAppearance(chunkId, chart.chartId, {
              kind: val("kind") as PresentationChart["kind"],
              ...(val("chartTitle") !== (view.nodes.get(chart.titleNodeId ?? "")?.text ?? chart.title ?? "")
                ? { title: val("chartTitle") }
                : {}),
              reverseCategories: check("reverseX"),
              reverseValues: check("reverseY"),
              labelContents: (["value", "category", "series"] as const).filter((key) => check(key + "Label")),
              ...(val("minimum") ? { minimum: num("minimum") } : {}),
              ...(val("maximum") ? { maximum: num("maximum") } : {}),
              ...(val("majorUnit") ? { majorUnit: num("majorUnit") } : {}),
              legend: val("legend") as PresentationChart["legend"],
              showLabels: check("labels"),
              showCategoryAxis: check("x"),
              showValueAxis: check("y"),
              showMajorGridlines: check("grid"),
              gapWidth: num("gap"),
              firstSliceAngle: num("slice"),
            }),
          )}
        </details>
      )}
    </fieldset>
  );
}
