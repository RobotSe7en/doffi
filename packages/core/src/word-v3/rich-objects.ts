import { type WordChart, WordChartPropertiesSchema } from "../contracts/word-chart.js";
import { WordEquationSchema, type WordMathTree } from "../contracts/word-math.js";
import type { WordMetadata } from "../contracts/word.js";
import type { DeepReadonly } from "../runtime.js";
import { DocumentError } from "../errors.js";
import { parseWordMath, validateWordMath } from "../word-math.js";

export type EditableChart = Omit<WordChart, "native">;
export type WordEquationValue = NonNullable<WordMetadata["equations"]>[number];
export interface EquationInput {
  readonly math: DeepReadonly<WordMathTree> | string;
  readonly display?: WordEquationValue["display"];
  readonly alignment?: WordEquationValue["alignment"];
  readonly fontFamily?: string;
}

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}
/** The typed vectors are authoritative. Native parts are retained only
 * from the previous package, never accepted from an editing command. */
export function editedChart(
  input: DeepReadonly<Partial<EditableChart>>,
  original?: DeepReadonly<WordChart>,
  replace = true,
): WordChart {
  const { native, ...base } = original ?? {};
  const chart = WordChartPropertiesSchema.parse({ ...(replace ? {} : base), ...input });
  const { series, categories, kind } = chart;
  if (!categories.length || new Set(series.map((s) => s.seriesId)).size !== series.length)
    fail("图表需包含分类和唯一的数据系列。");
  for (const item of series) {
    if (
      item.values.length !== categories.length ||
      (item.xValues && item.xValues.length !== categories.length) ||
      (item.pointColors && item.pointColors.length > categories.length)
    )
      fail("系列长度应与分类一致。");
    if (kind === "combo" && !item.kind) fail("请选择组合图的系列类型。");
    if ((kind === "scatter" || (kind === "combo" && item.kind === "scatter")) && !item.xValues)
      fail("散点图需要 X 值。");
  }
  for (const [min, max] of [
    [chart.minimum, chart.maximum],
    [chart.xMinimum, chart.xMaximum],
    [chart.secondaryMinimum, chart.secondaryMaximum],
    [chart.secondaryXMinimum, chart.secondaryXMaximum],
  ])
    if (min !== undefined && max !== undefined && min >= max) fail("坐标轴最大值应大于最小值。");
  if (kind === "combo" && series.some((s) => s.kind === "bar") && !series.every((s) => s.kind === "bar"))
    fail("条形图只能和条形系列组合。");
  for (const axis of ["primary", "secondary"]) {
    const members = series.filter((s) => (s.axis ?? "primary") === axis);
    const scatter = kind === "scatter" || members.some((s) => s.kind === "scatter");
    if (kind === "combo" && scatter && members.some((s) => s.kind !== "scatter"))
      fail("请将散点系列与分类系列分配到不同坐标轴。");
    const crossing = (axis === "primary" ? chart.axes?.value : chart.axes?.secondaryValue)?.crossesAt;
    if (!scatter && crossing !== undefined && !Number.isInteger(crossing)) fail("分类轴交叉点应为整数。");
  }
  return native ? { ...chart, native: native as WordChart["native"] } : chart;
}

export function equationValue(nodeId: string, input: EquationInput, existing?: WordEquationValue): WordEquationValue {
  const { math, ...options } = input;
  const tree = typeof math === "string" ? parseWordMath(math) : math;
  const value = WordEquationSchema.parse({ display: "inline", ...existing, ...options, ...tree, nodeId });
  validateWordMath(value);
  if (
    value.nodes.find((node) => node.mathId === value.rootMathId)?.kind === "equationGroup" &&
    value.display !== "block"
  )
    fail("公式组需要独立显示。");
  return value;
}
