import type { DeepReadonly, PresentationChart, PresentationDataSet, SourceStyleResolver } from "@doffi/core";
import { chartThemePalette } from "../../chart.js";
import { resolvedColor } from "../../drawing/appearance.js";
import { chartCategoryAxis, chartValueFraction, chartValueScale } from "../../chart-axis.js";
import { clipChartValueSegment } from "../../chart-clipping.js";
export interface PresentationV3ChartThumbnailPlan {
  readonly kind: "column" | "line" | "pie";
  readonly bars: readonly { readonly x: number; readonly y: number; readonly width: number; readonly height: number; readonly series: number }[];
  readonly lines: readonly { readonly x1: number; readonly y1: number; readonly x2: number; readonly y2: number; readonly series: number }[];
  readonly slices: readonly { readonly cx: number; readonly cy: number; readonly radius: number; readonly from: number; readonly to: number; readonly index: number }[];
}
/** Low-resolution navigation geometry shares the chart renderer's first-party
 * scale, category placement and value clipping; it preserves the chart family. */
export function planPresentationV3ChartThumbnail(chart: DeepReadonly<PresentationChart>, data: DeepReadonly<PresentationDataSet>, width: number, height: number): PresentationV3ChartThumbnailPlan {
  const bars: { x: number; y: number; width: number; height: number; series: number }[] = [], lines: { x1: number; y1: number; x2: number; y2: number; series: number }[] = [], slices: { cx: number; cy: number; radius: number; from: number; to: number; index: number }[] = [];
  if (chart.kind === "pie") {
    const values = data.series[0]?.values ?? [], maximum = Math.max(0, ...values.map(value => Math.max(0, value ?? 0))), sum = maximum ? values.reduce<number>((total, value) => total + Math.max(0, value ?? 0) / maximum, 0) : 0; let angle = (chart.firstSliceAngle ?? 0) * Math.PI / 180 - Math.PI / 2;
    if (sum) values.forEach((value, index) => { if (value === null || value <= 0) return; const to = angle + value / maximum / sum * Math.PI * 2; slices.push({ cx: width / 2, cy: height / 2, radius: Math.max(0, Math.min(width, height) / 2 - 4), from: angle, to, index }); angle = to; });
  } else if (data.categories.length) {
    const left = 10, top = 5, plotWidth = Math.max(1, width - 15), plotHeight = Math.max(1, height - 15), scale = chartValueScale(chart, data.series), category = chartCategoryAxis(data.categories.length, left, plotWidth, chart.kind === "column", !!chart.reverseCategories), y = (value: number): number => top + (chart.reverseValues ? chartValueFraction(value, scale.minimum, scale.maximum) : 1 - chartValueFraction(value, scale.minimum, scale.maximum)) * plotHeight;
    const baseline = y(Math.max(scale.minimum, Math.min(scale.maximum, 0))), slot = category.interval * .7 / Math.max(1, data.series.length);
    data.series.forEach((series, index) => {
      let previous: { x: number; value: number } | undefined;
      series.values.forEach((value, point) => {
        if (value === null) { previous = undefined; return; }
        const x = category.position(point);
        if (chart.kind === "column") { const pointY = y(Math.max(scale.minimum, Math.min(scale.maximum, value))); bars.push({ x: x - category.interval * .35 + index * slot, y: Math.min(baseline, pointY), width: slot * .9, height: Math.abs(pointY - baseline), series: index }); }
        else { if (previous) { const clipped = clipChartValueSegment(previous, { x, value }, scale.minimum, scale.maximum, 0, 1); if (clipped) lines.push({ x1: clipped[0].x, y1: top + (chart.reverseValues ? clipped[0].fraction : 1 - clipped[0].fraction) * plotHeight, x2: clipped[1].x, y2: top + (chart.reverseValues ? clipped[1].fraction : 1 - clipped[1].fraction) * plotHeight, series: index }); } previous = { x, value }; }
      });
    });
  }
  return { kind: chart.kind, bars, lines, slices };
}
/** Resolve automatic accents without building slide DOM or inheriting the
 * frame's background as the fill of every series. */
export function thumbnailChartPalette(document: Document, chart: DeepReadonly<PresentationChart>, data: DeepReadonly<PresentationDataSet>,
  resolver: SourceStyleResolver, frame: ReturnType<SourceStyleResolver["get"]>): readonly string[] {
  const paint = (css: typeof frame) => ({ color: css.color ?? "#000", getPropertyValue: (key: string) => css[key] ?? "" });
  const accents = chartThemePalette(document, paint(frame));
  if (!chart.seriesStyles?.length) return accents;
  const classes = new Map(chart.seriesStyles.map(s => [s.seriesId, s.cssClass]));
  const prefix = chart.kind === "line" ? "--office-line" : "--office-fill";
  const colors = data.series.map(({ seriesId }) => {
    const name = classes.get(seriesId);
    if (!name) return undefined;
    const own = resolver.specifiedClass(name);
    if (own[prefix + "-kind"] === "none") return "transparent";
    if (!own[prefix + "-color"]) return undefined;
    return resolvedColor(document, paint(resolver.classStyle(name, frame)), prefix);
  });
  if (chart.kind === "pie") return colors[0] ? [colors[0]] : accents;
  return colors.map((color, index) => color ?? accents[index % accents.length]!);
}
export function paintPresentationV3ChartThumbnail(context: CanvasRenderingContext2D, plan: PresentationV3ChartThumbnailPlan, width: number, height: number, palette: readonly string[]): void {
  if (plan.kind !== "pie") { context.strokeStyle = "#777"; context.lineWidth = 1; context.beginPath(); context.moveTo(10, 5); context.lineTo(10, height - 10); context.lineTo(width - 5, height - 10); context.stroke(); }
  for (const bar of plan.bars) { context.fillStyle = palette[bar.series % palette.length]!; context.fillRect(bar.x, bar.y, bar.width, bar.height); }
  for (const line of plan.lines) { context.strokeStyle = palette[line.series % palette.length]!; context.lineWidth = 2; context.beginPath(); context.moveTo(line.x1, line.y1); context.lineTo(line.x2, line.y2); context.stroke(); }
  for (const slice of plan.slices) { context.fillStyle = palette[slice.index % palette.length]!; context.beginPath(); context.moveTo(slice.cx, slice.cy); context.arc(slice.cx, slice.cy, slice.radius, slice.from, slice.to); context.closePath(); context.fill(); }
}
