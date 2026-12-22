import { describe, expect, it } from "vitest";
import { planPresentationV3ChartThumbnail } from "../../../packages/render/src/presentation/stage/chart-thumbnail.js";
const data = { dataSetId: "data", categories: ["甲", "乙", "丙"], series: [{ seriesId: "a", name: "A", values: [10, 20, 30] }, { seriesId: "b", name: "B", values: [30, 10, 20] }] };
const chart = { chartId: "chart", nodeId: "object", dataSetId: "data", legend: "none" as const, showLabels: false };
describe("presentation v3 chart-family thumbnails", () => {
  it("keeps multiple-series columns as bars", () => { const plan = planPresentationV3ChartThumbnail({ ...chart, kind: "column" }, data, 200, 100); expect(plan.bars).toHaveLength(6); expect(plan.lines).toHaveLength(0); expect(plan.slices).toHaveLength(0); });
  it("renders line series as clipped segments and honors null gaps", () => { const plan = planPresentationV3ChartThumbnail({ ...chart, kind: "line" }, { ...data, series: [{ ...data.series[0]!, values: [10, null, 30] }, data.series[1]!] }, 200, 100); expect(plan.bars).toHaveLength(0); expect(plan.lines).toHaveLength(2); expect(plan.lines.every(line => line.series === 1)).toBe(true); });
  it("preserves pie sectors and the initial native slice angle", () => { const plan = planPresentationV3ChartThumbnail({ ...chart, kind: "pie", firstSliceAngle: 90 }, { ...data, series: [data.series[0]!] }, 200, 100); expect(plan.slices).toHaveLength(3); expect(plan.bars).toHaveLength(0); expect(plan.lines).toHaveLength(0); expect(plan.slices[0]!.from).toBe(0); expect(plan.slices[2]!.to).toBeCloseTo(Math.PI * 2); });
});
