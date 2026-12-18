import { expect, it } from "vitest";
import { compare, median, summarize, violations, filename } from "../shared/metrics.mjs";

const sample = {
  inputs: [
    { engine: 17, paint: 25 },
    { engine: 16, paint: 15 },
  ],
  frames: [20, 20.1, 33.3, 33.4, 50, 51],
  tasks: [51, 75],
  resources: { hotAssetDigestCalls: 0 },
  events: [],
  canvas: [],
  errors: [],
};
it("keeps input samples paired and uses strict frame boundaries", () => {
  expect(summarize(sample)).toMatchObject({
    jank: { minor: 5, visible: 3, severe: 1, droppedFraction: 0.5 },
    chromeOverheadMs: { p50: 0, max: 8 },
    longTasks: { count: 2, tbtMs: 26, maxMs: 75 },
  });
  expect(median([{ x: 1 }, { x: 2 }, { x: 100 }])).toEqual({ x: 2 });
  expect(median([10, 20])).toBe(15);
  expect(filename({ os: "darwin", arch: "arm64", cpu: "Apple M5", tier: "ultra", cpuThrottle: 4 })).toBe(
    "darwin-arm64-apple-m5-ultra-cpu4x.json",
  );
});
it("checks individual samples even when the median passes", () => {
  expect(
    violations({
      ...sample,
      inputs: [{ engine: 0, paint: 2000 }],
      resources: { hotAssetDigestCalls: 1 },
      rebuilt: true,
      loadedAll: true,
    }),
  ).toHaveLength(4);
  expect(violations(sample)).toEqual(["Invalid engine or post-commit paint timestamp"]);
  expect(violations({ ...sample, inputs: [{ engine: 16, paint: 17 }] })).toEqual([]);
});
it("requires both regression thresholds and a matching scenario", () => {
  const metric = (p95: number, tbtMs: number, droppedFraction: number, visible: number) => ({
    W: { engineMs: { p95 }, longTasks: { tbtMs }, jank: { droppedFraction, visible } },
  });
  const baseline = metric(20, 125, 0.1, 10);
  const status = (...args: Parameters<typeof metric>) =>
    compare(metric(...args), baseline).map((r) => r.status);
  expect(status(23, 150, 0.12, 12)).toEqual(["OK", "OK", "OK"]);
  expect(status(24, 151, 0.121, 12)).toEqual(["REGRESSED", "REGRESSED", "REGRESSED"]);
  expect(status(16, 125, 0.15, 11)).toEqual(["OK", "OK", "IMPROVED"]);
  expect(() => compare(baseline, {})).toThrow(/baseline/);
});

it("retains the original delta for quantized Event Timing without gating the reference", () => {
  const metrics = (max: number) => ({ W: { eventTimingMs: { max }, inputToPaintMs: { max } } });
  expect(compare(metrics(40), metrics(32))).toMatchObject([
    { metric: "inputToPaintMs.max", status: "REGRESSED" },
    { metric: "eventTimingMs.max", status: "REFERENCE", thresholdStatus: "REGRESSED" },
  ]);
});
