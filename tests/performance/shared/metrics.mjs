import { arch, cpus, platform, release } from "node:os";
import { execFileSync } from "node:child_process";

export function fingerprint(options, chromiumVersion) {
  return {
    schemaVersion: 2,
    profile: options.quick ? "quick" : "full",
    gitSha: execFileSync("git", ["rev-parse", "HEAD"], { encoding: "utf8" }).trim(),
    dirty: Boolean(execFileSync("git", ["status", "--porcelain"], { encoding: "utf8" }).trim()),
    recordedAt: new Date().toISOString(),
    os: platform(),
    osRelease: release(),
    arch: arch(),
    cpu: cpus()[0].model,
    nodeVersion: process.version,
    chromiumVersion,
    viewport: { width: 1440, height: 1120 },
    dpr: 1,
    cpuThrottle: options.cpuThrottle,
    tier: options.tier,
    fixtureSeed: options.seed,
    headed: options.headed,
    runs: options.runs,
  };
}
export function filename(meta) {
  const cpu = meta.cpu
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-|-$/g, "");
  return (
    [meta.os, meta.arch, cpu, meta.tier].join("-") +
    (meta.cpuThrottle > 1 ? "-cpu" + meta.cpuThrottle + "x" : "") +
    ".json"
  );
}
function distribution(values) {
  const sorted = [...values].sort((a, b) => a - b);
  const at = (q) => sorted[Math.ceil(sorted.length * q) - 1] ?? null;
  return { count: sorted.length, p50: at(0.5), p95: at(0.95), p99: at(0.99), max: at(1) };
}
export function summarize(sample) {
  const { frames, tasks, inputs, resources } = sample;
  const wheels = sample.wheels ?? [];
  const lastInput = Math.max(sample.start, ...inputs.map((x) => x.start), ...wheels.map((x) => x.start));
  const count = (limit) => frames.filter((ms) => ms > limit).length;
  return {
    ...(sample.coldOpenMs != null && { coldOpenMs: sample.coldOpenMs }),
    elapsedMs: sample.end - sample.start,
    drainMs: sample.end - lastInput,
    wheelCount: wheels.length,
    firstFeedbackMs: distribution(inputs.map((x) => x.firstFeedback).filter(Number.isFinite)),
    keyboardToPaintMs: distribution(
      inputs.filter((x) => ["keydown", "beforeinput", "compositionend"].includes(x.type)).map((x) => x.paint),
    ),
    engineMs: distribution(inputs.map((x) => x.engine)),
    inputToPaintMs: distribution(inputs.map((x) => x.paint)),
    chromeOverheadMs: distribution(inputs.map((x) => Math.max(0, x.paint - x.engine))),
    eventTimingMs: distribution(sample.events.map((x) => x.duration)),
    canvasPaintMs: distribution(sample.canvas),
    raf: distribution(frames),
    jank: {
      minor: count(20),
      visible: count(33.3),
      severe: count(50),
      droppedFraction: frames.length ? count(33.3) / frames.length : 0,
    },
    longTasks: {
      count: tasks.length,
      maxMs: Math.max(0, ...tasks),
      tbtMs: tasks.reduce((sum, ms) => sum + Math.max(0, ms - 50), 0),
    },
    blankFrames: sample.blankFrames ?? 0,
    resources,
  };
}
export function median(values) {
  const first = values.find((v) => v != null);
  if (first == null) return null;
  if (typeof first === "object")
    return Object.fromEntries(Object.keys(first).map((k) => [k, median(values.map((v) => v?.[k]))]));
  const sorted = values.filter(Number.isFinite).sort((a, b) => a - b);
  return (sorted[Math.floor((sorted.length - 1) / 2)] + sorted[Math.floor(sorted.length / 2)]) / 2;
}
export function violations(sample) {
  const failures = [...sample.errors];
  if (sample.resources.hotAssetDigestCalls) failures.push("assetDigest called during interaction");
  if (
    sample.inputs.some(
      (x) => !Number.isFinite(x.engine) || !Number.isFinite(x.paint) || x.engine < 0 || x.paint < x.engine,
    )
  )
    failures.push("Invalid engine or post-commit paint timestamp");
  const slow = sample.inputs.filter((x) => x.paint >= 2000);
  if (slow.length)
    failures.push(
      "Input took at least 2000 ms (" +
        slow.length +
        " events, max " +
        Math.max(...slow.map((x) => x.paint)).toFixed(1) +
        " ms)",
    );
  if (sample.rebuilt) failures.push("Workbench rebuilt the editing surface");
  if (sample.loadedAll) failures.push("Loaded all cold chunks");
  return failures;
}
export function compare(results, baseline) {
  if (results["W-04"]?.exactNavigation) {
    results = { ...results, "W-04-exact": results["W-04"].exactNavigation };
    baseline = { ...baseline, "W-04-exact": baseline["W-04"]?.exactNavigation };
  }
  const rows = [];
  for (const [id, current] of Object.entries(results)) {
    const previous = baseline[id];
    if (!previous) throw Error("No baseline for " + id);
    const fields = [
      "coldOpenMs",
      "jank.droppedFraction",
      "longTasks.tbtMs",
      "longTasks.maxMs",
      ...["inputToPaintMs", "engineMs", "chromeOverheadMs", "raf", "canvasPaintMs", "eventTimingMs"].flatMap(
        (k) => ["p50", "p95", "p99", "max"].map((s) => k + "." + s),
      ),
    ];
    for (const metric of fields) {
      const read = (obj) => metric.split(".").reduce((value, k) => value?.[k], obj);
      const before = read(previous),
        after = read(current);
      if (!Number.isFinite(before) || !Number.isFinite(after)) continue;
      const delta = after - before;
      const dropped = metric === "jank.droppedFraction",
        tbt = metric === "longTasks.tbtMs";
      const regressed = dropped
        ? delta > 0.02 + 1e-12 && current.jank.visible - previous.jank.visible >= 2
        : delta > (tbt ? 25 : 3) && delta > before * (tbt ? 0.2 : 0.15);
      const improved = dropped
        ? -delta > 0.02 + 1e-12 && previous.jank.visible - current.jank.visible >= 2
        : -delta > 3 && -delta > before * 0.15;
      // Event Timing is quantized to 8 ms. Keep the original comparison
      // visible, but do not classify this diagnostic as a core latency.
      const thresholdStatus = regressed ? "REGRESSED" : improved ? "IMPROVED" : "OK";
      rows.push({
        id,
        metric,
        before,
        after,
        delta,
        relative: before ? delta / before : null,
        status: metric.startsWith("eventTimingMs.") ? "REFERENCE" : thresholdStatus,
        thresholdStatus,
      });
    }
  }
  return rows;
}
export function markdown({ meta, results, diff, failures, elapsedSeconds }) {
  const value = (n) => (Number.isFinite(n) ? n.toFixed(2) : "—");
  const pct = (n) => (n == null ? "—" : value(n * 100) + "%");
  return [
    "# 日常工作台基准",
    "",
    [
      meta.cpu,
      meta.tier,
      "v" + meta.schemaVersion + " " + meta.profile,
      meta.runs + " 轮",
      value(elapsedSeconds) + " 秒",
      "Chromium " + meta.chromiumVersion,
      meta.cpuThrottle + "× CPU",
      meta.gitSha + (meta.dirty ? " (dirty)" : ""),
    ].join(" · "),
    "",
    ...Array.from(
      new Set(failures),
      (f) => "- **FAILED** " + f.split("\n")[0] + " × " + failures.filter((x) => x === f).length,
    ),
    "",
    "| 场景 | 冷开 ms | 引擎 P95 ms | 输入至绘制 P95 ms | 差值 P95 ms | 帧 P95 ms | 掉帧率 | TBT ms | DOM 峰值 | 堆变化 MiB |",
    "|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|",
    ...Object.entries(results).map(
      ([id, m]) =>
        "| " +
        [
          id,
          value(m.coldOpenMs),
          value(m.engineMs.p95),
          value(m.inputToPaintMs.p95),
          value(m.chromeOverheadMs.p95),
          value(m.raf.p95),
          pct(m.jank.droppedFraction),
          value(m.longTasks.tbtMs),
          m.resources.peakDom,
          value(m.resources.heapDeltaBytes / 1048576),
        ].join(" | ") +
        " |",
    ),
    "",
    "## 离散输入与连续滚动",
    "",
    "双帧反馈仅供参考。输入至绘制包含引擎排队、工作台同步和随后的双帧。滚轮单独计数。下表时长单位为 ms，末次事件至结束包括探针收尾。各列取实测轮次中位数，单次超限见失败记录。",
    "",
    "| 场景 | 离散事件 | 滚轮 | 双帧反馈 P95 | 键盘与提交 P95 | 输入至绘制最大值 | 场景时长 | 末次事件至结束 | 初始冷正文块 |",
    "|---|---:|---:|---:|---:|---:|---:|---:|---:|",
    ...Object.entries(results).map(
      ([id, m]) =>
        "| " +
        [
          id,
          m.inputToPaintMs.count,
          m.wheelCount,
          value(m.firstFeedbackMs.p95),
          value(m.keyboardToPaintMs.p95),
          value(m.inputToPaintMs.max),
          value(m.elapsedMs),
          value(m.drainMs),
          m.resources.coldBodyChunks,
        ].join(" | ") +
        " |",
    ),
    "",
    ...(results["W-04"]?.exactNavigation
      ? [
          "独立完整分页后，W-04 精确页码跳转输入至绘制 P95 为 " +
            value(results["W-04"].exactNavigation.inputToPaintMs.p95) +
            " ms。",
          "",
        ]
      : []),
    ...(diff.length
      ? [
          "## 基线对比",
          "",
          "| 场景 | 指标 | 基线 | 本次 | 绝对变化 | 相对变化 | 判定 |",
          "|---|---|---:|---:|---:|---:|---|",
          ...diff.map(
            (r) =>
              "| " +
              [
                r.id,
                r.metric,
                value(r.before),
                value(r.after),
                value(r.delta),
                pct(r.relative),
                r.status === "REFERENCE"
                  ? "参考（原阈值 " + r.thresholdStatus + "）"
                  : r.status === "OK"
                    ? "OK"
                    : "**" + r.status + "**",
              ].join(" | ") +
              " |",
          ),
        ]
      : []),
    "",
  ].join("\n");
}
