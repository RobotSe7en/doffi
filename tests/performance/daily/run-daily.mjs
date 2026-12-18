import { parseArgs } from "node:util";
import { performance } from "node:perf_hooks";
import { resolve } from "node:path";
import { cachedFixture } from "../shared/fixture-cache.mjs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { runRounds } from "./rounds.mjs";
import { serve, openBrowser } from "../shared/browser.mjs";
import { seed } from "../shared/fixtures.mjs";
import {
  compare,
  filename,
  fingerprint,
  markdown,
  median,
  summarize,
  violations,
} from "../shared/metrics.mjs";
import { actions } from "./actions.mjs";
import { word } from "./word.mjs";
import { excel } from "./excel.mjs";
import { ppt } from "./ppt.mjs";

const formats = { word: [word, "W", 26], excel: [excel, "X", 22], ppt: [ppt, "P", 20] };
const { values: args } = parseArgs({
  options: {
    tier: { type: "string", default: "standard" },
    only: { type: "string" },
    scenario: { type: "string" },
    runs: { type: "string" },
    quick: { type: "boolean", default: false },
    "cpu-throttle": { type: "string", default: "1" },
    headed: { type: "boolean", default: false },
    "save-baseline": { type: "boolean" },
    compare: { type: "string" },
    "fail-on-regression": { type: "boolean" },
    list: { type: "boolean" },
  },
});
const { tier, headed } = args,
  runs = Number(args.runs ?? (args.quick ? 1 : 3)),
  cpuThrottle = Number(args["cpu-throttle"]);
if (
  !["standard", "heavy", "ultra"].includes(tier) ||
  !Number.isSafeInteger(runs) ||
  runs < 1 ||
  !Number.isFinite(cpuThrottle) ||
  cpuThrottle < 1
)
  throw Error("Invalid tier, runs or CPU rate");
if (args.only && !Object.hasOwn(formats, args.only)) throw Error("--only word|excel|ppt");
if (args["fail-on-regression"] && !args.compare) throw Error("--fail-on-regression requires --compare");
if (tier === "ultra" && !args.only && !args.scenario) args.only = "word";
if (args.quick && (args.compare || args["save-baseline"] || runs !== 1))
  throw Error("--quick is a single diagnostic round without baseline I/O");
const ids = Object.entries(formats).flatMap(([name, [, prefix, n]]) =>
  args.only && name !== args.only
    ? []
    : Array.from({ length: n }, (_, i) => prefix + "-" + String(i + 1).padStart(2, "0")),
);
const ultraCore = ["W-01", "W-02", "W-03", "W-04", "W-08", "W-12", "W-14", "W-17", "W-25", "W-26"];
const selected =
  args.scenario?.split(",") ?? (args.quick && tier === "ultra" && args.only === "word" ? ultraCore : ids);
for (const id of selected) if (!ids.includes(id)) throw Error("Invalid scenario for selected format: " + id);
if (args.list) {
  console.log(selected.join(" "));
  process.exit(0);
}
if (
  args["save-baseline"] &&
  (args.scenario || runs !== 3 || headed || (args.only && !(tier === "ultra" && args.only === "word")))
)
  throw Error("Save a full headless tier with three measured rounds");
const out = resolve(".cache/perf-runs", new Date().toISOString().replace(/[:.]/g, "-"));
const baselines = resolve(import.meta.dirname, "../baselines");
const meta = fingerprint({ cpuThrottle, runs, tier, headed, seed, quick: args.quick }, "");
const official = resolve(baselines, filename(meta));
const baseline = args.compare
  ? JSON.parse(await readFile(args.compare === "auto" ? official : args.compare, "utf8"))
  : null;
if (baseline) {
  for (const key of [
    "schemaVersion",
    "profile",
    "tier",
    "fixtureSeed",
    "cpuThrottle",
    "viewport",
    "dpr",
    "headed",
    ...(args.compare === "auto" ? ["os", "arch", "cpu"] : []),
  ])
    if (JSON.stringify(meta[key]) !== JSON.stringify(baseline.meta[key]))
      throw Error("Incompatible baseline " + key);
}
const report = { meta, fixtures: {}, results: {}, diff: [], failures: [], formats: {} };
const samples = {};
const start = performance.now();
await mkdir(out, { recursive: true });
const json = (path, obj) => writeFile(path, JSON.stringify(obj, null, 2) + "\n");
console.log(out);
const server = await serve(resolve(out, "host"));
function failure(id, error) {
  const reason = id + " " + (error?.message ?? String(error));
  report.failures.push(reason);
  console.error("FAILED", reason.slice(0, 300));
}
function record(id, round, raw) {
  for (const reason of violations(raw)) failure(id + " round " + round, reason);
  if (id === "W-04-exact") {
    if (round) {
      (samples[id] ??= []).push(summarize(raw));
      if (report.results["W-04"]) report.results["W-04"].exactNavigation = median(samples[id]);
    }
    return;
  }
  if (!round && !id.endsWith("-01")) return;
  (samples[id] ??= []).push(summarize(raw));
  report.results[id] = median(samples[id]);
}
async function runFormat(name, [suite, prefix, total]) {
  const queue = ids.filter((id) => id.startsWith(prefix) && selected.includes(id));
  if (!queue.length) return;
  const coldId = prefix + "-01",
    interactions = queue.filter((id) => id !== coldId);
  const { bytes, size, external, sha256, cacheHit } = cachedFixture(name, tier);
  if (external && args["save-baseline"]) throw Error("Cannot use external documents as reference data");
  console.log(name, external ? "external" : cacheHit ? "fixture cache hit" : "generated fixture");
  report.fixtures[name] = { size, external, sha256 };
  if (baseline && baseline.fixtures[name]?.sha256 !== sha256) throw Error("Different fixture for " + name);
  server.install(bytes);
  const { page, cdp, browser, errors } = await openBrowser(meta);
  meta.chromiumVersion = browser.version();
  const a = actions(page, cdp, name, size),
    tasks = suite(a);
  const rounds = (report.formats[name] = []);
  try {
    await page.goto(server.url, { timeout: 30000 });
    await runRounds({
      name,
      tier,
      external,
      prefix,
      total,
      coldId,
      queue,
      interactions,
      page,
      cdp,
      errors,
      a,
      tasks,
      rounds,
      runs,
      quick: args.quick,
      out,
      json,
      record,
      failure,
    });
  } finally {
    await browser.close();
  }
}
try {
  for (const [name, config] of Object.entries(formats)) {
    try {
      await runFormat(name, config);
    } catch (e) {
      failure(name, e);
    }
  }
  for (const id of [...selected, ...(selected.includes("W-04") ? ["W-04-exact"] : [])]) {
    const expected = id.endsWith("-01") ? 1 : runs;
    const actual = samples[id]?.length ?? 0;
    if (actual !== expected) failure(id, "Missing measured samples (" + actual + "/" + expected + ")");
  }
  if (baseline) report.diff = compare(report.results, baseline.results);
} catch (e) {
  failure("daily", e);
} finally {
  await server.close();
  report.elapsedSeconds = (performance.now() - start) / 1000;
  await json(resolve(out, "metrics.json"), report);
  await writeFile(resolve(out, "report.md"), markdown(report));
}
const regressions = report.diff.filter((r) => r.status === "REGRESSED");
for (const r of regressions) console.warn("REGRESSED", r.id, r.metric, r.before, "→", r.after);
console.log(
  Object.keys(report.results).length,
  "measured,",
  regressions.length,
  "regressions,",
  report.failures.length,
  "failures",
);
if (report.failures.length || (args["fail-on-regression"] && regressions.length)) process.exitCode = 1;
else if (args["save-baseline"]) {
  await mkdir(baselines, { recursive: true });
  await json(official, { meta, fixtures: report.fixtures, results: report.results });
  console.log("Saved", official);
}
