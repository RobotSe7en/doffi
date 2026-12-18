import { appendFileSync } from "node:fs";
import { expect } from "vitest";

// Only elapsed time is host-dependent. Invalid samples fail in both modes.
export function checkTiming(label: string, ms: number, limitMs?: number) {
  if (!Number.isFinite(ms) || ms < 0) throw new Error(`${label}: invalid time ${ms} ms`);
  if (limitMs !== undefined && (!Number.isFinite(limitMs) || limitMs <= 0)) {
    throw new Error(`${label}: invalid limit ${limitMs} ms`);
  }
  const exceeded = limitMs !== undefined && ms >= limitMs;
  const format = (value: number) => Number(value.toPrecision(6));
  const reference = limitMs === undefined ? "" : ` (target < ${format(limitMs)} ms)`;
  const message = `${label}: ${format(ms)} ms${reference}`;
  const summary = process.env.GITHUB_STEP_SUMMARY;
  if (summary) appendFileSync(summary, `- ${exceeded ? "⚠️ " : ""}${message}\n`);
  if (limitMs === undefined || process.env.DOFFI_PERF_TIMING === "report") {
    if (exceeded) console.warn(`::warning::${message}`);
    else console.info(message);
  } else {
    expect(ms, label).toBeLessThan(limitMs);
  }
}
