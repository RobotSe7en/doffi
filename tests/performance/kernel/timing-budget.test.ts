import { expect, it, vi } from "vitest";
import { checkTiming } from "../shared/timing-budget.js";

it("reports slow CI samples while keeping the same strict local boundary", () => {
  const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
  try {
    vi.stubEnv("GITHUB_STEP_SUMMARY", undefined);
    vi.stubEnv("DOFFI_PERF_TIMING", undefined);
    checkTiming("table", 399, 400);
    expect(() => checkTiming("table", 400, 400)).toThrow(/table/);
    vi.stubEnv("DOFFI_PERF_TIMING", "report");
    checkTiming("table", 399, 400);
    expect(warn).not.toHaveBeenCalled();
    checkTiming("table", 400, 400);
    expect(warn).toHaveBeenCalledWith("::warning::table: 400 ms (target < 400 ms)");
    for (const invalid of [NaN, Infinity, -1]) {
      expect(() => checkTiming("table", invalid, 400)).toThrow(/invalid time/);
      expect(() => checkTiming("table", 300, invalid)).toThrow(/invalid limit/);
    }
  } finally {
    vi.unstubAllEnvs();
    warn.mockRestore();
  }
});
