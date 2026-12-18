import { expect, it } from "vitest";
import { createWordV3Browser } from "../../fidelity/shared/word-browser-harness.mjs";
import { measureTable } from "../../fidelity/shared/word-table.js";
import { checkTiming } from "../shared/timing-budget.js";

it("mounts and measures the 520-row table on a warmed browser page", async () => {
  const harness = await createWordV3Browser();
  try {
    // Reuse the page as before the suite split. Each call owns a fresh store, session and canvas.
    const cold = await measureTable(harness);
    expect(cold.last).toBe(true);
    checkTiming("Word 520 rows, cold", cold.measureMs);
    const warm = await measureTable(harness);
    expect(warm.last).toBe(true);
    checkTiming("Word 520 rows, warm", warm.measureMs, 400);
  } finally {
    await harness.close();
  }
});
