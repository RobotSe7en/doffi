import { expect, it } from "vitest";
import { createWordV3Browser } from "../../fidelity/shared/word-browser-harness.mjs";
import { measureTable } from "../../fidelity/shared/word-table.js";

it("mounts and measures the 520-row table in under 400 ms", async () => {
  const harness = await createWordV3Browser();
  try {
    expect((await measureTable(harness)).measureMs).toBeLessThan(400);
  } finally {
    await harness.close();
  }
});
