import { expect, it } from "vitest";
import { createWorkbookCalculatedEvaluator, createWorkbookCalculator } from "../../../packages/core/src/internal.js";
import { scalarWorkbook } from "../shared/workbook-scalar-fixture.js";

it("binds completed calculation batches to the exact capture even with identical document ids, versions and formulas", () => {
  const make = () => scalarWorkbook([{ row: 0, column: 0, formula: "=1+2", value: { type: "number", value: 72 } }]);
  const left = make(), right = make(), calculator = createWorkbookCalculator(left);
  const batch = calculator.calculateSync();
  calculator.dispose();
  expect(Object.isFrozen(batch)).toBe(true);
  expect(() => createWorkbookCalculatedEvaluator(right, batch)).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  for (const fake of [{ ...batch }, Object.create(batch) as typeof batch]) {
    expect(() => createWorkbookCalculatedEvaluator(left, fake)).toThrowError(expect.objectContaining({ code: "InvalidOperation" }));
    expect(() => createWorkbookCalculator(left, {}, fake)).toThrowError(expect.objectContaining({ code: "InvalidOperation" }));
  }
  const reader = createWorkbookCalculatedEvaluator(left, batch);
  try {
    expect(reader.cell({ sheetId: "sheet-1", row: 0, column: 0 })).toMatchObject({ value: { type: "number", value: 3 } });
  } finally { reader.dispose(); }
});

it("rejects seed reuse across captures and source replacement at an asynchronous checkpoint", async () => {
  const cells = [{ row: 0, column: 0, formula: "=1+2", value: { type: "number" as const, value: 72 } }];
  let active = scalarWorkbook(cells);
  const calculator = createWorkbookCalculator(() => active);
  try {
    const seed = calculator.calculateSync();
    const replacement = scalarWorkbook(cells);
    expect(() => createWorkbookCalculator(replacement, {}, seed)).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
    await expect(calculator.calculate({ yield: async () => { active = replacement; } })).rejects.toMatchObject({ code: "RevisionConflict" });
    expect(calculator.getCell({ sheetId: "sheet-1", row: 0, column: 0 })).toMatchObject({ state: "stale" });
    expect(calculator.calculateSync()).toMatchObject({ calculated: 1, reused: 0 });
  } finally { calculator.dispose(); }
});
