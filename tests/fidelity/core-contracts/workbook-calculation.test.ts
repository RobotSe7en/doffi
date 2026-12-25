import { expect, test } from "vitest";
import { createWorkbookCalculator, createWorkbookScalarEvaluator } from "../../../packages/core/src/internal.js";
import { scalarWorkbook } from "../shared/workbook-scalar-fixture.js";
const location = (row: number, column = 0) => ({ sheetId: "sheet-1", row, column });
const number = (value: number) => ({ type: "number" as const, value });
test('completed immutable seeds retain full step and UTF-16 output budgets on constant-time reuse', () => {
  const text = '甲𠀀'.repeat(80), model = scalarWorkbook([{ row: 0, column: 0, value: { type: 'text', value: text } },
    { row: 0, column: 1, value: number(999), formula: '=A1' }, { row: 0, column: 2, value: number(999), formula: '=B1&"尾"' }]);
  const original = createWorkbookCalculator(model), initial = original.calculateSync(), seed = original.calculateSync();
  expect(seed).toMatchObject({ calculated: 0, reused: 2 }); expect(seed.codeUnits).toBeGreaterThan(2 * text.length);
  for (const limits of [{ maxCodeUnits: seed.codeUnits - 1 }, { maxSteps: seed.steps - 1 }]) {
    const bounded = createWorkbookCalculator(model, limits, seed);
    expect(() => bounded.calculateSync()).toThrowError(expect.objectContaining({ code: 'ResourceLimitExceeded' })); bounded.dispose();
  }
  const exact = createWorkbookCalculator(model, { maxCodeUnits: seed.codeUnits, maxSteps: seed.steps }, seed);
  expect(exact.calculateSync()).toMatchObject({ calculated: 0, reused: 2, codeUnits: seed.codeUnits, steps: seed.steps });
  expect(initial.cells[1]).toMatchObject({ value: { type: 'text', value: text + '尾' } }); exact.dispose(); original.dispose();
});
test("ISBLANK reads source presence even for unsupported, empty-string and cyclic formulas", () => {
  const model = scalarWorkbook([
    { row: 0, column: 0, value: number(999), formula: "=FUTUREFUNC()" }, { row: 1, column: 0, value: number(999), formula: '=ISBLANK(A2)' },
    { row: 2, column: 0, value: { type: "text", value: "" }, formula: '=""' },
    { row: 0, column: 1, value: number(999), formula: "=ISBLANK(A1)" }, { row: 2, column: 1, value: number(999), formula: "=ISBLANK(A3)" },
    { row: 3, column: 1, value: number(999), formula: "=ISBLANK(A4)" },
  ]);
  const evaluator = createWorkbookScalarEvaluator(model);
  expect(evaluator.evaluate("=ISBLANK(A1)", location(0, 1))).toMatchObject({ value: { type: "boolean", value: false } }); evaluator.dispose();
  const calculator = createWorkbookCalculator(model); calculator.calculateSync();
  for (const at of [location(0, 1), location(1), location(2, 1)]) expect(calculator.getCell(at)).toMatchObject({ state: "valid", value: { type: "boolean", value: false } });
  expect(calculator.getCell(location(3, 1))).toMatchObject({ state: "valid", value: { type: "boolean", value: true } }); calculator.dispose();
});
test("evaluates long dependency chains iteratively and never trusts imported caches", async () => {
  const size = 1200, model = scalarWorkbook(Array.from({ length: size }, (_, row) => ({ row, column: 0, value: number(9999), formula: row ? `=A${row}+1` : "=1" })));
  const before = model.sourceBytes(), calculator = createWorkbookCalculator(model), progress: string[] = [];
  const result = await calculator.calculate({ onProgress: value => progress.push(value.phase) });
  expect(result).toMatchObject({ calculated: size, reused: 0, dependencies: size - 1, documentId: "scalar-kernel", revision: 0 });
  expect(calculator.getCell(location(size - 1))).toMatchObject({ state: "valid", value: number(size), batchId: result.batchId });
  expect(model.sourceBytes()).toEqual(before); expect(progress).toContain("calculate");
  expect(calculator.calculateSync()).toMatchObject({ calculated: 0, reused: size }); calculator.dispose();
});
test("does not confuse unvisited conditional branches with actual cycles", () => {
  const model = scalarWorkbook([
    { row: 0, column: 0, value: number(999), formula: "=IF(FALSE,B1,0)" },
    { row: 0, column: 1, value: number(999), formula: "=A1+1" },
    { row: 1, column: 0, value: number(999), formula: "=B2+1" },
    { row: 1, column: 1, value: number(999), formula: "=A2+1" },
    { row: 2, column: 0, value: number(999), formula: "=IFERROR(1/0,7)" },
  ]), calculator = createWorkbookCalculator(model); calculator.calculateSync();
  expect(calculator.getCell(location(0))).toMatchObject({ state: "valid", value: number(0) });
  expect(calculator.getCell(location(0, 1))).toMatchObject({ state: "valid", value: number(1) });
  expect(calculator.getCell(location(1))).toMatchObject({ state: "unavailable", issue: { reason: "circular-reference" } });
  expect(calculator.getCell(location(2))).toMatchObject({ state: "valid", value: number(7) }); calculator.dispose();
});
test("selective lookups and presence functions do not eagerly evaluate unused cyclic dependents", () => {
  const model = scalarWorkbook([
    { row: 0, column: 0, value: number(999), formula: "=MATCH(1,A2:A3,0)" }, { row: 1, column: 0, value: number(1) },
    { row: 2, column: 0, value: number(999), formula: "=A1+1" },
    { row: 0, column: 1, value: number(999), formula: "=COUNTA(B1:B2)" }, { row: 1, column: 1, value: number(999), formula: "=B1+1" },
  ]), calculator = createWorkbookCalculator(model); calculator.calculateSync();
  expect(calculator.getCell(location(0))).toMatchObject({ state: "valid", value: number(1) });
  expect(calculator.getCell(location(2))).toMatchObject({ state: "valid", value: number(2) });
  expect(calculator.getCell(location(0, 1))).toMatchObject({ state: "valid", value: number(2) });
  expect(calculator.getCell(location(1, 1))).toMatchObject({ state: "valid", value: number(3) }); calculator.dispose();
});
test("whole-axis dependencies remain rectangular and include sparse distant data", () => {
  const model = scalarWorkbook([{ row: 0, column: 0, value: number(2) }, { row: 1_048_575, column: 0, value: number(5) },
    { row: 0, column: 1, value: number(999), formula: "=SUM(A:A)" }]), calculator = createWorkbookCalculator(model, { maxDependencies: 1 });
  expect(calculator.calculateSync()).toMatchObject({ dependencies: 1, calculated: 1 });
  expect(calculator.getCell(location(0, 1))).toMatchObject({ state: "valid", value: number(7) }); calculator.dispose();
});
test("batch budgets span graph, dependency evaluation and all output, and disposal cancels active work", async () => {
  const model = scalarWorkbook([{ row: 0, column: 0, value: number(999), formula: "=1+1" }, { row: 1, column: 0, value: number(999), formula: "=A1+1" }]);
  for (const input of [{ maxSteps: 1 }, { maxCodeUnits: 1 }, { maxFormulas: 1 }]) {
    const calculator = createWorkbookCalculator(model, input); expect(() => calculator.calculateSync()).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(calculator.getCell(location(0))).toMatchObject({ state: "stale" }); calculator.dispose();
  }
  const calculator = createWorkbookCalculator(scalarWorkbook(Array.from({ length: 100 }, (_, row) => ({ row, column: 0, value: number(999), formula: "=1" }))));
  await expect(calculator.calculate({ yield: async () => { calculator.dispose(); } })).rejects.toMatchObject({ code: "OperationCancelled" });
  expect(() => calculator.getCell(location(0))).toThrow(); calculator.dispose();
});
