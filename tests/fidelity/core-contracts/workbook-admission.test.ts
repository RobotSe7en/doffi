import { expect, it, onTestFinished, vi } from "vitest";
import { readWorkbookStyles, type WorkbookSharedData, type WorkbookSheet, type WorkbookMetadata } from "@doffi/core";
import { createWorkbookReadSession } from "@doffi/core/internal";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { nativeStore } from "../shared/fixtures.js";
import { printOptions } from "../shared/workbook-print-fixture.js";

async function altered(name: string, change: (shared: WorkbookSharedData, sheet: WorkbookSheet, native: WorkbookMetadata) => void) {
  const store = await nativeStore("xlsx", "xlsx/" + name + ".xlsx");
  const { tokens, themeCss } = await store.readStyles(), shared = readWorkbookStyles(tokens);
  change(shared, shared.sheets[0]!.metadata as unknown as WorkbookSheet, shared.nativeMetadata as unknown as WorkbookMetadata);
  await store.writeStyles(tokens, themeCss);
  return store;
}

type Mutation = Parameters<typeof altered>[1];
const cases: [string, string, Mutation][] = [
  ["worksheet owner", "01-values-text", (_, sheet) => { sheet.sheetId = "different"; }],
  ["formula owner", "01-values-text", shared => {
    Object.assign(shared, { formulaIndex: [{ sheetId: "missing", row: 0, column: 0, expression: "=1" }] });
  }],
  ["oversized stored string", "01-values-text", shared => {
    Object.assign(shared, { strings: [...shared.strings, "x".repeat(32768)] });
  }],
  ["active sheet", "01-values-text", (_, __, native) => { native.activeSheetId = "missing"; }],
  ["style class", "02-styles-dates", (_, sheet) => { sheet.defaultCssClass = "missing"; }],
  ["number format", "02-styles-dates", (_, sheet) => { sheet.defaultNumberFormatId = "missing"; }],
  ["overlapping merges", "03-structure", (_, sheet) => { sheet.merges.push(sheet.merges[0]!); }],
  ["header text", "05-native-table", (_, sheet) => { sheet.tables![0]!.columns[0]!.name = "different"; }],
  ["competing total label and formula", "05-native-table", (_, sheet) => {
    Object.assign(sheet.tables![0]!.columns[0]!, { totalFunction: "custom", totalFormula: "=SUM(A2:A4)" });
  }],
  ["duplicate table column", "05-native-table", (_, sheet) => {
    const columns = sheet.tables![0]!.columns;
    columns[1]!.columnId = columns[0]!.columnId;
  }],
  ["duplicate rule", "06-rules-validation", (_, sheet) => { sheet.conditionalRules!.push(sheet.conditionalRules![0]!); }],
  ["orphan chart", "07-three-charts", (_, __, native) => { native.objects = []; }],
  ["drawing owner", "08-images-shapes", (_, __, native) => { native.objects![0]!.sheetId = "missing"; }],
  ["resource ownership", "08-images-shapes", shared => {
    Object.assign(Object.values(shared.assets!)[0]!, { sha256: "0".repeat(64) });
  }],
  ["note binding", "09-classic-notes", (_, __, native) => { native.comments![0]!.annotationId = "missing"; }],
];

it.each(cases)("rejects inconsistent %s at columnar admission", async (_, name, change) => {
  const store = await altered(name, change), ranges = vi.spyOn(store, "readRange");
  const reader = createWorkbookReadSession(store);
  onTestFinished(() => reader.dispose());
  await expect(reader.open()).rejects.toMatchObject({ code: "InvalidDocument" });
  expect(ranges).not.toHaveBeenCalled();
});

it.each([
  ["handler", /<img /, '<img onerror="alert(1)" '],
  ["unbound source", /src="[^"]+"/, 'src="media/missing.png"'],
  ["unknown class", /<img /, '<img class="missing" '],
  ["invalid rotation", /data-office-rotation="[^"]+"/, 'data-office-rotation="bad"'],
] as const)("rejects auxiliary markup with %s before mounting a drawing", async (_, pattern, replacement) => {
  const store = await altered("08-images-shapes", shared => {
    const source = shared.auxiliaryContent!;
    const changed = source.replace(pattern, replacement);
    expect(changed).not.toBe(source);
    Object.assign(shared, { auxiliaryContent: changed });
  });
  await expect(renderToPdfPng(store, printOptions)).rejects.toMatchObject({ code: "InvalidDocument" });
});
