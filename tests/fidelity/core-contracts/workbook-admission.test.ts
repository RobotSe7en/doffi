import { expect, it, onTestFinished, vi } from "vitest";
import { exportChunkedPackageToXlsx } from "@doffi/office";
import { createWorkbookKernelSession, createWorkbookSessionWorkerServer, workbookSheetMetadata,
  type KernelMessageEndpoint, type WorkbookAutoFilter, readWorkbookStyles, type WorkbookSharedData, type WorkbookSheet, type WorkbookMetadata } from "@doffi/core";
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

it("rejects bad header writes atomically and saves a batch rename with its structured references", async () => {
  const store = await nativeStore("xlsx", "xlsx/05-native-table.xlsx");
  const session = createWorkbookKernelSession({ actorId: "headers", store, clientOptions: { inlineFallback: true } });
  await session.open();
  const sheetId = session.getStyles().workbook.sheets[0]!.sheetId;
  const header = (column: number, value: string | null) => ({ sheetId, row: 0, column, cell: { value } });
  const columns = () => workbookSheetMetadata(session.getStyles().workbook.sheets[0]!).tables![0]!.columns.map(c => c.name);
  try {
    const initial = columns();
    await expect(session.setCell(sheetId, 0, 0, { value: null })).rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(session.setCells([header(0, "Changed"), header(1, null)])).rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(session.setCell(sheetId, 0, 0, { value: initial[0]!, formula: "=A2" })).rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(session.setCell(sheetId, 0, 0, { value: "Suggestion" }, { branchId: "sug:agent", agentRunId: "agent" }))
      .rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(session.replaceAll({ sheetId, from: { row: 0, column: 0 }, to: { row: 1, column: 1 } },
      { text: initial[0]!, wholeCell: true }, "Changed")).rejects.toMatchObject({ code: "InvalidOperation" });
    expect(session.canUndo).toBe(false);
    expect((await session.getCell(sheetId, 0, 0)).value).toBe(initial[0]);
    await session.setCells([header(1, initial[2]!), header(2, initial[1]!)]);
    const swapped = workbookSheetMetadata(session.getStyles().workbook.sheets[0]!).tables![0]!.columns[3]!.calculatedFormula!;
    expect(swapped).toContain(initial[2]);
    expect(swapped.indexOf(initial[1]!)).toBeGreaterThan(swapped.indexOf(initial[2]!));
    await session.undo();
    await session.setCells([header(1, "Quantity"), header(2, "Price")]);
    expect(columns().slice(1, 3)).toEqual(["Quantity", "Price"]);
    await session.undo();
    expect(columns()).toEqual(initial);
    await session.redo();
    await session.flush();
  } finally { await session.dispose(); }
  const reopened = createWorkbookReadSession(store);
  try {
    await reopened.open();
    const table = workbookSheetMetadata(reopened.getStyles().workbook.sheets[0]!).tables![0]!;
    expect(table.columns.slice(1, 3).map(c => c.name)).toEqual(["Quantity", "Price"]);
    expect(table.columns[3]!.calculatedFormula).toContain("Quantity");
    expect(table.columns[3]!.calculatedFormula).toContain("Price");
    expect((await reopened.getCell(sheetId, 0, 2)).value).toBe("Price");
  } finally { await reopened.dispose(); }
  expect((await exportChunkedPackageToXlsx(store)).bytes.length).toBeGreaterThan(0);
});

it("retains a sheet-local name shadowing a native table and rejects global collisions", async () => {
  const store = await nativeStore("xlsx", "xlsx/05-native-table.xlsx");
  const session = createWorkbookKernelSession({ actorId: "names", store, clientOptions: { inlineFallback: true } });
  await session.open();
  const sheetId = await session.addSheet("Other");
  const definition = { name: "SalesTable", origin: { row: 0, column: 0 }, expression: "=42" };
  try {
    await expect(session.editDefinedName({ kind: "define", definition })).rejects.toMatchObject({ code: "InvalidOperation" });
    await session.editDefinedName({ kind: "define", definition: { ...definition, sheetId } });
    await session.setCell(sheetId, 0, 0, { value: null, formula: "=SalesTable" });
    await session.flush();
  } finally { await session.dispose(); }
  const reopened = createWorkbookKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } });
  try {
    await reopened.open();
    expect((await reopened.getCell(sheetId, 0, 0)).value).toBe(42);
    expect(workbookSheetMetadata(reopened.getStyles().workbook.sheets[0]!).tables![0]!.name).toBe("SalesTable");
  } finally { await reopened.dispose(); }
});

it("applies the stored sheet name rule to creation, copy and rename", async () => {
  const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx");
  const session = createWorkbookKernelSession({ actorId: "sheets", store, clientOptions: { inlineFallback: true } });
  await session.open();
  const sheetId = session.getStyles().workbook.sheets[0]!.sheetId;
  try {
    await expect(session.addSheet("Budget'")).rejects.toThrow();
    await expect(session.copySheet(sheetId, "'Copy")).rejects.toThrow();
    await expect(session.renameSheet(sheetId, "'26 Budget")).rejects.toThrow();
    expect(session.canUndo).toBe(false);
    await session.renameSheet(sheetId, "Team's Budget");
    await session.flush();
  } finally { await session.dispose(); }
  const reader = createWorkbookReadSession(store);
  try {
    await reader.open();
    expect(reader.getStyles().workbook.sheets[0]!.name).toBe("Team's Budget");
  } finally { await reader.dispose(); }
});

it("rejects retained XML aliases before any range read in both direct and Worker sessions", async () => {
  const store = await altered("08-images-shapes", shared => {
    Object.assign(shared.assets!, { "assets/alias.png": shared.nativeParts![shared.nativeWorkbookPart!]! });
  });
  const read = vi.spyOn(store, "readRange"), reader = createWorkbookReadSession(store);
  try { await expect(reader.open()).rejects.toMatchObject({ code: "UnsupportedFeature" }); }
  finally { await reader.dispose(); }
  const { port1, port2 } = new MessageChannel();
  const stop = createWorkbookSessionWorkerServer(port1 as unknown as KernelMessageEndpoint);
  const worker = createWorkbookKernelSession({ store, actorId: "asset", clientOptions: {
    createWorker: () => port2 as unknown as KernelMessageEndpoint,
  } });
  port1.start(); port2.start();
  try { await expect(worker.open()).rejects.toMatchObject({ code: "UnsupportedFeature" }); }
  finally { await worker.dispose(); stop(); port1.close(); port2.close(); }
  expect(read).not.toHaveBeenCalled();
});

it.each([
  { kind: "values", values: [], blank: false, dates: [{ grouping: "day", year: 2026, month: 2, day: 30 }] },
  { kind: "top", top: true, count: 101, percent: true },
] satisfies WorkbookAutoFilter["columns"][number]["criterion"][])("rejects invalid $kind criteria in live, remote and persisted filter overrides", async criterion => {
  const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx");
  const session = createWorkbookKernelSession({ actorId: "filters", store, clientOptions: { inlineFallback: true } });
  await session.open();
  const { sheetId, tileIds } = session.getStyles().workbook.sheets[0]!;
  const autoFilter = { range: { from: { row: 0, column: 0 }, to: { row: 1, column: 0 } },
    columns: [{ column: 0, hiddenButton: false, showButton: true, criterion }] };
  const state = { autoFilter };
  try {
    await expect(session.applyFilter(sheetId, autoFilter)).rejects.toMatchObject({ code: "InvalidDocument" });
    await expect(session.applyRemoteOps([{ opId: { actor: "peer", seq: 1 }, clock: 1, actorKind: "human",
      chunkId: tileIds[0]!, branchId: "main", payload: { kind: "map-set", nodeId: sheetId, key: "filter", value: { sheetId, state } } }]))
      .rejects.toMatchObject({ code: "InvalidDocument" });
    expect(session.canUndo).toBe(false);
  } finally { await session.dispose(); }
  const { tokens, themeCss } = await store.readStyles();
  Object.assign(readWorkbookStyles(tokens), { filterOverrides: { [sheetId]: { state } } });
  await store.writeStyles(tokens, themeCss);
  const reader = createWorkbookReadSession(store);
  try { await expect(reader.open()).rejects.toMatchObject({ code: "InvalidDocument" }); }
  finally { await reader.dispose(); }
});
