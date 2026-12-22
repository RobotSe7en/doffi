import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { checkMacOfficeChrome } from "../macos-1to1/workbench-chrome.js";
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-v3-harness.js";
const bytes = new Uint8Array(readFileSync(new URL("../../../examples/xlsx/02-styles-dates.xlsx", import.meta.url)));
const values = readFileSync(new URL("../../../examples/xlsx/01-values-text.xlsx", import.meta.url));
const entry = `
${reactWorkbenchTestHelpers}
window.setReactControlValue = setReactControlValue;

import {DocumentError as DialogError} from "@doffi/core";
import * as core from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")};
import {WorkbookWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/workbook/WorkbookWorkbench.tsx")};
import {importXlsxToChunkedPackage,exportChunkedPackageToXlsx} from ${JSON.stringify(workbenchRepository + "/packages/office/src/xlsx/chunk-codec/codec.ts")};
import {WorkbookFormatDialog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/workbook/WorkbookFormatDialog.tsx")};
import {resolvePreviewFontsInScope} from ${JSON.stringify(workbenchRepository + "/packages/render/src/index.ts")};
import {WorkbookSheetDialog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/workbook/WorkbookSheetDialog.tsx")};
function mountWorkbookWorkbench(container, session, options = {}) { const adapter = mountReactWorkbench(container, WorkbookWorkbench, { ...options, session }); const handle = adapter.handle; return new Proxy(handle, { get(target, key) { if (key === "update") return next => adapter.update(next); if (key === "dispose") return () => adapter.dispose(); if (key === "setTab") return id => flushSync(() => target.setTab(id)); if (key === "setAgentRuns") return ids => flushSync(() => target.setAgentRuns(ids)); const value = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value; } }); }
function mountDialog(Component, options) { const container = document.createElement("div"); options.root.append(container); const root = createRoot(container); const dispose = () => { flushSync(() => root.unmount()); container.remove(); }; flushSync(() => root.render(createElement(Component, { ...options, open: true, onClose: dispose }))); const dialog = container.querySelector("dialog"); return { dialog, show() {}, dispose }; }
function createWorkbookFormatDialog(options) { return mountDialog(WorkbookFormatDialog, options); }
function createWorkbookSheetDialog(root, session, editor, run) { return mountDialog(WorkbookSheetDialog, {root, session, editor, run}); }
window.dialogApi={createWorkbookFormatDialog,createWorkbookSheetDialog,resolvePreviewFontsInScope,DialogError};
window.createDaily = async(originalValues = false, custom, macPointScale = false)=>{
 const store=new core.InMemoryWorkbookChunkStore({formatVersion:2,documentId:'daily-ui',kind:'workbook',outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
 await importXlsxToChunkedPackage(new Uint8Array(custom ?? (originalValues ? ${JSON.stringify(Array.from(values))} : ${JSON.stringify(Array.from(bytes))})),store,{documentId:'daily-ui'});
 let session=core.createWorkbookKernelSession({actorId:'seed',store,clientOptions:{inlineFallback:true}});await session.open();let sheet=session.getStyles().workbook.sheets[0].sheetId;if(!originalValues)await session.setCell(sheet,0,0,{value:1234.567});await session.flush();await session.dispose();
 session=core.createWorkbookKernelSession({actorId:'daily',store,clientOptions:{workerUrl:'/workbook-worker.js'}});await session.open();let loads=0;
 const fonts=[{family:'Doffi Sans SC',aliases:['Daily Font'],load:async()=>{loads++;return(await fetch('/fonts/sans-regular.woff2')).arrayBuffer()}}];
 const wb=mountWorkbookWorkbench(window.mountRoot??document.getElementById('host'),session,{mode:'edit',fonts,macPointScale,onError:error=>window.reported.push(String(error))});await wb.ready;await wb.settled();
 const css=async(row=0,column=0)=>{const cell=await session.getCell(sheet,row,column),{workbook,themeCss}=session.getStyles(),e=workbook.styles[cell.styleId||0],r=new core.SourceStyleResolver([themeCss],core.DEFAULT_DOCUMENT_READ_LIMITS);return r.get({tag:'td',attrs:{class:e?.cssClass||'',style:e?.css||''},parent:{tag:'section',attrs:{class:'xlsx-theme'},parent:undefined}})};
 window.daily={core,store,session,wb,fonts,css,sheet,loads:()=>loads,export:async()=>{await session.flush();const result=await exportChunkedPackageToXlsx(store),next=new core.InMemoryWorkbookChunkStore({formatVersion:2,documentId:'reopen',kind:'workbook',outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importXlsxToChunkedPackage(result.bytes,next,{documentId:'reopen'});const s=core.createWorkbookKernelSession({actorId:'reopen',store:next,clientOptions:{inlineFallback:true}});await s.open();const resultStyles=s.getStyles(),cell=await s.getCell(resultStyles.workbook.sheets[0].sheetId,0,0);await s.dispose();return{styles:resultStyles,cell}}};return window.daily;
}; window.reported=[];
`;
it("opens all daily dialogs on LAN HTTP without secure clipboard/UUID APIs and retains the same two-canvas editor", async () => {
  const h = await createWorkbenchV3Browser({ entry, hostname: "doffi.lan" });
  try {
    await h.page.evaluate(async () => { const w = window as any; Object.defineProperty(crypto, "randomUUID", { configurable: true, value: undefined }); Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined }); await w.createDaily(); });
    const base = await h.page.evaluate(() => { const w = window as any; w.canvases = [...w.daily.wb.editor.element.querySelectorAll("canvas")]; return w.daily.session.previewRevision; });
    for (const [command, title] of [["format-cells", "设置单元格格式"], ["named-style-new", "新建命名单元格样式"], ["sheet-manager", "工作表管理"]] as const) { await h.page.evaluate(async id => (window as any).daily.wb.executeCommand(id), command); const dialog = h.page.getByRole("dialog", { name: title, exact: true }); await dialog.waitFor({ state: "visible" }); await dialog.press("Escape"); await dialog.waitFor({ state: "detached" }); }
    const result = await h.page.evaluate(async () => { const w = window as any, { wb, session } = w.daily; await wb.settled(); const result = { revision: session.previewRevision, same: w.canvases.every((canvas: HTMLCanvasElement, index: number) => canvas === wb.editor.element.querySelectorAll("canvas")[index]), cells: wb.editor.element.querySelectorAll("td,tr").length, insecure: !window.isSecureContext, errors: w.reported }; await wb.dispose(); await session.dispose(); return result; });
    expect(result).toEqual({ revision: base, same: true, cells: 0, insecure: true, errors: [] }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("commits the six-tab cell format draft as one undo, validates a hidden tab, and exports/reopens native properties", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { const w = window as any; await w.createDaily(); w.before = await w.daily.session.getCell(w.daily.sheet, 0, 0); await w.daily.wb.executeCommand("format-cells"); });
    const dialog = h.page.getByRole("dialog", { name: "设置单元格格式", exact: true }); expect(await dialog.getByRole("tab").allTextContents()).toEqual(["数字", "对齐", "字体", "边框", "填充", "保护"]);
    await dialog.getByRole("tab", { name: "字体", exact: true }).click(); await dialog.getByRole("spinbutton", { name: "字号（磅）", exact: true }).fill("410"); await dialog.getByRole("tab", { name: "数字", exact: true }).click(); await dialog.getByRole("button", { name: "确定", exact: true }).click(); expect(await dialog.getByRole("tab", { name: "字体", exact: true }).getAttribute("aria-selected")).toBe("true");
    await dialog.getByRole("spinbutton", { name: "字号（磅）", exact: true }).fill("12.5"); await dialog.getByRole("combobox", { name: "西文字体", exact: true }).fill("Liberation Sans"); await dialog.getByRole("combobox", { name: "西文字体", exact: true }).press("Enter"); await dialog.getByRole("textbox", { name: "文字颜色", exact: true }).fill("#123456"); await dialog.getByRole("combobox", { name: "下划线", exact: true }).selectOption("doubleAccounting"); await dialog.getByRole("combobox", { name: "删除线", exact: true }).selectOption("true");
    await dialog.getByRole("tab", { name: "对齐", exact: true }).click(); await dialog.getByRole("combobox", { name: "水平对齐", exact: true }).selectOption("distributed"); await dialog.getByRole("combobox", { name: "自动换行", exact: true }).selectOption("true"); await dialog.getByRole("spinbutton", { name: "文字旋转角度", exact: true }).fill("-45");
    await dialog.getByRole("tab", { name: "边框", exact: true }).click(); await dialog.getByRole("combobox", { name: "边框位置", exact: true }).selectOption("top"); await dialog.getByRole("combobox", { name: "边框线型", exact: true }).selectOption("thin"); await dialog.getByRole("button", { name: "应用边框到预览", exact: true }).click(); await dialog.getByRole("combobox", { name: "边框位置", exact: true }).selectOption("bottom"); await dialog.getByRole("combobox", { name: "边框线型", exact: true }).selectOption("double"); await dialog.getByRole("button", { name: "应用边框到预览", exact: true }).click(); await dialog.getByRole("combobox", { name: "边框位置", exact: true }).selectOption("diagonalBoth"); await dialog.getByRole("combobox", { name: "边框线型", exact: true }).selectOption("slantDashDot");
    await dialog.getByRole("tab", { name: "填充", exact: true }).click(); await dialog.getByRole("combobox", { name: "填充方式", exact: true }).selectOption("path"); await dialog.getByRole("textbox", { name: "填充前景色", exact: true }).fill("#abcdef"); await dialog.getByRole("textbox", { name: "填充背景色", exact: true }).fill("#102030");
    await dialog.getByRole("tab", { name: "数字", exact: true }).click(); await dialog.getByRole("textbox", { name: "数字格式代码", exact: true }).fill("0.000%"); await expect.poll(() => dialog.getByLabel("数字格式示例", { exact: true }).textContent()).toBe("123456.700%");
    await dialog.getByRole("tab", { name: "保护", exact: true }).click(); expect(await dialog.getByRole("checkbox", { name: "锁定", exact: true }).isDisabled()).toBe(true); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => { const w = window as any, { wb, session, css } = w.daily; await wb.settled(); const after = await css(); await wb.executeCommand("undo"); const restored = await session.getCell(w.daily.sheet, 0, 0), noUndo = !session.canUndo; await wb.executeCommand("redo"); const output = await w.daily.export(); const result = { after, restored, before: w.before, noUndo, output: output.styles.themeCss, errors: w.reported }; await wb.dispose(); await session.dispose(); return result; });
    expect(result.after).toMatchObject({ "font-size": "12.5pt", "--office-font-underline": "doubleAccounting", "--office-font-strike": "true", "--office-cell-horizontal": "distributed", "--office-cell-wrap": "true", "--office-cell-text-rotation": "135", "--office-cell-fill-kind": "gradient", "--office-cell-gradient-kind": "path", "--office-cell-border-top-kind": "thin", "--office-cell-border-bottom-kind": "double", "--office-cell-border-diagonal-kind": "slantDashDot" }); expect(result.restored).toEqual(result.before); expect(result.noUndo).toBe(true); expect(result.output).toContain("#123456"); expect(result.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("uses grouped C06 font input, loads committed hosted fonts, restores hover without source history, and reports the 1024 limit", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { await (window as any).createDaily(); });
    const font = h.page.getByRole("combobox", { name: "字体", exact: true }); await font.fill("Daily Font"); await font.press("Enter");
    const loaded = await h.page.evaluate(async () => { const w = window as any, d = w.daily; await d.wb.settled(); const canvas = d.wb.editor.surface.gridCanvas, value = await d.css(), loads = d.loads(), revision = d.session.previewRevision; d.wb.update({ fonts: [...d.fonts], missingFonts: ["MissingNativeFont"] }); return { value, loads, canvasSame: canvas === d.wb.editor.surface.gridCanvas, revision }; });
    expect(loaded.value["font-family"]).toBe('"Daily Font"'); expect(loaded.loads).toBeGreaterThan(0); expect(loaded.canvasSame).toBe(true);
    await h.page.getByRole("button", { name: "展开字号", exact: true }).click(); const list = h.page.getByRole("listbox", { name: "字号选项", exact: true }); await list.getByRole("option", { name: "24", exact: true }).hover();
    const hover = await h.page.evaluate(() => { const d = (window as any).daily; return { revision: d.session.previewRevision, preview: d.wb.editor.surface.previewProperties }; }); expect(hover.revision).toBe(loaded.revision); expect(hover.preview).toMatchObject({ "font-size": "24pt" }); await h.page.getByRole("combobox", { name: "字号", exact: true }).press("Escape");
    const result = await h.page.evaluate(async () => { const d = (window as any).daily; await d.wb.settled(); const restored = !d.wb.editor.surface.previewProperties; const large = await d.session.addSheet("大选区"); await d.wb.editor.setSheet(large); d.wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 199, column: 9 } }); await d.wb.settled(); const command = d.wb.commands().find((command: any) => command.id === "bold"), state = d.wb.editor.getState(), styleMenuEnabled = !d.wb.element.querySelector('button[aria-label="命名单元格样式"]').disabled; await d.wb.dispose(); await d.session.dispose(); return { restored, command, truncated: state.format.truncated, styleMenuEnabled }; });
    expect(result.restored).toBe(true); expect(result.command.enabled).toBe(false); expect(result.command.reason).toContain("1024"); expect(result.truncated).toBe(true); expect(result.styleMenuEnabled).toBe(true); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("manages native named styles, decimals, sheet copies/visibility and fill/clear commands from real daily workbench entries", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { const w = window as any; await w.createDaily(); await w.daily.wb.executeCommand("named-style-new"); });
    let dialog = h.page.getByRole("dialog", { name: "新建命名单元格样式", exact: true }); await dialog.getByRole("textbox", { name: "样式名称", exact: true }).fill("日常样式"); await dialog.getByRole("textbox", { name: "字体颜色", exact: true }).fill("#2456ab"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
    await h.page.getByRole("button", { name: "命名单元格样式", exact: true }).scrollIntoViewIfNeeded(); await h.page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
    await h.page.getByRole("button", { name: "命名单元格样式", exact: true }).click(); await h.page.getByRole("menuitem", { name: "应用：日常样式", exact: true }).click();
    await h.page.evaluate(async () => { const d = (window as any).daily; await d.wb.settled(); await d.wb.executeCommand("decimal-increase"); await d.wb.executeCommand("decimal-decrease"); await d.wb.executeCommand("sheet-manager"); });
    dialog = h.page.getByRole("dialog", { name: "工作表管理", exact: true }); await dialog.getByRole("combobox", { name: "工作表操作", exact: true }).selectOption("copy"); await dialog.getByRole("textbox", { name: "工作表名称", exact: true }).fill("副本"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => { const d = (window as any).daily; await d.wb.settled(); const copied = d.session.getStyles().workbook.sheets.find((sheet: any) => sheet.name === "副本"), active = d.wb.editor.surface.sheetId; await d.session.setSheetVisibility(copied.sheetId, "hidden"); await d.wb.settled(); const changed = d.wb.editor.surface.sheetId !== copied.sheetId, tabs = [...d.wb.element.querySelectorAll('[role="tablist"][aria-label="工作表"] button')].map((button: any) => button.textContent); d.wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 3, column: 0 } }); await d.wb.settled(); await d.wb.executeCommand("fill-down"); const filled = await d.session.getCell(d.wb.editor.surface.sheetId, 3, 0); await d.wb.executeCommand("clear-formats"); const cleared = await d.session.getCell(d.wb.editor.surface.sheetId, 3, 0); const named = d.session.getStyles().workbook.cellStyles.names.some((name: any) => name.name === "日常样式"); await d.wb.dispose(); await d.session.dispose(); return { active, copied: copied.sheetId, changed, tabs, filled, cleared, named, errors: (window as any).reported }; });
    expect(result.active).toBe(result.copied); expect(result.changed).toBe(true); expect(result.tabs).not.toContain("副本"); expect(result.filled.value).toBe(1234.567); expect(result.cleared.value).toBe(result.filled.value); expect(result.cleared.styleId ?? 0).toBe(0); expect(result.named).toBe(true); expect(result.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("edits the targeted named style's fill while another style is selected, preserving the other five groups, bindings and native reopen", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { const w = window as any; await w.createDaily(); const d = w.daily, apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true }; await d.session.defineNamedCellStyle({ styleId: "Headline", cssClass: "headline", numberFormatId: "num-0", apply }, { "font-family": '"Liberation Serif"', "font-size": "24pt", "font-weight": "bold", color: "#345678", "background-color": "#eeeeee", "--office-cell-horizontal": "right", "--office-cell-border-bottom-kind": "double" }, { name: { name: "Headline", styleId: "Headline", hidden: false, customBuiltin: false }, numberFormatCode: "0.000" }); await d.session.applyNamedCellStyle([{ sheetId: d.sheet, from: { row: 1, column: 0 }, to: { row: 1, column: 0 } }], "Headline"); d.wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }); await d.wb.settled(); });
    const trigger = h.page.getByRole("button", { name: "命名单元格样式", exact: true }); await trigger.scrollIntoViewIfNeeded(); await h.page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())))); await trigger.click(); await h.page.getByRole("menuitem", { name: "修改：Headline…", exact: true }).click();
    const dialog = h.page.getByRole("dialog", { name: "修改命名单元格样式", exact: true }); expect(await dialog.getByRole("spinbutton", { name: "字号", exact: true }).inputValue()).toBe("24"); expect(await dialog.getByRole("textbox", { name: "字体", exact: true }).inputValue()).toBe("Liberation Serif"); await dialog.getByRole("textbox", { name: "填充颜色", exact: true }).fill("#abcdef"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => { const d = (window as any).daily; await d.wb.settled(); const current = d.session.getStyles(), definition = current.workbook.cellStyles.definitions.find((definition: any) => definition.styleId === "Headline"), read = (snapshot: any, cssClass: string) => { const r = new d.core.SourceStyleResolver([snapshot.themeCss], d.core.DEFAULT_DOCUMENT_READ_LIMITS); return r.classStyle(cssClass, r.classStyle("xlsx-theme")); }, direct = read(current, definition.cssClass); const follower = await d.session.getCell(d.sheet, 1, 0), output = await d.export(), name = output.styles.workbook.cellStyles.names.find((name: any) => name.name === "Headline"), reopenedDefinition = output.styles.workbook.cellStyles.definitions.find((definition: any) => definition.styleId === name.styleId), reopened = read(output.styles, reopenedDefinition.cssClass); await d.wb.executeCommand("undo"); const undone = read(d.session.getStyles(), "headline"); const result = { direct, reopened, apply: reopenedDefinition.apply, numberFormat: output.styles.workbook.numberFormats.find((format: any) => format.formatId === reopenedDefinition.numberFormatId), follower: follower.styleId, undone, errors: (window as any).reported }; await d.wb.dispose(); await d.session.dispose(); return result; });
    for (const value of [result.direct, result.reopened]) expect(value).toMatchObject({ "font-size": "24pt", "font-weight": "bold", "--office-cell-foreground-color": "#345678", "--office-cell-fill-color": "#abcdef", "--office-cell-horizontal": "right", "--office-cell-border-bottom-kind": "double" }); expect(result.numberFormat.code).toBe("0.000"); expect(result.apply).toEqual({ font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true }); expect(result.undone["--office-cell-fill-color"]).toBe("#eeeeee"); expect(result.follower).toBeGreaterThan(0); expect(result.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("fills from the full original two-dimensional seed with real handle drags in all four directions and uses merged numeric series units", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { const w = window as any; await w.createDaily(); const d = w.daily; d.dragSheet = await d.session.addSheet("四向填充"); await d.wb.editor.setSheet(d.dragSheet); await d.session.setCells([{ sheetId: d.dragSheet, row: 4, column: 3, cell: { value: "A" } }, { sheetId: d.dragSheet, row: 4, column: 4, cell: { value: "B" } }, { sheetId: d.dragSheet, row: 5, column: 3, cell: { value: "C" } }, { sheetId: d.dragSheet, row: 5, column: 4, cell: { value: "D" } }]); await d.wb.settled(); });
    for (const [row, column, expected] of [[7, 4, "D"], [2, 3, "A"], [5, 6, "D"], [4, 1, "A"]] as const) {
      const coordinates = await h.page.evaluate(async ({ row, column }) => { const d = (window as any).daily, e = d.wb.editor; e.select({ from: { row: 4, column: 3 }, to: { row: 5, column: 4 } }); await d.wb.settled(); const origin = e.surface.interactionCanvas.getBoundingClientRect(), start = e.surface.cellRect(5, 4), end = e.surface.cellRect(row, column); return { x: origin.x + start.x + start.width - 1, y: origin.y + start.y + start.height - 1, endX: origin.x + end.x + end.width / 2, endY: origin.y + end.y + end.height / 2 }; }, { row, column });
      await h.page.mouse.move(coordinates.x, coordinates.y); await h.page.mouse.down(); await h.page.mouse.move(coordinates.endX, coordinates.endY, { steps: 6 }); await h.page.mouse.up();
      const value = await h.page.evaluate(async ({ row, column }) => { const d = (window as any).daily; await d.wb.settled(); const value = (await d.session.getCell(d.dragSheet, row, column)).value; await d.wb.executeCommand("undo"); return value; }, { row, column }); expect(value).toBe(expected);
    }
    await h.page.evaluate(async () => { const d = (window as any).daily; for (const [row, value] of [[0, 2], [2, 4]]) await d.session.setCell(d.dragSheet, row, 0, { value }); for (const row of [0, 2]) await d.session.mergeCells({ sheetId: d.dragSheet, from: { row, column: 0 }, to: { row: row + 1, column: 1 } }); d.wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 7, column: 1 } }); await d.wb.settled(); await d.wb.executeCommand("fill-series"); });
    const dialog = h.page.getByRole("dialog", { name: "数列填充", exact: true }); expect(await dialog.getByRole("combobox", { name: "数列方向", exact: true }).inputValue()).toBe("row"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => { const d = (window as any).daily; await d.wb.settled(); const values = await Promise.all([4, 6].map(async row => (await d.session.getCell(d.dragSheet, row, 0)).value)); await d.wb.dispose(); await d.session.dispose(); return { values, errors: (window as any).reported }; }); expect(result.values).toEqual([6, 8]); expect(result.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("echoes built-in number formats safely and initializes/updates both font roles in dialog previews", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as any; await w.createDaily(); const d = w.daily, state = { ...d.wb.editor.getState().format, numberFormatCode: "", numberFormatBuiltinId: 10, ascii: '"Arial"', eastAsia: '"宋体"', fontSize: 15 };
      const dialog = w.dialogApi.createWorkbookFormatDialog({ root: d.wb.element, state, shared: d.session.getStyles().workbook, apply: async () => {}, selectionKey: () => "same", restoreFocus() {} }); dialog.show();
      const code = dialog.dialog.querySelector('[aria-label="数字格式代码"]').value, category = dialog.dialog.querySelector('[aria-label="数字分类"]').value, preview = dialog.dialog.querySelector('[aria-label="字体预览"]'), initialized = preview.style.fontFamily === 'Arial, 宋体' && preview.style.fontSize === "15pt";
      const cjk = dialog.dialog.querySelector('[aria-label="中文字体"]'); (window as any).setReactControlValue(cjk, "楷体"); cjk.dispatchEvent(new Event("change", { bubbles: true })); const changed = preview.style.fontFamily.includes("楷体");
      dialog.dispose(); const unsupported = w.dialogApi.createWorkbookFormatDialog({ root: d.wb.element, state: { ...state, numberFormatBuiltinId: 163 }, shared: d.session.getStyles().workbook, apply: async () => {}, selectionKey: () => "same", restoreFocus() {} }); const unknown = unsupported.dialog.querySelector('[aria-label="数字格式代码"]').value; unsupported.dispose();
      await d.session.formatRanges([{ sheetId: d.sheet, from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }], {}, { numberFormatBuiltinId: 10 }); await d.wb.settled(); await d.wb.executeCommand("named-style-new"); const named = d.wb.element.querySelector('dialog [aria-label="数字格式"]').value;
      await d.wb.dispose(); await d.session.dispose(); return { code, category, initialized, changed, unknown, named, errors: w.reported };
    });
    expect(result).toEqual({ code: "0.00%", category: "百分比", initialized: true, changed: true, unknown: "", named: "0.00%", errors: [] }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
it("loads mixed-case hosted families and diagnoses missing fonts inside a ShadowRoot", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { const w = window as any, shadow = document.getElementById("host")!.attachShadow({ mode: "open" }); w.mountRoot = document.createElement("div"); shadow.append(w.mountRoot); await w.createDaily(); });
    const font = h.page.getByRole("combobox", { name: "字体", exact: true }); await font.fill("DaIlY FoNt"); await font.press("Enter");
    const result = await h.page.evaluate(async () => {
      const w = window as any, d = w.daily; await d.wb.settled(); const sample = document.createElement("span"); sample.id = "missing-shadow-font"; sample.style.fontFamily = '"Missing Shadow Family"'; sample.textContent = "Aa 字样"; w.mountRoot.append(sample); const reports = w.dialogApi.resolvePreviewFontsInScope(document, w.mountRoot, "#" + sample.id); sample.remove();
      const loaded = d.loads() > 0, missing = reports.some((report: any) => report.requestedFamily === "Missing Shadow Family" && report.substituted); await d.wb.dispose(); await d.session.dispose(); return { loaded, missing, errors: w.reported };
    });
    expect(result).toEqual({ loaded: true, missing: true, errors: [] }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});


it("provides 32 quick fills, synchronized text colors, font effects and rotation conflict feedback",async()=>{const h=await createWorkbenchV3Browser({entry});try{
 await h.page.evaluate(async()=>{await(window as any).createDaily();await(window as any).daily.wb.executeCommand("format-cells");});const dialog=h.page.getByRole("dialog",{name:"设置单元格格式",exact:true});await dialog.getByRole("tab",{name:"填充",exact:true}).click();expect(await dialog.locator(".wb-excel-color-grid button").count()).toBe(32);await dialog.getByRole("button",{name:"背景色 #7030a0",exact:true}).click();expect(await dialog.getByRole("textbox",{name:"填充前景色",exact:true}).inputValue()).toBe("#7030a0");expect(await dialog.locator(".wb-fill-preview").evaluate(node=>getComputedStyle(node).backgroundColor)).toBe("rgb(112, 48, 160)");await dialog.getByRole("textbox",{name:"填充前景色",exact:true}).fill("");await dialog.getByRole("button",{name:"确定",exact:true}).click();await expect.poll(()=>dialog.getByRole("alert").textContent()).toContain("填充前景色");await dialog.getByRole("button",{name:"背景色 #7030a0",exact:true}).click();await dialog.getByRole("tab",{name:"字体",exact:true}).click();await dialog.getByLabel("下划线",{exact:true}).selectOption("double");await dialog.getByLabel("删除线",{exact:true}).selectOption("true");const fontPreview=await dialog.getByLabel("字体预览",{exact:true}).evaluate(node=>({line:getComputedStyle(node).textDecorationLine,style:getComputedStyle(node).textDecorationStyle}));expect(fontPreview).toEqual({line:"underline line-through",style:"double"});await dialog.getByRole("tab",{name:"对齐",exact:true}).click();await dialog.getByLabel("文字方向",{exact:true}).selectOption("vertical");await dialog.getByLabel("文字旋转角度",{exact:true}).fill("30");expect(await dialog.getByLabel("文字方向",{exact:true}).inputValue()).toBe("horizontal");await dialog.getByLabel("文字方向",{exact:true}).selectOption("vertical");await dialog.getByRole("button",{name:"确定",exact:true}).click();await expect.poll(()=>dialog.getByRole("alert").textContent()).toContain("不能同时");await dialog.getByLabel("文字方向",{exact:true}).selectOption("horizontal");await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"detached"});const result=await h.page.evaluate(async()=>{const d=(window as any).daily;await d.wb.settled();const css=await d.css();await d.wb.dispose();await d.session.dispose();return css;});expect(result["--office-cell-text-rotation"]).toBe("30");expect(result["--office-cell-fill-color"]).toBe("#7030a0");expect(h.errors).toEqual([]);
 }finally{await h.close();}});

it("synchronizes nested named-style edits back to the outer textboxes without overwriting them on save",async()=>{const h=await createWorkbenchV3Browser({entry});try{
 await h.page.evaluate(async()=>{await(window as any).createDaily();await(window as any).daily.wb.executeCommand("named-style-new");});const outer=h.page.getByRole("dialog",{name:"新建命名单元格样式",exact:true});await outer.getByRole("textbox",{name:"样式名称",exact:true}).fill("嵌套回写");await outer.getByRole("textbox",{name:"字体",exact:true}).fill("Calibri");await outer.getByRole("button",{name:"格式…",exact:true}).click();const inner=h.page.getByRole("dialog",{name:"设置单元格格式",exact:true});await inner.getByRole("textbox",{name:"数字格式代码",exact:true}).fill("0.0000");await inner.getByRole("tab",{name:"字体",exact:true}).click();await inner.getByRole("combobox",{name:"西文字体",exact:true}).fill("Arial");await inner.getByRole("combobox",{name:"西文字体",exact:true}).press("Enter");await inner.getByLabel("字号（磅）",{exact:true}).fill("22");await inner.getByRole("textbox",{name:"文字颜色",exact:true}).fill("#123456");await inner.getByLabel("字形",{exact:true}).selectOption("bold");await inner.getByRole("tab",{name:"填充",exact:true}).click();await inner.getByRole("button",{name:"背景色 #a9d18e",exact:true}).click();await inner.getByRole("button",{name:"确定",exact:true}).click();await inner.waitFor({state:"detached"});expect(await outer.getByRole("textbox",{name:"字体",exact:true}).inputValue()).toBe("Arial");expect(await outer.getByRole("spinbutton",{name:"字号",exact:true}).inputValue()).toBe("22");expect(await outer.getByRole("textbox",{name:"字体颜色",exact:true}).inputValue()).toBe("#123456");expect(await outer.getByRole("textbox",{name:"填充颜色",exact:true}).inputValue()).toBe("#a9d18e");expect(await outer.getByRole("textbox",{name:"数字格式",exact:true}).inputValue()).toBe("0.0000");await outer.getByRole("button",{name:"确定",exact:true}).click();await outer.waitFor({state:"detached"});const result=await h.page.evaluate(async()=>{const d=(window as any).daily;await d.wb.settled();const shared=d.session.getStyles(),name=shared.workbook.cellStyles.names.find((n:any)=>n.name==="嵌套回写"),definition=shared.workbook.cellStyles.definitions.find((s:any)=>s.styleId===name.styleId),resolver=new d.core.SourceStyleResolver([shared.themeCss],d.core.DEFAULT_DOCUMENT_READ_LIMITS),css=resolver.classStyle(definition.cssClass),code=shared.workbook.numberFormats.find((f:any)=>f.formatId===definition.numberFormatId).code;await d.wb.dispose();await d.session.dispose();return{css,code,errors:(window as any).reported};});expect(result.css).toMatchObject({"font-family":'"Arial"',"font-size":"22pt","font-weight":"bold","--office-cell-foreground-color":"#123456","--office-cell-fill-color":"#a9d18e"});expect(result.code).toBe("0.0000");expect(result.errors).toEqual([]);
 }finally{await h.close();}});

it("clears stale copy-name conflict fields when changing either the action or source sheet",async()=>{const h=await createWorkbenchV3Browser({entry});try{
 await h.page.evaluate(async()=>{await(window as any).createDaily();const d=(window as any).daily;await d.session.addSheet("其他工作表");const facade=new Proxy(d.session,{get(target,key){if(key==="copySheet")return async()=>{throw new (window as any).dialogApi.DialogError("InvalidOperation","名称冲突",[{code:"copy-name-conflict",path:["named-id"],message:"本地名称"}]);};return Reflect.get(target,key,target);}});(window as any).dialogApi.createWorkbookSheetDialog(d.wb.element,facade,d.wb.editor,async(work:any)=>work()).show();});const dialog=h.page.getByRole("dialog",{name:"工作表管理",exact:true}),action=dialog.getByLabel("工作表操作",{exact:true});await action.selectOption("copy");await dialog.getByRole("button",{name:"确定",exact:true}).click();await expect.poll(()=>dialog.locator("[data-copy-name-conflict]").count()).toBe(1);await action.selectOption("properties");expect(await dialog.locator("[data-copy-name-conflict]").count()).toBe(0);await action.selectOption("copy");await dialog.getByRole("button",{name:"确定",exact:true}).click();await expect.poll(()=>dialog.locator("[data-copy-name-conflict]").count()).toBe(1);await dialog.getByLabel("管理工作表",{exact:true}).selectOption({label:"其他工作表"});expect(await dialog.locator("[data-copy-name-conflict]").count()).toBe(0);await dialog.getByRole("button",{name:"取消",exact:true}).click();await h.page.evaluate(async()=>{const d=(window as any).daily;await d.wb.dispose();await d.session.dispose();});expect(h.errors).toEqual([]);
 }finally{await h.close();}});

it("resets selection color bars and exposes mixed font, size, number and paint states",async()=>{const h=await createWorkbenchV3Browser({entry});try{
 const result=await h.page.evaluate(async()=>{await(window as any).createDaily();const d=(window as any).daily,e=d.wb.editor,sheet=await d.session.addSheet("混合格式");await e.setSheet(sheet);e.select({from:{row:0,column:0},to:{row:0,column:0}});await e.formatSelection({"font-family":'"Arial"',"font-size":"105pt",color:"#ff0000","background-color":"#ff0000"},{numberFormatCode:"0.00"});await d.wb.settled();await d.wb.executeCommand("font-grow");const grow=e.getState().format.fontSize;await d.wb.executeCommand("font-shrink");const shrink=e.getState().format.fontSize;e.select({from:{row:1,column:0},to:{row:1,column:0}});await e.formatSelection({"font-family":'"Liberation Serif"',"font-size":"14pt",color:"#0000ff","background-color":"#0000ff"},{numberFormatCode:"General"});e.select({from:{row:0,column:0},to:{row:1,column:0}});await d.wb.settled();const placeholders=["字体","字号","数字格式"].map(label=>d.wb.element.querySelector('[role="combobox"][aria-label="'+label+'"]').placeholder),bars=["字体颜色","填充颜色"].map(label=>{const b=d.wb.element.querySelector('button[aria-label="'+label+'"]');return{mixed:b.getAttribute("aria-valuetext"),style:b.querySelector(".wb-color-symbol").style.borderBottomStyle};});e.select({from:{row:3,column:0},to:{row:3,column:0}});await d.wb.settled();const fill=d.wb.element.querySelector('button[aria-label="填充颜色"] .wb-color-symbol').style.borderBottomColor;await d.wb.dispose();await d.session.dispose();return{placeholders,bars,fill,grow,shrink,errors:(window as any).reported};});expect(result).toMatchObject({placeholders:["混合","混合","混合"],bars:[{mixed:"混合",style:"dashed"},{mixed:"混合",style:"dashed"}],fill:"rgb(208, 208, 208)",grow:110,shrink:100,errors:[]});expect(h.errors).toEqual([]);
 }finally{await h.close();}});

it.each(["preserve","formatsOnly"])("uses the current %s format mode for real handle drags",async mode=>{const h=await createWorkbenchV3Browser({entry});try{
 await h.page.evaluate(async()=>{await(window as any).createDaily();const d=(window as any).daily,e=d.wb.editor;d.fillSheet=await d.session.addSheet("填充模式");await e.setSheet(d.fillSheet);await d.session.setCells([{sheetId:d.fillSheet,row:0,column:0,cell:{value:7}},{sheetId:d.fillSheet,row:1,column:0,cell:{value:99}}]);e.select({from:{row:0,column:0},to:{row:0,column:0}});await e.formatSelection({"background-color":"#ff0000"});e.select({from:{row:1,column:0},to:{row:1,column:0}});await e.formatSelection({"background-color":"#0000ff"});e.select({from:{row:0,column:0},to:{row:0,column:0}});await d.wb.settled();});const trigger=h.page.getByRole("button",{name:"填充",exact:true});await trigger.scrollIntoViewIfNeeded();await h.page.evaluate(()=>new Promise<void>(yes=>requestAnimationFrame(()=>requestAnimationFrame(()=>yes()))));await trigger.click();await h.page.getByRole("menuitemcheckbox",{name:mode==="preserve"?"保留目标格式":"仅填充格式",exact:true}).click();const coordinates=await h.page.evaluate(()=>{const d=(window as any).daily,e=d.wb.editor,box=e.surface.interactionCanvas.getBoundingClientRect(),from=e.surface.cellRect(0,0),to=e.surface.cellRect(1,0);return{x:box.x+from.x+from.width-1,y:box.y+from.y+from.height-1,toX:box.x+to.x+to.width/2,toY:box.y+to.y+to.height/2};});await h.page.mouse.move(coordinates.x,coordinates.y);await h.page.mouse.down();await h.page.mouse.move(coordinates.toX,coordinates.toY,{steps:5});await h.page.mouse.up();const result=await h.page.evaluate(async()=>{const d=(window as any).daily;await d.wb.settled();const cell=await d.session.getCell(d.fillSheet,1,0),shared=d.session.getStyles(),r=new d.core.SourceStyleResolver([shared.themeCss],d.core.DEFAULT_DOCUMENT_READ_LIMITS),color=r.classStyle(shared.workbook.styles[cell.styleId??0].cssClass)["--office-cell-fill-color"];await d.wb.executeCommand("undo");const undone=(await d.session.getCell(d.fillSheet,1,0)).value;await d.wb.dispose();await d.session.dispose();return{cell,color,undone,errors:(window as any).reported};});expect(result.cell.value).toBe(mode==="preserve"?7:99);expect(result.color).toBe(mode==="preserve"?"#0000ff":"#ff0000");expect(result.undone).toBe(99);expect(result.errors).toEqual([]);
 }finally{await h.close();}});


it("infers numeric series from two merged logical seeds when only a fill format is supplied",async()=>{const h=await createWorkbenchV3Browser({entry});try{const result=await h.page.evaluate(async()=>{await(window as any).createDaily();const d=(window as any).daily,e=d.wb.editor,sheet=await d.session.addSheet("合并种子");await e.setSheet(sheet);for(const [row,value]of [[0,2],[2,4]] as const){await d.session.setCell(sheet,row,0,{value});await d.session.mergeCells({sheetId:sheet,from:{row,column:0},to:{row:row+1,column:1}});}await e.fill({from:{row:0,column:0},to:{row:3,column:1}},{from:{row:0,column:0},to:{row:7,column:1}},{format:"preserve"});const values=[];for(const row of [4,6])values.push((await d.session.getCell(sheet,row,0)).value);await d.wb.executeCommand("undo");const undone=(await d.session.getCell(sheet,4,0)).value;await d.wb.dispose();await d.session.dispose();return{values,undone,errors:(window as any).reported};});expect(result).toEqual({values:[6,8],undone:null,errors:[]});expect(h.errors).toEqual([]);}finally{await h.close();}});

it("synchronizes nested named-style fills and resets tint/alpha on an outer solid color", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => { await (window as any).createDaily(); });
    for (const kind of ["none", "solid", "linear", "darkGrid"]) {
      await h.page.evaluate(async () => { await (window as any).daily.wb.executeCommand("named-style-new"); });
      const outer = h.page.getByRole("dialog", { name: "新建命名单元格样式", exact: true }); await outer.getByRole("textbox", { name: "样式名称", exact: true }).fill("填充同步-" + kind); await outer.getByRole("textbox", { name: "填充颜色", exact: true }).fill("#112233");
      await outer.getByRole("button", { name: "格式…", exact: true }).click(); const inner = h.page.getByRole("dialog", { name: "设置单元格格式", exact: true }); await inner.getByRole("tab", { name: "填充", exact: true }).click(); await inner.getByLabel("填充方式", { exact: true }).selectOption(kind);
      if (kind !== "none") { await inner.getByRole("textbox", { name: "填充前景色", exact: true }).fill("#445566"); await inner.getByRole("textbox", { name: "填充背景色", exact: true }).fill("#ffffff"); }
      await inner.getByRole("button", { name: "确定", exact: true }).click(); await inner.waitFor({ state: "detached" });
      if (kind === "none" || kind === "solid") expect(await outer.getByRole("textbox", { name: "填充颜色", exact: true }).inputValue()).toBe(kind === "none" ? "transparent" : "#445566");
      if (kind === "solid") await outer.getByRole("textbox", { name: "填充颜色", exact: true }).fill("#778899");
      await outer.getByRole("button", { name: "确定", exact: true }).click(); await outer.waitFor({ state: "detached" });
    }
    const result = await h.page.evaluate(async () => { const d = (window as any).daily, s = d.session.getStyles(), resolver = new d.core.SourceStyleResolver([s.themeCss], d.core.DEFAULT_DOCUMENT_READ_LIMITS), fills = Object.fromEntries(s.workbook.cellStyles.names.filter((n: any) => n.name.startsWith("填充同步-")).map((n: any) => { const definition = s.workbook.cellStyles.definitions.find((v: any) => v.styleId === n.styleId); return [n.name.slice(5), resolver.specifiedClass(definition.cssClass)]; })); await d.wb.dispose(); await d.session.dispose(); return { fills, errors: (window as any).reported }; });
    expect(result.fills.none).toMatchObject({ "background-color": "transparent", "--office-cell-fill-kind": "none", "--office-cell-fill-color": "initial" }); expect(result.fills.solid).toMatchObject({ "background-color": "#778899", "--office-cell-fill-color": "#778899", "--office-cell-fill-tint": "0", "--office-cell-fill-native-alpha": "initial" }); for (const kind of ["linear", "darkGrid"]) expect(result.fills[kind]["background-color"]).toBeUndefined(); expect(result.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it.each(["Enter", "Control+Enter"])("MAC-XLSX-ZOOM %s scales the grid, selects B1 at 125% and keeps formula input and undo aligned", async key => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async original => { await (window as any).createDaily(original); }, key === "Control+Enter");
    const read = () => h.page.evaluate(async () => {
      const { wb, session, sheet } = (window as any).daily;
      await wb.settled();
      const surface = wb.editor.surface;
      const cell = surface.cellRect(0, 1), rect = surface.element.getBoundingClientRect();
      const ratio = rect.width / surface.element.clientWidth;
      return { width: cell.width * ratio, x: rect.left + (cell.x + cell.width / 2) * ratio, y: rect.top + (cell.y + cell.height / 2) * ratio,
        revision: session.previewRevision, undo: session.canUndo, selection: wb.editor.selection.from, cell: await session.getCell(sheet, 0, 1) };
    });
    const before = await read();
    await h.page.getByRole("button", { name: "放大", exact: true }).click();
    const zoomed = await read();
    expect(zoomed.width / before.width).toBeCloseTo(1.25, 2);
    await h.page.mouse.click(zoomed.x, zoomed.y);
    expect(await read()).toMatchObject({ selection: { row: 0, column: 1 }, undo: false, revision: before.revision });
    const formula = h.page.getByLabel("公式栏", { exact: true });
    await formula.fill("=2*9");
    await formula.press(key);
    expect(await read()).toMatchObject({ cell: { value: 18, formula: "=2*9" }, revision: before.revision + 1 });
    const selection = (await read()).selection;
    if (key === "Control+Enter") expect(selection).toEqual({ row: 0, column: 1 });
    await h.page.getByRole("button", { name: "缩小", exact: true }).click();
    expect(await read()).toMatchObject({ width: before.width, selection });
    if (key === "Control+Enter") expect(await h.page.getByLabel("名称框", { exact: true }).inputValue()).toBe("B1");
    await h.page.evaluate(async () => { await (window as any).daily.session.undo(); });
    expect(await read()).toMatchObject({ cell: before.cell, undo: false });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-XLSX-NUMBER applies all twelve Office formats to a range and reopens each XLSX with a single undo", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const d = await (window as any).createDaily();
      await d.session.setCell(d.sheet, 0, 0, {value: 12.3});
      d.wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 1, column: 0 } });
      await d.wb.settled();
    });
    // V1 compared the entire source except the revision manifest. Reopen
    // durable V3 data and compare every tile, source asset and style token.
    // Native XML can legitimately be reserialized with different prefixes.
    const source = () => h.page.evaluate(async () => {
      const { core, session, store } = (window as any).daily;
      await session.flush();
      const saved = core.createWorkbookKernelSession({ store, actorId: "verify-format", clientOptions: { inlineFallback: true } });
      try {
        await saved.open();
        const manifest = core.decodeChunkManifest(await store.readManifest());
        await saved.ensureChunksLoaded(Object.keys(manifest.chunkIndex));
        const { tokens, themeCss } = await store.readStyles();
        const { catalogStamp, ...data } = tokens.workbook.data;
        // Absent collections and the implicit shared theme have these defaults
        // until the first catalog edit. Keep all authored values in the comparison.
        tokens.workbook.data = { axisEdits: [], visualRules: [], richTextCells: [], themeCss, ...data };
        const binary = (bytes: Uint8Array) => {
          let s = "";
          for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192));
          return btoa(s);
        };
        const tiles: Record<string, string> = {}, assets: Record<string, string> = {};
        for (const [id, tile] of saved.store.tiles)
          tiles[id] = binary(core.encodeWorkbookTile({ ...tile, clocks: new Map() }));
        for (const id of Object.keys(manifest.assetIndex))
          assets[id] = binary(await store.readRange(id, 0, manifest.assetIndex[id].byteLength));
        return { tokens, themeCss, tiles, assets };
      } finally { await saved.dispose(); }
    });
    const original = await source();
    for (const [id, code, builtin] of [
      ["numberGeneral", "General", 0], ["numberNumber", "0.00", 2], ["numberCurrency", "¥#,##0.00"],
      ["numberAccounting", '_ ¥* #,##0.00_ ;_ ¥* -#,##0.00_ ;_ ¥* "-"??_ ;_ @_ '],
      ["numberShortDate", "yyyy/m/d"], ["numberLongDate", 'yyyy"年"m"月"d"日"'], ["numberTime", "h:mm:ss", 21],
      ["numberPercent", "0.00%", 10], ["numberFraction", "# ?/?", 12], ["numberScientific", "0.00E+00", 11],
      ["numberText", "@", 49], ["number-comma", "#,##0.00", 4],
    ] as const) {
      const r = await h.page.evaluate(async id => {
        const d = (window as any).daily;
        const cells = () => Promise.all([0,1].map(row => d.session.getCell(d.sheet, row, 0)));
        const format = (styles: any, cell: any) => {
          const book = styles.workbook, key = book.styles[cell.styleId ?? 0]?.numberFormatId;
          return book.numberFormats.find((x: any) => x.formatId === key);
        };
        const before = await cells();
        await d.wb.executeCommand(id); await d.wb.settled();
        const edited = await cells(), reopened = await d.export();
        const formats = edited.map(cell => format(d.session.getStyles(), cell));
        await d.session.undo(); await d.wb.settled();
        return { before, edited, formats, native: format(reopened.styles, reopened.cell), value: reopened.cell.value, restored: await cells() };
      }, id);
      expect(r.formats.map((f: any) => f?.code), id).toEqual([code, code]);
      expect(r.edited[0].value, id).toBe(12.3);
      expect(r.value, id).toBe(12.3);
      expect(r.native?.code === code || builtin !== undefined && r.native?.builtinId === builtin, id + JSON.stringify(r.native)).toBe(true);
      expect(r.restored, id).toEqual(r.before);
      expect(await source(), id).toEqual(original);
      const undone = await h.page.evaluate(() => (window as any).daily.export());
      expect(undone.cell, id).toEqual(r.before[0]);
    }
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-CHROME-EXCEL keeps native Home dimensions, view zoom and reset outside document history", async () => {
  const h = await createWorkbenchV3Browser({ entry }), page = h.page;
  try {
    await page.evaluate(async () => { await (window as any).createDaily(); });
    await checkMacOfficeChrome(page);
    await page.getByRole("tab",{name:"视图",exact:true}).click();
    await page.getByRole("button",{name:"缩放",exact:true}).click({timeout:3000});
    const dialog = page.getByRole("dialog",{name:"缩放",exact:true});
    await dialog.getByRole("spinbutton").fill("75");
    await dialog.getByRole("button",{name:"确定",exact:true}).click();
    const slider = page.getByRole("slider",{name:"工作簿缩放"});
    await expect.poll(()=>slider.inputValue()).toBe("75");
    await page.getByRole("button",{name:"100%",exact:true}).click();
    await expect.poll(()=>slider.inputValue()).toBe("100");
    expect(await page.evaluate(()=>(window as any).daily.session.canUndo)).toBe(false);
  } finally { await h.close(); }
});

it("MAC-XLSX-DIALOG keeps the format modal visible and routes number and formula buttons through shared history", async () => {
  const h = await createWorkbenchV3Browser({ entry, viewport:{width:1600,height:1000} }), page = h.page;
  try {
    await page.evaluate(async()=>{ await (window as any).createDaily(); });
    const read = () => page.evaluate(async()=>{
      const {session,wb,sheet}=(window as any).daily;
      await wb.settled();
      return {cell:await session.getCell(sheet,0,0), undo:session.canUndo};
    });
    const before = await read(), formats = page.getByRole("combobox",{name:"数字格式",exact:true});
    expect(await formats.isEnabled({timeout:3000})).toBe(true);
    await page.getByRole("button",{name:"格式",exact:true}).click({timeout:3000});
    await page.getByRole("menuitem",{name:"设置单元格格式…",exact:true}).click({timeout:3000});
    const dialog = page.getByRole("dialog",{name:"设置单元格格式",exact:true});
    await dialog.waitFor({timeout:3000});
    expect(await dialog.evaluate(el=>{
      const r=el.getBoundingClientRect();
      const root=el.getRootNode() as ShadowRoot;
      return (el as HTMLDialogElement).open && el.matches(":modal") && r.width>0 && r.height>0 &&
        el.contains(root.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2));
    })).toBe(true);
    expect(await dialog.getByRole("tab").allTextContents()).toEqual(["数字","对齐","字体","边框","填充","保护"]);
    await dialog.getByRole("tab",{name:"字体",exact:true}).click();
    expect(await dialog.getByLabel("西文字体",{exact:true}).isVisible()).toBe(true);
    await dialog.getByRole("button",{name:"取消",exact:true}).click();
    expect(await read()).toEqual(before);
    await formats.fill("货币"); await formats.press("Enter");
    await expect.poll(()=>formats.inputValue()).toBe("货币");
    const formatted = await read();
    expect(formatted.undo).toBe(true);
    expect(formatted.cell.styleId).not.toBe(before.cell.styleId);
    const input = page.getByLabel("公式栏",{exact:true});
    await input.fill("42");
    await page.getByRole("button",{name:"确认公式",exact:true}).click();
    await expect.poll(async()=>(await read()).cell.value).toBe(42);
    await input.fill("cancelled");
    await page.getByRole("button",{name:"取消公式",exact:true}).click();
    await expect.poll(()=>input.inputValue()).toBe("42");
    expect((await read()).cell.value).toBe(42);
    const undo = () => page.evaluate(()=>(window as any).daily.wb.executeCommand("undo"));
    await undo(); expect(await read()).toEqual(formatted);
    await undo(); expect(await read()).toEqual(before);
    expect(await page.locator(".wb-status").evaluate(el=>el.getBoundingClientRect().bottom)).toBeLessThanOrEqual(1001);
    expect(await page.evaluate(()=>(window as any).reported)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("loads a hosted alias once before the standalone WorkbookWorkbench first paints", async () => {
  const parts = new Map(readDocumentZip(values));
  const source='Authorized Test Serif', family='SDK Hosted Serif';
  for(const k of ['xl/styles.xml','xl/theme/theme1.xml'])if(parts.has(k))parts.set(k,new TextEncoder().encode(new TextDecoder().decode(parts.get(k)).replace(/Noto Sans CJK SC|Liberation Sans/g,source)));
  const input=Array.from(writeOpcZip(parts));
  const entry=`
  ${reactWorkbenchTestHelpers}
  import * as core from '@doffi/core';
  import {WorkbookWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/workbook/WorkbookWorkbench.tsx")};
  import {importXlsxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/xlsx/chunk-codec/codec.ts")};

  window.startTest = async ()=>{
   const store=new core.InMemoryWorkbookChunkStore({formatVersion:2,documentId:'daily-ui',kind:'workbook',outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
   await importXlsxToChunkedPackage(new Uint8Array(${JSON.stringify(input)}),store,{documentId:'daily-ui'});
   const session=core.createWorkbookKernelSession({actorId:'daily',store,clientOptions:{workerUrl:'/workbook-worker.js'}});await session.open();const events=[],errors=[];
   const family=${JSON.stringify(family)},source=${JSON.stringify(source)};
   const fonts=[{family,aliases:[source],equivalentAliases:true,load:async()=>{events.push("load");return(await fetch('/fonts/serif-regular.woff2')).arrayBuffer()}}];
   const metrics=session.setLayoutMetrics.bind(session);session.setLayoutMetrics=(...args)=>{events.push(['metrics',...args]);return metrics(...args)};
   const app=mountReactWorkbench(document.getElementById('host'),WorkbookWorkbench,{session,mode:"edit",fonts,onError:error=>errors.push(String(error))});
   const w=app.handle;await w.ready;await w.settled();const surf=w.editor.surface;
   const values={events,installed:[...document.fonts].some(face=>face.family===family&&face.status==='loaded'),hasAlias:session.getStyles().themeCss.includes(source),effective:surf.resolveCellFont(source),actual:surf.painter.textStyle(surf.painter.style(0)).ascii,canUndo:session.canUndo,errors};await app.dispose();await session.dispose();return values;
  };
  `;
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(() => (window as any).startTest());
    expect(result).toMatchObject({ events: ["load"], installed: true, hasAlias: true,
      effective: [{ requestedFamily: source, selectedFamily: family, substituted: false }], canUndo: false, errors: [] });
    expect(result.actual).toContain(family);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
}, 90000);

it("paints the visible blank Excel grid at 100% and 125% without extending the stored sheet", async () => {
  const h = await createWorkbenchV3Browser({ entry, viewport: { width: 1440, height: 1000 } });
  try {
    const states = await h.page.evaluate(async () => {
      const w = window as any;
      await w.createDaily(true);
      const { wb, session } = w.daily, surface = wb.editor.surface, states = [];
      const source = session.getStyles().workbook.sheets[0];
      for (const zoom of [1, 1.25]) {
        surface.setZoom(zoom); await surface.settled();
        const { totalHeight, defaultRowHeight } = surface.axisMetrics;
        const y = Math.round(24 + totalHeight + defaultRowHeight * 2);
        const ctx = surface.gridCanvas.getContext("2d");
        const red = (offset: number) => ctx.getImageData(Math.round(60 * zoom), Math.round((y + offset) * zoom), 1, 1).data[0];
        states.push({ line: Math.min(red(-1), red(0), red(1)), empty: red(5), hit: surface.hitTest(60, y),
          same: source === session.getStyles().workbook.sheets[0], undo: session.canUndo });
      }
      await wb.dispose(); await session.dispose(); return states;
    });
    for (const state of states) {
      expect(state.line).toBeLessThan(250); expect(state.empty).toBe(255);
      expect(state.hit).toBeUndefined(); expect(state.same).toBe(true); expect(state.undo).toBe(false);
    }
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-XLSX selects a scaled native table button and filters only the data rows, with undo and redo", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  const table = readFileSync(new URL("../../../examples/xlsx/05-native-table.xlsx", import.meta.url));
  try {
    const point = await h.page.evaluate(async bytes => {
      const w = window as any;
      await w.createDaily(true, bytes, true);
      const surface = w.daily.wb.editor.surface;
      const normal = surface.screenScale;
      surface.setZoom(1.25);
      await surface.settled();
      const cell = surface.cellRect(0, 0), rect = surface.element.getBoundingClientRect(), ratio = surface.screenScale;
      return { normal, ratio, x: rect.left + (cell.x + cell.width - 8) * ratio, y: rect.top + (cell.y + cell.height - 8) * ratio };
    }, Array.from(table));
    expect(point.normal).toBe(.75);
    expect(point.ratio).toBe(.9375);
    await h.page.mouse.click(point.x, point.y);
    const popup = h.page.locator("[data-workbook-filter]");
    await popup.getByLabel("筛选值").fill("甲", { timeout: 2000 });
    await popup.getByRole("button", { name: "筛选", exact: true }).click();
    await popup.waitFor({ state: "detached", timeout: 3000 });
    const result = await h.page.evaluate(async () => {
      const { session, wb } = (window as any).daily;
      const read = async () => {
        await wb.settled();
        const metadata = session.getStyles().workbook.sheets[0].metadata;
        return [metadata.tables[0].autoFilter.columns[0]?.criterion?.values[0] ?? null, !!metadata.autoFilter,
          wb.editor.surface.axisSize("row", 5) > 0, !!wb.editor.surface.cellRect(2, 0)];
      };
      const filtered = await read();
      await session.undo(); const undone = await read();
      await session.redo(); const redone = await read();
      return { filtered, undone, redone, errors: (window as any).reported };
    });
    expect(result).toEqual({ filtered: ["甲", false, true, false], undone: [null, false, true, true], redone: ["甲", false, true, false], errors: [] });
  } finally { await h.close(); }
});

it("MAC-XLSX uses a shared screen origin for Mac grid, scroll track and drawing layers", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const offsets = await h.page.evaluate(async bytes => {
      const w = window as any;
      await w.createDaily(true, bytes, true);
      const { wb, session } = w.daily;
      const surface = wb.editor.surface;
      const offsets: number[] = [];
      for (const zoom of [1, 1.5]) {
        surface.setZoom(zoom);
        await wb.settled();
        const origin = surface.element.getBoundingClientRect().left;
        const x = surface.cellRect(0, 0).x * surface.screenScale;
        for (const selector of ["[data-workbook-v3-drawings]", '[data-workbook-scrollbar="horizontal"]']) {
          offsets.push(Math.abs(surface.element.querySelector(selector).getBoundingClientRect().left - origin - x));
        }
        offsets.push(Math.abs(x - 22 * zoom));
      }
      await wb.dispose(); await session.dispose();
      return offsets;
    }, Array.from(readFileSync(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))));
    expect(Math.max(...offsets)).toBeLessThan(.1);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("applies and undoes an editable quick style in the wide Excel ribbon and keeps the menu at narrow widths",async()=>{
  const h=await createWorkbenchV3Browser({entry}),p=h.page;
  try {
    await p.setViewportSize({width:1920,height:980});
    await p.evaluate(async()=>{await (window as any).createDaily();});
    const gallery=p.getByRole("group",{name:"快速单元格样式"});
    await gallery.waitFor({state:"visible",timeout:3000});
    const read=()=>p.evaluate(async()=>{const d=(window as any).daily;await d.wb.settled();return {cell:await d.session.getCell(d.sheet,0,0),css:await d.css()};});
    const before=await read();
    await gallery.getByRole("button",{name:"好",exact:true}).click();
    const after=await read();
    expect(after.cell.value).toEqual(before.cell.value);
    expect(after.css["background-color"].toLowerCase()).toBe("#c6efce");
    expect(after.css.color.toLowerCase()).toBe("#006100");
    await p.evaluate(async()=>{await (window as any).daily.session.undo();});
    expect((await read()).cell).toEqual(before.cell);
    await p.setViewportSize({width:1050,height:800});
    await gallery.waitFor({state:"hidden",timeout:3000});
    expect(await p.getByRole("button",{name:"命名单元格样式",exact:true}).isEnabled()).toBe(true);
    expect(await p.evaluate(()=>(window as any).reported)).toEqual([]);
  } finally {await h.close();}
});

it("MAC-XLSX paints one untinted active cell across a frozen merge and centers text at both zoom levels", async () => {
  const parts = new Map(readDocumentZip(new Uint8Array(readFileSync(new URL("../../../examples/xlsx/03-structure.xlsx", import.meta.url)))));
  const path = "xl/worksheets/sheet1.xml";
  parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)!)
    .replace('<mergeCells count="2">', '<mergeCells count="3"><mergeCell ref="A1:D1"/>')));
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async input => {
      const w = window as any;
      await w.createDaily(true, input, true);
      const { wb, session } = w.daily, surface = wb.editor.surface;
      try {
        const states = [];
        for (const zoom of [1, 1.5]) {
          surface.setZoom(zoom);
          await wb.settled();
          const box = surface.cellRect(0, 0), canvas = surface.interactionCanvas;
          const scale = surface.screenScale * devicePixelRatio;
          const alpha = (x: number, y: number) => canvas.getContext("2d")
            .getImageData(Math.floor((x + box.x) * scale), Math.floor((y + box.y) * scale), 1, 1).data[3];
          const split = surface.axisSize("column", 0);
          states.push([alpha(6, box.height / 2), alpha(split - 1, box.height / 2),
            alpha(box.width - 1, box.height / 2), alpha(box.width - 10, 1)]);
        }
        const ctx = document.createElement("canvas").getContext("2d")!;
        const strokes: string[] = [], tops: number[] = [];
        ctx.strokeText = value => { strokes.push(value); };
        ctx.fillText = (_value, _x, y) => { tops.push(y); };
        const painter = surface.painter;
        // Simulate installed system families even on the CI font image.
        const resolve = painter.resolvedFamily;
        painter.resolvedFamily = (name: string) => name;
        const draw = (value: string, family: string, weight: string) => painter.text(ctx,
          { x: 0, y: 0, width: 120, height: 48 }, { value, styleId: 0 },
          { "font-family": family, "font-size": "12pt", "font-weight": weight, "--office-cell-vertical": "center" });
        try {
          draw("复核", "SimSun", "bold"); draw("审定", "黑体", "700");
          draw("小计", "SimSun", "normal"); draw("合计", "Microsoft YaHei", "bold");
          const face = new FontFace("SimSun", 'local("Arial")', { weight: "700" });
          document.fonts.add(face);
          try { draw("注册字面", "SimSun", "700"); } finally { document.fonts.delete(face); }
        } finally { painter.resolvedFamily = resolve; }
        return { states, strokes, tops };
      } finally { await wb.dispose(); await session.dispose(); }
    }, Array.from(writeOpcZip(parts)));
    for (const [inside, split, right, top] of result.states) {
      expect([inside, split]).toEqual([0, 0]);
      expect(right).toBeGreaterThan(100);
      expect(top).toBeGreaterThan(100);
    }
    expect(result.strokes).toEqual(["复核", "审定"]);
    for (const top of result.tops) expect(top).toBeCloseTo(16, 2);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
