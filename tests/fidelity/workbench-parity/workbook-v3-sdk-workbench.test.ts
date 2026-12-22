import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-v3-harness.js";

const entry = `
${reactWorkbenchTestHelpers}
window.setReactControlValue = setReactControlValue; window.flushReact=flushSync;

import * as core from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")};
import { projectWorkbookV3Preview } from ${JSON.stringify(workbenchRepository + "/packages/core/src/internal.ts")};
import { WorkbookWorkbench } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/workbook/WorkbookWorkbench.tsx")};
function mountWorkbookWorkbench(container, session, options = {}) { const adapter = mountReactWorkbench(container, WorkbookWorkbench, { ...options, session }); const handle = adapter.handle; return new Proxy(handle, { get(target, key) { if (key === "update") return next => adapter.update(next); if (key === "refreshReact") return () => adapter.update({}); if (key === "dispose") return () => adapter.dispose(); if (key === "setTab") return id => flushSync(() => target.setTab(id)); if (key === "setAgentRuns") return ids => flushSync(() => target.setAgentRuns(ids)); const value = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value; } }); }
window.workbookSDK = { core, mountWorkbookWorkbench };
window.createBook = async (options = {}) => {
 const {InMemoryWorkbookChunkStore, createColumnarTile, encodeWorkbookTile, createWorkbookKernelSession, CellValueType} = core;
 if (!window.fixedBookFont) { const face = new FontFace("Doffi Sans SC", "url(/fonts/sans-regular.woff2)"); await face.load(); document.fonts.add(face); window.fixedBookFont = face; }
 const store = new InMemoryWorkbookChunkStore({formatVersion:2,documentId:'sdk-book-'+Math.random(),kind:'workbook',outline:[],chunkIndex:{'s1.t0.0':{snapshotPath:'chunks/s1.t0.0.snap.bin'}},assetIndex:{},versionVector:{}});
 const data={dateSystem:'1900',sheets:[{sheetId:'s1',name:'Sheet1',rowCount:1000,columnCount:20,defaultRowHeight:20,defaultColumnWidth:72,tileIds:['s1.t0.0']},{sheetId:'s2',name:'Sheet2',rowCount:100,columnCount:20,defaultRowHeight:20,defaultColumnWidth:72,tileIds:[]}],strings:[''],styles:[{cssClass:'base'},{cssClass:'bold',name:'强调'}]};
 if (options.diagnosticsSource) data.visualRules = [{sheetId:'s1',origin:{row:0,column:0},dialect:'legacy',showValue:true,stopIfTrue:false,kind:'dataBar',ruleId:'producer-case',priority:1,ranges:[{from:{row:0,column:0},to:{row:1,column:0}}],thresholds:[{type:'num',value:0,gte:true},{type:'num',value:200,gte:true}],minLength:10,maxLength:90,fillClass:'diagnostic-bar',gradient:false,border:false,direction:'context',axisPosition:'none',negativeBarColorSameAsPositive:true,negativeBarBorderColorSameAsPositive:true}];
 await store.writeStyles({colors:{},fonts:{},styles:{},numbering:{},workbook:{format:'doffi-workbook-chunks',version:1,data}},'.base{font-family:"Doffi Sans SC",sans-serif;font-size:11pt}.bold{font-weight:700}.diagnostic-bar{--office-scale-color:#36a46a}');
 const tile=createColumnarTile(0,0);for(let row=0;row<30;row++)for(let column=0;column<8;column++){let at=column*256+row;tile.types[at]=CellValueType.Number;tile.numbers[at]=row*20+column;}
 await store.commitChunkSnapshot('s1.t0.0',encodeWorkbookTile(tile),0);
 const session=createWorkbookKernelSession({actorId:'sdk-human',store,clientOptions:{workerUrl:'/workbook-worker.js'}});await session.open();
 const host=document.createElement('div');host.style.cssText='height:720px;min-height:0;flex:1;min-width:0';document.getElementById('host').append(host);
 const wb=mountWorkbookWorkbench(host,session,{mode:'edit',...options});await wb.ready;await wb.settled();return{store,session,host,wb};
};`;

it("mounts isolated accessible chrome outside the two-canvas editor and updates modes without remounting", async () => {
  const h = await createWorkbenchV3Browser({ entry, hostname: "doffi.lan" });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb, session, host } = await w.createBook({ title: "第一工作簿" }), second = await w.createBook({ title: "第二工作簿" });
      const root = wb.editor.element, canvases = Array.from(root.querySelectorAll("canvas")), ids = Array.from(document.querySelectorAll("[id]")).map((node: any) => node.id);
      const counts = { nodes: root.querySelectorAll("*").length, canvases: canvases.length, cells: root.querySelectorAll("td,th,[data-row][data-column]").length, reviewInside: !!root.querySelector("[data-doffi-workbook-review]") };
      wb.setTab("data"); await wb.setMode("readonly"); const fallback = wb.element.querySelector('[role="tab"][aria-selected="true"]').textContent, collapsed = wb.element.querySelector(".wb-ribbon").hidden, dataDisabled = wb.element.querySelector('[role="tab"][aria-controls$="-data"]').disabled;
      wb.setTab("view"); const viewExpanded = !wb.element.querySelector(".wb-ribbon").hidden;
      await wb.setMode("edit"); wb.update({ mode: "readonly" }); wb.update({ mode: "edit" }); await wb.settled(); const lastModeWins = wb.editor.currentMode === "edit"; wb.update({ title: "已更新", className: "host-theme" });
      const sameCanvas = root === wb.editor.element && canvases.every((canvas, index) => canvas === root.querySelectorAll("canvas")[index]);
      const firstLabel = host.querySelector("header h1").textContent, secondLabel = second.host.querySelector("header h1").textContent;
      await wb.dispose(); const disabled = wb.commands().every((command: any) => !command.enabled); let rejected = false; try { await wb.executeCommand("copy"); } catch (error: any) { rejected = error.code === "InvalidOperation"; }
      const externalSessionAlive = (await session.getCell("s1", 0, 0)).value === 0, removed = !host.querySelector(".doffi-wb-root"); await second.wb.dispose(); await session.dispose(); await second.session.dispose();
      return { lastModeWins, counts, uniqueIds: new Set(ids).size === ids.length, fallback, collapsed, dataDisabled, viewExpanded, sameCanvas, firstLabel, secondLabel, disabled, rejected, externalSessionAlive, removed, insecure: !window.isSecureContext };
    });
    expect(result).toMatchObject({ lastModeWins: true, counts: { canvases: 2, cells: 0, reviewInside: false }, uniqueIds: true, fallback: "开始", collapsed: true, dataDisabled: true, viewExpanded: true, sameCanvas: true, firstLabel: "已更新", secondLabel: "第二工作簿", disabled: true, rejected: true, externalSessionAlive: true, removed: true, insecure: true }); expect(result.counts.nodes).toBeLessThan(100); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("serializes delayed commits and native paste, keeps formula provenance and gates floating/IME editing", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, book = await w.createBook(), { session } = book; await book.wb.dispose();
      let release: (() => void) | undefined, entered: (() => void) | undefined; const gate = new Promise<void>(yes => { release = yes; }), started = new Promise<void>(yes => { entered = yes; }), original = session.setCell.bind(session); let hold = true;
      const facade = new Proxy(session, { get(target, key) { return key === "setCell" ? async (...args: unknown[]) => { if (hold) { entered?.(); await gate; } return original(...args); } : Reflect.get(target, key); } });
      const wb = w.workbookSDK.mountWorkbookWorkbench(book.host, facade, { mode: "edit" }); await wb.ready; const editor = wb.editor, formula = wb.element.querySelector('[aria-label="公式栏"]') as HTMLInputElement;
      editor.select({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }); await wb.settled(); formula.focus(); (window as any).setReactControlValue(formula, "=SUM(B1:B2)"); formula.dispatchEvent(new Event("input", { bubbles: true }));
      formula.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); await started;
      const disabledWhilePending = wb.commands().filter((command: any) => ["apply-style", "insert-row", "sort-descending", "copy"].includes(command.id)).every((command: any) => !command.enabled);
      const data = new DataTransfer(); data.setData("text/plain", "=SUM(C1:C2)"); const paste = new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data }); editor.surface.element.dispatchEvent(paste);
      hold = false; release?.(); await wb.settled(); const pasted = await session.getCell("s1", 0, 0); await session.undo(); const formulaBeforePaste = await session.getCell("s1", 0, 0); await session.redo();
      await editor.beginEdit(1, 0, "floating"); const floatingDisabled = wb.commands().filter((command: any) => ["apply-style", "insert-row", "merge"].includes(command.id)).every((command: any) => !command.enabled);
      editor.floatingEditor.element.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); let refused = false; try { await wb.setMode("readonly"); } catch (error: any) { refused = error.code === "InvalidOperation"; }
      const imeDisabled = wb.commands().every((command: any) => !command.enabled); editor.floatingEditor.element.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); editor.cancelEdit(); await wb.settled(); const enabledAfter = wb.commands().find((command: any) => command.id === "insert-row").enabled, formulaAfterCancel = formula.value;
      formula.focus(); formula.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); (window as any).setReactControlValue(formula, "中文草稿"); formula.dispatchEvent(new InputEvent("input", { bubbles: true, isComposing: true })); const held = formula.value, formulaImeDisabled = wb.commands().every((command: any) => !command.enabled); formula.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); formula.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await wb.dispose(); await session.dispose(); return { formulaAfterCancel, disabledWhilePending, pasteCaptured: paste.defaultPrevented, pasted: pasted.formula, formulaBeforePaste: formulaBeforePaste.formula, floatingDisabled, refused, imeDisabled, enabledAfter, held, formulaImeDisabled };
    });
    expect(result).toMatchObject({ formulaAfterCancel: "=SUM(C1:C2)", disabledWhilePending: true, pasteCaptured: true, pasted: "=SUM(C1:C2)", formulaBeforePaste: "=SUM(B1:B2)", floatingDisabled: true, refused: true, imeDisabled: true, enabledAfter: true, held: "中文草稿", formulaImeDisabled: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("restores diagnostics per sheet and source and hosts real suggestion review outside the grid", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, book = await w.createBook({ diagnosticsSource: true }), { session } = book; await book.wb.dispose();
      // Native visual-rule diagnostics are reported by readVisualRules, while
      // projectViewport is the binary cell frame and carries no issues field.
      const readRules = session.readVisualRules.bind(session), facade = new Proxy(session, { get(target, key) { return key === "readVisualRules" ? async (...args: any[]) => { const value = await readRules(...args); return args[0] === "s1" ? { ...value, issues: [...value.issues, { ruleId: "producer-case", reason: "unavailable-cell" }] } : value; } : Reflect.get(target, key); } });
      const wb = w.workbookSDK.mountWorkbookWorkbench(book.host, facade, { mode: "edit" }); await wb.ready; await wb.settled();
      const diagnostics = wb.element.querySelector("[data-doffi-workbook-diagnostics]"); const first = diagnostics.textContent.includes("部分图表数据无法计算。");
      wb.editor.options.onFontDiagnostics([{ requestedFamily: "Unavailable", selectedFamily: "system-ui", substituted: true, missingCharacters: [], glyphAuditComplete: true }]);
      wb.refreshReact(); const firstFont = diagnostics.textContent.includes("Unavailable → system-ui");
      const sheetTabs = wb.element.querySelector('[role="tablist"][aria-label="工作表"]'); Array.from<HTMLButtonElement>(sheetTabs.querySelectorAll("button")).find((button: any) => button.textContent === "Sheet2")!.click(); await wb.settled(); const cleared = diagnostics.hidden && !diagnostics.textContent.includes("无法计算") && !diagnostics.textContent.includes("Unavailable");
      Array.from<HTMLButtonElement>(sheetTabs.querySelectorAll("button")).find((button: any) => button.textContent === "Sheet1")!.click(); await wb.settled(); const restored = diagnostics.textContent.includes("部分图表数据无法计算。");
      let sourceCleared = false; const offSource = session.onChange(() => { wb.refreshReact(); sourceCleared = sourceCleared || !diagnostics.textContent.includes("部分图表数据无法计算。"); });
      await session.applyRemoteOps([{ opId: { actor: "agent", seq: 1 }, clock: 500, chunkId: "s1.t0.0", branchId: "sug:review", actorKind: "agent", payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s1", row: 0, column: 0, cell: { value: 777 } } } }]); await wb.settled();
      const review = wb.element.querySelector("[data-doffi-workbook-review]"), outside = !wb.editor.element.contains(review), pending = !review.hidden;
      Array.from<HTMLButtonElement>(review.querySelectorAll("button")).find((button: any) => button.textContent === "接受当前格")!.click(); await wb.settled(); const accepted = (await session.getCell("s1", 0, 0)).value; await session.undo(); const undone = (await session.getCell("s1", 0, 0)).value;
      wb.setAgentRuns(["host-authorized-run"]); const taskEntry = review.textContent.includes("host-authorized-run") && review.textContent.includes("撤回任务");
      offSource(); await wb.dispose(); await session.dispose(); return { first, firstFont, cleared, restored, sourceCleared, outside, pending, accepted, undone, taskEntry };
    });
    expect(result).toEqual({ first: true, firstFont: true, cleared: true, restored: true, sourceCleared: true, outside: true, pending: true, accepted: 777, undone: 0, taskEntry: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("applies row/column and rename dialogs in one undo, cancels without history and fits a narrow viewport", async () => {
  const h = await createWorkbenchV3Browser({ entry, viewport: { width: 390, height: 844 } });
  try {
    await h.page.evaluate(async () => { const w = window as unknown as Record<string, any>; w.book = await w.createBook(); });
    await h.page.getByRole("button", {name:"格式",exact:true}).click();
    await h.page.locator('.wb-menu-form [data-command-id="row-height-dialog"]').click(); await expect.poll(()=>h.page.getByRole("menu",{name:"格式",exact:true}).count()).toBe(0);
    const dialog = h.page.getByRole("dialog", { name: "设置行高", exact: true }); await dialog.getByRole("spinbutton", { name: "行高", exact: true }).fill("33"); await dialog.getByRole("spinbutton", { name: "行高", exact: true }).press("Enter"); await dialog.waitFor({ state: "detached" });
    const row = await h.page.evaluate(async () => { const w = window as unknown as Record<string, any>, { wb, session } = w.book; await wb.settled(); const after = await session.queryAxisPosition("s1", 0, 0); await wb.executeCommand("undo"); const before = await session.queryAxisPosition("s1", 0, 0); return { after: after.height, before: before.height, focused: document.activeElement === wb.editor.surface.element }; });
    expect(row).toEqual({ after: 33, before: 23, focused: true });
    await h.page.getByRole("button", {name:"格式",exact:true}).click();
    await h.page.getByRole("menuitem", { name: "设置列宽…", exact: true }).click(); const column = h.page.getByRole("dialog", { name: "设置列宽", exact: true }); await column.getByRole("spinbutton", { name: "列宽", exact: true }).fill("111"); await column.getByRole("spinbutton", { name: "列宽", exact: true }).press("Escape"); await column.waitFor({ state: "detached" });
    const canceled = await h.page.evaluate(async () => { const w = window as unknown as Record<string, any>, { session } = w.book; return { width: (await session.queryAxisPosition("s1", 0, 0)).width, canUndo: session.canUndo }; }); expect(canceled).toEqual({ width: 72, canUndo: false });
    await h.page.getByRole("tablist",{name:"工作表",exact:true}).click({button:"right"}); await h.page.getByRole("button", { name: "重命名…", exact: true }).click(); await expect.poll(()=>h.page.getByRole("menu",{name:"工作表操作",exact:true}).count()).toBe(0); const rename = h.page.getByRole("dialog", { name: "重命名工作表", exact: true }); const box = await rename.boundingBox(); expect(box!.x).toBeGreaterThanOrEqual(16); expect(box!.x + box!.width).toBeLessThanOrEqual(374);
    await rename.getByRole("textbox", { name: "工作表名称", exact: true }).fill("名字/非法"); await rename.getByRole("textbox", { name: "工作表名称", exact: true }).press("Enter"); await rename.getByRole("alert").waitFor({ state: "visible" });
    await rename.getByRole("textbox", { name: "工作表名称", exact: true }).fill("已重命名"); await rename.getByRole("textbox", { name: "工作表名称", exact: true }).press("Enter"); await rename.waitFor({ state: "detached" });
    const final = await h.page.evaluate(async () => { const w = window as unknown as Record<string, any>, { wb, session } = w.book; await wb.settled(); const name = session.getStyles().workbook.sheets[0].name; await wb.executeCommand("undo"); const undone = session.getStyles().workbook.sheets[0].name; const fits = document.documentElement.scrollWidth <= 390, internal = { nodes: wb.editor.element.querySelectorAll("*").length, canvases: wb.editor.element.querySelectorAll("canvas").length }; await wb.dispose(); await session.dispose(); return { name, undone, fits, internal }; });
    expect(final).toMatchObject({ name: "已重命名", undone: "Sheet1", fits: true, internal: { canvases: 2 } }); expect(final.internal.nodes).toBeLessThan(100); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("opens bounded loaded-tile find from Ctrl+F and commits drafts before host export and synchronous print handoff", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, book = await w.createBook(), { wb, session } = book; let exported: unknown, printed: unknown, synchronousPrint = false;
      const editor = wb.editor, canvases = Array.from(editor.element.querySelectorAll("canvas"));
      wb.update({ hostActions: { onExportNative: async () => { exported = (await session.getCell("s1", 0, 0)).formula; }, onPrint: async () => { synchronousPrint = true; await wb.flush(); printed = (await session.getCell("s1", 0, 0)).value; } } });
      const formula = wb.element.querySelector('[aria-label="公式栏"]'); editor.select({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }); await wb.settled(); formula.focus(); (window as any).setReactControlValue(formula, "=SUM(B1:B2)"); formula.dispatchEvent(new Event("input", { bubbles: true })); await wb.executeCommand("export-native");
      formula.focus(); (window as any).setReactControlValue(formula, "99"); formula.dispatchEvent(new Event("input", { bubbles: true })); const printing = wb.executeCommand("print"), immediate = synchronousPrint; await printing;
      const loaded = session.loadedChunkIds.slice(); editor.surface.element.focus(); editor.surface.element.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ctrlKey: true, bubbles: true, cancelable: true }));
      const find = wb.element.querySelector('[aria-label="工作表查找面板"]'), query = find.querySelector('[aria-label="工作表查找"]'); (window as any).setReactControlValue(query, "2"); query.dispatchEvent(new Event("input", { bubbles: true })); find.querySelector("form").dispatchEvent(new Event("submit", { bubbles: true, cancelable: true })); await wb.settled();
      // Navigation to the first result is queued after search publication.
      await new Promise<void>(yes => setTimeout(yes, 0)); await wb.settled();
      const found = !find.hidden && find.textContent.includes("/") && find.querySelectorAll(".wb-book-find-results button").length > 0, after = session.loadedChunkIds.slice();
      const controller = new AbortController(); controller.abort(); let aborted = false; try { await editor.findInActiveSheet("2", { signal: controller.signal }); } catch (error: any) { aborted = error.name === "AbortError"; }
      const bounds = await editor.findInActiveSheet("2", { maxMatches: 3 }), sameCanvas = canvases.every((canvas, index) => canvas === editor.element.querySelectorAll("canvas")[index]);
      await wb.dispose(); await session.dispose(); return { exported, printed, immediate, found, loaded, after, aborted, bounded: bounds.length, sameCanvas };
    });
    expect(result).toMatchObject({ exported: "=SUM(B1:B2)", printed: 99, immediate: true, found: true, aborted: true, bounded: 3, sameCanvas: true }); expect(result.after).toEqual(result.loaded); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("keeps review selection on chrome updates and allows an export callback to flush its prepared input", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, book = await w.createBook(), { wb, session } = book;
      await session.applyRemoteOps([1, 2].map(seq => ({ opId: { actor: "reviewer", seq }, clock: 600 + seq, chunkId: "s1.t0.0", branchId: "sug:branch" + seq, actorKind: "agent", payload: { kind: "map-set", nodeId: "0." + seq, key: "cell", value: { sheetId: "s1", row: seq, column: 0, cell: { value: seq } } } }))); await wb.settled();
      wb.setAgentRuns(["run-a", "run-b"]); const picker = wb.element.querySelector('[aria-label="建议分支"]') as HTMLSelectElement; picker.value = "sug:branch2"; picker.dispatchEvent(new Event("change", { bubbles: true })); wb.setAgentRuns(["run-a", "run-b"]); wb.update({ title: "Updated" }); const preserved = wb.element.querySelector('[aria-label="建议分支"]').value === "sug:branch2";
      let exports = 0; wb.update({ hostActions: { onExportNative: async () => { await wb.flush(); await wb.settled(); exports++; } } }); await wb.executeCommand("export-native");
      await wb.dispose(); await session.dispose(); return { preserved, exports };
    });
    expect(result).toEqual({ preserved: true, exports: 1 }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("refreshes the active endpoint for reversed selections and prefers current system clipboard text", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb, session } = await w.createBook(), e = wb.editor;
      e.select({ from: { row: 0, column: 0 }, to: { row: 2, column: 2 } }); await wb.settled(); window.flushReact(()=>wb.element.querySelector('button[aria-label="命名单元格样式"]').click()); const formula = wb.element.querySelector('[aria-label="公式栏"]'), style = wb.element.querySelector('[aria-label="工作簿样式"]'), forward = formula.value;
      (window as any).setReactControlValue(style, "1"); style.dispatchEvent(new Event("change")); e.select({ from: { row: 2, column: 2 }, to: { row: 0, column: 0 } }); await wb.settled(); const reverse = formula.value, reset = style.value;
      const previous = Object.getOwnPropertyDescriptor(navigator, "clipboard"); Object.defineProperty(navigator, "clipboard", { configurable: true, value: { writeText: async () => {}, readText: async () => "fresh external" } });
      try { e.select({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }); await wb.executeCommand("copy"); e.select({ from: { row: 5, column: 5 }, to: { row: 5, column: 5 } }); await wb.executeCommand("paste"); const value = (await session.getCell("s1", 5, 5)).value;
        await wb.dispose(); await session.dispose(); return { forward, reverse, reset, value };
      } finally { if (previous) Object.defineProperty(navigator, "clipboard", previous); else delete (navigator as unknown as Record<string, unknown>).clipboard; }
    });
    expect(result).toEqual({ forward: "42", reverse: "0", reset: "0", value: "fresh external" }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("restores the compact V1 ribbon without clipping either Cells row or adding cell DOM", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const w = window as any, {wb,session} = await w.createBook();
      const ribbon = wb.element.querySelector('.wb-ribbon'), box = ribbon.getBoundingClientRect();
      const controls = Array.from<HTMLElement>(ribbon.querySelectorAll('.workbook-cells button[aria-haspopup=menu]'));
      const visible = controls.map(control => control.getBoundingClientRect()).filter(rect => rect.height > 0);
      const editor = wb.editor.element, result = {height:box.height, fields:wb.element.querySelectorAll('fieldset.wb-group').length, rowsVisible:visible.length === 3 && visible.every(rect=>rect.top>=box.top && rect.bottom<=box.bottom), nodes:editor.querySelectorAll('*').length, canvases:editor.querySelectorAll('canvas').length, cells:editor.querySelectorAll('td,th,[data-row][data-column]').length};
      await wb.dispose(); await session.dispose(); return result;
    });
    expect(result.height).toBeLessThanOrEqual(90); expect(result.fields).toBe(0); expect(result.rowsVisible).toBe(true); expect(result.nodes).toBeLessThan(100); expect(result.canvases).toBe(2); expect(result.cells).toBe(0); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("disposes a pending hosted-font format without mutating the host-owned session", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as any; const gate = new Promise<void>(yes => { w.releaseFont = yes; });
      w.fontBook = await w.createBook({fonts:[{family:"Delayed Host Font",aliases:[],load:async()=>{w.delayedFontEntered=true;await gate;return(await fetch('/fonts/sans-regular.woff2')).arrayBuffer();}}]});
      w.fontRevision = w.fontBook.session.previewRevision;
    });
    const input = h.page.getByRole("combobox", {name:"字体",exact:true}); await input.fill("Delayed Host Font"); await input.press("Enter");
    await expect.poll(() => h.page.evaluate(() => !!(window as any).delayedFontEntered)).toBe(true);
    const result = await h.page.evaluate(async () => {
      const w = window as any, {wb,session} = w.fontBook; const disposal = wb.dispose(); w.releaseFont(); await disposal; await wb.settled();
      const result = {revision:session.previewRevision,previous:w.fontRevision,value:(await session.getCell("s1",0,0)).value,disabled:wb.commands().every((command:any)=>!command.enabled),removed:!document.querySelector('.doffi-wb-root')}; await session.dispose(); return result;
    });
    expect(result.revision).toBe(result.previous); expect(result.value).toBe(0); expect(result.disabled).toBe(true); expect(result.removed).toBe(true); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("keeps text menus readable and uses distinct row, column and number-format artwork", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const m = await (window as any).createBook(),
        root = m.wb.element;
      const menus = [
        "边框",
        "方向",
        "命名单元格样式",
        "插入",
        "删除",
        "格式",
      ].map((label) => {
        const b = root.querySelector('button[aria-label="' + label + '"]');
        return {
          label,
          width: b.getBoundingClientRect().width,
          client: b.clientWidth,
          scroll: b.scrollWidth,
        };
      });
      const paths = (ids: string[]) =>
        ids.map((id) =>
          root
            .querySelector(
              'button[data-command-id="' + id + '"] path',
            )
            ?.getAttribute("d"),
        );
      (root.querySelector('button[aria-label="格式"]') as HTMLButtonElement).click();
      await m.wb.settled();
      const dimensions = paths([
          "row-height",
          "column-width",
          "row-height-dialog",
          "column-width-dialog",
        ]),
        operations: (string|null|undefined)[] = [];
      for (const label of ["插入", "删除"]) {
        (root.querySelector('button[aria-label="' + label + '"]') as HTMLButtonElement).click();
        await m.wb.settled();
        operations.push(...paths(label === "插入" ? ["insert-row-before", "insert-column-before"] : ["delete-row", "delete-column"]));
      }
      const numbers = paths(["numberAccounting", "numberPercent", "number-comma"]);
      await m.wb.dispose();
      await m.session.dispose();
      return { menus, dimensions, operations, numbers };
    });
    expect(
      result.menus.every(
        (item) => item.width > 23 && item.client >= item.scroll,
      ),
    ).toBe(true);
    for (const paths of [
      result.dimensions,
      result.operations,
      result.numbers,
    ]) {
      expect(paths.every(Boolean), JSON.stringify({menus:result.menus,dimensions:result.dimensions,operations:result.operations,numbers:result.numbers})).toBe(true);
      expect(new Set(paths).size).toBe(paths.length);
    }
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
});

it("checks host grants for cell groups, structural objects and task reversal at the Workbook review bar",async()=>{
  const h=await createWorkbenchV3Browser({entry});
  try{
    const result=await h.page.evaluate(async()=>{
      const w=window as unknown as Record<string,any>, reviewed:string[][]=[];
      const collaboration={branches:[{branchId:"sug:book",label:"Agent",scope:"A1:B1",canReview:true,
        hunks:[{hunkId:"agent:1",label:"A1"},{hunkId:"agent:2",label:"B1"},{hunkId:"agent:3",label:"冻结",disabledReason:"仅管理员"}]}],
        runs:[{agentRunId:"book",label:"run",canRevert:false}],
        onReview:async(_id:string,_accept:boolean,ids:string[])=>{reviewed.push(ids);},onRevertAgentRun:async()=>{throw new Error("unauthorized");}};
      const {session,wb}=await w.createBook({hostActions:{collaboration}});
      await session.applyRemoteOps([1,2,3].map(seq=>({opId:{actor:"agent",seq},clock:500+seq,chunkId:"s1.t0.0",branchId:"sug:book",actorKind:"agent",agentRunId:"book",
        payload:seq===3?{kind:"map-set",nodeId:"s1",key:"structure",value:{kind:"freeze",sheetId:"s1",rows:1,columns:0}}:
          {kind:"map-set",nodeId:(seq-1)+".0",key:"cell",value:{row:0,column:seq-1,sheetId:"s1",cell:{value:100+seq}}}})));
      wb.editor.select({from:{row:0,column:0},to:{row:0,column:1}});await wb.settled();
      const bar=wb.element.querySelector("[data-doffi-workbook-review]") as HTMLElement;
      const button=(text:string)=>Array.from(bar.querySelectorAll("button")).find(b=>b.textContent===text)!;
      const blocked=button("接受整支").disabled && button("撤回任务").disabled;
      button("接受范围 (2)").click(); await wb.settled();
      const select=(name:string,value:string)=>{const el=bar.querySelector('[aria-label="'+name+'"]') as HTMLSelectElement;
        el.value=value;el.dispatchEvent(new Event("change",{bubbles:true}));};
      select("建议作用域","global");await wb.settled();
      select("审阅目标","agent:3");await wb.settled();
      const reason=bar.innerText.includes("仅管理员") && button("接受当前对象").disabled;
      const count=session.suggestions().length;
      await wb.dispose(); await session.dispose();return {reviewed,blocked,reason,count};
    });
    expect(result).toEqual({reviewed:[["agent:1","agent:2"]],blocked:true,reason:true,count:3});
    expect(h.errors).toEqual([]);
  }finally{await h.close();}
});
it("scopes table and validation suggestions by their affected ranges and rechecks individual grants",async()=>{
  const h=await createWorkbenchV3Browser({entry});
  try {
    const result=await h.page.evaluate(async()=>{
      const w=window as unknown as Record<string,any>, reviewed:string[][]=[];
      const collaboration={branches:[{branchId:"sug:objects",label:"Agent",scope:"区域",canReview:true,
        hunks:[{hunkId:"bot:1",label:"表内验证"},{hunkId:"bot:2",label:"另一张表",disabledReason:"需要对象权限"}]}],
        onReview:async(_id:string,_accept:boolean,ids:string[])=>{reviewed.push(ids);}};
      const {session,wb}=await w.createBook({hostActions:{collaboration}});
      const origin={row:7,column:3};
      await session.editTable("s1",{kind:"create",name:"Rates",range:{from:{row:5,column:2},to:{row:9,column:3}}});
      const changes=[
        {kind:"rules",sheetId:"s1",edit:{kind:"validation",version:null,rule:{kind:"whole",ruleId:"limit",formulas:["=1"],operator:"greaterThan",
          ranges:[{from:origin,to:origin}],origin,allowBlank:true,showInputMessage:true,showErrorMessage:true,errorStyle:"stop",errorTitle:"",error:"",promptTitle:"",prompt:""}}},
        {kind:"table",sheetId:"s1",edit:{kind:"create",name:"Other",range:{from:{row:12,column:0},to:{row:16,column:2}}}}
      ];
      await session.applyRemoteOps(changes.map((value,index)=>({opId:{actor:"bot",seq:index+1},clock:500+index,chunkId:"s1.t0.0",branchId:"sug:objects",
        actorKind:"agent",agentRunId:"objects",payload:{kind:"map-set",nodeId:"s1",key:"structure",value}})));
      wb.editor.select({from:{row:6,column:2},to:{row:6,column:2}});
      await wb.settled();
      const bar=wb.element.querySelector("[data-doffi-workbook-review]") as HTMLElement;
      const options=()=>Array.from(bar.querySelectorAll('[aria-label="审阅目标"] option'),o=>o.textContent);
      const local=options(),scope=bar.querySelector('[aria-label="建议作用域"]') as HTMLSelectElement;
      scope.value="table";scope.dispatchEvent(new Event("change",{bubbles:true}));
      await wb.settled();
      const table=options();
      const button=(label:string)=>Array.from(bar.querySelectorAll("button")).find(b=>b.textContent===label)!;
      button("接受当前表项").click();
      await wb.settled();
      const blocked=button("接受整支").disabled;
      scope.value="global";scope.dispatchEvent(new Event("change",{bubbles:true}));
      await wb.settled();
      const global=options();
      await wb.dispose();await session.dispose();
      return {local,table,global,reviewed,blocked};
    });
    expect(result).toEqual({local:[],table:["表内验证"],global:["表内验证","另一张表"],reviewed:[["bot:1"]],blocked:true});
    expect(h.errors).toEqual([]);
  } finally {await h.close();}
});
it("finds and replaces matches on two sheets through the worker with a single undo", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const result = await h.page.evaluate(async () => {
      const win = window as unknown as Record<string, any>, { wb, session } = await win.createBook();
      await session.setCells([
        { sheetId: "s1", row: 905, column: 0, cell: { value: "apple" } },
        { sheetId: "s2", row: 80, column: 4, cell: { value: "APPLE" } },
      ]);
      await wb.executeCommand("find");
      const panel = wb.element.querySelector('[aria-label="工作表查找面板"]');
      const field = (label: string) => panel.querySelector('[aria-label="' + label + '"]');
      field("查找范围").value = "workbook";
      field("查找范围").dispatchEvent(new Event("change", { bubbles: true }));
      for (const [key, value] of [["工作表查找", "apple"], ["替换为", "lemon"]] as const) {
        win.setReactControlValue(field(key), value);
        field(key).dispatchEvent(new Event("input", { bubbles: true }));
      }
      panel.querySelector("form").dispatchEvent(new Event("submit", { bubbles: true, cancelable: true }));
      await wb.settled();
      const results = panel.querySelectorAll(".wb-book-find-results button");
      const labels = Array.from(results, (button: any) => button.textContent);
      field("下一个匹配").click();
      await wb.settled();
      const next = wb.editor.getState().activeSheetId;
      Array.from<HTMLElement>(panel.querySelectorAll("button")).find((button: any) => button.textContent === "全部替换")?.click();
      await wb.settled();
      const read = async () => [(await session.getCell("s1", 905, 0)).value, (await session.getCell("s2", 80, 4)).value];
      const after = await read(), note = panel.querySelector('[role="status"]')?.textContent;
      await session.undo();
      const before = await read();
      await wb.dispose(); await session.dispose();
      return { labels, next, after, before, note };
    });
    expect(result).toEqual({
      labels: ["Sheet1!A906apple", "Sheet2!E81APPLE"], next: "s2",
      after: ["lemon", "lemon"], before: ["apple", "APPLE"], note: "已替换 2 个单元格",
    });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("submits two sort keys and a displayed-value filter using the Data ribbon without changing the header", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb, session } = w.book = await w.createBook();
      await session.setCells([[1, 1], [2, 1], [3, 0]].map(([row, value]) => ({
        sheetId: "s1", row, column: 0, cell: { value },
      })));
      wb.editor.select({ from: { row: 3, column: 1 }, to: { row: 0, column: 0 } });
      wb.setTab("data");
      await wb.settled();
    });
    await h.page.getByRole("button", { name: "排序", exact: true }).click();
    const sort = h.page.getByRole("dialog", { name: "自定义排序" });
    await sort.getByLabel("数据包含标题").check();
    await sort.getByRole("button", { name: "添加条件" }).click();
    await sort.getByLabel("顺序 2").selectOption("desc");
    await sort.getByRole("button", { name: "确定" }).click();
    await sort.waitFor({ state: "detached" });
    await h.page.getByRole("button", { name: "筛选", exact: true }).click();
    await h.page.getByRole("button", { name: "条件筛选…", exact: true }).click();
    const filter = h.page.getByRole("dialog", { name: "条件筛选" });
    await h.page.evaluate(async () => { await (window as unknown as Record<string,any>).book.wb.settled(); });
    await expect.poll(() => filter.count()).toBe(1);
    await filter.getByRole("textbox", { name: "显示值", exact: true }).fill("1");
    await filter.getByRole("button", { name: "确定" }).click();
    await filter.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      const values = () => Promise.all([0, 1, 2, 3].map(async row => (await session.getCell("s1", row, 1)).value));
      const sorted = await values(), hidden = (await session.queryAxisPosition("s1", 1, 0)).height;
      await session.undo(); const restored = (await session.queryAxisPosition("s1", 1, 0)).height;
      await session.undo(); const original = await values(); await wb.dispose(); await session.dispose();
      return { sorted, hidden, restored, original };
    });
    expect(result).toEqual({ sorted: [1, 61, 41, 21], hidden: 0, restored: 23, original: [1, 21, 41, 61] });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("creates and uses a name, inserts a function and sums from the formula commands", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb } = w.book = await w.createBook();
      wb.editor.select({ from: { row: 30, column: 0 }, to: { row: 30, column: 0 } });
      await wb.executeCommand("auto-sum");
      await wb.executeCommand("define-name");
    });
    const manager = h.page.getByRole("dialog", { name: "名称管理器" });
    await manager.getByRole("textbox", { name: "名称", exact: true }).fill("YearlyTotal");
    await manager.getByRole("button", { name: "确定" }).click();
    await manager.waitFor({ state: "detached" });
    await h.page.evaluate(async () => {
      const { wb } = (window as unknown as Record<string, any>).book;
      wb.editor.select({ from: { row: 30, column: 2 }, to: { row: 30, column: 2 } });
      await wb.executeCommand("insert-function");
    });
    const functions = h.page.getByRole("dialog", { name: "插入函数" });
    await functions.getByRole("textbox", { name: "函数参数" }).fill("YearlyTotal,2");
    await functions.getByRole("button", { name: "确定" }).click();
    await functions.waitFor({ state: "detached" });
    const values = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      await wb.executeCommand("recalculate-sheet"); await wb.executeCommand("recalculate");
      const cells = [(await session.getCell("s1", 30, 0)).value, (await session.getCell("s1", 30, 2)).value];
      await wb.dispose(); await session.dispose();
      return cells;
    });
    expect(values).toEqual([8700, 8702]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("round-trips safe HTML, skips blanks, and clears selected categories through a Worker in one undo", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    const initial = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb, session } = w.book = await w.createBook();
      let tsv = "";
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
        writeText: async (text: string) => { tsv = text; }, readText: async () => tsv,
      } });
      const e = wb.editor;
      await e.paste("external", {}, '<table><tr><td style="font-weight:bold;background-color:#ffeecc">42</td><td></td></tr>' +
        '<tr><td colspan="2">=1+1<script>window.invalidPaste=true</script><img src="/should-not-load" onerror="window.invalidPaste=true"/></td></tr></table>');
      const original = await session.getCell("s1", 0, 0);
      const text = await session.getCell("s1", 1, 0);
      e.select({ from: { row: 0, column: 0 }, to: { row: 1, column: 1 } });
      await wb.executeCommand("copy");
      const html: string = e.clipboardHTML;
      e.select({ from: { row: 5, column: 0 }, to: { row: 5, column: 0 } });
      await wb.executeCommand("paste-special");
      return { value: original.value, styled: original.styleId > 1, literal: text.value, invalid: !!w.invalidPaste,
        span: html.includes('colspan="2"'), safe: !/img|script|onerror/.test(html) };
    });
    expect(initial).toEqual({ value: 42, styled: true, literal: "=1+1", invalid: false, span: true, safe: true });
    const dialog = h.page.getByRole("dialog", { name: "选择性粘贴" });
    await dialog.getByRole("radio", { name: "值", exact: true }).check();
    await dialog.getByRole("checkbox", { name: "跳过空单元格" }).check();
    await dialog.getByRole("button", { name: "粘贴" }).click();
    await dialog.waitFor({ state: "detached" });
    const pasted = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      const values = [(await session.getCell("s1", 5, 0)).value, (await session.getCell("s1", 5, 1)).value];
      await wb.executeCommand("clear-special");
      return values;
    });
    expect(pasted).toEqual([42, 101]);
    const clear = h.page.getByRole("dialog", { name: "清除选项" });
    await clear.getByRole("checkbox", { name: "单元格格式" }).check();
    await clear.getByRole("button", { name: "清除" }).click();
    await clear.waitFor({ state: "detached" });
    const restored = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      const read = async () => (await session.getCell("s1", 5, 0)).value;
      const cleared = await read(); await wb.executeCommand("undo"); const after = await read();
      await wb.executeCommand("undo"); const before = await read();
      await wb.dispose(); await session.dispose();
      return { cleared, after, before };
    });
    expect(restored).toEqual({ cleared: null, after: 42, before: 100 });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("edits hyperlinks and delegates navigation to the latest host grant", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb } = w.book = await w.createBook();
      await wb.executeCommand("hyperlinks");
    });
    const dialog = h.page.getByRole("dialog", { name: "超链接" });
    await dialog.getByRole("textbox", { name: "目标位置" }).fill("Sheet2!B7");
    await dialog.getByRole("button", { name: "保存链接" }).click();
    await dialog.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      let rejected = false, calls = 0;
      try { await wb.editor.followHyperlink(); } catch { rejected = true; }
      const before = wb.editor.surface.sheetId;
      wb.update({ onOpenHyperlink: (link: { location?: string }) => { calls++; return link.location === "Sheet2!B7"; } });
      await wb.executeCommand("open-hyperlink");
      const after = wb.editor.surface.sheetId, current = wb.editor.selection.from;
      await wb.dispose(); await session.dispose();
      return { rejected, calls, before, after, current };
    });
    expect(result).toEqual({ rejected: true, calls: 1, before: "s1", after: "s2", current: { row: 6, column: 1 } });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("creates a calculated table from the ribbon and edits the style with one undo", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb } = w.book = await w.createBook();
      wb.editor.select({ from: { row: 0, column: 0 }, to: { row: 3, column: 1 } });
      await wb.settled();
    });
    await h.page.getByRole("button", { name: "套用表格格式" }).click();
    const table = h.page.getByRole("dialog", { name: "创建智能表" });
    await table.getByRole("textbox", { name: "表名称" }).fill("RegionCosts");
    await table.getByRole("textbox", { name: "列标题" }).fill("Key");
    await table.getByRole("spinbutton", { name: "列序号" }).fill("2");
    await table.getByRole("textbox", { name: "列标题" }).fill("Total");
    await table.getByRole("textbox", { name: "计算列公式" }).fill("=[@Key]*2");
    await table.getByRole("button", { name: "确定" }).click();
    await table.waitFor({ state: "detached" });
    await h.page.evaluate(async () => {
      const { wb } = (window as unknown as Record<string, any>).book;
      await wb.executeCommand("tables");
    });
    const manager = h.page.getByRole("dialog", { name: "管理智能表" });
    await manager.getByLabel("表格样式").selectOption("TableStyleLight3");
    await manager.getByLabel("镶边行").uncheck();
    await manager.getByRole("button", { name: "确定" }).click();
    await manager.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      const read = () => session.getStyles().workbook.sheets[0].metadata.tables[0];
      const formula = (await session.getCell("s1", 2, 1)).value;
      const style = read().style.name, stripes = read().rowStripes;
      await wb.executeCommand("undo");
      const restored = read().style.name;
      await wb.dispose(); await session.dispose();
      return { formula, style, stripes, restored };
    });
    expect(result).toEqual({ formula: 80, style: "TableStyleLight3", stripes: false, restored: "TableStyleMedium2" });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("edits validation and conditional rules in the workbench and guards real formula-bar input", async () => {
  const h = await createWorkbenchV3Browser({ entry });
  try {
    await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { wb } = w.book = await w.createBook();
      wb.setTab("data"); await wb.settled();
    });
    await h.page.getByRole("button", { name: "数据验证", exact: true }).click();
    const validation = h.page.getByRole("dialog", { name: "数据验证" });
    await validation.getByLabel("规则类型").selectOption("whole");
    await validation.getByLabel("应用于").fill("A1:A2");
    await validation.getByLabel("最小值").fill("1");
    await validation.getByLabel("最大值").fill("8");
    await validation.getByLabel("提示内容").fill("整数 1 至 8");
    await validation.getByLabel("警告样式").selectOption("stop");
    await validation.getByLabel("警告内容").fill("超出上限");
    await validation.getByRole("button", { name: "确定" }).click();
    await validation.waitFor({ state: "detached" });
    const input = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      let error = "";
      try { await wb.editor.commitFormulaInput("12"); } catch (reason) { error = (reason as Error).message; }
      const rejected = (await session.getCell("s1", 0, 0)).value;
      await wb.editor.commitFormulaInput("5");
      const accepted = (await session.getCell("s1", 0, 0)).value;
      wb.setTab("home"); await wb.settled();
      return { error, rejected, accepted };
    });
    expect(input).toEqual({ error: "超出上限", rejected: 0, accepted: 5 });
    await h.page.getByRole("button", { name: "条件格式", exact: true }).click();
    const conditional = h.page.getByRole("dialog", { name: "条件格式规则管理器" });
    await conditional.getByLabel("规则类型").selectOption("expression");
    await conditional.getByLabel("应用于").fill("A1:A2");
    await conditional.getByRole("textbox", { name: "公式", exact: true }).fill("=A1>3");
    await conditional.getByLabel("为真则停止").check();
    await conditional.getByRole("button", { name: "确定" }).click();
    await conditional.waitFor({ state: "detached" });
    const result = await h.page.evaluate(async () => {
      const { wb, session } = (window as unknown as Record<string, any>).book;
      const get = () => session.getStyles().workbook.sheets[0].metadata;
      const text = get().dataValidations[0].prompt, rule = get().conditionalRules[0];
      await wb.executeCommand("undo");
      const remaining = get().conditionalRules?.length ?? 0;
      await wb.dispose(); await session.dispose();
      return { text, expression: rule.expression, stop: rule.stopIfTrue, remaining };
    });
    expect(result).toEqual({ text: "整数 1 至 8", expression: "=A1>3", stop: true, remaining: 0 });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

const objectsEntry = entry + `
import { importXlsxToChunkedPackage } from "${workbenchRepository}/packages/office/src/xlsx/chunk-codec/codec.ts";
window.openObjectWorkbook = async (bytes, freeze) => {
 const store = new core.InMemoryWorkbookChunkStore();
 await importXlsxToChunkedPackage(Uint8Array.from(bytes),store,{documentId:"workbook-v3"});
 // The source examples have only 1×1 and 4×3 used cells. Provide empty scroll
 // room around the untouched native anchors and chart cells for this viewport.
 const {tokens,themeCss}=await store.readStyles();
 const sheet=tokens.workbook.data.sheets[0]; sheet.rowCount=1000;sheet.columnCount=100;
 await store.writeStyles(tokens,themeCss);
 const session=core.createWorkbookKernelSession({actorId:"host",store,clientOptions:{workerUrl:"/workbook-worker.js"}}); await session.open();
 if(freeze)await session.setFreeze(sheet.sheetId,5,2);
 const host=document.createElement("div"); host.style.cssText="height:720px;flex:1;min-width:0;min-height:0";
 document.getElementById("host").append(host);
 const wb=mountWorkbookWorkbench(host,session,{mode:"edit"});await wb.ready;await wb.settled();
 const editor=wb.editor;editor.surface.setZoom(freeze?1.5:1);await wb.settled();
 const snapshot=()=>projectWorkbookV3Preview(session.getStyles().workbook,"workbook-v3",session.previewRevision,themeCss);
 window.nativeBook={session,wb,editor,sheet,snapshot};
 return snapshot().metadata.workbook.objects[0].nodeId;
};`;

it("moves a native picture across four frozen fragments at 150% and keeps the active input aligned", async () => {
  const h = await createWorkbenchV3Browser({ entry: objectsEntry });
  try {
    const images = [...readFileSync(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))];
    const nodeId = await h.page.evaluate(bytes => (window as any).openObjectWorkbook(bytes, true), images);
    const roots = h.page.locator('[data-office-view="workbook-drawing"][data-source-node-id="' + nodeId + '"]');
    expect(await roots.evaluateAll(nodes => nodes.map(node => node.getAttribute("data-pane")).sort()))
      .toEqual(["body", "corner", "frozenColumns", "frozenRows"]);
    const corner = roots.and(h.page.locator('[data-pane="corner"]'));
    const box = (await corner.boundingBox())!;
    const x = box.x + box.width * .7, y = box.y + box.height * .7;
    await h.page.mouse.move(x, y); await h.page.mouse.down();
    await h.page.mouse.move(x + 36, y + 18, { steps: 3 }); await h.page.mouse.up();
    const moved = await h.page.evaluate(async () => {
      const { wb, snapshot, editor } = (window as any).nativeBook;
      await wb.settled();
      const object = snapshot().metadata.workbook.objects[0];
      return { from: object.anchor.from, node: editor.selectedDrawing };
    });
    expect(moved.node).toBe(nodeId);
    expect(moved.from).toEqual({ row: 2, column: 1, offsetXPt: 18, offsetYPt: 9 });
    await h.page.getByRole("toolbar", { name: "绘图工具" }).getByRole("button", { name: "设置对象格式" }).click();
    const dialog = h.page.getByRole("dialog", { name: "设置对象格式" });
    await dialog.getByLabel("旋转角度").fill("0");
    await dialog.getByLabel("右侧裁剪 (%)").fill("25");
    await dialog.getByRole("button", { name: "确定" }).click();
    await dialog.waitFor({ state: "hidden" });
    const body = roots.and(h.page.locator('[data-pane="body"]'));
    const handle = (await body.locator('[data-drawing-handle="resize"]').boundingBox())!;
    await h.page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
    await h.page.mouse.down(); await h.page.mouse.move(handle.x + handle.width / 2 + 30, handle.y + handle.height / 2 + 12);
    await h.page.mouse.up();
    const state = await h.page.evaluate(async () => {
      const { wb, snapshot, editor, session } = (window as any).nativeBook;
      await wb.settled();
      const image = snapshot().metadata.workbook.objects[0];
      const crop = snapshot().content.html.includes('data-office-crop-right="0.25"');
      await wb.executeCommand("undo"); await wb.settled();
      const width = snapshot().metadata.workbook.objects[0].anchor.widthPt;
      const copied = await editor.copySelection();
      editor.select({ from: { row: 12, column: 3 }, to: { row: 12, column: 3 } });
      await editor.paste(copied); await wb.settled();
      const pasted = snapshot().metadata.workbook.objects.at(-1).anchor.from;
      await editor.beginEdit(6, 2, "draft");
      const field = editor.floatingEditor.element;
      field.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      const offsets = [];
      for (const scale of [.75, 2]) {
        editor.surface.setZoom(scale); await editor.settled();
        const parent = editor.surface.element.getBoundingClientRect(), input = field.getBoundingClientRect();
        const box = editor.surface.cellRect(6, 2);
        offsets.push(Math.max(Math.abs(input.x - parent.x - box.x * scale), Math.abs(input.y - parent.y - box.y * scale)));
      }
      const stable = field === editor.floatingEditor.element && editor.floatingEditor.isComposing;
      field.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
      editor.cancelEdit(); await wb.dispose(); await session.dispose();
      return { width, crop, stable, offsets, pasted, newWidth: image.anchor.widthPt, newHeight: image.anchor.heightPt };
    });
    expect(state).toMatchObject({ width: 160, newWidth: 175, newHeight: 126, crop: true, stable: true, pasted: { row: 12, column: 3 } });
    expect(Math.max(...state.offsets)).toBeLessThan(.1);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("edits a native chart through its actual drawing frame and updates the Worker source", async () => {
  const h = await createWorkbenchV3Browser({ entry: objectsEntry });
  try {
    const charts = [...readFileSync(new URL("../../../examples/xlsx/07-three-charts.xlsx", import.meta.url))];
    const nodeId = await h.page.evaluate(bytes => (window as any).openObjectWorkbook(bytes, false), charts);
    await h.page.locator('[data-source-node-id="' + nodeId + '"] [data-office-view="workbook-drawing-body"]').first().dblclick();
    const dialog = h.page.getByRole("dialog", { name: "设置图表格式" });
    await dialog.getByLabel("图表标题").fill("净收入");
    await dialog.getByLabel("图表类型").selectOption("line");
    await dialog.getByLabel("系列值区域").fill("Data!$C$2:$C$4");
    await dialog.getByLabel("纵轴最大值").fill("500");
    await dialog.getByRole("button", { name: "确定" }).click();
    await dialog.waitFor({ state: "hidden" });
    const result = await h.page.evaluate(async () => {
      const { wb, snapshot, session, editor } = (window as any).nativeBook;
      await wb.settled();
      const chart = snapshot().metadata.workbook.charts[0];
      const root = editor.element.querySelector("[data-workbook-v3-drawings]").shadowRoot;
      const visible = root.textContent.includes("净收入");
      await wb.dispose(); await session.dispose();
      return { kind: chart.kind, maximum: chart.maximum, expression: chart.series[0].values.expression, visible };
    });
    expect(result).toEqual({ kind: "line", maximum: 500, expression: "=Data!$C$2:$C$4", visible: true });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
