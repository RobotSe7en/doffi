import { createWorkbookDailyControls } from "./workbook-daily.js";
import { DocumentError } from "@doffi/core";
import type { FontResolution } from "@doffi/render";
import type { KernelValue, WorkbookKernelSession } from "@doffi/core";
import { mountWorkbookV3Editor } from "../workbook-v3/index.js";
import type { WorkbookV3Editor, WorkbookV3EditorOptions, WorkbookV3EditorState } from "../workbook-v3/index.js";
import { createWorkbenchCommandRegistry } from "./command-registry.js";
import type { WorkbenchCommandRegistry, WorkbenchCommandSpec, WorkbenchQueueToken } from "./command-registry.js";
import type { WorkbenchHostAction, WorkbenchInstance, WorkbenchMode, WorkbenchOptions, WorkbenchTabSpec, WorkbenchUpdate } from "./contracts.js";
import { createRibbonShell, createWorkbenchButton, createWorkbenchGroup } from "./ribbon-shell.js";
import { workbenchCommandIcon } from "./icons.js";
import type { RibbonShell } from "./ribbon-shell.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbookWorkbenchStyles } from "./workbook-styles.js";
import { createWorkbookV3Panels } from "./workbook-panels.js";
import type { WorkbookV3Panels, WorkbookWorkbenchRunOptions } from "./workbook-panels.js";

export interface WorkbookV3WorkbenchOptions extends Omit<WorkbookV3EditorOptions, "chrome">, WorkbenchOptions {
  readonly styleLabels?: readonly string[];
  /** Authorized run IDs are supplied by the host; the SDK never reads private history. */
  readonly agentRunIds?: readonly string[];
}
export interface WorkbookV3WorkbenchInstance extends WorkbenchInstance<WorkbookV3Editor> {
  settled(): Promise<void>;
  flush(): Promise<void>;
  setAgentRuns(ids: readonly string[]): void;
}
function record(value: KernelValue | undefined): Readonly<Record<string, KernelValue>> | undefined { return value && typeof value === "object" && !Array.isArray(value) ? value as Readonly<Record<string, KernelValue>> : undefined; }
function styleLabel(style: KernelValue, id: number, labels: readonly string[] | undefined): string { const token = record(style); return labels?.[id] ?? (typeof token?.name === "string" ? token.name : id === 0 ? "默认样式" : "样式 " + id); }
const inputTarget = (target: EventTarget | null): boolean => { const element = target as HTMLElement | null; return !!element?.closest?.("input,textarea,select,button,[contenteditable=true]"); };

/** Reusable Office chrome over one host-owned Workbook kernel and two canvases. */
export function mountWorkbookV3Workbench(container: HTMLElement, session: WorkbookKernelSession, options: WorkbookV3WorkbenchOptions = {}): WorkbookV3WorkbenchInstance {
  const document = container.ownerDocument, editorHost = document.createElement("div"), layout = document.createElement("div"), main = document.createElement("div"), errorBox = document.createElement("div"), errorText = document.createElement("span"), dismissError = document.createElement("button");
  let config: WorkbookV3WorkbenchOptions = options, mode: WorkbenchMode = options.mode ?? "edit", initialized = false, disposed = false, shell: RibbonShell | undefined, panels: WorkbookV3Panels | undefined, registry: WorkbenchCommandRegistry | undefined, buffer: string | undefined, activeStyle = 0, chosenStyle: number | undefined, rowHeight = "20", columnWidth = "72", filterValue = "", stylePicker: HTMLSelectElement | undefined, stateKey = "", agentRuns = options.agentRunIds ?? [];
  let targetMode: WorkbenchMode = mode, syncing = false, lastStyles: readonly KernelValue[] | undefined, lastStyleLabels: readonly string[] | undefined;
  const first = session.getStyles().workbook.sheets.find(sheet => sheet.sheetId === options.sheetId) ?? session.getStyles().workbook.sheets[0]!;
  let state: WorkbookV3EditorState = { mode, canUndo: session.canUndo, canRedo: session.canRedo, activeSheetId: first.sheetId, sheets: session.getStyles().workbook.sheets, selection: { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }, address: "A1", summary: { totalCells: 1, truncated: false }, editing: false, composing: false };
  let daily: ReturnType<typeof createWorkbookDailyControls> | undefined;
  const pendingDiagnostics: { readonly reason: string }[] = []; let pendingFonts: readonly FontResolution[] | undefined;
  editorHost.className = "wb-editor-host"; editorHost.setAttribute("aria-label", "Workbook v3 文档画布"); layout.className = "wb-book-layout"; main.className = "wb-book-main"; main.append(editorHost); layout.append(main);
  errorBox.className = "wb-book-diagnostic-error"; errorBox.setAttribute("role", "alert"); errorBox.hidden = true; dismissError.type = "button"; dismissError.textContent = "×"; dismissError.setAttribute("aria-label", "关闭错误"); dismissError.addEventListener("click", () => { errorBox.hidden = true; }); errorBox.append(errorText, dismissError);
  const report = (error: unknown): void => { if (disposed) return; errorText.textContent = error instanceof Error ? error.message : String(error); errorBox.hidden = false; config.onError?.(error); };
  const composing = (): boolean => !!panels?.composing || !!editor.floatingEditor?.isComposing;
  function refresh(): void {
    if (disposed || syncing) return; syncing = true;
    try {
      if (initialized) { state = editor.getState(); mode = state.mode; }
      const key = state.activeSheetId + ":" + state.address + ":" + state.selection.to.row + ":" + state.selection.to.column; if (key !== stateKey) { stateKey = key; chosenStyle = undefined; }
      registry?.refresh(); const busy = !!config.busy || !initialized || !!registry?.queue.pending;
      shell?.update({ mode, busy }); panels?.update(state, busy); daily?.update();
      if (stylePicker) { const styles = session.getStyles().workbook.styles; if (styles !== lastStyles || config.styleLabels !== lastStyleLabels) { lastStyles = styles; lastStyleLabels = config.styleLabels; stylePicker.replaceChildren(); styles.forEach((style, index) => { const option = document.createElement("option"); option.value = String(index); option.textContent = styleLabel(style, index, config.styleLabels); stylePicker!.append(option); }); } stylePicker.value = String(chosenStyle ?? activeStyle); }
    } finally { syncing = false; }
  }
  const editor = mountWorkbookV3Editor(editorHost, session, { ...options, mode, chrome: { footer: false, review: false },
    onRequest: request => { if (disposed) return; config.onRequest?.(request); if (request === "find") panels?.showFind(); else if (request === "format-cells") void registry?.executeCommand("format-cells").catch(report); else void registry?.executeCommand("print").catch(report); },
    onSheetChange: sheetId => { if (disposed) return; panels?.sheetChanged(); pendingDiagnostics.length = 0; pendingFonts = undefined; config.onSheetChange?.(sheetId); },
    onDiagnostic: issue => { if (disposed) return; if (panels) panels.diagnostic(issue); else if (pendingDiagnostics.length < 100) pendingDiagnostics.push(issue); config.onDiagnostic?.(issue); },
    onFontDiagnostics: fonts => { if (disposed) return; daily?.fontDiagnostics(fonts.filter(font => font.substituted).map(font => font.requestedFamily)); if (panels) panels.fontDiagnostics(fonts); else pendingFonts = fonts; config.onFontDiagnostics?.(fonts); }, onError: report,
  });
  function assertReady(token?: WorkbenchQueueToken): void {
    token?.assertCurrent(); if (disposed || composing()) throw new DocumentError("InvalidOperation", "请先完成当前输入。");
  }
  async function prepare(token?: WorkbenchQueueToken, runOptions?: WorkbookWorkbenchRunOptions): Promise<void> {
    assertReady(token);
    await editor.settled(); assertReady(token);
    if (runOptions?.commitInput !== false) { if (panels) await panels.commitDraft(); else await editor.floatingEditor?.commit(); }
    await editor.settled(); await editor.clipboardReady(); assertReady(token);
  }
  async function perform<T>(action: () => Promise<T> | T, token?: WorkbenchQueueToken, runOptions?: WorkbookWorkbenchRunOptions): Promise<T> { await prepare(token, runOptions); const result = await action(); await editor.settled(); await editor.clipboardReady(); token?.assertCurrent(); refresh(); return result; }
  function run<T>(action: () => Promise<T> | T, runOptions?: WorkbookWorkbenchRunOptions): Promise<T> {
    if (!registry || disposed || composing()) return Promise.reject(new DocumentError("InvalidOperation", "请先完成当前输入。"));
    const result = registry.queue.run(token => perform(action, token, runOptions)); refresh(); return result.finally(refresh);
  }
  const structural = (): boolean => !state.editing;
  const structureReason = (): string => state.editing ? "请先完成或取消单元格编辑" : "当前选区不可用";
  const specs: WorkbenchCommandSpec[] = [];
  const add = (id: string, label: string, action: () => Promise<unknown> | unknown, editing = true, enabled?: () => boolean, reason?: () => string): void => { specs.push({ id, label, editing, ...(enabled ? { enabled } : {}), ...(reason ? { reason } : {}), run: () => perform(action) }); };
  const whole = (id: string, label: string, action: () => Promise<unknown> | unknown, enabled: () => boolean = () => true): void => add(id, label, action, true, () => structural() && enabled(), structureReason);
  let preparedHostDepth = 0;
  const hostAction = (key: "onNew" | "onOpen" | "onExportNative" | "onExportPdf" | "onExportPng" | "onPrint"): WorkbenchHostAction | undefined => config.hostActions?.[key];
  const invokePreparedHost = async (action: WorkbenchHostAction | undefined): Promise<void> => { preparedHostDepth++; try { await action?.(); } finally { preparedHostDepth--; } };
  const fileInput = document.createElement("input"); fileInput.type = "file"; fileInput.accept = ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"; fileInput.hidden = true; fileInput.setAttribute("aria-label", "打开 XLSX 文件"); fileInput.addEventListener("change", () => { const file = fileInput.files?.[0]; fileInput.value = ""; if (file && config.hostActions?.onOpenFile) { const callback = config.hostActions.onOpenFile; void run(() => callback(file)).catch(report); } });
  for (const [id, label, key] of [["new", "新建工作簿", "onNew"], ["export-native", "导出 XLSX", "onExportNative"], ["export-pdf", "导出 PDF", "onExportPdf"], ["export-png", "导出 PNG", "onExportPng"]] as const) add(id, label, () => invokePreparedHost(hostAction(key)), false, () => !!hostAction(key), () => "宿主未配置此文件操作");
  specs.push({ id: "open", label: "打开 XLSX", immediate: true, enabled: () => !!config.hostActions?.onOpen || !!config.hostActions?.onOpenFile, reason: () => "宿主未配置此文件操作", run: () => { if (config.hostActions?.onOpen) return config.hostActions.onOpen(); fileInput.click(); return undefined; } });
  specs.push({ id: "print", label: "打印预览", immediate: true, enabled: () => !!config.hostActions?.onPrint, reason: () => "宿主未配置打印操作", run: () => config.hostActions?.onPrint?.() });
  add("undo", "撤销", () => editor.undo(), true, () => state.canUndo); add("redo", "重做", () => editor.redo(), true, () => state.canRedo);
  async function writeSystemClipboard(text: string): Promise<void> {
    try { if (document.defaultView?.navigator.clipboard?.writeText) { await document.defaultView.navigator.clipboard.writeText(text); return; } } catch { /* The bounded session clipboard remains usable on LAN HTTP. */ }
    const textarea = document.createElement("textarea"), focused = (container.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement | null; textarea.value = text; textarea.style.cssText = "position:fixed;left:-10000px;top:0"; document.body.append(textarea); try { textarea.select(); document.execCommand("copy"); } finally { textarea.remove(); focused?.focus({ preventScroll: true }); }
  }
  add("copy", "复制", async () => { buffer = await editor.copySelection(); await writeSystemClipboard(buffer); }, false);
  add("cut", "剪切", async () => { buffer = await editor.cutSelection(); await writeSystemClipboard(buffer); });
  add("paste", "粘贴", async () => {
    let text: string | undefined; try { text = await document.defaultView?.navigator.clipboard?.readText(); } catch { /* Fall back to the bounded session clipboard. */ }
    if (text === undefined || text === "" && buffer !== undefined) text = buffer;
    if (text === undefined) throw new DocumentError("UnsupportedFeature", "浏览器不允许读取系统剪贴板，请使用 Ctrl/⌘+V。");
    const limit = 64 * 1024 * 1024; if (text.length > limit || (text.length * 3 > limit && new TextEncoder().encode(text).byteLength > limit)) throw new DocumentError("ResourceLimitExceeded", "剪贴板内容超过 64 MiB。");
    await editor.paste(text);
  }, true, () => buffer !== undefined || !!document.defaultView?.navigator.clipboard?.readText, () => "请先复制单元格，或使用 Ctrl/⌘+V 粘贴外部内容");
  whole("apply-style", "应用样式", () => editor.applyStyleToSelection(chosenStyle ?? activeStyle), () => session.getStyles().workbook.styles.length > 0 && state.summary.totalCells <= 1024);
  whole("merge", "合并单元格", () => editor.mergeSelection(), () => state.summary.totalCells > 1); whole("unmerge", "取消合并", () => editor.unmergeSelection());
  whole("insert-row", "插入行", () => editor.insertRows()); whole("delete-row", "删除行", () => editor.deleteRows()); whole("insert-column", "插入列", () => editor.insertColumns()); whole("delete-column", "删除列", () => editor.deleteColumns());
  const axisValue = (value: string, axis: "row" | "column"): number => { const size = Number(value); if (!value.trim() || !Number.isFinite(size) || size < 0 || size > (axis === "row" ? 409 / .75 : 1785)) throw new DocumentError("InvalidOperation", "请输入有效的" + (axis === "row" ? "行高" : "列宽") + "。"); return size; };
  whole("row-height", "设置行高", () => editor.setSelectedAxisSize("row", axisValue(rowHeight, "row"))); whole("column-width", "设置列宽", () => editor.setSelectedAxisSize("column", axisValue(columnWidth, "column")));
  whole("row-height-dialog", "设置行高…", () => panels?.openAxisDialog("row", rowHeight)); whole("column-width-dialog", "设置列宽…", () => panels?.openAxisDialog("column", columnWidth));
  whole("sort-ascending", "升序排序", () => editor.sortSelection(false), () => state.selection.from.row !== state.selection.to.row); whole("sort-descending", "降序排序", () => editor.sortSelection(true), () => state.selection.from.row !== state.selection.to.row);
  whole("filter", "按活动列筛选", () => filterValue === "" ? editor.filterByActiveColumn() : editor.filterByActiveColumn(filterValue)); whole("clear-filter", "清除筛选", () => editor.clearActiveFilter());
  whole("freeze", "冻结窗格", () => editor.setFreezeAtActiveCell()); whole("unfreeze", "取消冻结", () => editor.clearFreeze());
  whole("add-sheet", "新增工作表", () => editor.addSheet()); whole("rename-sheet", "重命名工作表", () => editor.renameSheet(panels?.sheetName ?? ""), () => !!panels?.sheetName.trim() && panels.sheetName !== state.sheets.find(sheet => sheet.sheetId === state.activeSheetId)?.name); whole("rename-sheet-dialog", "重命名工作表…", () => panels?.openRenameDialog()); whole("delete-sheet", "删除工作表", () => editor.deleteSheet(), () => state.sheets.length > 1);
  add("find", "查找", () => panels?.showFind(), false);
  daily = createWorkbookDailyControls({ editor, session, state: () => state, target: () => registry!, root: () => shell?.element ?? container, config: () => config, run, perform: action => perform(action), report });
  specs.push(...daily.specs);
  registry = createWorkbenchCommandRegistry(specs, () => ({ mode, composing: composing(), selection: true, busy: !initialized || !!config.busy }));
  const target = registry;
  const controls = (parent: HTMLElement, ids: readonly string[]): void => { for (const id of ids) createWorkbenchButton(parent, id, target, specs.find(spec => spec.id === id)!.label, report, workbenchCommandIcon(id)); };
  const input = (parent: HTMLElement, label: string, value: string, change: (value: string) => void, command: string, type = "text"): HTMLInputElement => { const field = document.createElement("input"); field.type = type; field.value = value; field.setAttribute("aria-label", label); field.dataset.commandId = command; field.addEventListener("input", () => change(field.value)); parent.append(field); return field; };
  const tabs: readonly WorkbenchTabSpec[] = [
    { id: "file", label: "文件", render(panel): void { controls(createWorkbenchGroup(panel, "文件"), ["new", "open", "export-native", "export-pdf", "export-png"]); createWorkbenchButton(createWorkbenchGroup(panel, "打印"), "print", target, "预览并打印", report, "print"); } },
    { id: "home", label: "开始", render(panel): void {
      controls(createWorkbenchGroup(panel, "剪贴板与历史"), ["undo", "redo", "copy", "cut", "paste"]);
      const style = createWorkbenchGroup(panel, "已有单元格格式"); stylePicker = document.createElement("select"); stylePicker.className = "wb-book-style"; stylePicker.setAttribute("aria-label", "工作簿样式"); stylePicker.title = "应用文档中已有的单元格格式；命名单元格样式请使用样式库。"; stylePicker.dataset.commandId = "apply-style"; stylePicker.addEventListener("change", () => { chosenStyle = Number(stylePicker!.value); }); style.append(stylePicker); controls(style, ["apply-style"]); daily!.render(panel);
      const axes = createWorkbenchGroup(panel, "行与列 · 像素"); controls(axes, ["insert-row", "delete-row", "insert-column", "delete-column"]); const row = input(axes, "行高", rowHeight, value => { rowHeight = value; }, "row-height", "number"), column = input(axes, "列宽", columnWidth, value => { columnWidth = value; }, "column-width", "number"); row.className = column.className = "wb-book-axis"; row.min = column.min = "0"; row.max = String(409 / .75); column.max = "1785"; controls(axes, ["row-height", "column-width", "row-height-dialog", "column-width-dialog"]); controls(createWorkbenchGroup(panel, "编辑"), ["find"]);
    } },
    { id: "data", label: "数据", editOnly: true, render(panel): void { const group = createWorkbenchGroup(panel, "排序与筛选"); controls(group, ["sort-ascending", "sort-descending"]); const value = input(group, "筛选值", filterValue, value => { filterValue = value; }, "filter"); value.className = "wb-book-filter"; value.placeholder = "留空使用活动格"; controls(group, ["filter", "clear-filter"]); } },
    { id: "view", label: "视图", render(panel): void { controls(createWorkbenchGroup(panel, "窗口"), ["freeze", "unfreeze"]); controls(createWorkbenchGroup(panel, "编辑"), ["find"]); } },
    ...(config.contextualTabExtensions ?? []),
  ];
  shell = createRibbonShell(container, { ...options, kind: "workbook", mode, busy: true, target, tabs, onModeChange: next => { void setMode(next).catch(report); }, onError: report, composing });
  shell.content.append(layout); layout.prepend(errorBox); shell.element.append(fileInput); ensureWorkbenchStyle(shell.element, "doffi-workbench-workbook", workbookWorkbenchStyles);
  const cleanup: (() => void)[] = [target.subscribeCommands(() => refresh()), editor.subscribe(snapshot => { state = snapshot; if (initialized) refresh(); }), session.onChange(() => { if (disposed) return; panels?.sourceChanged(); refresh(); })];
  const paste = (event: ClipboardEvent): void => { if (disposed || !target.queue.pending || mode !== "edit" || editor.floatingEditor || inputTarget(event.target)) return; const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); event.stopPropagation(); void run(() => editor.paste(text)).catch(report); };
  const copied = (event: ClipboardEvent): void => { if (event.defaultPrevented && event.clipboardData) { buffer = event.clipboardData.getData("text/plain"); refresh(); } };
  editorHost.addEventListener("compositionstart", refresh); editorHost.addEventListener("compositionend", refresh); cleanup.push(() => { editorHost.removeEventListener("compositionstart", refresh); editorHost.removeEventListener("compositionend", refresh); });
  editorHost.addEventListener("paste", paste, true); editorHost.addEventListener("copy", copied); editorHost.addEventListener("cut", copied); cleanup.push(() => { editorHost.removeEventListener("paste", paste, true); editorHost.removeEventListener("copy", copied); editorHost.removeEventListener("cut", copied); });
  const ready = editor.ready.then(async () => {
    if (disposed) return; state = editor.getState(); panels = createWorkbookV3Panels({ root: shell!.element, editor, session, target, status: shell!.status, run, report, refreshCommands: refresh, onActiveStyle: id => { activeStyle = id; refresh(); } });
    layout.prepend(panels.formula); main.append(panels.find); layout.append(panels.review, panels.diagnostics, panels.sheets); const manage = document.createElement("button"); manage.type = "button"; manage.dataset.commandId = "sheet-manager"; manage.textContent = "工作表管理…"; manage.addEventListener("click", () => { void target.executeCommand("sheet-manager").catch(report); }); panels.sheets.append(manage); panels.setAgentRuns(agentRuns); for (const issue of pendingDiagnostics) panels.diagnostic(issue); pendingDiagnostics.length = 0; if (pendingFonts) panels.fontDiagnostics(pendingFonts); pendingFonts = undefined;
    await editor.clipboardReady(); if (disposed) return; initialized = true; refresh();
  });
  let modeGeneration = 0;
  async function applyMode(next: WorkbenchMode, notify: boolean): Promise<void> {
    if (next !== "readonly" && next !== "edit") throw new DocumentError("InvalidOperation", "未知工作台模式。");
    if (disposed) throw new DocumentError("InvalidOperation", "工作台已卸载。");
    if (next === targetMode) return;
    if (composing()) throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    targetMode = next; const generation = ++modeGeneration;
    try { await run(() => { if (generation !== modeGeneration) return; editor.setMode(next); mode = next; config = { ...config, mode: next }; if (notify) config.onModeChange?.(next); }); }
    catch (error) { if (generation === modeGeneration) targetMode = mode; throw error; }
  }
  function setMode(next: WorkbenchMode): Promise<void> { return applyMode(next, true); }
  refresh();
  return { element: shell.element, editor, ready,
    commands: () => target.commands(), executeCommand: id => target.executeCommand(id), subscribeCommands: listener => target.subscribeCommands(listener), setMode,
    setTab(id: string): void { shell?.setTab(id); refresh(); },
    update(next: WorkbenchUpdate): void { if (disposed) return; const { mode: nextMode, ...rest } = next; config = { ...config, ...rest }; shell?.update(rest); if (nextMode !== undefined && nextMode !== targetMode) void applyMode(nextMode, false).catch(report); refresh(); },
    async flush(): Promise<void> { await ready; if (preparedHostDepth) await prepare(); else await run(async () => {}); },
    async settled(): Promise<void> { await ready; if (!preparedHostDepth) await target.queue.settled(); await editor.settled(); await editor.clipboardReady(); await panels?.settled(); },
    setAgentRuns(ids: readonly string[]): void { if (disposed) return; const next = Array.from(new Set(ids)); if (next.length === agentRuns.length && next.every((id, index) => id === agentRuns[index])) return; agentRuns = next; panels?.setAgentRuns(agentRuns); },
    async dispose(): Promise<void> { if (disposed) return; disposed = true; target.dispose(); cleanup.splice(0).forEach(off => off()); daily?.dispose(); panels?.dispose(); pendingDiagnostics.length = 0; pendingFonts = undefined; buffer = undefined; shell?.dispose(); await editor.dispose(); },
  };
}
