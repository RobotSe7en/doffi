import { DocumentError } from "@doffi/core";
import type { FontResolution } from "@doffi/render";
import type { WorkbookKernelSession } from "@doffi/core";
import type { WorkbookV3Editor, WorkbookV3EditorState, WorkbookV3ActiveCellSnapshot, WorkbookV3FindMatch } from "../workbook-v3/index.js";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
import type { WorkbenchCommandTarget } from "./contracts.js";

export interface WorkbookWorkbenchRunOptions { readonly commitInput?: boolean }
export type WorkbookWorkbenchRun = <T>(action: () => Promise<T> | T, options?: WorkbookWorkbenchRunOptions) => Promise<T>;
export interface WorkbookPanelsOptions {
  readonly root: HTMLElement;
  readonly editor: WorkbookV3Editor;
  readonly session: WorkbookKernelSession;
  readonly target: WorkbenchCommandTarget;
  readonly status: HTMLElement;
  readonly run: WorkbookWorkbenchRun;
  readonly report: (error: unknown) => void;
  readonly refreshCommands: () => void;
  readonly onActiveStyle: (styleId: number) => void;
}
export interface WorkbookV3Panels {
  readonly formula: HTMLElement;
  readonly sheets: HTMLElement;
  readonly find: HTMLElement;
  readonly diagnostics: HTMLElement;
  readonly review: HTMLElement;
  readonly composing: boolean;
  readonly sheetName: string;
  readonly draft: string | undefined;
  update(state: WorkbookV3EditorState, busy: boolean): void;
  sourceChanged(): void;
  sheetChanged(): void;
  diagnostic(issue: { readonly reason: string }): void;
  fontDiagnostics(fonts: readonly FontResolution[]): void;
  commitDraft(): Promise<void>;
  settled(): Promise<void>;
  cancelDraft(): void;
  showFind(): void;
  setAgentRuns(ids: readonly string[]): void;
  openAxisDialog(axis: "row" | "column", initial: string): void;
  openRenameDialog(): void;
  dispose(): void;
}
const issueLabels: Readonly<Record<string, string>> = {
  "reference-error": "部分图表引用已失效。", "unresolved-reference": "部分图表引用暂时无法解析。", "non-scalar-label": "部分图表标签没有可显示的单一值。",
  "stale-cell": "部分图表数据尚未重新计算。", "unavailable-cell": "部分图表数据无法计算。", "imported-cell": "部分图表数据只有来源文件的历史结果。", "error-point": "部分图表数据包含错误值。",
  "negative-pie-magnitude": "饼图按负数的绝对值绘制，标签保留原始符号。", "drawing-text-overflow": "部分对象文字超出其边界。", "approximate-shadow": "部分对象阴影采用近似效果。", "chart-label-overflow": "部分图表标签超出其边界。", "chart-title-overflow": "部分图表标题超出其边界。",
};
const point = (letters: string, digits: string): { row: number; column: number } => { let column = 0; for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64; return { row: Number(digits) - 1, column: column - 1 }; };
const number = (value: number | undefined): string => value === undefined ? "—" : value.toLocaleString("zh-CN", { maximumFractionDigits: 6 });
const selectionKey = (state: WorkbookV3EditorState): string => state.activeSheetId + ":" + state.address + ":" + state.selection.to.row + ":" + state.selection.to.column;

/** DOM panels own only drafts and derived projections; all writes use the editor queue. */
export function createWorkbookV3Panels(options: WorkbookPanelsOptions): WorkbookV3Panels {
  const { editor, session, root, status } = options, document = root.ownerDocument;
  const formula = document.createElement("div"), sheets = document.createElement("div"), find = document.createElement("aside"), diagnostics = document.createElement("details"), review = document.createElement("div");
  formula.className = "wb-book-formula"; formula.setAttribute("aria-label", "工作表公式编辑"); formula.dataset.doffiWorkbookFormula = "";
  sheets.className = "wb-book-sheets"; sheets.dataset.doffiWorkbookSheets = ""; find.className = "wb-book-find"; find.setAttribute("aria-label", "工作表查找面板"); find.hidden = true;
  diagnostics.className = "wb-book-diagnostics"; diagnostics.dataset.doffiWorkbookDiagnostics = ""; diagnostics.hidden = true; review.className = "wb-book-review"; review.dataset.doffiWorkbookReview = ""; review.setAttribute("aria-label", "建议与 Agent 审阅"); review.hidden = true;
  let state = editor.getState(), busy = true, disposed = false, composing = false, formulaFocused = false, addressFocused = false, draft: { value: string; sheetId: string; selection: WorkbookV3EditorState["selection"] } | undefined, cell: WorkbookV3ActiveCellSnapshot | undefined, readGeneration = 0, readKey = "", reviewSignature = "", sourceRevision = 0, searchGeneration = 0, searchController: AbortController | undefined, matches: readonly WorkbookV3FindMatch[] = [], matchIndex = -1, agentRuns: readonly string[] = [];
  let lastSheets: readonly { sheetId: string; name: string }[] = [];
  let activeRead: Promise<void> = Promise.resolve();
  const dialogs = new Set<WorkbenchDialog>(), previewMessages = new Set<string>(); let fontMessages: readonly string[] = [];
  const execute = (id: string): void => { void options.target.executeCommand(id).catch(options.report); };
  const run = <T>(action: () => Promise<T> | T, config?: WorkbookWorkbenchRunOptions): void => { void options.run(action, config).catch(options.report); };
  const button = (parent: HTMLElement, label: string, action: () => void): HTMLButtonElement => { const button = document.createElement("button"); button.type = "button"; button.textContent = label; button.addEventListener("pointerdown", event => event.preventDefault()); button.addEventListener("mousedown", event => event.preventDefault()); button.addEventListener("click", action); parent.append(button); return button; };
  const nameBox = document.createElement("input"), formulaInput = document.createElement("input"); nameBox.className = "wb-book-name"; nameBox.setAttribute("aria-label", "名称框"); nameBox.value = state.address; formulaInput.className = "wb-book-input"; formulaInput.setAttribute("aria-label", "公式栏"); formulaInput.spellcheck = false; formulaInput.autocomplete = "off";
  const fx = document.createElement("span"); fx.textContent = "ƒx"; fx.setAttribute("aria-hidden", "true"); formula.append(nameBox, fx);
  const cancel = button(formula, "×", () => cancelDraft()), accept = button(formula, "✓", () => commitFormula()); cancel.setAttribute("aria-label", "取消公式"); accept.setAttribute("aria-label", "确认公式"); formula.append(formulaInput);
  function focusGrid(): void { if (!disposed) editor.surface.element.focus({ preventScroll: true }); }
  function cancelDraft(): void { if (composing || editor.floatingEditor?.isComposing) return; draft = undefined; editor.cancelEdit(); formulaInput.value = cell?.formula ?? String(cell?.value ?? ""); formulaFocused = false; focusGrid(); options.refreshCommands(); }
  async function commitDraft(): Promise<void> {
    if (composing || editor.floatingEditor?.isComposing) throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    const saved = draft;
    if (!saved) { await editor.floatingEditor?.commit(); return; }
    if (saved.sheetId !== editor.getState().activeSheetId) throw new DocumentError("RevisionConflict", "公式草稿所在工作表已切换。");
    draft = undefined;
    const previousSelection = editor.selection;
    if (!editor.floatingEditor && (previousSelection.to.row !== saved.selection.to.row || previousSelection.to.column !== saved.selection.to.column)) editor.select(saved.selection);
    const selectionDuringCommit = editor.selection;
    try { await editor.commitFormulaInput(saved.value); }
    catch (error) { if (!draft) draft = saved; throw error; }
    finally { if (!disposed && editor.selection === selectionDuringCommit && previousSelection !== selectionDuringCommit) editor.select(previousSelection); }
    formulaFocused = false;
  }
  function commitFormula(): void { if (composing || editor.floatingEditor?.isComposing) return; const key = selectionKey(editor.getState()); run(async () => { await commitDraft(); if (key === selectionKey(editor.getState())) focusGrid(); }, { commitInput: false }); }
  const setDraft = (): void => { const current = editor.getState(); draft = { value: formulaInput.value, sheetId: current.activeSheetId, selection: editor.selection }; if (!composing && !editor.floatingEditor?.isComposing) editor.floatingEditor?.setValue(formulaInput.value); options.refreshCommands(); };
  formulaInput.addEventListener("focus", () => { formulaFocused = true; });
  formulaInput.addEventListener("input", setDraft);
  formulaInput.addEventListener("compositionstart", () => { composing = true; options.refreshCommands(); });
  formulaInput.addEventListener("compositionend", () => { composing = false; setDraft(); options.refreshCommands(); });
  formulaInput.addEventListener("blur", event => { formulaFocused = false; const target = (event as FocusEvent).relatedTarget as HTMLElement | null; if (target?.closest("[data-workbook-v3-editor]") && !target.hasAttribute("data-workbook-floating-editor") && draft) commitFormula(); });
  formulaInput.addEventListener("keydown", event => { if (event.isComposing || composing) return; if (event.key === "Enter") { event.preventDefault(); if (!draft) setDraft(); commitFormula(); } else if (event.key === "Escape") { event.preventDefault(); cancelDraft(); } });
  nameBox.addEventListener("focus", () => { addressFocused = true; });
  nameBox.addEventListener("blur", () => { addressFocused = false; nameBox.value = state.address; });
  nameBox.addEventListener("keydown", event => {
    if (event.isComposing || composing) return;
    if (event.key === "Escape") { event.preventDefault(); nameBox.value = state.address; addressFocused = false; focusGrid(); return; }
    if (event.key !== "Enter") return; event.preventDefault(); const address = nameBox.value;
    run(async () => { const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(address.trim()); if (!match) throw new DocumentError("InvalidOperation", "请输入 A1 或 A1:B3 形式的地址。"); const from = point(match[1]!, match[2]!), to = match[3] ? point(match[3], match[4]!) : from; editor.select({ from, to }); await editor.surface.scrollToCell(to.row, to.column); await editor.clipboardReady(); addressFocused = false; nameBox.value = editor.getState().address; focusGrid(); });
  });
  const sheetTabs = document.createElement("div"); sheetTabs.className = "wb-book-sheet-tabs"; sheetTabs.setAttribute("role", "tablist"); sheetTabs.setAttribute("aria-label", "工作表"); sheets.append(sheetTabs);
  const add = button(sheets, "新增工作表", () => execute("add-sheet")), sheetName = document.createElement("input"); sheetName.className = "wb-book-sheet-name"; sheetName.setAttribute("aria-label", "工作表名称"); sheetName.maxLength = 31; sheets.append(sheetName);
  const rename = button(sheets, "重命名工作表", () => execute("rename-sheet")), renameDialog = button(sheets, "重命名…", () => execute("rename-sheet-dialog")), remove = button(sheets, "删除工作表", () => execute("delete-sheet"));
  sheetName.addEventListener("input", () => options.refreshCommands()); sheetName.addEventListener("keydown", event => { if (event.key === "Enter" && !event.isComposing) { event.preventDefault(); execute("rename-sheet"); } else if (event.key === "Escape") { event.preventDefault(); sheetName.value = state.sheets.find(sheet => sheet.sheetId === state.activeSheetId)?.name ?? ""; focusGrid(); } });
  const findHeading = document.createElement("div"), findTitle = document.createElement("strong"); findHeading.className = "wb-book-find-heading"; findTitle.textContent = "查找工作表"; findHeading.append(findTitle); button(findHeading, "×", () => closeFind()).setAttribute("aria-label", "关闭查找"); find.append(findHeading);
  const explanation = document.createElement("p"); explanation.textContent = "仅检索当前工作表已加载的分片，最多显示 2000 项。"; find.append(explanation);
  const form = document.createElement("form"), query = document.createElement("input"); query.setAttribute("aria-label", "工作表查找"); query.placeholder = "输入查找内容"; form.append(query); const search = document.createElement("button"); search.type = "submit"; search.textContent = "查找工作表"; form.append(search); find.append(form);
  const findOptions = document.createElement("div"), caseLabel = document.createElement("label"), caseSensitive = document.createElement("input"), count = document.createElement("span"), results = document.createElement("div"); findOptions.className = "wb-book-find-options"; caseSensitive.type = "checkbox"; caseLabel.append(caseSensitive, "区分大小写"); count.setAttribute("aria-live", "polite"); findOptions.append(caseLabel, count); results.className = "wb-book-find-results";
  const previous = button(findOptions, "↑", () => go((matchIndex + matches.length - 1) % matches.length)), next = button(findOptions, "↓", () => go((matchIndex + 1) % matches.length)), stop = button(findOptions, "停止", () => stopSearch()); previous.setAttribute("aria-label", "上一个匹配"); next.setAttribute("aria-label", "下一个匹配"); stop.disabled = true; find.append(findOptions, results);
  function stopSearch(): void { searchGeneration++; searchController?.abort(); searchController = undefined; stop.disabled = true; search.disabled = !query.value; search.textContent = "查找工作表"; }
  function closeFind(): void { stopSearch(); find.hidden = true; focusGrid(); }
  function renderMatches(): void { count.textContent = matches.length ? `${matchIndex + 1} / ${matches.length}${matches.length === 2000 ? "（最多 2000 项）" : ""}` : "无匹配"; previous.disabled = next.disabled = !matches.length || busy; results.replaceChildren(); matches.slice(0, 8).forEach((match, index) => { const item = button(results, "", () => go(index)), address = document.createElement("b"), text = document.createElement("span"); address.textContent = match.address; text.textContent = match.text.slice(0, 60); item.append(address, text); item.setAttribute("aria-pressed", String(index === matchIndex)); item.disabled = busy; }); }
  function go(index: number): void { const match = matches[index]; if (!match) return; matchIndex = index; renderMatches(); run(async () => { if (match.sheetId !== editor.getState().activeSheetId) throw new DocumentError("RevisionConflict", "查找结果所在工作表已切换。"); const at = { row: match.row, column: match.column }; editor.select({ from: at, to: at }); await editor.surface.scrollToCell(at.row, at.column); }); }
  function clearMatches(): void { stopSearch(); matches = []; matchIndex = -1; renderMatches(); }
  query.addEventListener("input", clearMatches); caseSensitive.addEventListener("change", clearMatches);
  form.addEventListener("submit", event => { event.preventDefault(); if (!query.value || disposed) return; stopSearch(); const generation = ++searchGeneration, controller = new AbortController(), sheetId = state.activeSheetId; searchController = controller; search.disabled = true; stop.disabled = false; search.textContent = "正在查找…"; void options.run(async () => { const found = await editor.findInActiveSheet(query.value, { caseSensitive: caseSensitive.checked, maxMatches: 2000, signal: controller.signal }); if (!disposed && generation === searchGeneration && sheetId === editor.getState().activeSheetId && !controller.signal.aborted) { matches = found; matchIndex = found.length ? 0 : -1; renderMatches(); } }).then(() => { if (generation === searchGeneration && matches.length) go(0); }).catch(error => { if (!controller.signal.aborted && !disposed) options.report(error); }).finally(() => { if (generation === searchGeneration) { searchController = undefined; search.disabled = !query.value; stop.disabled = true; search.textContent = "查找工作表"; } }); });
  const diagnosticSummary = document.createElement("summary"), diagnosticBody = document.createElement("div"); diagnostics.append(diagnosticSummary, diagnosticBody);
  function renderDiagnostics(): void { const messages = [...fontMessages, ...previewMessages]; diagnostics.hidden = !messages.length; diagnosticSummary.textContent = `对象预览提示（${messages.length}）`; diagnosticBody.replaceChildren(); for (const message of messages) { const p = document.createElement("p"); p.textContent = message; diagnosticBody.append(p); } }
  const summaryMode = document.createElement("span"), selection = document.createElement("span"), statistics = document.createElement("div"), dimensions = document.createElement("span"); statistics.className = "wb-book-statistics"; statistics.setAttribute("aria-live", "polite"); dimensions.setAttribute("aria-label", "工作表尺寸"); status.setAttribute("aria-label", "工作簿状态栏"); status.append(summaryMode, selection, statistics, dimensions);
  function renderReview(): void {
    const operations = session.suggestions(), branches = Array.from(new Set(operations.map(op => op.branchId))), selected = state.selection, from = { row: Math.min(selected.from.row, selected.to.row), column: Math.min(selected.from.column, selected.to.column) }, to = { row: Math.max(selected.from.row, selected.to.row), column: Math.max(selected.from.column, selected.to.column) };
    const hunk = operations.find(op => { if (op.payload.kind !== "map-set" || op.payload.key !== "cell") return false; const value = op.payload.value as unknown as { sheetId: string; row: number; column: number }; return value.sheetId === state.activeSheetId && value.row >= from.row && value.row <= to.row && value.column >= from.column && value.column <= to.column; });
    const knownRuns = Array.from(new Set([...agentRuns, ...operations.flatMap(op => op.agentRunId ? [op.agentRunId] : [])]));
    const signature = JSON.stringify([branches, hunk?.opId, knownRuns, state.mode, busy]); if (reviewSignature === signature) return; reviewSignature = signature; const oldBranch = review.querySelector<HTMLSelectElement>('[aria-label="建议分支"]')?.value, oldRun = review.querySelector<HTMLSelectElement>('[aria-label="撤回 Agent 任务ID"]')?.value; review.replaceChildren(); review.hidden = !branches.length && !knownRuns.length;
    if (branches.length) { const branch = document.createElement("select"); branch.setAttribute("aria-label", "建议分支"); for (const id of branches) { const option = document.createElement("option"); option.value = id; option.textContent = id; branch.append(option); } if (oldBranch && branches.includes(oldBranch as `sug:${string}`)) branch.value = oldBranch; review.append(branch); const accept = button(review, "接受整支", () => run(() => editor.reviewBranch(branch.value as `sug:${string}`, true))), reject = button(review, "拒绝整支", () => run(() => editor.reviewBranch(branch.value as `sug:${string}`, false))); accept.disabled = reject.disabled = busy || state.mode !== "edit"; if (hunk) { const id = `${hunk.opId.actor}:${hunk.opId.seq}`, acceptCell = button(review, "接受当前格", () => run(() => editor.reviewBranch(hunk.branchId as `sug:${string}`, true, id))), rejectCell = button(review, "拒绝当前格", () => run(() => editor.reviewBranch(hunk.branchId as `sug:${string}`, false, id))); acceptCell.disabled = rejectCell.disabled = busy || state.mode !== "edit"; } branch.disabled = busy; }
    if (knownRuns.length) { const runId = document.createElement("select"); runId.setAttribute("aria-label", "撤回 Agent 任务ID"); knownRuns.forEach(id => { const option = document.createElement("option"); option.value = id; option.textContent = id; runId.append(option); }); if (oldRun && knownRuns.includes(oldRun)) runId.value = oldRun; review.append(runId); const revert = button(review, "撤回任务", () => run(async () => { const id = runId.value; await editor.revertAgentRun(id); agentRuns = agentRuns.filter(value => value !== id); reviewSignature = ""; renderReview(); })); revert.disabled = busy || state.mode !== "edit"; }
  }
  function readActive(): void {
    const key = selectionKey(state) + ":" + sourceRevision; if (key === readKey || disposed) return; readKey = key; const generation = ++readGeneration;
    activeRead = editor.readActiveCell().then(value => { if (disposed || generation !== readGeneration || value.sheetId !== state.activeSheetId || value.row !== state.selection.to.row || value.column !== state.selection.to.column) return; cell = value; options.onActiveStyle(value.styleId ?? 0); if (!formulaFocused && !composing && !editor.floatingEditor && !draft) formulaInput.value = value.formula ?? String(value.value ?? ""); }).catch(error => { if (!disposed && generation === readGeneration) options.report(error); });
  }
  function update(nextState: WorkbookV3EditorState, nextBusy: boolean): void {
    const previous = state; state = nextState; busy = nextBusy;
    if (previous.editing && !state.editing && !draft && !composing) { readKey = ""; if (cell && cell.sheetId === state.activeSheetId && cell.row === state.selection.to.row && cell.column === state.selection.to.column) formulaInput.value = cell.formula ?? String(cell.value ?? ""); }
    if (!addressFocused) nameBox.value = state.address;
    if (state.editing && state.formulaInput !== undefined && !composing) { formulaInput.value = state.formulaInput; if (draft) draft = { ...draft, value: state.formulaInput }; }
    const disabled = busy || state.mode !== "edit"; formulaInput.disabled = disabled; cancel.disabled = accept.disabled = disabled || composing || state.composing; nameBox.disabled = busy || composing || state.composing;
    if (state.sheets.length !== lastSheets.length || state.sheets.some((sheet, i) => sheet.sheetId !== lastSheets[i]!.sheetId || sheet.name !== lastSheets[i]!.name || (sheet.metadata as unknown as { visibility?: string })?.visibility !== (lastSheets[i] as unknown as { visibility?: string })?.visibility)) { lastSheets = state.sheets.map(({ sheetId, name, metadata }) => ({ sheetId, name, visibility: (metadata as unknown as { visibility?: string })?.visibility })); const activeButton = sheetTabs.contains((root.getRootNode() as Document | ShadowRoot).activeElement) ? (root.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement : null, focusedId = activeButton?.dataset.sheetId; sheetTabs.replaceChildren(); state.sheets.filter(sheet => !["hidden", "veryHidden"].includes((sheet.metadata as unknown as { visibility?: string })?.visibility ?? "visible")).forEach((sheet, index) => { const tab = button(sheetTabs, sheet.name, () => run(() => editor.setSheet(sheet.sheetId))); tab.dataset.sheetId = sheet.sheetId; tab.id = root.id + "-sheet-" + index; tab.setAttribute("role", "tab"); tab.addEventListener("keydown", event => { if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return; event.preventDefault(); const visible = state.sheets.filter(sheet => !["hidden", "veryHidden"].includes((sheet.metadata as unknown as { visibility?: string })?.visibility ?? "visible")), at = visible.findIndex(value => value.sheetId === sheet.sheetId), nextIndex = event.key === "Home" ? 0 : event.key === "End" ? visible.length - 1 : (at + (event.key === "ArrowRight" ? 1 : -1) + visible.length) % visible.length, selected = visible[nextIndex]; if (selected) run(async () => { await editor.setSheet(selected.sheetId); Array.from(sheetTabs.querySelectorAll<HTMLButtonElement>("button")).find(button => button.dataset.sheetId === selected.sheetId)?.focus(); }); }); }); if (focusedId) Array.from(sheetTabs.querySelectorAll<HTMLButtonElement>("button")).find(button => button.dataset.sheetId === focusedId)?.focus(); }
    for (const tab of sheetTabs.querySelectorAll<HTMLButtonElement>("button")) { const selected = tab.dataset.sheetId === state.activeSheetId; tab.setAttribute("aria-selected", String(selected)); tab.tabIndex = selected ? 0 : -1; tab.disabled = busy || composing || state.composing; }
    const activeSheet = state.sheets.find(sheet => sheet.sheetId === state.activeSheetId);
    if (previous.activeSheetId !== state.activeSheetId || previous.sheets.find(sheet => sheet.sheetId === previous.activeSheetId)?.name !== activeSheet?.name || !sheetName.value) sheetName.value = activeSheet?.name ?? "";
    add.disabled = renameDialog.disabled = disabled || state.editing || composing || state.composing; rename.disabled = disabled || state.editing || !sheetName.value.trim() || sheetName.value === activeSheet?.name; remove.disabled = disabled || state.editing || state.sheets.length <= 1; sheetName.disabled = disabled || state.editing || composing || state.composing;
    summaryMode.textContent = state.mode === "edit" ? "编辑" : "查看"; selection.textContent = "选区 " + state.address; const summary = state.summary; statistics.textContent = summary.truncated ? `统计已截断 · 选区共 ${number(summary.totalCells)} 格（统计上限 1024 格）` : `计数 ${number(summary.count)} 数值 ${number(summary.numericCount)} 求和 ${number(summary.sum)} 均值 ${number(summary.average)} 最小 ${number(summary.min)} 最大 ${number(summary.max)}`; dimensions.textContent = `${number(activeSheet?.rowCount)} 行 × ${number(activeSheet?.columnCount)} 列`; renderReview(); readActive();
  }
  function dialogOptions(title: string, onSubmit: () => Promise<void>): Parameters<typeof createWorkbenchDialog>[1] { return { title, container: root, selectionKey: () => selectionKey(editor.getState()), onSubmit, restoreFocus: (_submitted, changed) => { if (!changed) focusGrid(); } }; }
  return { formula, sheets, find, diagnostics, review,
    get composing(): boolean { return composing; }, get sheetName(): string { return sheetName.value; }, get draft(): string | undefined { return draft?.value; }, update,
    sourceChanged(): void { sourceRevision++; previewMessages.clear(); renderDiagnostics(); clearMatches(); readActive(); },
    sheetChanged(): void { previewMessages.clear(); fontMessages = []; readGeneration++; readKey = ""; draft = undefined; cell = undefined; formulaInput.value = ""; renderDiagnostics(); clearMatches(); },
    diagnostic(issue: { readonly reason: string }): void { if (disposed) return; const message = issueLabels[issue.reason] ?? `对象预览提示：${issue.reason}`; if (!previewMessages.has(message)) { previewMessages.add(message); renderDiagnostics(); } },
    fontDiagnostics(fonts: readonly FontResolution[]): void { if (disposed) return; const substitutions = Array.from(new Set(fonts.filter(font => font.substituted).map(font => `${font.requestedFamily} → ${font.selectedFamily}`))), missing = Array.from(new Set(fonts.flatMap(font => font.missingCharacters))), messages: string[] = []; if (substitutions.length) messages.push(`对象预览使用了替代字体：${substitutions.slice(0, 5).join("；")}${substitutions.length > 5 ? `（共 ${substitutions.length} 项）` : ""}`); if (missing.length) messages.push(`部分文字缺少字形：${missing.slice(0, 16).join("")}${missing.length > 16 ? `（共 ${missing.length} 个字符）` : ""}`); if (fonts.some(font => !font.glyphAuditComplete)) messages.push("当前环境未完成全部字形检查。"); if (messages.join("\n") !== fontMessages.join("\n")) { fontMessages = messages; renderDiagnostics(); } },
    commitDraft, cancelDraft,
    async settled(): Promise<void> { for (;;) { const reading = activeRead; await reading; if (reading === activeRead) return; } },
    showFind(): void { if (disposed) return; find.hidden = false; query.focus(); },
    setAgentRuns(ids: readonly string[]): void { const next = Array.from(new Set(ids.filter(Boolean))); if (next.length === agentRuns.length && next.every((id, index) => id === agentRuns[index])) return; agentRuns = next; reviewSignature = ""; renderReview(); },
    openAxisDialog(axis: "row" | "column", initial: string): void { const targetSheet = state.activeSheetId, targetSelection = editor.selection, label = axis === "row" ? "行高" : "列宽", input = document.createElement("input"), field = document.createElement("label"); input.type = "number"; input.min = "0"; input.max = axis === "row" ? String(409 / .75) : "1785"; input.step = "any"; input.value = initial; input.setAttribute("aria-label", label); field.append(label + "（像素）", input); const dialog = createWorkbenchDialog(document, dialogOptions("设置" + label, async () => { if (!input.value.trim() || !Number.isFinite(Number(input.value)) || Number(input.value) < 0 || Number(input.value) > Number(input.max)) throw new DocumentError("InvalidOperation", "请输入有效的" + label + "。"); await options.run(async () => { if (editor.getState().activeSheetId !== targetSheet) throw new DocumentError("RevisionConflict", "对话框所在工作表已切换。"); const laterSelection = editor.selection; if (laterSelection !== targetSelection) editor.select(targetSelection); const submittedSelection = editor.selection; try { await editor.setSelectedAxisSize(axis, Number(input.value)); } finally { if (!disposed && editor.selection === submittedSelection && laterSelection !== submittedSelection) editor.select(laterSelection); } }); })); dialogs.add(dialog); dialog.content.append(field); dialog.dialog.addEventListener("close", () => dialogs.delete(dialog)); dialog.show(); },
    openRenameDialog(): void { const sheetId = state.activeSheetId, input = document.createElement("input"), field = document.createElement("label"); input.value = state.sheets.find(sheet => sheet.sheetId === sheetId)?.name ?? ""; input.maxLength = 31; input.setAttribute("aria-label", "工作表名称"); field.append("工作表名称", input); const dialog = createWorkbenchDialog(document, dialogOptions("重命名工作表", async () => { if (!input.value.trim()) throw new DocumentError("InvalidOperation", "请输入工作表名称。"); await options.run(() => editor.renameSheet(input.value, sheetId)); })); dialogs.add(dialog); dialog.content.append(field); dialog.dialog.addEventListener("close", () => dialogs.delete(dialog)); dialog.show(); },
    dispose(): void { if (disposed) return; disposed = true; readGeneration++; stopSearch(); for (const dialog of dialogs) dialog.dispose(); dialogs.clear(); previewMessages.clear(); fontMessages = []; formula.remove(); sheets.remove(); find.remove(); diagnostics.remove(); review.remove(); },
  };
}
