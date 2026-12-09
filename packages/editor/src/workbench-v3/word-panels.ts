import { DocumentError } from "@doffi/core";
import type { WordNodeView } from "@doffi/core";
import type { WordV3Editor } from "../word-v3/editor.js";
import type { WordV3EditorState } from "../word-v3/state.js";
import type { WordV3FindResult } from "../word-v3/find.js";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
export interface WordWorkbenchPanelsOptions {
  readonly container: HTMLElement;
  readonly editor: WordV3Editor;
  readonly onError: (error: unknown) => void;
  readonly selectionEpoch: () => number;
  readonly busy: () => boolean;
  readonly run: (work: () => Promise<unknown>, editing?: boolean, restoreFocus?: boolean) => Promise<void>;
  readonly onVisibilityChange: () => void;
}
export function firstWordWorkbenchParagraph(node: WordNodeView): WordNodeView | undefined {
  if (node.text !== undefined && !Object.prototype.hasOwnProperty.call(node.attributes, "data-word-native-object")) return node;
  for (const child of node.children) { const found = firstWordWorkbenchParagraph(child); if (found) return found; }
  return undefined;
}
/** Supporting panels own transient drafts, never a second document source. */
export class WordV3WorkbenchPanels {
  readonly outline: HTMLElement;
  readonly find: HTMLElement;
  private readonly outlineList: HTMLElement;
  private readonly query: HTMLInputElement;
  private readonly replacement: HTMLInputElement;
  private readonly replaceRow: HTMLElement;
  private readonly caseSensitive: HTMLInputElement;
  private readonly full: HTMLInputElement;
  private readonly resultStatus: HTMLElement;
  private readonly findSubmit: HTMLButtonElement;
  private readonly replaceCurrent: HTMLButtonElement;
  private readonly replaceAll: HTMLButtonElement;
  private readonly previous: HTMLButtonElement;
  private readonly next: HTMLButtonElement;
  private readonly stop: HTMLButtonElement;
  private readonly toggleReplace: HTMLButtonElement;
  private lastOutline: WordV3EditorState["outline"] = [];
  private controller: AbortController | undefined;
  private result: WordV3FindResult | undefined;
  private active = 0;
  private generation = 0;
  private working = false;
  private disposed = false;
  private readonly dialogs = new Set<WorkbenchDialog>();
  constructor(private readonly options: WordWorkbenchPanelsOptions) {
    const document = options.container.ownerDocument;
    this.outline = document.createElement("aside"); this.outline.className = "wb-word-outline"; this.outline.dataset.doffiWordOutline = ""; this.outline.setAttribute("aria-label", "文档大纲"); this.outline.hidden = true;
    const outlineHeading = document.createElement("div"), heading = document.createElement("h2"), closeOutline = document.createElement("button"); outlineHeading.className = "wb-word-panel-heading"; heading.textContent = "文档大纲"; closeOutline.type = "button"; closeOutline.textContent = "‹"; closeOutline.setAttribute("aria-label", "收起大纲"); closeOutline.addEventListener("click", () => this.showOutline(false)); outlineHeading.append(heading, closeOutline);
    this.outlineList = document.createElement("nav"); this.outlineList.setAttribute("aria-label", "标题导航"); this.outline.append(outlineHeading, this.outlineList);
    this.find = document.createElement("section"); this.find.className = "wb-word-find"; this.find.dataset.doffiWordFind = ""; this.find.setAttribute("aria-label", "Word 查找替换"); this.find.hidden = true;
    const findHeading = document.createElement("div"), title = document.createElement("h2"), closeFind = document.createElement("button"); findHeading.className = "wb-word-panel-heading"; title.textContent = "查找与替换"; closeFind.type = "button"; closeFind.textContent = "×"; closeFind.setAttribute("aria-label", "关闭查找"); closeFind.addEventListener("click", () => { this.closeFind(); options.editor.canvas.stage.focus({ preventScroll: true }); options.editor.input.restore(); }); findHeading.append(title, closeFind);
    const form = document.createElement("form"), queryRow = document.createElement("div"); queryRow.className = "wb-word-find-row";
    this.query = document.createElement("input"); this.query.type = "text"; this.query.setAttribute("aria-label", "Word 查找内容"); this.query.placeholder = "查找内容";
    this.findSubmit = document.createElement("button"); this.findSubmit.type = "submit"; this.findSubmit.textContent = "查找"; queryRow.append(this.query, this.findSubmit);
    const flags = document.createElement("div"); flags.className = "wb-word-find-row";
    const checkbox = (text: string): HTMLInputElement => { const label = document.createElement("label"), input = document.createElement("input"); input.type = "checkbox"; label.append(input, document.createTextNode(text)); flags.append(label); input.addEventListener("change", () => this.clearResults()); return input; };
    this.full = checkbox("全文检索"); this.caseSensitive = checkbox("区分大小写"); this.toggleReplace = document.createElement("button"); this.toggleReplace.type = "button"; this.toggleReplace.textContent = "展开替换"; this.toggleReplace.addEventListener("click", () => this.setReplacing(this.replaceRow.hidden === true)); flags.append(this.toggleReplace);
    const hint = document.createElement("p"); hint.className = "wb-word-muted"; hint.textContent = "默认仅检索已加载分片，每次最多匹配或替换 2000 项。全文检索会显式加载冷分片。";
    this.replaceRow = document.createElement("div"); this.replaceRow.className = "wb-word-find-row"; this.replaceRow.hidden = true;
    this.replacement = document.createElement("input"); this.replacement.type = "text"; this.replacement.setAttribute("aria-label", "Word 替换内容"); this.replacement.placeholder = "替换为";
    this.replaceCurrent = document.createElement("button"); this.replaceCurrent.type = "button"; this.replaceCurrent.textContent = "替换当前"; this.replaceCurrent.addEventListener("click", () => { void this.replace(false); });
    this.replaceAll = document.createElement("button"); this.replaceAll.type = "button"; this.replaceAll.textContent = "全部替换"; this.replaceAll.addEventListener("click", () => { void this.replace(true); }); this.replaceRow.append(this.replacement, this.replaceCurrent, this.replaceAll);
    const footer = document.createElement("div"); footer.className = "wb-word-find-row"; this.resultStatus = document.createElement("span"); this.resultStatus.setAttribute("role", "status"); this.resultStatus.textContent = "输入文字后开始查找";
    this.previous = document.createElement("button"); this.previous.type = "button"; this.previous.textContent = "↑"; this.previous.setAttribute("aria-label", "上一个匹配"); this.previous.addEventListener("click", () => { void this.navigate(-1); });
    this.next = document.createElement("button"); this.next.type = "button"; this.next.textContent = "↓"; this.next.setAttribute("aria-label", "下一个匹配"); this.next.addEventListener("click", () => { void this.navigate(1); });
    this.stop = document.createElement("button"); this.stop.type = "button"; this.stop.textContent = "停止查找"; this.stop.addEventListener("click", () => { this.clearResults(); this.resultStatus.textContent = "已停止查找"; }); footer.append(this.resultStatus, this.previous, this.next, this.stop);
    form.append(queryRow, flags, hint, this.replaceRow, footer); this.find.append(findHeading, form); options.container.append(this.find); form.addEventListener("submit", event => { event.preventDefault(); void this.search(); }); this.query.addEventListener("input", () => this.clearResults());
  }
  get outlineVisible(): boolean { return !this.outline.hidden; }
  get findVisible(): boolean { return !this.find.hidden; }
  showOutline(visible: boolean): void { this.outline.hidden = !visible; this.options.onVisibilityChange(); }
  private setReplacing(replacing: boolean): void { this.replaceRow.hidden = !replacing; this.toggleReplace.textContent = replacing ? "收起替换" : "展开替换"; this.toggleReplace.setAttribute("aria-expanded", String(replacing)); }
  showFind(replacing = false): void { this.find.hidden = false; this.setReplacing(replacing); this.query.focus(); this.query.select(); this.refresh(this.options.editor.getState()); }
  closeFind(): void { this.clearResults(); this.find.hidden = true; this.options.onVisibilityChange(); }
  private clearResults(): void { this.generation++; this.controller?.abort(); this.controller = undefined; this.working = false; this.result = undefined; this.active = 0; this.resultStatus.textContent = "输入文字后开始查找"; this.refresh(this.options.editor.getState()); }
  private async search(): Promise<void> {
    if (!this.query.value || this.working || this.disposed) return;
    this.controller?.abort(); const controller = new AbortController(), generation = ++this.generation; this.controller = controller; this.working = true; this.resultStatus.textContent = "正在查找…"; this.refresh(this.options.editor.getState());
    const query = this.query.value;
    try { await this.options.run(async () => { const result = await this.options.editor.find(query, { maxMatches: 2000, caseSensitive: this.caseSensitive.checked, loadColdChunks: this.full.checked, signal: controller.signal }); if (this.disposed || generation !== this.generation) return; this.result = result; this.active = 0; if (result.matches[0]) await this.options.editor.scrollToMatch(result.matches[0]); this.resultStatus.textContent = result.matches.length ? `1 / ${result.matches.length} 项${result.truncated ? "（达到上限）" : ""}` : `未找到匹配内容${result.skippedIncompleteParagraphs ? `（跳过 ${result.skippedIncompleteParagraphs} 个未完整加载的续段）` : ""}`; }, false, false); }
    catch (error) { if (!controller.signal.aborted && generation === this.generation) this.options.onError(error); }
    finally { if (generation === this.generation) { this.working = false; this.refresh(this.options.editor.getState()); } }
  }
  private async navigate(delta: number): Promise<void> {
    if (!this.result?.matches.length || this.working || this.disposed) return;
    const active = (this.active + delta + this.result.matches.length) % this.result.matches.length, match = this.result.matches[active]!;
    try { await this.options.run(async () => { await this.options.editor.scrollToMatch(match); this.active = active; this.resultStatus.textContent = `${active + 1} / ${this.result!.matches.length} 项`; }, false, false); } catch (error) { this.options.onError(error); }
  }
  private async replace(all: boolean): Promise<void> {
    if (this.working || this.disposed || !this.options.editor.editable || !this.query.value) return;
    const match = this.result?.matches[this.active]; if (!all && !match) return;
    this.controller?.abort(); const controller = new AbortController(), generation = ++this.generation; this.controller = controller; this.working = true; this.refresh(this.options.editor.getState());
    const query = this.query.value, replacement = this.replacement.value;
    try { await this.options.run(async () => { const count = all ? await this.options.editor.replaceAll(query, replacement, { maxMatches: 2000, caseSensitive: this.caseSensitive.checked, loadColdChunks: this.full.checked, signal: controller.signal }) : (await this.options.editor.replaceMatch(match!, replacement), 1); if (this.disposed || generation !== this.generation) return; this.result = undefined; this.active = 0; this.resultStatus.textContent = `已替换 ${count} 项，可撤销此操作`; }, true, false); }
    catch (error) { if (!controller.signal.aborted && generation === this.generation) this.options.onError(error); }
    finally { if (generation === this.generation) { this.working = false; this.refresh(this.options.editor.getState()); } }
  }
  refresh(state: WordV3EditorState): void {
    if (this.disposed) return;
    const blocked = this.options.busy() || state.composing;
    this.findSubmit.disabled = blocked || this.working || !this.query.value; this.replaceCurrent.disabled = blocked || this.working || state.mode !== "edit" || !this.result?.matches.length; this.replaceAll.disabled = blocked || this.working || state.mode !== "edit" || !this.query.value; this.previous.disabled = this.next.disabled = blocked || this.working || !this.result?.matches.length; this.stop.hidden = !this.working;
    const sameOutline = state.outline === this.lastOutline || state.outline.length === this.lastOutline.length && state.outline.every((item, i) => { const previous = this.lastOutline[i]!; return item.chunkId === previous.chunkId && item.nodeId === previous.nodeId && item.title === previous.title && item.level === previous.level && item.loaded === previous.loaded; });
    if (!sameOutline) { this.lastOutline = state.outline; this.outlineList.replaceChildren(); const list = this.outline.ownerDocument.createElement("ol"); for (const item of state.outline) { const li = this.outline.ownerDocument.createElement("li"), button = this.outline.ownerDocument.createElement("button"); button.type = "button"; button.textContent = item.title || "未命名标题"; button.title = item.title; button.style.paddingLeft = (Math.max(1, Math.min(6, item.level)) - 1) * 12 + 5 + "px"; if (!item.loaded) { const badge = this.outline.ownerDocument.createElement("small"); badge.textContent = "按需打开"; button.append(badge); } button.addEventListener("click", () => { void this.options.run(() => this.options.editor.canvas.jumpToNode(item.nodeId, item.chunkId), false, false).catch(this.options.onError); }); li.append(button); list.append(li); } if (!state.outline.length) list.textContent = "应用标题样式后，这里会显示文档大纲。"; this.outlineList.append(list); }
  }
  private dialog(title: string, onSubmit: () => Promise<unknown>, submitLabel = "确定"): WorkbenchDialog {
    const editor = this.options.editor; let submittedRange: typeof editor.selection.range;
    const dialog = createWorkbenchDialog(this.options.container.ownerDocument, { title, container: this.options.container, selectionKey: this.options.selectionEpoch, submitLabel, onSubmit: async () => { await this.options.run(onSubmit, true, false); submittedRange = editor.selection.range; }, restoreFocus: (submitted, changed) => {
      if (!changed && !this.disposed) {
        // Native dialog close restores the old DOM selection before its close event.
        const resume = editor.input.suspendSelection();
        try {
          if (submitted && submittedRange) { editor.selection.set(submittedRange.anchor, submittedRange.focus); editor.changedSelection(); }
          editor.input.restore();
          editor.canvas.stage.focus({ preventScroll: true });
          editor.input.restore();
        } finally { resume(); }
      }
    } }); this.dialogs.add(dialog); dialog.dialog.addEventListener("close", () => this.dialogs.delete(dialog)); return dialog;
  }
  openLink(): void {
    const editor = this.options.editor, document = this.options.container.ownerDocument, input = document.createElement("input"); input.type = "text"; input.setAttribute("aria-label", "链接地址"); input.placeholder = "https:// 或 mailto:"; input.value = editor.getState().selection?.hyperlink ?? "";
    const dialog = this.dialog("编辑链接", async () => { const url = input.value.trim(); if (url && !/^(?:https?:|mailto:)/i.test(url)) throw new DocumentError("InvalidOperation", "链接必须使用 https://、http:// 或 mailto:。"); await editor.commands.setHyperlink(url || null); }, "应用链接"); const label = document.createElement("label"); label.textContent = "链接地址"; label.append(input); dialog.content.append(label);
    const remove = document.createElement("button"); remove.type = "button"; remove.textContent = "移除链接"; remove.addEventListener("click", () => { input.value = ""; dialog.footer.querySelector<HTMLButtonElement>(".primary")?.click(); }); dialog.footer.prepend(remove); dialog.show();
  }
  openTable(insert: (rows: number, columns: number) => Promise<unknown>): void {
    const document = this.options.container.ownerDocument, rows = document.createElement("input"), columns = document.createElement("input"); for (const [input, label] of [[rows, "表格行数"], [columns, "表格列数"]] as const) { input.type = "number"; input.min = "1"; input.max = "100"; input.step = "1"; input.value = "2"; input.setAttribute("aria-label", label); }
    const dialog = this.dialog("插入表格", async () => { const r = Number(rows.value), c = Number(columns.value); if (![r, c].every(value => Number.isInteger(value) && value >= 1 && value <= 100)) throw new DocumentError("InvalidOperation", "表格行列数必须为 1～100 的整数。"); await insert(r, c); }, "插入表格"); for (const [input, text] of [[rows, "行数"], [columns, "列数"]] as const) { const label = document.createElement("label"); label.textContent = text; label.append(input); dialog.content.append(label); } dialog.show();
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.controller?.abort(); this.generation++; this.dialogs.forEach(dialog => dialog.dispose()); this.dialogs.clear(); this.outline.remove(); this.find.remove(); }
}
