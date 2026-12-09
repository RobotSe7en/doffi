import { DocumentError } from "@doffi/core";
import type { WordChunkView } from "@doffi/core";
import { tokenizeWordFieldArgs } from "@doffi/render";
import { mountWordV3Editor } from "../word-v3/editor.js";
import type { WordV3Editor, WordV3EditorOptions } from "../word-v3/editor.js";
import { wordV3TableCells, wordV3TableContext } from "../word-v3/state.js";
import type { WordV3EditorState } from "../word-v3/state.js";
import { createWorkbenchCommandRegistry } from "./command-registry.js";
import type { WorkbenchCommandRegistry, WorkbenchCommandSpec } from "./command-registry.js";
import type { WorkbenchCommandState, WorkbenchContextualTabSpec, WorkbenchHostActions, WorkbenchInstance, WorkbenchMode, WorkbenchOptions, WorkbenchTabSpec, WorkbenchUpdate } from "./contracts.js";
import { createRibbonShell, createWorkbenchButton, createWorkbenchGroup } from "./ribbon-shell.js";
import { createOfficeIcon, workbenchCommandIcon } from "./icons.js";
import type { RibbonShell } from "./ribbon-shell.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { createWorkbenchMenu } from "./menu.js";
import type { WorkbenchMenu } from "./menu.js";
import { printWordV3Session } from "./word-print.js";
import { createWordV3WorkbenchContextMenu } from "./word-context-menu.js";
import { firstWordWorkbenchParagraph, WordV3WorkbenchPanels } from "./word-panels.js";
import { wordWorkbenchStyles } from "./word-styles.js";

export interface WordV3WorkbenchOptions extends WordV3EditorOptions, WorkbenchOptions {}
export interface WordV3WorkbenchInstance extends WorkbenchInstance<WordV3Editor> {}
function fontPoints(value: string | number | null | undefined): number { const size = typeof value === "number" ? value : Number.parseFloat(value ?? "12"); return Number.isFinite(size) ? typeof value === "string" && /px$/i.test(value) ? size * .75 : size : 12; }
function familyName(value: string | null | undefined): string { return (value ?? "").replace(/^['"]|['"]$/g, ""); }
class WordWorkbench implements WordV3WorkbenchInstance {
  readonly element: HTMLElement;
  readonly editor: WordV3Editor;
  readonly ready: Promise<void>;
  private readonly shell: RibbonShell;
  private readonly registry: WorkbenchCommandRegistry;
  private readonly panels: WordV3WorkbenchPanels;
  private readonly menus: WorkbenchMenu[] = [];
  private readonly offs: (() => void)[] = [];
  private readonly controls = new Map<string, HTMLInputElement | HTMLSelectElement>();
  private readonly drafts = new Map<string, string>();
  private state: WordV3EditorState;
  private config: WorkbenchUpdate;
  private loaded = false;
  private syncing = false;
  private readonly commandSpecs: readonly WorkbenchCommandSpec[];
  private readonly tableCoordinates: HTMLElement[] = [];
  private renderedDirectories: typeof this.directories | undefined;
  private readonly jump: HTMLButtonElement;
  private readonly smaller: HTMLButtonElement;
  private readonly larger: HTMLButtonElement;
  private disposed = false;
  private epoch = 0;
  private commentsVisible = true;
  private reviewVisible = false;
  private directoryId = "";
  private directoryViews: readonly WordChunkView[] = [];
  private directoryStyles: unknown;
  private directories: readonly { id: string; label: string }[] = [];
  private readonly statusPage: HTMLElement;
  private readonly statusMode: HTMLElement;
  private readonly statusTable: HTMLElement;
  private readonly statusCounts: HTMLElement;
  private readonly goto: HTMLInputElement;
  private readonly zoom: HTMLInputElement;
  private readonly zoomLabel: HTMLElement;
  private readonly imageInput: HTMLInputElement;
  private readonly fileInput: HTMLInputElement;
  constructor(container: HTMLElement, private readonly options: WordV3WorkbenchOptions) {
    const document = container.ownerDocument, editorHost = document.createElement("div"); editorHost.className = "wb-editor-host"; editorHost.dataset.doffiWordEditorHost = ""; container.append(editorHost);
    this.config = { title: options.title ?? "新建文档", mode: options.mode ?? "readonly", ...(options.busy === undefined ? {} : { busy: options.busy }), ...(options.hostActions ? { hostActions: options.hostActions } : {}), ...(options.activeTab ? { activeTab: options.activeTab } : {}), ...(options.className === undefined ? {} : { className: options.className }) };
    this.editor = mountWordV3Editor(editorHost, { ...options, mode: this.config.mode!, disposeSession: false, onError: error => this.report(error), onRequest: request => { options.onRequest?.(request); if (this.disposed) return; if (request === "find" || request === "replace") this.panels.showFind(request === "replace"); else if (request === "link") void this.executeCommand("link").catch(error => this.report(error)); else if (request === "goto") this.goto.focus(); else if (request === "print") void this.executeCommand(this.host().onPrint ? "print" : "print-system").catch(error => this.report(error)); } });
    this.state = this.editor.getState();
    this.imageInput = document.createElement("input"); this.imageInput.type = "file"; this.imageInput.accept = ".png,.jpg,.jpeg,.gif,.webp,.svg"; this.imageInput.hidden = true; this.imageInput.setAttribute("aria-label", "Word 插入图片"); this.imageInput.addEventListener("change", () => { const file = this.imageInput.files?.[0]; this.imageInput.value = ""; if (file) void this.run(() => this.editor.commands.insertImageFile(file)).catch(error => this.report(error)); });
    this.fileInput = document.createElement("input"); this.fileInput.type = "file"; this.fileInput.accept = ".docx"; this.fileInput.hidden = true; this.fileInput.setAttribute("aria-label", "Word 打开 DOCX"); this.fileInput.addEventListener("change", () => { const file = this.fileInput.files?.[0]; this.fileInput.value = ""; if (file && this.config.hostActions?.onOpenFile) void this.run(async () => { await this.config.hostActions!.onOpenFile!(file); }, false, false).catch(error => this.report(error)); });
    this.commandSpecs = this.specs();
    this.registry = createWorkbenchCommandRegistry(this.commandSpecs, () => ({ mode: this.editor.mode, composing: this.state.composing, selection: !!this.state.selection, busy: !this.loaded || !!this.config.busy }));
    this.shell = createRibbonShell(container, { ...this.config, kind: "document", target: this.registry, tabs: [], composing: () => this.state.composing, onModeChange: mode => { this.setMode(mode); options.onModeChange?.(mode); }, onError: error => this.report(error) });
    this.element = this.shell.element; ensureWorkbenchStyle(this.element, "doffi-workbench-word", wordWorkbenchStyles);
    const body = document.createElement("div"); body.className = "wb-word-body"; this.shell.content.append(body); body.append(editorHost); this.element.append(this.imageInput, this.fileInput);
    this.panels = new WordV3WorkbenchPanels({ container: body, editor: this.editor, selectionEpoch: () => this.epoch, busy: () => !this.loaded || !!this.config.busy || this.registry.queue.pending > 0, onError: error => this.report(error), onVisibilityChange: () => this.refresh(), run: (work, editing = true, restore = true) => this.run(work, editing, restore) }); body.prepend(this.panels.outline);
    this.menus.push(createWordV3WorkbenchContextMenu({ container: this.element, editor: this.editor, target: this.registry, ...(options.contextMenuExtensions ? { extensions: options.contextMenuExtensions } : {}), onError: error => this.report(error) }));
    const part = (): HTMLElement => { const element = document.createElement("span"); element.className = "wb-word-status-part"; this.shell.status.append(element); return element; };
    const summary = part(); this.statusPage = document.createElement("span"); this.statusMode = document.createElement("span"); this.statusTable = document.createElement("span"); this.statusCounts = document.createElement("span"); this.statusCounts.className = "wb-word-status-counts"; summary.append(this.statusPage, this.statusMode, this.statusTable, this.statusCounts);
    const controls = part(), form = document.createElement("form"); form.setAttribute("aria-label", "转到页面"); this.goto = document.createElement("input"); this.goto.type = "number"; this.goto.min = "1"; this.goto.value = "1"; this.goto.setAttribute("aria-label", "目标页码"); const jump = document.createElement("button"); this.jump = jump; jump.type = "submit"; jump.textContent = "转到"; form.append(this.goto, jump); form.addEventListener("submit", event => { event.preventDefault(); const page = Number(this.goto.value); if (!Number.isInteger(page) || page < 1 || page > this.state.pageCount) { this.report(new DocumentError("InvalidOperation", "页码超出文档范围。")); return; } void this.run(() => this.editor.canvas.jumpToPage(page - 1), false).catch(error => this.report(error)); }); controls.append(form);
    const smaller = document.createElement("button"), larger = document.createElement("button"); this.smaller = smaller; this.larger = larger; smaller.type = larger.type = "button"; smaller.textContent = "−"; smaller.setAttribute("aria-label", "缩小"); larger.textContent = "+"; larger.setAttribute("aria-label", "放大"); smaller.addEventListener("click", () => { void this.setZoom(this.state.zoom - .25); }); larger.addEventListener("click", () => { void this.setZoom(this.state.zoom + .25); });
    this.zoom = document.createElement("input"); this.zoom.type = "range"; this.zoom.min = "25"; this.zoom.max = "300"; this.zoom.step = "1"; this.zoom.setAttribute("aria-label", "Word 缩放"); this.zoom.addEventListener("input", () => { void this.setZoom(Number(this.zoom.value) / 100); }); this.zoomLabel = document.createElement("span"); controls.append(smaller, this.zoom, larger, this.zoomLabel);
    const pointer = (): void => { this.epoch++; }, key = (event: KeyboardEvent): void => { if (["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown", "Home", "End", "PageUp", "PageDown"].includes(event.key) || (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a") this.epoch++; };
    this.editor.canvas.stage.addEventListener("pointerdown", pointer); this.editor.canvas.stage.addEventListener("keydown", key); this.offs.push(() => { this.editor.canvas.stage.removeEventListener("pointerdown", pointer); this.editor.canvas.stage.removeEventListener("keydown", key); });
    this.offs.push(this.editor.subscribe(state => { this.state = state; this.refresh(); }));
    this.offs.push(this.registry.subscribeCommands(() => { if (!this.syncing) this.refresh(); }));
    this.shell.setTabs(this.tabs());
    this.editor.review.element.style.display = "none";
    this.ready = this.editor.ready.then(() => { if (!this.disposed) { this.loaded = true; this.refresh(); } }); this.refresh();
  }
  private report(error: unknown): void { if (!this.disposed) this.options.onError?.(error); }
  private async run(work: () => Promise<unknown>, editing = true, restore = true): Promise<void> {
    if (this.disposed || !this.loaded || this.config.busy || this.state.composing || editing && !this.editor.editable) throw new DocumentError("InvalidOperation", "当前不能执行此操作。");
    const epoch = this.epoch;
    await this.registry.queue.run(async token => { await this.editor.idle(); token.assertCurrent(); if (this.state.composing || editing && !this.editor.editable) throw new DocumentError("InvalidOperation", "命令上下文已改变。"); await work(); token.assertCurrent(); await this.editor.idle(); });
    if (restore && epoch === this.epoch && !this.disposed) { this.editor.canvas.stage.focus({ preventScroll: true }); this.editor.input.restore(); }
    this.refresh();
  }
  private async setZoom(value: number): Promise<void> { try { await this.run(() => this.editor.setZoom(Math.min(3, Math.max(.25, value))), false, false); } catch (error) { this.report(error); } }
  private host(): WorkbenchHostActions { return this.config.hostActions ?? {}; }
  private specs(): readonly WorkbenchCommandSpec[] {
    const editor = this.editor, selected = (): boolean => !!this.state.selection, text = (): boolean => !!this.state.selection && !this.state.selection.collapsed;
    const focus = async (work: () => Promise<unknown>): Promise<void> => { const epoch = this.epoch; await editor.idle(); await work(); await editor.idle(); if (epoch === this.epoch && !this.disposed) { editor.canvas.stage.focus({ preventScroll: true }); editor.input.restore(); } };
    const edit = (id: string, label: string, work: () => Promise<unknown>, enabled: () => boolean = selected, active?: () => boolean | "mixed" | undefined): WorkbenchCommandSpec => ({ id, label, editing: true, enabled, run: () => focus(work), ...(active ? { active } : {}) });
    const file = (id: string, label: string, key: "onNew" | "onOpen" | "onExportNative" | "onExportPdf" | "onExportPng"): WorkbenchCommandSpec => ({ id, label, enabled: () => key === "onOpen" ? !!(this.host().onOpen || this.host().onOpenFile) : !!this.host()[key], reason: () => "宿主未配置此文件操作", immediate: key === "onOpen", run: async () => { if (key === "onOpen" && !this.host().onOpen && this.host().onOpenFile) { this.fileInput.click(); return; } if (key === "onOpen") { await this.host().onOpen?.(); return; } await editor.idle(); await this.host()[key]?.(); } });
    const commands: WorkbenchCommandSpec[] = [file("new", "新建", "onNew"), file("open", "打开 DOCX", "onOpen"), file("export-native", "导出 DOCX", "onExportNative"), file("export-pdf", "导出 PDF", "onExportPdf"), file("export-png", "导出 PNG", "onExportPng"),
      { id: "print", label: "打印预览", immediate: true, run: () => { const print = this.host().onPrint; return print ? print() : printWordV3Session(editor.session, { mode: "preview", prepare: () => editor.idle(), document: this.element.ownerDocument, title: this.config.title ?? "打印预览", ...(this.options.canvas?.fonts ? { fonts: this.options.canvas.fonts } : {}) }); } },
      { id: "print-system", label: "系统打印", immediate: true, run: () => { return printWordV3Session(editor.session, { mode: "system", prepare: () => editor.idle(), document: this.element.ownerDocument, ...(this.options.canvas?.fonts ? { fonts: this.options.canvas.fonts } : {}) }); } },
      edit("undo", "撤销", () => editor.commands.undo(), () => this.state.canUndo), edit("redo", "重做", () => editor.commands.redo(), () => this.state.canRedo),
      { id: "copy", label: "复制", enabled: text, run: () => editor.copySelection() }, edit("cut", "剪切", () => editor.cutSelection(), text), edit("paste", "保留源格式", () => editor.pasteWithMode("keepSource")), edit("paste-merge", "合并格式", () => editor.pasteWithMode("mergeFormat")), edit("paste-plain", "仅保留文本", () => editor.pasteWithMode("plainText")),
      ...(["bold", "italic", "underline", "strike"] as const).map((mark, index) => edit(mark, ["加粗", "斜体", "下划线", "删除线"][index]!, () => editor.commands.toggleMark(mark), selected, () => this.state.selection?.mixed[mark] ? "mixed" : this.state.selection?.[mark] ?? false)),
      edit("font-family", "字体", () => editor.commands.setFontFamily(this.value("font-family"))), edit("font-size", "字号", async () => { const value = Number(this.value("font-size")); if (!Number.isFinite(value) || value < 1 || value > 1638) throw new DocumentError("InvalidOperation", "字号必须在 1～1638 之间。"); await editor.commands.setFontSize(value); }),
      edit("text-color", "文字颜色", () => editor.commands.setTextColor(this.value("text-color"))), edit("highlight", "高亮颜色", () => editor.commands.setHighlightColor(this.value("highlight"))), edit("clear-highlight", "清除高亮", () => editor.commands.setHighlightColor(null)), edit("clear-format", "清除格式", () => editor.commands.clearFormatting()),
      ...(["left", "center", "right", "justify"] as const).map((align, index) => edit("align-" + align, ["左对齐", "居中", "右对齐", "两端对齐"][index]!, () => editor.commands.setParagraphProperties({ align }), selected, () => this.state.selection?.mixed.align ? "mixed" : this.state.selection?.align === align)),
      edit("line-height", "行距", () => editor.commands.setParagraphProperties({ lineHeight: Number(this.value("line-height")) })),
      edit("list-bullet", "无序列表", () => editor.commands.toggleList("bullet"), selected, () => this.state.availableNumbering.find(item => item.numberingId === this.state.selection?.numberingId)?.kind === "bullet"), edit("list-decimal", "有序列表", () => editor.commands.toggleList("decimal"), selected, () => this.state.availableNumbering.find(item => item.numberingId === this.state.selection?.numberingId)?.kind === "decimal"), edit("indent-less", "减少列表缩进", () => editor.commands.indentList(-1), () => !!this.state.selection?.numberingId), edit("indent-more", "增加列表缩进", () => editor.commands.indentList(1), () => !!this.state.selection?.numberingId),
      edit("paragraph-style", "段落样式", () => editor.commands.setParagraphStyle(this.value("paragraph-style"))),
      { id: "find", label: "查找", run: () => this.panels.showFind(false) }, { id: "replace", label: "替换", editing: true, run: () => this.panels.showFind(true) },
      { id: "table-dialog", label: "插入表格…", editing: true, enabled: selected, run: () => this.panels.openTable((rows, columns) => this.insertTable(rows, columns)) },
      { id: "image", label: "插入图片", editing: true, enabled: selected, immediate: true, run: () => this.imageInput.click() }, edit("page-break", "插入分页符", () => editor.commands.insertPageBreak()),
      { id: "link", label: "插入链接", editing: true, enabled: text, run: () => this.panels.openLink() }, { id: "comment", label: "新建批注", editing: true, enabled: () => { const range = editor.selection.range; return text() && range?.anchor.chunkId === range?.focus.chunkId && range?.anchor.nodeId === range?.focus.nodeId; }, run: () => { this.commentsVisible = true; editor.annotations.element.style.display = ""; editor.annotations.openComposer(); this.refresh(); } },
      { id: "comments", label: "显示批注", active: () => this.commentsVisible, run: () => { this.commentsVisible = !this.commentsVisible; editor.annotations.element.style.display = this.commentsVisible ? "" : "none"; this.refresh(); } },
      { id: "review", label: "修订面板", active: () => this.reviewVisible, run: async () => { this.reviewVisible = !this.reviewVisible; editor.review.element.style.display = this.reviewVisible ? "" : "none"; if (this.reviewVisible) await editor.review.open(); this.refresh(); } }, edit("review-accept", "接受全部修订", () => editor.review.review("all", "accept"), () => this.state.counts.revisions > 0), edit("review-reject", "拒绝全部修订", () => editor.review.review("all", "reject"), () => this.state.counts.revisions > 0),
      { id: "outline", label: "文档大纲", active: () => this.panels?.outlineVisible ?? false, run: () => this.panels.showOutline(!this.panels.outlineVisible) },
      { id: "directory-scan", label: "扫描目录", run: async () => { await editor.session.ensureChunksLoaded(editor.session.getStyles().word.chunks.map(chunk => chunk.chunkId)); await editor.refresh(); } }, edit("directory-update", "更新目录", () => editor.commands.refreshDirectory(this.directoryId), () => !!this.directoryId),
      edit("table-row-before", "在上方插入行", () => this.tableAction(() => editor.commands.insertRowRelative("before")), () => !!this.state.inTable), edit("table-row-after", "在下方插入行", () => this.tableAction(() => editor.commands.insertRowRelative("after")), () => !!this.state.inTable), edit("table-row-delete", "删除当前行", () => this.tableAction(() => editor.commands.deleteCurrentRow()), () => !!this.state.inTable),
      edit("table-column-before", "在左侧插入列", () => this.tableAction(() => editor.commands.insertColumnRelative("before")), () => !!this.state.inTable), edit("table-column-after", "在右侧插入列", () => this.tableAction(() => editor.commands.insertColumnRelative("after")), () => !!this.state.inTable), edit("table-column-delete", "删除当前列", () => this.tableAction(() => editor.commands.deleteCurrentColumn()), () => !!this.state.inTable),
      edit("table-merge", "合并单元格", () => this.tableAction(() => editor.commands.mergeSelectedCells()), () => this.canMerge()), edit("table-split", "拆分单元格", () => this.tableAction(() => editor.commands.splitCurrentCell()), () => !!this.state.inTable && (this.state.inTable.rowSpan > 1 || this.state.inTable.colSpan > 1)),
      edit("delete-image", "删除图片", () => editor.run(() => editor.selection.delete()), () => this.inlineImageSelected()),
    ]; return commands;
  }
  private inlineImageSelected(): boolean { const range = this.editor.selection.range; if (!range || range.anchor.chunkId !== range.focus.chunkId || range.anchor.nodeId !== range.focus.nodeId || Math.abs(range.anchor.offset - range.focus.offset) !== 1) return false; const node = this.editor.session.getChunk(range.focus.chunkId)?.nodes.get(range.focus.nodeId); return !!node?.runs?.some(run => run.embed?.kind === "img" && run.from === Math.min(range.anchor.offset, range.focus.offset)); }
  private canMerge(): boolean { const range = this.editor.selection.range, a = wordV3TableContext(this.editor.session, range?.anchor), b = this.state.inTable; if (!a || !b || a.chunkId !== b.chunkId || a.tableId !== b.tableId || a.cellNodeId === b.cellNodeId) return false; const table = this.editor.session.getChunk(a.chunkId)?.nodes.get(a.tableId); if (!table) return false; const r = Math.min(a.row, b.row), c = Math.min(a.col, b.col), endR = Math.max(a.row + a.rowSpan, b.row + b.rowSpan), endC = Math.max(a.col + a.colSpan, b.col + b.colSpan), cells = wordV3TableCells(table).cells.filter(cell => cell.row < endR && cell.row + cell.rowSpan > r && cell.col < endC && cell.col + cell.colSpan > c); return cells.length > 1 && cells.every(cell => cell.row >= r && cell.col >= c && cell.row + cell.rowSpan <= endR && cell.col + cell.colSpan <= endC) && cells.reduce((sum, cell) => sum + cell.rowSpan * cell.colSpan, 0) === (endR - r) * (endC - c); }
  private async tableAction(work: () => Promise<unknown>): Promise<void> {
    const before = this.state.inTable, epoch = this.epoch; await work(); if (!before || this.disposed || epoch !== this.epoch) return;
    const current = this.editor.getState(); if (current.selection && this.editor.session.getChunk(before.chunkId)?.nodes.has(before.cellNodeId)) return;
    const table = this.editor.session.getChunk(before.chunkId)?.nodes.get(before.tableId); if (!table) return;
    const grid = wordV3TableCells(table), nearest = grid.cells.find(cell => cell.row === Math.min(before.row, grid.rows.length - 1) && cell.col <= before.col && cell.col + cell.colSpan > before.col) ?? grid.cells[grid.cells.length - 1], paragraph = nearest ? firstWordWorkbenchParagraph(nearest.node) : undefined;
    if (paragraph) { this.editor.selection.set({ chunkId: before.chunkId, nodeId: paragraph.nodeId, offset: 0 }); this.editor.changedSelection(); }
  }
  private async insertTable(rows: number, columns: number): Promise<void> { const epoch = this.epoch, id = await this.editor.commands.insertTableAtSelection(rows, columns); if (this.disposed || epoch !== this.epoch) return; const chunkId = this.editor.session.loadedChunkIds.find(chunk => this.editor.session.getChunk(chunk)?.nodes.has(id)), table = chunkId ? this.editor.session.getChunk(chunkId)?.nodes.get(id) : undefined, target = table ? firstWordWorkbenchParagraph(table) : undefined; if (chunkId && target) { await this.editor.canvas.jumpToNode(id, chunkId); await this.editor.refresh(); if (this.disposed || epoch !== this.epoch) return; this.editor.selection.set({ chunkId, nodeId: target.nodeId, offset: 0 }); this.editor.changedSelection(); this.editor.input.restore(); } }
  private button(parent: HTMLElement, id: string, label?: string): HTMLButtonElement { return createWorkbenchButton(parent, id, this.registry, label ?? this.commandSpecs.find(spec => spec.id === id)!.label, error => this.report(error), workbenchCommandIcon(id)); }
  private value(id: string): string { return this.drafts.get(id) ?? this.controls.get(id)?.value ?? ""; }
  private field(parent: HTMLElement, id: string, label: string, values?: readonly (readonly [string, string])[], type = "text"): HTMLInputElement | HTMLSelectElement {
    const document = parent.ownerDocument, wrap = document.createElement("label"), input = values ? document.createElement("select") : document.createElement("input"); wrap.textContent = label; input.setAttribute("aria-label", label); input.dataset.commandId = id;
    if (values) { for (const [value, text] of values) { const option = document.createElement("option"); option.value = value; option.textContent = text; input.append(option); } } else (input as HTMLInputElement).type = type;
    input.addEventListener("change", () => { if (!input.value || id === "directory-choice") return; this.drafts.set(id, input.value); void this.executeCommand(id).catch(error => this.report(error)).finally(() => { this.drafts.delete(id); if (!this.disposed) this.refreshFields(); }); }); wrap.append(input); parent.append(wrap); this.controls.set(id, input); return input;
  }
  private tabs(): readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[] {
    return [
      { id: "file", label: "文件", keyTip: "F", render: panel => { const group = createWorkbenchGroup(panel, "文件与输出"); for (const id of ["new", "open", "export-native", "export-pdf", "export-png", "print-system"]) this.button(group, id); this.button(group, "print", "打开打印预览"); } },
      { id: "home", label: "开始", keyTip: "H", render: panel => this.renderHome(panel) },
      { id: "insert", label: "插入", keyTip: "N", editOnly: true, render: panel => { const group = createWorkbenchGroup(panel, "插入"); this.renderTableMenu(group); for (const id of ["image", "page-break", "link", "comment"]) this.button(group, id); } },
      { id: "references", label: "引用", keyTip: "S", editOnly: true, render: panel => { const group = createWorkbenchGroup(panel, "目录"); const select = this.field(group, "directory-choice", "文档目录", []); select.removeAttribute("data-command-id"); select.addEventListener("change", () => { this.directoryId = select.value; this.registry.refresh(); }); for (const id of ["directory-scan", "directory-update"]) this.button(group, id); this.refreshDirectoryControl(); } },
      { id: "review", label: "审阅", keyTip: "R", render: panel => { const group = createWorkbenchGroup(panel, "批注与修订"); for (const id of ["comment", "comments", "review", "review-accept", "review-reject"]) this.button(group, id); } },
      { id: "view", label: "视图", keyTip: "W", render: panel => { const group = createWorkbenchGroup(panel, "视图"); this.button(group, "outline"); const label = panel.ownerDocument.createElement("label"), input = panel.ownerDocument.createElement("input"); label.textContent = "缩放"; input.type = "number"; input.min = "25"; input.max = "300"; input.value = String(Math.round(this.state.zoom * 100)); input.setAttribute("aria-label", "文档缩放百分比"); input.addEventListener("change", () => { void this.setZoom(Number(input.value) / 100); }); label.append(input); group.append(label); this.controls.set("zoom-view", input); } },
      { id: "table-layout", label: "表格布局", keyTip: "JL", contextual: true, isVisible: () => !!this.state.inTable && this.editor.mode === "edit", render: panel => { const group = createWorkbenchGroup(panel, "表格布局"); for (const id of ["table-row-before", "table-row-after", "table-row-delete", "table-column-before", "table-column-after", "table-column-delete", "table-merge", "table-split"]) this.button(group, id); const coordinate = panel.ownerDocument.createElement("span"); coordinate.dataset.doffiWordTableCoordinates = ""; this.tableCoordinates.push(coordinate); group.append(coordinate); } },
      ...(this.options.contextualTabExtensions ?? []),
    ];
  }
  private renderHome(panel: HTMLElement): void {
    const history = createWorkbenchGroup(panel, "历史"); this.button(history, "undo"); this.button(history, "redo");
    const clipboard = createWorkbenchGroup(panel, "剪贴板"); this.button(clipboard, "cut"); this.button(clipboard, "copy"); const split = panel.ownerDocument.createElement("span"); split.className = "wb-word-menu-host"; clipboard.append(split); this.button(split, "paste", "粘贴"); const arrow = panel.ownerDocument.createElement("button"); arrow.type = "button"; arrow.textContent = "▾"; arrow.setAttribute("aria-label", "粘贴选项"); arrow.dataset.commandId = "paste"; split.append(arrow); this.menus.push(createWorkbenchMenu({ container: this.element, trigger: arrow, label: "粘贴选项", items: () => ["paste", "paste-merge", "paste-plain"].map(id => { const state = this.commands().find(command => command.id === id); return { id, label: state!.label, enabled: state!.enabled, ...(state?.reason ? { reason: state.reason } : {}), run: () => this.executeCommand(id) }; }), onError: error => this.report(error) }));
    const font = createWorkbenchGroup(panel, "字体"); this.field(font, "font-family", "字体", [["", "默认字体"], ...["宋体", "黑体", "仿宋", "楷体", "Arial", "Calibri", "Times New Roman"].map(value => [value, value] as const)]); const size = this.field(font, "font-size", "字号", undefined, "number") as HTMLInputElement; size.min = "1"; size.max = "1638"; size.step = ".5"; size.className = "wb-word-font-size"; size.addEventListener("keydown", event => { if (event.key === "Enter") { event.preventDefault(); size.dispatchEvent(new Event("change")); } });
    for (const id of ["bold", "italic", "underline", "strike"]) this.button(font, id); this.field(font, "text-color", "文字颜色", undefined, "color"); this.field(font, "highlight", "高亮颜色", undefined, "color"); for (const id of ["clear-highlight", "clear-format"]) this.button(font, id);
    const paragraph = createWorkbenchGroup(panel, "段落"); for (const id of ["align-left", "align-center", "align-right", "align-justify"]) this.button(paragraph, id); this.field(paragraph, "line-height", "行距", [["", "默认"], ...["1", "1.15", "1.5", "2", "2.5", "3"].map(value => [value, value + " 倍"] as const)]); for (const id of ["list-bullet", "list-decimal", "indent-less", "indent-more"]) this.button(paragraph, id);
    const styles = createWorkbenchGroup(panel, "样式"), known = this.editor.session.getStyles().word.metadata.word?.styles ?? [], defaultId = known.find(style => style.kind === "paragraph" && style.default)?.styleId ?? "Normal", entries = new Map([[defaultId, "正文"], ["Heading1", "标题 1"], ["Heading2", "标题 2"], ["Heading3", "标题 3"]]); for (const style of known) if (style.kind === "paragraph" && !entries.has(style.styleId)) entries.set(style.styleId, style.name || style.styleId); this.field(styles, "paragraph-style", "段落样式", [["", "选择样式"], ...entries]);
    const editing = createWorkbenchGroup(panel, "编辑"); this.button(editing, "find"); this.button(editing, "replace"); this.refreshFields();
  }
  private renderTableMenu(parent: HTMLElement): void {
    const trigger = parent.ownerDocument.createElement("button"), label = parent.ownerDocument.createElement("span"); trigger.type = "button"; label.textContent = "表格"; trigger.append(createOfficeIcon("table", 15, parent.ownerDocument), label); trigger.dataset.commandId = "table-dialog"; parent.append(trigger);
    this.menus.push(createWorkbenchMenu({ container: this.element, trigger, label: "插入表格菜单", items: () => [{ id: "table-dialog", label: "插入表格…", enabled: this.commands().find(command => command.id === "table-dialog")?.enabled ?? false, run: () => this.executeCommand("table-dialog") }], onError: error => this.report(error), beforeOpen: (element, close) => {
      const document = parent.ownerDocument, caption = document.createElement("div"), grid = document.createElement("div"); caption.className = "wb-word-grid-caption"; caption.textContent = "选择表格行列"; grid.className = "wb-word-table-grid"; grid.setAttribute("role", "group"); grid.setAttribute("aria-label", "快速插入表格");
      const cells: HTMLButtonElement[] = [];
      for (let row = 1; row <= 8; row++) for (let column = 1; column <= 8; column++) { const button = document.createElement("button"); button.type = "button"; button.setAttribute("role", "menuitem"); button.setAttribute("aria-label", `${row} 行 ${column} 列`); button.dataset.tableRows = String(row); button.dataset.tableColumns = String(column); const highlight = (): void => { caption.textContent = `${row} × ${column} 表格`; for (const cell of cells) cell.dataset.highlighted = String(Number(cell.dataset.tableRows) <= row && Number(cell.dataset.tableColumns) <= column); }; button.addEventListener("pointerenter", highlight); button.addEventListener("focus", highlight); button.addEventListener("click", () => { close(); void this.run(() => this.insertTable(row, column)).catch(error => this.report(error)); }); cells.push(button); grid.append(button); }
      element.prepend(caption, grid);
    } }));
  }
  private refreshFields(): void {
    const selected = this.state.selection, active = (this.element.getRootNode() as Document | ShadowRoot).activeElement;
    const set = (id: string, value: string, mixed = false): void => { const input = this.controls.get(id); if (!input || input === active || this.drafts.has(id)) return; if (input.tagName === "SELECT" && value && !Array.from((input as HTMLSelectElement).options).some(option => option.value === value)) { const option = input.ownerDocument.createElement("option"); option.value = value; option.textContent = value; input.append(option); } input.value = mixed ? "" : value; if (input instanceof input.ownerDocument.defaultView!.HTMLInputElement) input.placeholder = mixed ? "混合" : ""; input.setAttribute("aria-valuetext", mixed ? "混合" : value); };
    set("font-family", familyName(selected?.fontFamily), !!selected?.mixed.fontFamily); set("font-size", selected ? String(fontPoints(selected.fontSize)) : "", !!selected?.mixed.fontSize); set("text-color", /^#[\da-f]{6}$/i.test(selected?.color ?? "") ? selected!.color! : "#000000", !!selected?.mixed.color); set("highlight", /^#[\da-f]{6}$/i.test(selected?.background ?? "") ? selected!.background! : "#ffff00", !!selected?.mixed.background); set("paragraph-style", selected?.styleId ?? "", !!selected?.mixed.styleId);
    const node = selected ? this.editor.session.getChunk(selected.chunkId)?.nodes.get(selected.paragraphId) : undefined, line = node?.properties["css:line-height"]; set("line-height", typeof line === "string" ? line : ""); set("zoom-view", String(Math.round(this.state.zoom * 100)));
  }
  private refreshDirectoryControl(): void {
    const styles = this.editor.session.getStyles(), views = this.editor.session.loadedChunkIds.map(id => this.editor.session.getChunk(id)!);
    if (this.directoryStyles !== styles || views.length !== this.directoryViews.length || views.some((view, i) => view !== this.directoryViews[i])) {
      this.directoryStyles = styles; this.directoryViews = views;
      const records = views.flatMap(view => view.records), removed = new Set(records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[])), fields = new Map([...(styles.word.metadata.word?.fields ?? []), ...records.filter(record => record.field === "fields").map(record => record.value as unknown as { nodeId: string; instruction: string })].map(field => [field.nodeId, field]));
      this.directories = Array.from(fields.values()).flatMap(field => { const args = tokenizeWordFieldArgs(field.instruction), kind = args[0]?.toUpperCase(); return !removed.has(field.nodeId) && ["TOC", "INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "") ? [{ id: field.nodeId, label: kind === "TOC" ? args.includes("\\c") ? "图表目录" : "目录" : kind === "INDEX" ? "索引" : kind === "TOA" ? "引文目录" : "参考文献" }] : []; });
      if (!this.directories.some(field => field.id === this.directoryId)) this.directoryId = this.directories[0]?.id ?? "";
    }
      const select = this.controls.get("directory-choice") as HTMLSelectElement | undefined;
      if (select && this.renderedDirectories !== this.directories) { this.renderedDirectories = this.directories; select.replaceChildren(); if (!this.directories.length) { const option = select.ownerDocument.createElement("option"); option.textContent = "未发现目录"; option.value = ""; select.append(option); } for (const [index, field] of this.directories.entries()) { const option = select.ownerDocument.createElement("option"); option.value = field.id; option.textContent = field.label + " " + (index + 1); select.append(option); } select.value = this.directoryId; }
      if (select) select.disabled = !this.directories.length || !this.loaded || !!this.config.busy || this.state.composing || this.registry.queue.pending > 0;
  }
  private refresh(): void {
    if (this.disposed || this.syncing || !this.shell || !this.panels || !this.statusPage) return; this.syncing = true;
    try {
      const disabled = !this.loaded || !!this.config.busy || this.state.composing || this.registry.queue.pending > 0;
      const { activeTab: _activeTab, ...chrome } = this.config; this.registry.refresh(); this.shell.update({ ...chrome, busy: disabled }); this.panels.refresh(this.state); this.refreshFields(); this.refreshDirectoryControl();
      this.statusPage.textContent = `第 ${this.state.pageIndex + 1} / ${this.state.pageCount} 页`; this.statusMode.textContent = this.editor.mode === "edit" ? "编辑" : "查看"; const table = this.state.inTable; this.statusTable.textContent = table ? `表格 · 第 ${table.row + 1} 行，第 ${table.col + 1} 列` : ""; this.statusCounts.textContent = `修订 ${this.state.counts.revisions} · 批注 ${this.state.counts.annotations}`;
      this.goto.max = String(this.state.pageCount); this.goto.disabled = this.jump.disabled = disabled || this.state.pageCount <= 1;
      this.zoom.disabled = disabled; this.smaller.disabled = disabled || this.state.zoom <= .25; this.larger.disabled = disabled || this.state.zoom >= 3;
      const zoomView = this.controls.get("zoom-view"); if (zoomView) zoomView.disabled = disabled;
      this.zoom.value = String(Math.round(this.state.zoom * 100)); this.zoomLabel.textContent = Math.round(this.state.zoom * 100) + "%";
      for (const coordinate of this.tableCoordinates) coordinate.textContent = table ? `${table.row + 1} 行 ${table.col + 1} 列` : "";
    } finally { this.syncing = false; }
  }
  commands(): readonly WorkbenchCommandState[] { return this.registry.commands(); }
  executeCommand(id: string): Promise<void> { return this.registry.executeCommand(id); }
  subscribeCommands(listener: (commands: readonly WorkbenchCommandState[]) => void): () => void { return this.registry.subscribeCommands(listener); }
  private applyMode(mode: WorkbenchMode): void {
    if (this.disposed || this.registry.queue.pending || this.state.composing) throw new DocumentError("InvalidOperation", "请等待当前命令或组合输入完成。");
    this.syncing = true; try { this.editor.setMode(mode); this.config = { ...this.config, mode }; this.state = this.editor.getState(); } finally { this.syncing = false; }
  }
  setMode(mode: WorkbenchMode): void { this.applyMode(mode); this.refresh(); }
  setTab(id: string): void { this.shell.setTab(id); this.refresh(); }
  update(options: WorkbenchUpdate): void { if (this.disposed) return; if (options.mode && options.mode !== this.editor.mode) this.applyMode(options.mode); this.config = { ...this.config, ...options }; if (options.activeTab) this.shell.setTab(options.activeTab); this.refresh(); }
  async dispose(): Promise<void> { if (this.disposed) return; this.disposed = true; this.registry.dispose(); this.offs.splice(0).forEach(off => off()); this.menus.splice(0).forEach(menu => menu.dispose()); this.panels.dispose(); this.shell.dispose(); await this.editor.dispose(); if (this.options.disposeSession) await this.editor.session.dispose(); }
}
export function mountWordV3Workbench(container: HTMLElement, options: WordV3WorkbenchOptions): WordV3WorkbenchInstance { return new WordWorkbench(container, options); }
