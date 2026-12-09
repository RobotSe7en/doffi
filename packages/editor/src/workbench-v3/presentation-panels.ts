import { createOpaqueId, DocumentError, PresentationDataSetSchema } from "@doffi/core";
import type { PresentationMetadata, SlideChunkView, SlideNodeView, SuggestionHunk } from "@doffi/core";
import { PresentationThumbnailStrip } from "@doffi/render";
import type { PresentationV3Editor, PresentationV3EditorState, PresentationV3ObjectSummary } from "../presentation-v3/index.js";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
import type { WorkbenchCommandTarget } from "./contracts.js";
import { workbenchCommandIcon } from "./icons.js";
import { createWorkbenchButton } from "./ribbon-shell.js";

type ChartData = Omit<PresentationMetadata["dataSets"][number], "dataSetId">;
interface ChartSource { readonly chunkId: string; readonly chart: PresentationMetadata["charts"][number]; readonly data: PresentationMetadata["dataSets"][number] }
interface PropertyField { readonly input: HTMLInputElement; update(state: PresentationV3EditorState, unavailable: boolean): void }
export interface PresentationWorkbenchPanelOptions {
  readonly root: HTMLElement;
  readonly content: HTMLElement;
  readonly center: HTMLElement;
  readonly editor: PresentationV3Editor;
  readonly target: WorkbenchCommandTarget;
  readonly commandLabels: ReadonlyMap<string, string>;
  readonly trackControls: (element: HTMLElement) => void;
  readonly busy: () => boolean;
  readonly run: (work: () => void | Promise<unknown>, editing?: boolean) => Promise<void>;
  readonly onError: (error: unknown) => void;
}
function source(editor: PresentationV3Editor, state = editor.getState()): ChartSource | undefined {
  const chunkId = state.slides[state.activeSlideIndex]?.chunkId, view = chunkId ? editor.session.getSlide(chunkId) : undefined;
  if (!chunkId || !view || state.selectedObjects.length !== 1) return undefined;
  const chart = (view.records.charts as unknown as PresentationMetadata["charts"] | undefined)?.find(item => item.nodeId === state.selectedObjects[0]?.nodeId);
  const data = (view.records.dataSets as unknown as PresentationMetadata["dataSets"] | undefined)?.find(item => item.dataSetId === chart?.dataSetId);
  return chart && data ? { chunkId, chart, data } : undefined;
}
function validateChart(raw: unknown, current: ChartSource): ChartData {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) throw new DocumentError("InvalidOperation", "图表数据应为 categories 与 series 对象。");
  const parsed = PresentationDataSetSchema.parse({ ...raw, dataSetId: current.data.dataSetId });
  if (!parsed.categories.length || !parsed.series.length || parsed.categories.length * parsed.series.length > 10000) throw new DocumentError("ResourceLimitExceeded", "图表数据需包含分类和系列，且不超过 10000 个数值。");
  if (parsed.series.some(series => series.values.length !== parsed.categories.length)) throw new DocumentError("InvalidOperation", "每个系列的数值个数必须与分类一致。");
  if (current.chart.kind === "pie" && (parsed.series.length !== 1 || parsed.series[0]!.values.some(value => value !== null && value < 0))) throw new DocumentError("InvalidOperation", "饼图须为单系列非负数值。");
  return { categories: parsed.categories, series: parsed.series };
}
function cloneData(data: ChartData): ChartData { return { categories: [...data.categories], series: data.series.map(series => ({ ...series, values: [...series.values] })) }; }
function button(parent: HTMLElement, label: string, work: () => void): HTMLButtonElement {
  const result = parent.ownerDocument.createElement("button"); result.type = "button"; result.textContent = label; result.addEventListener("click", work); parent.append(result); return result;
}
function title(parent: HTMLElement, text: string, level = "h2"): void { const element = parent.ownerDocument.createElement(level); element.textContent = text; parent.append(element); }
function input(parent: HTMLElement, label: string, type = "text"): HTMLInputElement {
  const wrap = parent.ownerDocument.createElement("label"), field = parent.ownerDocument.createElement("input"); wrap.textContent = label; field.type = type; field.setAttribute("aria-label", label); wrap.append(field); parent.append(wrap); return field;
}
/** Stable chart form. Typing does not replace focused inputs or commit until Apply. */
class ChartForm {
  readonly element: HTMLElement;
  readonly json: HTMLTextAreaElement;
  private readonly grid: HTMLElement;
  private readonly tools: HTMLElement;
  private readonly controls: HTMLButtonElement[] = [];
  private current: ChartSource;
  private draft: ChartData;
  private disabled = false;
  private dirty = false;
  private signature: string;
  constructor(parent: HTMLElement, current: ChartSource, private readonly apply: (current: ChartSource, data: ChartData) => Promise<void>, report: (error: unknown) => void, includeApply: boolean) {
    const document = parent.ownerDocument; this.current = current; this.draft = cloneData(current.data); this.signature = JSON.stringify(current.data);
    this.element = document.createElement("section"); this.element.dataset.doffiChartData = ""; title(this.element, "图表数据"); this.grid = document.createElement("div"); this.grid.className = "wb-ppt-chart-grid"; this.tools = document.createElement("div"); this.tools.className = "wb-ppt-chart-tools"; this.element.append(this.grid, this.tools);
    const edit = (label: string, change: (next: ChartData) => void): void => { this.controls.push(button(this.tools, label, () => { if (this.disabled) return; const next = cloneData(this.draft); change(next); this.draft = next; this.dirty = true; this.drawGrid(); this.syncJSON(); })); };
    edit("添加分类", next => { if ((next.categories.length + 1) * next.series.length > 10000) return; next.categories.push("分类 " + (next.categories.length + 1)); next.series.forEach(series => series.values.push(null)); });
    edit("删除最后分类", next => { if (next.categories.length <= 1) return; next.categories.pop(); next.series.forEach(series => series.values.pop()); });
    edit("添加系列", next => { if (this.current.chart.kind === "pie" || next.categories.length * (next.series.length + 1) > 10000) return; next.series.push({ seriesId: "series-" + createOpaqueId(), name: "系列 " + (next.series.length + 1), values: next.categories.map(() => null) }); });
    edit("删除最后系列", next => { if (next.series.length > 1) next.series.pop(); });
    if (includeApply) this.controls.push(button(this.element, "应用图表数据", () => { void this.submit().catch(report); }));
    const advanced = document.createElement("details"), summary = document.createElement("summary"); summary.textContent = "高级数据 JSON"; this.json = document.createElement("textarea"); this.json.className = "wb-ppt-chart-json"; this.json.setAttribute("aria-label", "图表数据 JSON"); this.json.maxLength = 100000; advanced.append(summary, this.json); this.element.append(advanced); parent.append(this.element);
    this.json.addEventListener("input", () => { this.dirty = true; try { const parsed = validateChart(JSON.parse(this.json.value), this.current); this.draft = cloneData(parsed); this.drawGrid(); } catch { /* Incomplete JSON stays editable and is validated on submit. */ } });
    this.drawGrid(); this.syncJSON();
  }
  private syncJSON(): void { this.json.value = JSON.stringify({ categories: this.draft.categories, series: this.draft.series }, null, 2); }
  private drawGrid(): void {
    const document = this.element.ownerDocument, table = document.createElement("table"), head = document.createElement("thead"), header = document.createElement("tr"), category = document.createElement("th"); category.textContent = "分类"; header.append(category);
    const field = (parent: HTMLElement, label: string, value: string, commit: (value: string) => void, type = "text"): void => {
      const control = document.createElement("input"); control.type = type; control.value = value; control.setAttribute("aria-label", label); control.disabled = this.disabled; control.addEventListener("input", () => { commit(control.value); this.dirty = true; this.syncJSON(); }); parent.append(control);
    };
    this.draft.series.slice(0, 8).forEach((series, index) => { const th = document.createElement("th"); field(th, `图表系列 ${index + 1} 名称`, series.name, value => { this.draft.series[index]!.name = value; }); header.append(th); }); head.append(header); table.append(head);
    const body = document.createElement("tbody"); this.draft.categories.slice(0, 80).forEach((value, row) => { const tr = document.createElement("tr"), td = document.createElement("td"); field(td, `图表分类 ${row + 1}`, value, next => { this.draft.categories[row] = next; }); tr.append(td); this.draft.series.slice(0, 8).forEach((series, column) => { const cell = document.createElement("td"); field(cell, `图表系列 ${column + 1} 数值 ${row + 1}`, series.values[row] === null || series.values[row] === undefined ? "" : String(series.values[row]), next => { this.draft.series[column]!.values[row] = next === "" ? null : Number(next); }, "number"); tr.append(cell); }); body.append(tr); }); table.append(body); this.grid.replaceChildren(table);
    if (this.draft.categories.length > 80 || this.draft.series.length > 8) { const note = document.createElement("p"); note.className = "wb-ppt-muted"; note.textContent = "表格显示前 80 项分类与 8 个系列；完整数据可在高级编辑中修改。"; this.grid.append(note); }
    this.updateDisabled(this.disabled);
  }
  updateDisabled(disabled: boolean): void {
    this.disabled = disabled; for (const control of this.element.querySelectorAll<HTMLInputElement | HTMLTextAreaElement | HTMLButtonElement>("input,textarea,button")) control.disabled = disabled;
    if (this.controls[1]) this.controls[1].disabled = disabled || this.draft.categories.length <= 1;
    if (this.controls[2]) this.controls[2].disabled = disabled || this.current.chart.kind === "pie" || this.draft.categories.length * (this.draft.series.length + 1) > 10000;
    if (this.controls[3]) this.controls[3].disabled = disabled || this.draft.series.length <= 1;
  }
  update(current: ChartSource, disabled: boolean): void { const signature = JSON.stringify(current.data); if (!this.dirty && signature !== this.signature) { this.current = current; this.signature = signature; this.draft = cloneData(current.data); this.drawGrid(); this.syncJSON(); } this.updateDisabled(disabled); }
  async submit(): Promise<void> { if (this.disabled) throw new DocumentError("InvalidOperation", "当前不能修改图表数据。"); const data = validateChart(JSON.parse(this.json.value), this.current); await this.apply(this.current, data); this.dirty = false; this.signature = JSON.stringify({ ...data, dataSetId: this.current.data.dataSetId }); }
}

export class PresentationV3WorkbenchPanels {
  readonly thumbnails: PresentationThumbnailStrip;
  readonly ready: Promise<void>;
  readonly notes: HTMLTextAreaElement;
  readonly inspector: HTMLElement;
  private readonly rail: HTMLElement;
  private readonly railCount: HTMLElement;
  private readonly notesSection: HTMLElement;
  private readonly picker: HTMLSelectElement;
  private readonly properties: HTMLElement;
  private readonly fields: PropertyField[] = [];
  private readonly chartHost: HTMLElement;
  private readonly comments: HTMLElement;
  private readonly commentList: HTMLElement;
  private readonly suggestionList: HTMLElement;
  private readonly commentDraft: HTMLTextAreaElement;
  private readonly addComment: HTMLButtonElement;
  private readonly unsubs: (() => void)[] = [];
  private readonly dialogs = new Set<WorkbenchDialog>();
  private lastState: PresentationV3EditorState;
  private chartForm: ChartForm | undefined;
  private chartKey = "";
  private selectionKey = "";
  private pickerKey = "";
  private reviewKey = "";
  private commentsOpen = false;
  private noteOwner: string | undefined;
  private noteDirty = false;
  private noteComposing = false;
  private notePendingBlur = false;
  private noteWrite: Promise<void> = Promise.resolve();
  private disposed = false;
  constructor(private readonly options: PresentationWorkbenchPanelOptions) {
    const { root, content, center, editor, target, onError } = options, document = root.ownerDocument;
    this.lastState = editor.getState();
    this.rail = document.createElement("aside"); this.rail.className = "wb-ppt-rail"; this.rail.setAttribute("aria-label", "幻灯片导航");
    const heading = document.createElement("div"); heading.className = "wb-ppt-rail-heading"; heading.textContent = "幻灯片"; this.railCount = document.createElement("span"); heading.append(this.railCount); this.rail.append(heading);
    const actions = document.createElement("div"); actions.className = "wb-ppt-rail-actions"; this.rail.append(actions); for (const id of ["add-slide", "duplicate-slide", "delete-slide", "slide-up", "slide-down"]) createWorkbenchButton(actions, id, target, options.commandLabels.get(id)!, onError, workbenchCommandIcon(id)); options.trackControls(actions);
    const thumbHost = document.createElement("div"); thumbHost.className = "wb-ppt-thumbnails"; this.rail.append(thumbHost); content.prepend(this.rail);
    this.thumbnails = new PresentationThumbnailStrip(thumbHost, editor.session, { width: 150, maxEntries: 64, maxBytes: 24_000_000,
      onSelect: id => { void options.run(async () => { await this.flushNotes(); await editor.showSlide(id); }, false).catch(onError); },
      imageSource: sha => Array.from(editor.stage.slide?.querySelectorAll<HTMLImageElement>("img[data-asset-sha256]") ?? []).find(image => image.dataset.assetSha256 === sha && image.complete && image.naturalWidth > 0), onError,
    });
    const observer = new document.defaultView!.MutationObserver(() => this.decorateThumbnails(this.lastState)); observer.observe(this.thumbnails.element, { childList: true, subtree: true }); this.unsubs.push(() => observer.disconnect()); this.ready = this.thumbnails.ready.then(() => this.decorateThumbnails(this.lastState));
    this.notesSection = document.createElement("section"); this.notesSection.className = "wb-ppt-notes"; const noteTitle = document.createElement("div"); noteTitle.className = "wb-ppt-notes-header"; noteTitle.textContent = "演讲者备注"; const hint = document.createElement("span"); hint.textContent = "离开输入框后保存到当前页"; noteTitle.append(hint); this.notes = document.createElement("textarea"); this.notes.setAttribute("aria-label", "演讲者备注"); this.notes.placeholder = "添加演讲者备注…"; this.notesSection.append(noteTitle, this.notes); center.append(this.notesSection);
    this.notes.addEventListener("input", () => { this.noteDirty = true; });
    this.notes.addEventListener("blur", () => {
      if (this.noteComposing) { this.notePendingBlur = true; return; }
      // Fullscreen focuses the editor after startSlideShow already captured the
      // notes draft. A clean blur must not queue an editing command in show mode.
      if (this.noteDirty) void options.run(() => this.flushNotes(), false).catch(onError);
    });
    this.notes.addEventListener("compositionstart", () => { this.noteComposing = true; editor.setExternalNotesComposing(true); });
    this.notes.addEventListener("compositionend", () => { this.noteComposing = false; editor.setExternalNotesComposing(false); if (this.notePendingBlur) { this.notePendingBlur = false; if (this.noteDirty) void options.run(() => this.flushNotes(), false).catch(onError); } });
    this.inspector = document.createElement("aside"); this.inspector.className = "wb-ppt-inspector"; this.inspector.setAttribute("aria-label", "对象属性检查器"); this.inspector.tabIndex = -1; this.inspector.dataset.mobileOpen = "false"; content.append(this.inspector);
    title(this.inspector, "属性检查器"); const close = button(this.inspector, "收起属性检查器", () => { this.inspector.dataset.mobileOpen = "false"; editor.element.focus(); }); close.setAttribute("aria-label", "收起属性检查器");
    const pickerLabel = document.createElement("label"); pickerLabel.textContent = "当前页对象"; this.picker = document.createElement("select"); this.picker.multiple = true; this.picker.size = 4; this.picker.setAttribute("aria-label", "选择对象"); pickerLabel.append(this.picker); this.inspector.append(pickerLabel);
    this.picker.addEventListener("change", () => { const ids = Array.from(this.picker.selectedOptions).map(option => option.value); void options.run(async () => { await editor.finishTextEdit(); editor.select(ids); }, false).catch(onError); });
    this.properties = document.createElement("section"); title(this.properties, "位置与尺寸"); const grid = document.createElement("div"); grid.className = "wb-ppt-fields"; this.properties.append(grid); this.inspector.append(this.properties);
    for (const [key, label, min] of [["x", "对象 X", undefined], ["y", "对象 Y", undefined], ["width", "对象宽度", 0.01], ["height", "对象高度", 0.01], ["rotation", "对象旋转", undefined]] as const) this.fields.push(this.propertyField(grid, label, object => object[key], value => editor.setSelectionGeometry({ [key]: value }), "number", min));
    const flips = document.createElement("div"); flips.className = "wb-ppt-flips"; this.properties.append(flips); for (const [key, label] of [["flipH", "水平翻转"], ["flipV", "垂直翻转"]] as const) this.fields.push(this.propertyField(flips, label, object => object[key], value => editor.setSelectionGeometry({ [key]: value }), "checkbox"));
    title(this.properties, "填充与描边", "h3");
    this.fields.push(this.propertyField(this.properties, "填充色", object => object.fillColor, value => editor.setSelectionStyle({ fillColor: value }), "text"));
    this.fields.push(this.propertyField(this.properties, "填充不透明度", object => object.fillOpacity, value => editor.setSelectionStyle({ fillOpacity: value }), "number", 0, 1));
    this.fields.push(this.propertyField(this.properties, "描边色", object => object.strokeColor, value => editor.setSelectionStyle({ strokeColor: value }), "text"));
    this.fields.push(this.propertyField(this.properties, "描边线宽", object => object.strokeWidth, value => editor.setSelectionStyle({ strokeWidth: value }), "number", 0));
    button(this.properties, "清除填充", () => { void options.run(() => editor.setSelectionStyle({ fillColor: null })).catch(onError); }).dataset.pptEditControl = "";
    button(this.properties, "清除描边", () => { void options.run(() => editor.setSelectionStyle({ strokeColor: null })).catch(onError); }).dataset.pptEditControl = "";
    const units = document.createElement("p"); units.className = "wb-ppt-muted"; units.textContent = "位置与尺寸单位 pt；旋转单位 °；描边宽度单位 px。"; this.properties.append(units);
    this.chartHost = document.createElement("div"); this.inspector.append(this.chartHost);
    this.comments = document.createElement("section"); this.comments.className = "wb-ppt-comments"; this.comments.setAttribute("aria-label", "批注抽屉"); this.comments.hidden = true; title(this.comments, "本页批注"); this.commentList = document.createElement("div"); this.comments.append(this.commentList); this.commentDraft = document.createElement("textarea"); this.commentDraft.setAttribute("aria-label", "新批注"); this.commentDraft.maxLength = 32767; this.commentDraft.placeholder = "对所选对象或当前页添加批注…"; this.comments.append(this.commentDraft); this.addComment = button(this.comments, "添加批注", () => { const body = this.commentDraft.value.trim(), snapshot = editor.getState(), chunkId = snapshot.slides[snapshot.activeSlideIndex]?.chunkId, view = chunkId ? editor.session.getSlide(chunkId) : undefined; if (!body || !chunkId || !view) return; const nodeId = snapshot.selectedObjects[0]?.nodeId ?? view.descriptor.rootNodeId; void options.run(async () => { await editor.session.addAnnotation(chunkId, { kind: "node-item", nodeId }, body); if (this.commentDraft.value.trim() === body) this.commentDraft.value = ""; }).catch(onError); }); this.commentDraft.addEventListener("input", () => { this.addComment.disabled = options.busy() || editor.editingMode !== "edit" || !this.commentDraft.value.trim(); }); title(this.comments, "协作建议"); this.suggestionList = document.createElement("div"); this.comments.append(this.suggestionList); this.inspector.append(this.comments);
  }
  private propertyField<T extends string | number | boolean | null>(parent: HTMLElement, label: string, read: (object: PresentationV3ObjectSummary) => T, apply: (value: T) => Promise<void>, type: "number" | "text" | "checkbox", min?: number, max?: number): PropertyField {
    const field = input(parent, label, type); if (min !== undefined) field.min = String(min); if (max !== undefined) field.max = String(max); if (type === "number") field.step = "any";
    let dirty = false, key = "", original: T | undefined;
    const commit = (): void => {
      if (!dirty || field.disabled || this.disposed) return; dirty = false; const selected = this.selectionKey; if (selected !== key || !field.reportValidity()) return;
      const raw = field.value, value = (type === "checkbox" ? field.checked : type === "number" ? Number(raw) : raw.trim() || null) as T;
      if (type === "number" && (!raw || !Number.isFinite(value))) return; if (value === original) return;
      void this.options.run(async () => { if (selected !== this.selectionKey) throw new DocumentError("RevisionConflict", "属性编辑期间选区已改变。"); await apply(value); }).catch(this.options.onError);
    };
    field.addEventListener("input", () => { dirty = true; }); field.addEventListener("blur", commit); field.addEventListener("keydown", event => { if (event.key === "Enter" && !event.isComposing) { event.preventDefault(); commit(); field.blur(); } else if (event.key === "Escape") { dirty = false; field.blur(); this.update(this.options.editor.getState()); } }); if (type === "checkbox") field.addEventListener("change", () => { dirty = true; commit(); });
    return { input: field, update: (state, unavailable): void => {
      const values = state.selectedObjects.map(read), mixed = values.some(value => value !== values[0]), nextKey = state.selectedObjects.map(object => object.nodeId).join("\u0000");
      if (key !== nextKey) { key = nextKey; dirty = false; }
      field.disabled = unavailable || !values.length;
      if (dirty && field === (field.getRootNode() as Document | ShadowRoot).activeElement) return;
      original = mixed ? undefined : values[0]; field.dataset.mixed = String(mixed); field.placeholder = mixed ? "混合" : type === "text" ? "无" : "";
      if (type === "checkbox") { field.indeterminate = mixed; field.checked = !mixed && original === true; } else field.value = mixed || original === null || original === undefined ? "" : String(original);
    } };
  }
  private decorateThumbnails(state: PresentationV3EditorState): void { const active = state.slides[state.activeSlideIndex]?.chunkId; if (active) this.thumbnails.setActive(active); for (const item of this.thumbnails.element.querySelectorAll<HTMLButtonElement>("[data-slide-chunk-id]")) { const slide = state.slides.find(slide => slide.chunkId === item.dataset.slideChunkId); if (!slide) continue; item.title = slide.title + (slide.commentCount ? ` · ${slide.commentCount} 条批注` : ""); if (slide.commentCount) item.dataset.commentCount = String(slide.commentCount); else delete item.dataset.commentCount; } }
  async flushNotes(): Promise<void> {
    if (this.noteComposing || this.options.editor.getState().notesComposing) throw new DocumentError("InvalidOperation", "请先完成备注组合输入。");
    const owner = this.noteOwner, text = this.notes.value; if (!this.noteDirty || !owner || this.disposed) { await this.noteWrite; return; }
    this.noteDirty = false;
    const task = this.noteWrite.then(async () => { if (this.disposed) return; await this.options.editor.session.setNotes(owner, text); }); this.noteWrite = task.catch(() => {});
    try { await task; } catch (error) { if (this.noteOwner === owner && this.notes.value === text) this.noteDirty = true; throw error; }
  }
  toggleComments(force?: boolean): void { this.commentsOpen = force ?? !this.commentsOpen; this.comments.hidden = !this.commentsOpen; if (this.commentsOpen) this.inspector.dataset.mobileOpen = "true"; }
  get commentsVisible(): boolean { return this.commentsOpen; }
  focusInspector(): void { this.inspector.dataset.mobileOpen = "true"; this.inspector.focus({ preventScroll: true }); }
  focusChartData(): void { this.focusInspector(); this.chartHost.scrollIntoView({ block: "nearest" }); this.chartHost.querySelector<HTMLInputElement>("input")?.focus(); }
  openTableDialog(): void {
    const { root, editor } = this.options, document = root.ownerDocument, selection = this.selectionKey, chunkId = editor.stage.activeChunkId; let insertedSelection: string | undefined;
    const dialog = createWorkbenchDialog(document, { title: "插入表格", container: root, selectionKey: () => this.selectionKey, restoreFocus: (submitted, changed) => { if ((!changed || submitted && this.selectionKey === insertedSelection) && !this.disposed) editor.element.focus({ preventScroll: true }); }, onSubmit: async () => { const row = Number(rows.value), column = Number(columns.value); if (!Number.isInteger(row) || row < 1 || row > 100 || !Number.isInteger(column) || column < 1 || column > 100) throw new DocumentError("InvalidOperation", "行列数须为 1～100 的整数。"); await this.options.run(async () => { if (selection !== this.selectionKey || chunkId !== editor.stage.activeChunkId) throw new DocumentError("RevisionConflict", "插入表格期间选区已改变。"); insertedSelection = await editor.insertTable(row, column); }); } });
    const rows = input(dialog.content, "表格行数", "number"), columns = input(dialog.content, "表格列数", "number"); for (const field of [rows, columns]) { field.required = true; field.min = "1"; field.max = "100"; field.value = "2"; } this.dialogs.add(dialog); dialog.dialog.addEventListener("close", () => this.dialogs.delete(dialog)); dialog.show();
  }
  openChartDialog(): void {
    const current = source(this.options.editor); if (!current) throw new DocumentError("InvalidOperation", "请选择一个图表。");
    let form: ChartForm;
    const dialog = createWorkbenchDialog(this.options.root.ownerDocument, { title: "编辑图表数据", container: this.options.root, selectionKey: () => this.selectionKey, restoreFocus: (_submitted, changed) => { if (!changed && !this.disposed) this.options.editor.element.focus({ preventScroll: true }); }, onSubmit: () => form.submit() });
    form = new ChartForm(dialog.content, current, (owner, data) => this.applyChart(owner, data), this.options.onError, false); this.dialogs.add(dialog); dialog.dialog.addEventListener("close", () => this.dialogs.delete(dialog)); dialog.show();
  }
  private async applyChart(owner: ChartSource, data: ChartData): Promise<void> { await this.options.run(async () => { const current = source(this.options.editor); if (!current || current.chunkId !== owner.chunkId || current.chart.chartId !== owner.chart.chartId) throw new DocumentError("RevisionConflict", "图表数据编辑期间选区已改变。"); await this.options.editor.session.setChartData(owner.chunkId, owner.chart.chartId, data); }); }
  private updateReviews(state: PresentationV3EditorState, view: SlideChunkView | undefined, unavailable: boolean): void {
    const suggestions = view?.suggestions.filter(hunk => hunk.status === "pending") ?? [], runs = Object.entries(this.options.editor.session.getStyles().presentation.collaboration?.agentRunChunks ?? {}).filter(([, ids]) => !!view && ids.includes(view.chunkId));
    const signature = JSON.stringify([view?.chunkId, state.comments, suggestions, runs]);
    if (signature !== this.reviewKey) {
      this.reviewKey = signature; this.commentList.replaceChildren(); this.suggestionList.replaceChildren(); const document = this.options.root.ownerDocument;
      for (const annotation of state.comments) { const article = document.createElement("article"), body = document.createElement("p"), status = document.createElement("small"); article.className = "wb-ppt-comment"; article.dataset.annotationId = annotation.annotationId; body.textContent = annotation.body; status.textContent = ({ open: "待处理", resolved: "已解决", closed: "已关闭", needs_reanchor: "待重新定位" })[annotation.status]; article.append(body, status); const action = button(article, annotation.status === "resolved" ? "重新打开批注" : "解决批注", () => { if (!view) return; void this.options.run(() => this.options.editor.session.updateAnnotation(view.chunkId, annotation.annotationId, { status: annotation.status === "resolved" ? "open" : "resolved" })).catch(this.options.onError); }); action.dataset.pptEditControl = ""; this.commentList.append(article); }
      if (!state.comments.length) { const empty = document.createElement("p"); empty.textContent = "当前页没有批注。"; this.commentList.append(empty); }
      const branches = new Map<string, SuggestionHunk[]>(); for (const hunk of suggestions) { const list = branches.get(hunk.branchId) ?? []; list.push(hunk); branches.set(hunk.branchId, list); }
      for (const [branch, hunks] of branches) { const group = document.createElement("article"); group.className = "wb-ppt-comment"; group.dataset.branchId = branch; title(group, "建议 " + branch.slice(4), "h3"); button(group, "接受整支建议", () => { void this.options.run(() => this.options.editor.acceptBranch(branch as `sug:${string}`)).catch(this.options.onError); }).dataset.pptEditControl = ""; button(group, "拒绝整支建议", () => { void this.options.run(() => this.options.editor.rejectBranch(branch as `sug:${string}`)).catch(this.options.onError); }).dataset.pptEditControl = ""; for (const hunk of hunks) { const item = document.createElement("div"); item.dataset.hunkId = hunk.hunkId; item.textContent = "文稿修改建议"; button(item, "接受建议", () => { void this.options.run(() => this.options.editor.acceptHunk(hunk)).catch(this.options.onError); }).dataset.pptEditControl = ""; button(item, "拒绝建议", () => { void this.options.run(() => this.options.editor.rejectHunk(hunk)).catch(this.options.onError); }).dataset.pptEditControl = ""; group.append(item); } this.suggestionList.append(group); }
      for (const [run] of runs) { const item = document.createElement("div"); item.textContent = "Agent " + run; button(item, "撤回本次直写", () => { void this.options.run(() => this.options.editor.revertAgentRun(run)).catch(this.options.onError); }).dataset.pptEditControl = ""; this.suggestionList.append(item); }
      if (!suggestions.length && !runs.length) { const empty = document.createElement("p"); empty.textContent = "没有待审建议。"; this.suggestionList.append(empty); }
    }
    for (const control of this.inspector.querySelectorAll<HTMLButtonElement>("[data-ppt-edit-control]")) control.disabled = unavailable;
  }
  update(state: PresentationV3EditorState): void {
    if (this.disposed) return; this.lastState = state; const unavailable = this.options.busy() || state.mode !== "edit" || state.presenting || state.notesComposing || !!state.textEditing?.composing, chunkId = state.slides[state.activeSlideIndex]?.chunkId, view = chunkId ? this.options.editor.session.getSlide(chunkId) : undefined;
    this.selectionKey = state.selectedObjects.map(object => object.nodeId).join("\u0000"); this.railCount.textContent = String(state.slideCount); this.rail.hidden = state.presenting; this.notesSection.hidden = state.presenting; this.inspector.hidden = state.presenting; this.decorateThumbnails(state);
    if (this.noteOwner !== chunkId) { this.noteOwner = chunkId; this.notes.value = state.notes; this.noteDirty = false; this.commentDraft.value = ""; } else if (!this.noteDirty && !this.noteComposing && this.notes !== (this.notes.getRootNode() as Document | ShadowRoot).activeElement) this.notes.value = state.notes;
    this.notes.readOnly = state.mode !== "edit" || state.presenting; this.notes.disabled = this.options.busy() && !this.noteComposing || !!state.textEditing?.composing || !chunkId;
    const objects = view?.objects.filter(object => view.nodes.get(object.nodeId)?.parentId === view.descriptor.rootNodeId) ?? [];
    const text = (node: SlideNodeView | undefined): string => node?.text ?? node?.children.map(child => text(child)).join("") ?? "";
    const labels = objects.map(object => {
      const kind = ({ text: "文本框", geometry: "形状", image: "图片", connector: "连接线", table: "表格", chart: "图表", group: "组合" })[object.kind];
      const summary = object.name || text(view?.nodes.get(object.nodeId)).trim(); return kind + (summary ? " · " + summary.slice(0, 48) : "");
    }), pickerKey = objects.map((object, i) => object.nodeId + "\u0000" + labels[i]).join("\u0001");
    if (pickerKey !== this.pickerKey) { this.pickerKey = pickerKey; this.picker.replaceChildren(); for (const [index, object] of objects.entries()) { const option = this.picker.ownerDocument.createElement("option"); option.value = object.nodeId; option.textContent = `${index + 1}. ${labels[index]}`; this.picker.append(option); } }
    for (const option of this.picker.options) option.selected = state.selectedObjects.some(object => object.nodeId === option.value); this.picker.disabled = this.options.busy() || state.presenting || state.notesComposing || !!state.textEditing?.composing;
    this.properties.hidden = !state.selectedObjects.length; this.fields.forEach(field => field.update(state, unavailable)); const chart = source(this.options.editor, state), chartKey = chart ? chart.chunkId + "\u0000" + chart.chart.chartId : "";
    if (chartKey !== this.chartKey) { this.chartKey = chartKey; this.chartHost.replaceChildren(); this.chartForm = chart ? new ChartForm(this.chartHost, chart, (owner, data) => this.applyChart(owner, data), this.options.onError, true) : undefined; }
    if (chart) this.chartForm?.update(chart, unavailable); this.commentDraft.disabled = unavailable; this.addComment.disabled = unavailable || !this.commentDraft.value.trim(); this.updateReviews(state, view, unavailable);
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.unsubs.splice(0).forEach(off => off()); this.dialogs.forEach(dialog => dialog.dispose()); this.dialogs.clear(); this.thumbnails.dispose(); if (this.noteComposing) this.options.editor.setExternalNotesComposing(false); this.rail.remove(); this.notesSection.remove(); this.inspector.remove(); }
}
