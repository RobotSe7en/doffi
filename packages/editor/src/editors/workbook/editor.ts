import { readWorkbookV3SelectionFormat } from "./format-state.js";
import type { WorkbookV3SelectionFormat } from "./format-state.js";
import { containsValidation, workbookRuleVersion, workbookLinkAt, workbookLinkTarget, workbookSeriesUnit, DocumentError, workbookTileId } from "@doffi/core";
import type { ActorPresence, BranchId, WorkbookKernelSession, WorkbookClearOptions, WorkbookPasteOptions, WorkbookLink, WorkbookSheet, WorkbookAutoFilter, WorkbookCellValue, WorkbookCell, WorkbookSheetRange } from "@doffi/core";
import { CanvasWorkbookSurface, DecodedWorkbookViewport } from "@doffi/render";
import type { CanvasWorkbookSurfaceOptions, WorkbookCanvasHit, WorkbookCanvasSelection } from "@doffi/render";
import { encodeWorkbookHTML, parseWorkbookHTML, encodeWorkbookTSVCell, parseWorkbookTSV } from "./clipboard.js";
import { FloatingWorkbookEditor } from "./floating-editor.js";
import { WorkbookV3CellAddress } from "./state.js";
import type { WorkbookV3ActiveCellSnapshot, WorkbookV3ChromeOptions, WorkbookV3EditorState, WorkbookV3FindMatch, WorkbookV3FindOptions, WorkbookV3SelectionSummary } from "./state.js";
import type { WorkbookV3ClipboardSnapshot } from "./clipboard.js";
const MAX_PREFETCH_CELLS = 1024;
const VIEWPORT_READ_ROWS = 256;
const VIEWPORT_READ_COLS = 128;
export interface WorkbookV3CellEdit { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookCell }
/** The UI depends on document commands, never mutable tile/geometry storage.
 * Every batch remains one compensating session transaction. */
export interface WorkbookV3UISession extends WorkbookKernelSession {
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  insertRows(sheetId: string, at: number, count?: number, options?: { formatSource?: "before" | "after" | "none" }): Promise<void>;
  deleteRows(sheetId: string, at: number, count?: number): Promise<void>;
  insertColumns(sheetId: string, at: number, count?: number, options?: { formatSource?: "before" | "after" | "none" }): Promise<void>;
  deleteColumns(sheetId: string, at: number, count?: number): Promise<void>;
  mergeCells(range: WorkbookSheetRange, options?: { coveredContent?: "reject" | "clear"; center?: boolean }): Promise<void>;
  unmergeCells(range: WorkbookSheetRange, options?: { coveredContent?: "reject" | "clear"; center?: boolean }): Promise<void>;
  setFreeze(sheetId: string, rows: number, columns: number): Promise<void>;
  addSheet(name?: string, options?: { beforeSheetId?: string }): Promise<string>;
  deleteSheet(sheetId: string): Promise<void>;
  renameSheet(sheetId: string, name: string): Promise<void>;
  setCells(edits: readonly WorkbookV3CellEdit[], options?: { readonly branchId?: BranchId; readonly agentRunId?: string }): Promise<readonly string[]>;
  findCellEdge(sheetId: string, row: number, column: number, dr: -1 | 0 | 1, dc: -1 | 0 | 1): Promise<{ row: number; column: number }>;
  setAxisSizes(sheetId: string, axis: "row" | "column", indices: readonly number[], pixels: number): Promise<readonly string[]>;
  setAxisSize(sheetId: string, axis: "row" | "column", index: number, pixels: number): Promise<readonly string[]>;
}
export interface WorkbookV3EditorOptions extends CanvasWorkbookSurfaceOptions {
  readonly defaultFillFormat?: "source" | "preserve" | "formatsOnly"; readonly chrome?: WorkbookV3ChromeOptions; readonly mode?: "readonly" | "edit"; readonly disposeSession?: boolean; readonly maxClipboardCells?: number;
  readonly confirmValidation?: (message:string, style:"warning"|"information")=>boolean|Promise<boolean>;
  /** External navigation is performed only by the host. Returning true for an
   * internal link authorizes the editor to reveal the resolved target. */
  readonly onOpenHyperlink?: (link: WorkbookLink, sheetId: string) => boolean | Promise<boolean>;
  readonly onDrawingSelection?: (nodeId: string | undefined) => void;
  readonly onDrawingProperties?: (nodeId: string) => void;
  readonly onRequest?: (request: "find" | "print" | "format-cells" | "hyperlinks") => void;
  readonly onSelectionChange?: (selection: WorkbookCanvasSelection) => void;
}
const ordered = (selection: WorkbookCanvasSelection): WorkbookCanvasSelection => ({ from: { row: Math.min(selection.from.row, selection.to.row), column: Math.min(selection.from.column, selection.to.column) }, to: { row: Math.max(selection.from.row, selection.to.row), column: Math.max(selection.from.column, selection.to.column) } });
const inputTarget = (target: EventTarget | null): boolean => { const element = target as HTMLElement | null; return !!element && typeof element.closest === "function" && !!element.closest("input,textarea,select,button,[contenteditable=true]"); };
const cellInput = (value: string): WorkbookCell => value.startsWith("=") ? { value: null, formula: value } : value === "" ? { value: null } : /^(?:[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)$/i.test(value) && Number.isFinite(Number(value)) ? { value: Number(value) } : /^(TRUE|FALSE)$/i.test(value) ? { value: value.toUpperCase() === "TRUE" } : { value };
export class WorkbookEditorController {
  defaultFillFormat: "source" | "preserve" | "formatsOnly";
  readonly element: HTMLDivElement; readonly surface: CanvasWorkbookSurface; readonly ready: Promise<void>;
  private readonly session: WorkbookV3UISession; private readonly view: HTMLDivElement; private readonly sheetTabs: HTMLSelectElement | undefined; private readonly review: HTMLDivElement | undefined;
  private readonly cleanup: (() => void)[] = []; private readonly peers = new Map<string, ActorPresence>();
  private selectedDrawingId: string | undefined;
  private mode: "readonly" | "edit"; private floating: FloatingWorkbookEditor | undefined; private editGeneration = 0; private disposed = false;
  private format: WorkbookV3SelectionFormat = { properties: {}, mixed: [] };
  private clipboardError: unknown;
  private clipboard = ""; private clipboardToken = 0; private selectionRead: Promise<string> = Promise.resolve(""); private cutRange: WorkbookSheetRange | undefined;
  private lastReview: { mode: string; branches: readonly BranchId[]; hunkId: string; sheetId: string } | undefined; private sheetTabsSnapshot: readonly { sheetId: string; name: string }[] = [];
  private readonly listeners = new Set<(state: WorkbookV3EditorState) => void>();
  private summary: WorkbookV3SelectionSummary = { totalCells: 1, truncated: false, count: 0, numericCount: 0, sum: 0 };
  private selectedFrames: readonly DecodedWorkbookViewport[] = [];
  private copiedHTML = "";
  private copiedObject: { nodeId: string; sheetId: string; cut: boolean; text: string } | undefined;
  private copied: WorkbookV3ClipboardSnapshot | undefined; private cutText: string | undefined;
  private presenceTimer: number | undefined;
  private gesture: { hit: WorkbookCanvasHit; startX: number; startY: number; selection: WorkbookCanvasSelection; pointerId: number; size?: number; deferred?: boolean } | undefined;
  private queue: Promise<void> = Promise.resolve();
  private readonly inputCommits = new Set<Promise<void>>();
  private trackInputCommit(work: () => Promise<void>): Promise<void> {
    const task = Promise.resolve().then(work); this.inputCommits.add(task);
    void task.then(() => this.inputCommits.delete(task), () => this.inputCommits.delete(task)); return task;
  }
  constructor(readonly container: HTMLElement, session: WorkbookKernelSession, readonly options: WorkbookV3EditorOptions = {}) {
    this.defaultFillFormat=options.defaultFillFormat??"source"; this.session = session as WorkbookV3UISession; this.mode = options.mode ?? "edit"; const doc = container.ownerDocument;
    this.element = doc.createElement("div"); this.element.dataset.workbookV3Editor = ""; this.element.style.cssText = "position:relative;display:flex;flex-direction:column;width:100%;height:100%;min-height:150px";
    this.view = doc.createElement("div"); this.view.style.cssText = "position:relative;flex:1;min-height:100px;overflow:hidden";
    this.element.append(this.view); container.append(this.element);
    if (options.chrome?.footer !== false) {
      const footer = doc.createElement("div"); footer.style.cssText = "display:flex;height:28px;align-items:center;gap:8px;background:#f2f4f6;font:12px sans-serif";
      this.sheetTabs = doc.createElement("select"); this.sheetTabs.setAttribute("aria-label", "切换工作表"); footer.append(this.sheetTabs); this.element.append(footer); this.refreshSheetTabs();
    }
    if (options.chrome?.review !== false) {
      this.review = doc.createElement("div"); this.review.dataset.workbookReview = ""; this.review.style.cssText = "position:absolute;right:18px;top:4px;z-index:3;display:flex;gap:4px;font:12px sans-serif";
    }
    this.surface = new CanvasWorkbookSurface(this.view, session, { ...options, drawingInteraction: {
      editable: () => !this.disposed && this.mode === "edit" && !this.floating?.isComposing,
      select: nodeId => {
        if (this.floating?.isComposing) return;
        this.surface.element.focus({ preventScroll: true });
        this.selectDrawing(nodeId);
      },
      open: nodeId => options.onDrawingProperties?.(nodeId),
      follow: nodeId => {
        if (workbookLinkAt(session.getStyles().workbook, this.surface.sheetId, { nodeId }))
          run(() => this.followHyperlink(nodeId));
      },
      edit: input => {
        const sheetId = this.surface.sheetId;
        const previous = session.getStyles().workbook.sheets.find(s => s.sheetId === sheetId)
          ?.drawingChanges?.find(c => c.nodeId === input.nodeId)?.version ?? null;
        run(() => this.change(() => session.editDrawing(sheetId, { ...input, previous })));
      },
    } });
    if (this.review) this.surface.element.append(this.review);
    if (this.sheetTabs) this.sheetTabs.value = options.sheetId ?? session.getStyles().workbook.sheets[0]!.sheetId;
    this.surface.element.setAttribute("aria-readonly", String(this.mode === "readonly"));
    const listen = <K extends keyof HTMLElementEventMap>(element: HTMLElement, type: K, listener: (event: HTMLElementEventMap[K]) => void): void => { element.addEventListener(type, listener); this.cleanup.push(() => element.removeEventListener(type, listener)); };
    const run = (action: () => Promise<unknown>): void => { this.queue = this.queue.catch(() => {}).then(async () => { if (!this.disposed) await action(); }); void this.queue.catch(error => options.onError?.(error)); };
    if (this.sheetTabs) listen(this.sheetTabs, "change", () => run(() => this.setSheet(this.sheetTabs!.value)));
    listen(this.surface.element, "keydown", event => { if (inputTarget(event.target) || this.disposed) return; this.key(event, run); });
    listen(this.surface.element, "dblclick", event => { const hit = this.hit(event); if (hit?.region === "cell" && this.mode === "edit") run(() => this.beginEdit(hit.row, hit.column)); });
    listen(this.surface.element, "pointerdown", event => {
      if (event.button !== 0 || event.target !== this.surface.interactionCanvas) return;
      const hit = this.hit(event); if (!hit) return; event.preventDefault(); this.surface.element.focus();
      if (hit.region === "filterButton") { this.openFilter(hit); return; }
      this.cancelEdit(); const selection = this.surface.currentSelection;
      this.gesture = { hit, startX: event.clientX, startY: event.clientY, selection, pointerId: event.pointerId };
      if (hit.resize) { const index = hit.resize === "row" ? hit.row : hit.column; this.gesture.size = this.surface.axisSize(hit.resize, index) ?? (hit.resize === "row" ? this.surface.axisMetrics.defaultRowHeight : this.surface.axisMetrics.defaultColumnWidth); }
      else if (hit.region !== "fillHandle") this.select(hit.region === "corner" ? { from: { row: 0, column: 0 }, to: { row: this.surface.axisMetrics.rowCount - 1, column: this.surface.axisMetrics.columnCount - 1 } } : hit.region === "rowHeader" ? { from: { row: hit.row, column: 0 }, to: { row: hit.row, column: this.surface.axisMetrics.columnCount - 1 } } : hit.region === "colHeader" ? { from: { row: 0, column: hit.column }, to: { row: this.surface.axisMetrics.rowCount - 1, column: hit.column } } : { from: event.shiftKey ? selection.from : { row: hit.row, column: hit.column }, to: { row: hit.row, column: hit.column } });
      this.surface.interactionCanvas.setPointerCapture?.(event.pointerId);
    });
    listen(this.surface.interactionCanvas, "pointermove", event => {
      const gesture = this.gesture; if (!gesture || gesture.pointerId !== event.pointerId || gesture.hit.resize) return;
      const hit = this.hit(event); if (hit?.region === "cell" || hit?.region === "fillHandle") { gesture.deferred = true;
        if (gesture.hit.region === "fillHandle") { const seed = ordered(gesture.selection), vertical = hit.row < seed.from.row || hit.row > seed.to.row, horizontal = hit.column < seed.from.column || hit.column > seed.to.column; const dr = hit.row < seed.from.row ? seed.from.row - hit.row : Math.max(0, hit.row - seed.to.row), dc = hit.column < seed.from.column ? seed.from.column - hit.column : Math.max(0, hit.column - seed.to.column); const axis = vertical && (!horizontal || dr >= dc) ? "row" : "column"; this.select({ from: { row: axis === "row" ? Math.min(seed.from.row, hit.row) : seed.from.row, column: axis === "column" ? Math.min(seed.from.column, hit.column) : seed.from.column }, to: { row: axis === "row" ? Math.max(seed.to.row, hit.row) : seed.to.row, column: axis === "column" ? Math.max(seed.to.column, hit.column) : seed.to.column } }, { deferPrefetch: true }); }
        else this.select({ from: this.surface.currentSelection.from, to: { row: hit.row, column: hit.column } }, { deferPrefetch: true }); }
      const box = this.surface.element.getBoundingClientRect(); if (event.clientY < box.top + 30) this.surface.scroller.scrollBy(0, -20); else if (event.clientY > box.bottom - 30) this.surface.scroller.scrollBy(0, 20);
    });
    listen(this.surface.interactionCanvas, "pointerup", event => {
      const gesture = this.gesture; this.gesture = undefined; if (!gesture || gesture.pointerId !== event.pointerId) return;
      if (gesture.deferred) this.prepareClipboard();
      if (this.mode !== "edit") return;
      if (gesture.hit.resize && gesture.size !== undefined) { const size = Math.max(0, gesture.size + (gesture.hit.resize === "row" ? event.clientY - gesture.startY : (event.clientX - gesture.startX) * (this.surface.rightToLeft ? -1 : 1)) / this.surface.screenScale); run(() => this.session.setAxisSize(this.surface.sheetId, gesture.hit.resize!, gesture.hit.resize === "row" ? gesture.hit.row : gesture.hit.column, size)); }
      else if (gesture.hit.region === "fillHandle") run(() => this.fill(gesture.selection, this.surface.currentSelection, {format:this.defaultFillFormat}));
    });
    listen(this.surface.interactionCanvas, "pointercancel", () => { this.gesture = undefined; });
    listen(this.surface.element, "copy", event => { if (this.floating || inputTarget(event.target)) return; event.preventDefault(); if (this.selectedDrawingId) { event.clipboardData?.setData("text/plain", this.captureDrawing(false)); return; } if (this.clipboardError) { this.options.onError?.(this.clipboardError); return; } event.clipboardData?.setData("text/plain", this.clipboard); this.captureClipboard(this.clipboard, false); if (this.copiedHTML) event.clipboardData?.setData("text/html", this.copiedHTML); });
    listen(this.surface.element, "cut", event => { if (this.floating || inputTarget(event.target) || this.mode !== "edit") return; event.preventDefault(); if (this.selectedDrawingId) { event.clipboardData?.setData("text/plain", this.captureDrawing(true)); return; } if (this.clipboardError) { this.options.onError?.(this.clipboardError); return; } event.clipboardData?.setData("text/plain", this.clipboard); this.captureClipboard(this.clipboard, true); if (this.copiedHTML) event.clipboardData?.setData("text/html", this.copiedHTML); });
    listen(this.surface.element, "paste", event => { if (this.floating || inputTarget(event.target) || this.mode !== "edit") return; const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); const html = event.clipboardData?.getData("text/html"); run(() => this.paste(text, {}, html)); });
    const frame = (): void => { this.floating?.reposition(); }; this.surface.element.addEventListener("workbook-v3-frame", frame); this.cleanup.push(() => this.surface.element.removeEventListener("workbook-v3-frame", frame));
    this.cleanup.push(session.onPresence(presence => { this.peers.set(presence.actorId, presence); this.surface.setPresence([...this.peers.values()]); }), session.onChange(() => { this.refreshSheetTabs(); this.showValidationPrompt(); this.renderReview(); this.prepareClipboard(); this.emit(); }));
    this.ready = this.surface.ready.then(() => { this.showValidationPrompt(); this.renderReview(); this.prepareClipboard(); this.emit(); });
  }
  getState(): WorkbookV3EditorState {
    const selection = this.selection, range = ordered(selection), first = WorkbookV3CellAddress(range.from.row, range.from.column), last = WorkbookV3CellAddress(range.to.row, range.to.column);
    return { mode: this.mode, canUndo: this.session.canUndo === true, canRedo: this.session.canRedo === true, activeSheetId: this.surface.sheetId, sheets: this.session.getStyles().workbook.sheets.map(sheet => ({ ...sheet })), selection: { from: { ...selection.from }, to: { ...selection.to } }, address: first === last ? first : first + ":" + last, summary: { ...this.summary }, format: this.format, editing: !!this.floating, composing: this.floating?.isComposing ?? false, ...(this.floating ? { formulaInput: this.floating.element.value } : {}) };
  }
  subscribe(listener: (state: WorkbookV3EditorState) => void): () => void { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; }
  private emit(): void { if (!this.disposed && this.listeners.size) { const state = this.getState(); for (const listener of this.listeners) listener(state); } }
  private refreshSheetTabs(): void {
    const sheets = this.session.getStyles().workbook.sheets.filter(sheet => (sheet.metadata as unknown as { visibility?: string })?.visibility !== "hidden" && (sheet.metadata as unknown as { visibility?: string })?.visibility !== "veryHidden");
    if (this.surface && !sheets.some(sheet => sheet.sheetId === this.surface.sheetId) && sheets[0]) { const id = sheets[0].sheetId; this.queue = this.queue.catch(() => {}).then(() => this.setSheet(id)); }
    if (!this.sheetTabs) return;
    if (sheets.length === this.sheetTabsSnapshot.length && sheets.every((sheet, index) => sheet.sheetId === this.sheetTabsSnapshot[index]!.sheetId && sheet.name === this.sheetTabsSnapshot[index]!.name)) return;
    this.sheetTabsSnapshot = sheets.map(sheet => ({ sheetId: sheet.sheetId, name: sheet.name }));
    const active = this.sheetTabs.value; this.sheetTabs.replaceChildren();
    for (const sheet of sheets) { const option = this.sheetTabs.ownerDocument.createElement("option"); option.value = sheet.sheetId; option.textContent = sheet.name; this.sheetTabs.append(option); }
    if (sheets.some(sheet => sheet.sheetId === active)) this.sheetTabs.value = active;
  }
  async readActiveCell(): Promise<WorkbookV3ActiveCellSnapshot> {
    const sheetId = this.surface.sheetId, { row, column } = this.selection.to, cell = await this.session.getCell(sheetId, row, column);
    return { ...cell, sheetId, row, column, address: WorkbookV3CellAddress(row, column) };
  }
  private validationPrompt: HTMLElement|undefined;
  private showValidationPrompt():void {
    const sheet=this.session.getStyles().workbook.sheets.find(s=>s.sheetId===this.surface.sheetId);
    const {row,column}=this.selection.to;
    const rule=sheet && containsValidation(sheet,row,column);
    const enabled=rule?.showInputMessage && !(sheet?.metadata as {disableValidationPrompts?:boolean}|undefined)?.disableValidationPrompts;
    const message=enabled?[rule.promptTitle,rule.prompt].filter(Boolean).join(" · "):"";
    if (!message || this.mode!=="edit") {
      this.validationPrompt?.remove();
      this.validationPrompt=undefined;
      return;
    }
    if (!this.validationPrompt) {
      const node=this.element.ownerDocument.createElement("div");
      node.setAttribute("role","status");
      node.setAttribute("aria-label","数据验证提示");
      node.style.cssText="position:absolute;bottom:20px;right:20px;z-index:4;max-width:260px;padding:8px 12px;background:#fff5c6;color:#483e13;border:1px solid #b4a46a;pointer-events:none;white-space:pre-wrap;overflow-wrap:anywhere";
      this.view.append(node);this.validationPrompt=node;
    }
    if(this.validationPrompt.textContent!==message)this.validationPrompt.textContent=message;
  }
  private async writeInput(sheetId:string,row:number,column:number,value:WorkbookCell):Promise<void>{
    const active=()=>this.session.getStyles().workbook.sheets.find(s=>s.sheetId===sheetId);
    const sheet=active(), rule=sheet && containsValidation(sheet,row,column);
    if(sheet && rule?.showErrorMessage && rule.kind!=="none"){
      const result=await this.session.validateCellInput(sheetId,row,column,value);
      if(!result || result.state==="unavailable")
        throw new DocumentError("UnsupportedFeature","无法计算数据验证条件，已保留原值。"+(result?.issue?.reason??""));
      if(result.state==="invalid"){
        const message=[rule.errorTitle,rule.error||"输入值不符合数据验证条件。"].filter(Boolean).join("\n");
        if(rule.errorStyle==="stop") throw new DocumentError("InvalidOperation",message);
        const confirm=this.options.confirmValidation??((text:string)=>this.element.ownerDocument.defaultView!.confirm(text));
        const prompt=(rule.errorStyle==="warning"?"警告":"信息")+"\n"+message+"\n仍要输入此值吗？";
        if(!await confirm(prompt,rule.errorStyle))throw new DocumentError("OperationCancelled","已保留原值。");
      }
      const latest=active();
      if(!latest || this.disposed || this.mode!=="edit" || this.surface.sheetId!==sheetId ||
        containsValidation(latest,row,column)?.ruleId!==rule.ruleId || workbookRuleVersion(sheet,rule.ruleId)!==workbookRuleVersion(latest,rule.ruleId))
        throw new DocumentError("RevisionConflict","验证规则或目标已经改变，请重新输入。");
      await this.session.setCell(sheetId,row,column,value,{validated:result.validated});
      return;
    }
    await this.session.setCell(sheetId,row,column,value);
  }
  async commitFormulaInput(rawText: string): Promise<void> {
    if (this.mode !== "edit" || this.floating?.isComposing) return;
    const sheetId = this.surface.sheetId, { row, column } = this.floating?.options.origin ?? this.selection.to, previous = await this.session.getCell(sheetId, row, column);
    await this.writeInput(sheetId, row, column, { ...cellInput(rawText), ...(previous.styleId === undefined ? {} : { styleId: previous.styleId }) });
    this.cancelEdit(); this.surface.invalidate(); await this.surface.settled(); this.prepareClipboard(); this.emit();
  }
  async applyStyleToSelection(styleId: number): Promise<void> {
    if (this.mode !== "edit") return;
    const styles = this.session.getStyles().workbook.styles;
    if (!Number.isSafeInteger(styleId) || styleId < 0 || styleId >= styles.length || styles[styleId] === undefined) throw new DocumentError("InvalidOperation", "Unknown workbook style.");
    const range = this.bounded();
    if (this.selectionCellCount(range) > MAX_PREFETCH_CELLS) throw new DocumentError("ResourceLimitExceeded", "Style application is limited to 1024 cells.");
    const sheetId = this.surface.sheetId, cells = await this.readCells(sheetId, range);
    await this.session.setCells(cells.map(item => ({ sheetId, row: item.row, column: item.column, cell: { ...item.cell, styleId } })));
    this.surface.invalidate(); await this.surface.settled();
  }
  private searchAreas(scope: WorkbookV3FindOptions["scope"]): WorkbookSheetRange[] {
    return this.session.getStyles().workbook.sheets.flatMap(sheet =>
      (scope === "workbook" || sheet.sheetId === this.surface.sheetId) && sheet.rowCount && sheet.columnCount ?
        [{ sheetId: sheet.sheetId, from: { row: 0, column: 0 }, to: { row: sheet.rowCount - 1, column: sheet.columnCount - 1 } }] : []);
  }
  private searchQuery(text: string, options: WorkbookV3FindOptions) {
    return { text, in: options.in ?? "values", matchCase: !!options.caseSensitive, wholeCell: !!options.wholeCell };
  }
  async *findPages(query: string, options: WorkbookV3FindOptions = {}): AsyncGenerator<readonly WorkbookV3FindMatch[]> {
    const max = options.maxMatches ?? Number.MAX_SAFE_INTEGER;
    if (!Number.isSafeInteger(max) || max < 1) throw new DocumentError("InvalidOperation", "Invalid find match limit.");
    const aborted = (): void => { if (options.signal?.aborted) throw new DOMException("Find cancelled.", "AbortError"); };
    aborted();
    if (!query) return;
    let remaining = max;
    for (const area of this.searchAreas(options.scope)) {
      let start: number | undefined = 0;
      while (start !== undefined && remaining > 0) {
        aborted();
        const page: Awaited<ReturnType<WorkbookKernelSession["findCells"]>> = await this.session.findCells(area, this.searchQuery(query, options),
          { start, limit: 256, includeValues: true }, options.signal).catch(error => { aborted(); throw error; });
        aborted();
        const matches = (page.values ?? []).map((value, i) => {
          const row = page.coordinates[2 * i]!, column = page.coordinates[2 * i + 1]!;
          return { sheetId: area.sheetId, row, column, address: WorkbookV3CellAddress(row, column), value, text: String(value ?? "") };
        }).sort((a, b) => a.row - b.row || a.column - b.column);
        if (matches.length) {
          const batch = matches.slice(0, remaining);
          remaining -= batch.length;
          yield batch;
        }
        start = page.next;
      }
    }
  }
  async findInActiveSheet(query: string, options: WorkbookV3FindOptions = {}): Promise<readonly WorkbookV3FindMatch[]> {
    const maxMatches = options.maxMatches ?? 2000;
    if (maxMatches > 100000) throw new DocumentError("InvalidOperation", "Invalid find match limit.");
    const result: WorkbookV3FindMatch[] = [];
    for await (const page of this.findPages(query, { ...options, scope: "sheet", maxMatches })) result.push(...page);
    return result;
  }
  async replaceMatches(query: string, replacement: string, options: WorkbookV3FindOptions = {}, single?: WorkbookV3FindMatch): Promise<number> {
    const point = single && { row: single.row, column: single.column };
    const areas = single && point ? [{ sheetId: single.sheetId, from: point, to: point }] : this.searchAreas(options.scope);
    let count = 0;
    await this.change(async () => { count = await this.session.replaceAll(areas, this.searchQuery(query, options), replacement, options.signal); });
    return count;
  }
  private async change(action: () => Promise<unknown>): Promise<void> { if (this.mode !== "edit") return; await action(); this.refreshSheetTabs(); this.surface.invalidate(); await this.surface.settled(); this.prepareClipboard(); this.emit(); }
  async undo(): Promise<void> { await this.change(() => this.session.undo()); }
  async redo(): Promise<void> { await this.change(() => this.session.redo()); }
  async insertRows(at: number = ordered(this.selection).from.row, count: number = ordered(this.selection).to.row - ordered(this.selection).from.row + 1, options: { formatSource?: "before" | "after" | "none" } = {}): Promise<void> { await this.change(() => this.session.insertRows(this.surface.sheetId, at, count, options)); }
  async deleteRows(at: number = ordered(this.selection).from.row, count: number = ordered(this.selection).to.row - ordered(this.selection).from.row + 1): Promise<void> { await this.change(() => this.session.deleteRows(this.surface.sheetId, at, count)); }
  async insertColumns(at: number = ordered(this.selection).from.column, count: number = ordered(this.selection).to.column - ordered(this.selection).from.column + 1, options: { formatSource?: "before" | "after" | "none" } = {}): Promise<void> { await this.change(() => this.session.insertColumns(this.surface.sheetId, at, count, options)); }
  async deleteColumns(at: number = ordered(this.selection).from.column, count: number = ordered(this.selection).to.column - ordered(this.selection).from.column + 1): Promise<void> { await this.change(() => this.session.deleteColumns(this.surface.sheetId, at, count)); }
  async mergeSelection(options: { coveredContent?: "reject" | "clear"; center?: boolean } = {}): Promise<void> { const range = this.bounded(); await this.change(() => this.session.mergeCells({ sheetId: this.surface.sheetId, ...range }, options)); }
  async unmergeSelection(): Promise<void> { const range = this.bounded(); await this.change(() => this.session.unmergeCells({ sheetId: this.surface.sheetId, ...range })); }
  selectionRanges(): readonly WorkbookSheetRange[] { return [{ sheetId: this.surface.sheetId, ...ordered(this.selection) }]; }
  async formatSelection(properties: Readonly<Record<string, string>>, options?: import("@doffi/core").WorkbookV3FormatOptions): Promise<void> { this.surface.setFormatPreview(undefined); await this.change(() => this.session.formatRanges(this.selectionRanges(), properties, options)); }
  async adjustDecimals(delta: 1 | -1): Promise<void> { await this.change(() => this.session.adjustDecimals(this.selectionRanges(), delta)); }
  async applyNamedCellStyle(styleId: string): Promise<void> { await this.change(() => this.session.applyNamedCellStyle(this.selectionRanges(), styleId)); }
  async clearSelection(mode: "all" | "contents" | "formats" | WorkbookClearOptions): Promise<void> { await this.change(() => this.session.clearRanges(this.selectionRanges(), mode)); }
  async setSelectedAxisHidden(axis: "row" | "column", hidden: boolean): Promise<void> { const range = ordered(this.selection), from = range.from[axis], to = range.to[axis]; if (to - from >= 250000) throw new DocumentError("ResourceLimitExceeded", "行列隐藏超过单步 250000 项预算。"); await this.change(() => this.session.setAxisHidden(this.surface.sheetId, axis, Array.from({ length: to - from + 1 }, (_, index) => from + index), hidden)); }
  previewFormat(properties: Readonly<Record<string, string>> | undefined): void { if (!this.disposed) this.surface.setFormatPreview(properties); }
  async sortSelection(descending = false, column: number = this.selection.to.column): Promise<void> {
    const range = this.bounded();
    if (range.to.row <= range.from.row || !Number.isSafeInteger(column) || column < range.from.column || column > range.to.column) throw new DocumentError("InvalidOperation", "Sorting needs at least two rows and a column inside the selection.");
    await this.change(() => this.session.sortRange({ sheetId: this.surface.sheetId, ...range }, column, descending));
  }
  async filterByActiveColumn(value?: WorkbookCellValue): Promise<void> { if (this.mode !== "edit") return; const sheetId = this.surface.sheetId, column = this.selection.to.column, input = value === undefined ? (await this.readActiveCell()).value : typeof value === "string" ? cellInput(value).value : value; await this.change(() => this.session.filterRows(sheetId, column, { operator: "eq", value: input })); }
  async clearActiveFilter(): Promise<void> { await this.change(() => this.session.clearFilter(this.surface.sheetId)); }
  async setFreezeAtActiveCell(): Promise<void> { const at = this.selection.to; await this.change(() => this.session.setFreeze(this.surface.sheetId, at.row, at.column)); }
  async clearFreeze(): Promise<void> { await this.change(() => this.session.setFreeze(this.surface.sheetId, 0, 0)); }
  async setSelectedAxisSize(axis: "row" | "column", px: number): Promise<void> {
    if ((axis !== "row" && axis !== "column") || !Number.isFinite(px) || px < 0 || px > (axis === "row" ? 409 / 0.75 : 1785)) throw new DocumentError("InvalidOperation", "Axis size is outside its native limits.");
    const range = this.bounded(), from = axis === "row" ? range.from.row : range.from.column, to = axis === "row" ? range.to.row : range.to.column;
    if (to - from + 1 > 1024) throw new DocumentError("ResourceLimitExceeded", "Axis size application is limited to 1024 indices.");
    const indices = Array.from({ length: to - from + 1 }, (_, i) => from + i);
    await this.change(() => this.session.setAxisSizes(this.surface.sheetId, axis, indices, px));
  }
  async addSheet(name?: string): Promise<string | undefined> { if (this.mode !== "edit") return undefined; const id = await this.session.addSheet(name); this.refreshSheetTabs(); await this.setSheet(id); return id; }
  async deleteSheet(sheetId: string = this.surface.sheetId): Promise<void> {
    if (this.mode !== "edit") return;
    const previous = this.surface.sheetId, fallback = this.session.getStyles().workbook.sheets.find(sheet => sheet.sheetId !== sheetId);
    // Move the view before the catalog drops its active sheet; Worker response latency
    // must not let a scheduled canvas frame query a deleted identity.
    if (previous === sheetId && fallback) await this.setSheet(fallback.sheetId);
    try { await this.session.deleteSheet(sheetId); }
    catch (error) { if (this.surface.sheetId !== previous && this.session.getStyles().workbook.sheets.some(sheet => sheet.sheetId === previous)) await this.setSheet(previous); throw error; }
    this.refreshSheetTabs(); this.renderReview(); this.prepareClipboard(); this.emit();
  }
  async renameSheet(name: string, sheetId: string = this.surface.sheetId): Promise<void> { await this.change(() => this.session.renameSheet(sheetId, name)); }
  get currentMode(): "readonly" | "edit" { return this.mode; }
  get floatingEditor(): FloatingWorkbookEditor | undefined { return this.floating; }
  get selectedDrawing(): string | undefined { return this.selectedDrawingId; }
  selectDrawing(nodeId: string | undefined): void {
    if (this.selectedDrawingId === nodeId) return;
    this.selectedDrawingId = nodeId;
    this.surface.selectDrawing(nodeId);
    this.options.onDrawingSelection?.(nodeId);
  }
  get selection(): WorkbookCanvasSelection { return this.surface.currentSelection; }
  setMode(mode: "readonly" | "edit"): void { if (mode !== "readonly" && mode !== "edit") throw new Error("Invalid editor mode."); if (mode === "readonly") this.cancelEdit(); this.mode = mode; this.surface.selectDrawing(this.selectedDrawingId); this.showValidationPrompt(); this.surface.element.setAttribute("aria-readonly", String(mode === "readonly")); this.renderReview(); this.emit(); }
  private hit(event: MouseEvent): WorkbookCanvasHit | undefined { const box = this.surface.element.getBoundingClientRect(); return this.surface.hitTest((event.clientX - box.left) / this.surface.screenScale, (event.clientY - box.top) / this.surface.screenScale); }
  select(selection: WorkbookCanvasSelection, options: { readonly deferPrefetch?: boolean } = {}): void {
    const metrics = this.surface.axisMetrics;
    if (!metrics || ![selection.from, selection.to].every(at => Number.isSafeInteger(at.row) && at.row >= 0 && at.row < metrics.rowCount && Number.isSafeInteger(at.column) && at.column >= 0 && at.column < metrics.columnCount)) throw new DocumentError("InvalidOperation", "Selection lies outside the worksheet.");
    this.selectDrawing(undefined); this.surface.setSelection(selection); this.showValidationPrompt(); this.options.onSelectionChange?.(selection);
    if (!options.deferPrefetch) this.prepareClipboard();
    this.renderReview(); this.emit();
    if (this.presenceTimer === undefined && !this.disposed) {
      this.presenceTimer = this.element.ownerDocument.defaultView!.setTimeout(() => {
        this.presenceTimer = undefined; if (this.disposed) return;
        const at = this.selection.to;
        this.session.sendPresence({ chunkId: workbookTileId(this.surface.sheetId, at.row >>> 8, at.column >>> 5), anchor: { kind: "cell-coord", sheetId: this.surface.sheetId, row: at.row, col: at.column }, status: "idle" });
      }, 40);
    }
  }
  async setSheet(sheetId: string): Promise<void> { this.selectDrawing(undefined); this.cancelEdit(); await this.surface.setSheet(sheetId); this.showValidationPrompt(); if (this.sheetTabs) this.sheetTabs.value = sheetId; this.renderReview(); this.prepareClipboard(); this.emit(); }
  async beginEdit(row: number = this.selection.to.row, column: number = this.selection.to.column, initial?: string): Promise<void> {
    if (this.disposed || this.mode !== "edit") return; this.selectDrawing(undefined); this.cancelEdit(); const generation = ++this.editGeneration, sheetId = this.surface.sheetId, cell = await this.session.getCell(sheetId, row, column);
    await this.surface.scrollToCell(row, column); if (this.disposed || generation !== this.editGeneration) return;
    this.floating = new FloatingWorkbookEditor(this.surface.element, { origin: { row, column }, value: initial ?? cell.formula ?? String(cell.value ?? ""), rect: () => this.surface.editingRect(row, column), onCommit: (value, movement, reverse) => {
      const selected = this.selection;
      return this.trackInputCommit(async () => { const next = cellInput(value); await this.writeInput(sheetId, row, column, { ...next, ...(cell.styleId === undefined ? {} : { styleId: cell.styleId }) });
      if (this.disposed) return;
      if (generation === this.editGeneration) this.cancelEdit(); this.surface.invalidate(); await this.surface.settled();
      if (!this.disposed && selected === this.selection && sheetId === this.surface.sheetId) { if (movement !== "none") await this.navigate(movement === "enter" ? reverse ? -1 : 1 : 0, movement === "tab" ? reverse ? -1 : 1 : 0, false); this.surface.element.focus(); }
      });
    }, onChange: () => this.emit(), onCancel: () => { this.cancelEdit(); this.surface.element.focus(); }, onFormulaReferences: ranges => this.surface.setFormulaReferences(ranges), ...(this.options.onError ? { onError: this.options.onError } : {}) }); this.emit();
  }
  cancelEdit(): void { this.editGeneration++; this.floating?.dispose(); this.floating = undefined; this.emit(); }
  private key(event: KeyboardEvent, run: (action: () => Promise<unknown>) => void): void {
    if (inputTarget(event.target) || this.floating?.isComposing || event.isComposing) return;
    const command = event.ctrlKey || event.metaKey, key = event.key.toLowerCase();
    if (command && !event.altKey && !event.shiftKey && (key === "f" || key === "p")) { event.preventDefault(); this.options.onRequest?.(key === "f" ? "find" : "print"); return; }
    if (command && !event.altKey && key === "k" && this.options.onRequest) { event.preventDefault(); this.options.onRequest("hyperlinks"); return; }
    const nodeId = this.selectedDrawingId;
    if (nodeId && (event.key === "Escape" || event.key === "Enter" || command && key === "1")) {
      event.preventDefault();
      if (event.key === "Escape") this.selectDrawing(undefined);
      else if (this.mode === "edit") this.options.onDrawingProperties?.(nodeId);
      else run(() => this.followHyperlink(nodeId));
      return;
    }
    if (command && !event.altKey && key === "1" && this.mode === "edit") { event.preventDefault(); this.options.onRequest?.("format-cells"); return; }
    if (command && ["c", "x", "v"].includes(key)) return;
    if (command && ["z", "y"].includes(key)) { if (this.mode === "edit") { event.preventDefault(); run(() => key === "y" || event.shiftKey ? this.session.redo() : this.session.undo()); } return; }
    if (command && key === "a") { event.preventDefault(); this.select({ from: { row: 0, column: 0 }, to: { row: this.surface.axisMetrics.rowCount - 1, column: this.surface.axisMetrics.columnCount - 1 } }); return; }
    const stepX=this.surface.rightToLeft ? -1:1;
    const direction = ({ ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -stepX], ArrowRight: [0, stepX] } as Record<string, readonly number[]>)[event.key];
    if (direction && nodeId) {
      event.preventDefault();
      const step = event.shiftKey ? 7.5 : .75, sheetId = this.surface.sheetId;
      run(() => this.change(() => this.session.editDrawing(sheetId, { nodeId,
        motion: { dxPt: direction[1]! * step, dyPt: direction[0]! * step } })));
      return;
    }
    if (direction) { event.preventDefault(); run(() => this.navigate(direction[0]!, direction[1]!, event.shiftKey, command)); return; }
    if (event.key === "PageUp" || event.key === "PageDown") { event.preventDefault(); const count = Math.max(1, Math.floor(this.surface.viewportSize.height / this.surface.axisMetrics.defaultRowHeight)); run(() => this.navigate((event.key === "PageUp" ? -1 : 1) * count, 0, event.shiftKey)); return; }
    if (event.key === "Home" || event.key === "End") { event.preventDefault(); const at = this.selection.to; const row = command ? event.key === "End" ? this.surface.axisMetrics.rowCount - 1 : 0 : at.row, column = event.key === "End" ? this.surface.axisMetrics.columnCount - 1 : 0; run(async () => { this.select({ from: event.shiftKey ? this.selection.from : { row, column }, to: { row, column } }); await this.surface.scrollToCell(row, column); }); return; }
    if (this.mode !== "edit") return;
    if (["Delete", "Backspace"].includes(event.key)) { event.preventDefault(); run(() => this.clear()); }
    else if (["F2", "Enter"].includes(event.key)) { event.preventDefault(); run(() => this.beginEdit()); }
    else if (event.key === "Tab") { event.preventDefault(); run(() => this.navigate(0, event.shiftKey ? -1 : 1, false)); }
    else if (event.keyCode === 229 || event.key === "Process") { run(() => this.beginEdit(this.selection.to.row, this.selection.to.column, "")); }
    else if (!command && !event.altKey && event.key.length === 1) { event.preventDefault(); run(() => this.beginEdit(this.selection.to.row, this.selection.to.column, event.key)); }
  }
  private async navigate(dr: number, dc: number, extend: boolean, edge = false): Promise<void> {
    const metrics = this.surface.axisMetrics, current = this.selection.to; let row = Math.max(0, Math.min(metrics.rowCount - 1, current.row + dr)), column = Math.max(0, Math.min(metrics.columnCount - 1, current.column + dc));
    if (edge) { const target = await this.session.findCellEdge(this.surface.sheetId, current.row, current.column, dr as -1 | 0 | 1, dc as -1 | 0 | 1); row = target.row; column = target.column; }
    this.select({ from: extend ? this.selection.from : { row, column }, to: { row, column } }); await this.surface.scrollToCell(row, column);
  }
  private bounded(selection = this.selection): WorkbookCanvasSelection {
    const range = ordered(selection), count = (range.to.row - range.from.row + 1) * (range.to.column - range.from.column + 1);
    if (count > (this.options.maxClipboardCells ?? 100000)) throw new Error("The selection exceeds the explicit clipboard/edit cell budget."); return range;
  }
  private prepareClipboard(): void {
    const token = ++this.clipboardToken; this.clipboardError = undefined;
    const range = ordered(this.selection), sheetId = this.surface.sheetId, count = this.selectionCellCount(range);
    this.summary = count > MAX_PREFETCH_CELLS ? { truncated: true, totalCells: count } : { truncated: false, totalCells: count };
    this.clipboard = ""; this.selectedFrames = []; this.format = { properties: {}, mixed: [], ...(count > MAX_PREFETCH_CELLS ? { truncated: true } : {}) };
    if (count > (this.options.maxClipboardCells ?? 100000)) { this.clipboardError = new Error("The selection exceeds the explicit clipboard/edit cell budget."); this.selectionRead = Promise.resolve(""); this.emit(); return; }
    if (count > MAX_PREFETCH_CELLS) { this.selectionRead = Promise.resolve(""); this.emit(); return; }
    this.selectionRead = Promise.resolve().then(() => this.readSelection(range, () => token === this.clipboardToken && !this.disposed, summary => { this.summary = summary; this.emit(); }, sheetId)).then(text => { if (token === this.clipboardToken && !this.disposed) this.clipboard = text; return text; }).catch(error => { if (token === this.clipboardToken) { this.clipboard = ""; this.clipboardError = error; } return ""; });
  }
  private selectionCellCount(range: WorkbookCanvasSelection): number { return (range.to.row - range.from.row + 1) * (range.to.column - range.from.column + 1); }
  private captureDrawing(cut: boolean): string {
    const nodeId = this.selectedDrawingId!, sheetId = this.surface.sheetId;
    const native = this.session.getStyles().workbook.nativeMetadata as unknown as import("@doffi/core").WorkbookMetadata;
    const label = native?.objects?.find(o => o.nodeId === nodeId)?.name ?? nodeId;
    const text = "[绘图] " + label;
    this.copiedObject = { nodeId, sheetId, text, cut };
    this.copiedHTML = ""; this.cutRange = undefined; this.cutText = undefined; this.copied = undefined;
    return text;
  }
  private captureClipboard(text: string, cut: boolean, selection = ordered(this.selection), sheetId = this.surface.sheetId): void {
    const range = { from: { ...selection.from }, to: { ...selection.to } };
    this.copiedObject = undefined;
    this.cutRange = cut ? { sheetId, ...range } : undefined; this.cutText = cut ? text : undefined;
    const cells = this.readCells(sheetId, range);
    // Native copy is synchronous. Surface any read failure on paste.
    void cells.catch(() => {});
    this.copied = { sheetId, ...range, text, cells };
    const frames = this.selectedFrames;
    const sheet = this.session.getStyles().workbook.sheets.find(item => item.sheetId === sheetId);
    const merges = (sheet?.metadata as unknown as { merges?: readonly WorkbookCanvasSelection[] })?.merges ?? [];
    this.copiedHTML = frames.length ? encodeWorkbookHTML(range, merges, (row, column) => {
      const item = this.lookupFrame(frames, row, column);
      return { value: item?.value, style: this.surface.readCellStyle(item?.styleId ?? 0) };
    }) : "";
    if (this.selectionCellCount(range) > MAX_PREFETCH_CELLS) this.selectedFrames = [];
  }
  get clipboardHTML(): string { return this.copiedHTML; }
  async copySelection(): Promise<string> {
    if (this.selectedDrawingId) return this.captureDrawing(false);
    const sheetId = this.surface.sheetId, range = this.bounded(), text = await this.readSelection(range, () => !this.disposed, undefined, sheetId);
    this.captureClipboard(text, false, range, sheetId); return text;
  }
  async cutSelection(): Promise<string> {
    if (this.mode !== "edit") return "";
    if (this.selectedDrawingId) return this.captureDrawing(true);
    const sheetId = this.surface.sheetId, range = this.bounded(), text = await this.readSelection(range, () => !this.disposed, undefined, sheetId);
    this.captureClipboard(text, true, range, sheetId); return text;
  }
  private async readCells(sheetId: string, range: WorkbookCanvasSelection): Promise<readonly { row: number; column: number; cell: WorkbookCell }[]> {
    const width = range.to.column - range.from.column + 1;
    if (this.selectionCellCount(range) > MAX_PREFETCH_CELLS) {
      const cells = await this.session.copyRangeCells({ sheetId, ...range });
      return cells.map((cell, index) => ({ row: range.from.row + Math.floor(index / width), column: range.from.column + index % width, cell }));
    }
    const coordinates: { row: number; column: number }[] = [];
    for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) coordinates.push({ row, column });
    const cells: { row: number; column: number; cell: WorkbookCell }[] = [];
    for (let start = 0; start < coordinates.length; start += 16) {
      if (this.disposed) throw new Error("Workbook editor disposed.");
      const batch = coordinates.slice(start, start + 16), values = await Promise.all(batch.map(at => this.session.getCell(sheetId, at.row, at.column)));
      for (let i = 0; i < batch.length; i++) cells.push({ ...batch[i]!, cell: { ...values[i]! } });
    }
    return cells;
  }
  private async readRangeFrames(sheetId: string, range: WorkbookCanvasSelection, valid: () => boolean = () => !this.disposed): Promise<DecodedWorkbookViewport[] | undefined> {
    const frames: DecodedWorkbookViewport[] = [];
    for (let row = range.from.row; row <= range.to.row; row += VIEWPORT_READ_ROWS) {
      const rows = Math.min(VIEWPORT_READ_ROWS, range.to.row - row + 1);
      for (let column = range.from.column; column <= range.to.column; column += VIEWPORT_READ_COLS) {
        if (!valid()) return undefined;
        const columns = Math.min(VIEWPORT_READ_COLS, range.to.column - column + 1);
        const frame = await this.session.projectViewport({ sheetId, row, column, rows, columns });
        frames.push(new DecodedWorkbookViewport(frame.frame));
      }
    }
    return frames;
  }
  private lookupFrame(frames: readonly DecodedWorkbookViewport[], row: number, column: number) {
    for (const frame of frames) { const cell = frame.at(row, column); if (cell) return cell; }
    return undefined;
  }
  private summarize(range: WorkbookCanvasSelection, frames: readonly DecodedWorkbookViewport[]): WorkbookV3SelectionSummary {
    const totalCells = this.selectionCellCount(range);
    if (totalCells > MAX_PREFETCH_CELLS) return { totalCells, truncated: true };
    let count = 0, numericCount = 0, sum = 0, min = Infinity, max = -Infinity;
    for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) {
      const cell = this.lookupFrame(frames, row, column), value = cell?.value;
      if (value !== null && value !== undefined && value !== "") count++;
      if (typeof value === "number" && cell?.type !== 4 && Number.isFinite(value)) { numericCount++; sum += value; min = Math.min(min, value); max = Math.max(max, value); }
    }
    return { totalCells, truncated: false, count, numericCount, sum, ...(numericCount ? { average: sum / numericCount, min, max } : {}) };
  }
  private async readSelection(selection: WorkbookCanvasSelection, valid: () => boolean, onSummary?: (summary: WorkbookV3SelectionSummary) => void, sheetId = this.surface.sheetId): Promise<string> {
    const range = this.bounded(selection), frames = await this.readRangeFrames(sheetId, range, valid);
    if (!frames || !valid()) return "";
    this.selectedFrames = frames;
    if (this.selectionCellCount(range) <= MAX_PREFETCH_CELLS) {
      const cells = []; for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) { const cell = this.lookupFrame(frames, row, column); cells.push({ styleId: cell?.styleId ?? 0, value: cell?.value ?? null, style: this.surface.readCellStyle(cell?.styleId ?? 0) }); }
      this.format = readWorkbookV3SelectionFormat(cells, this.session.getStyles().workbook, this.options.hostLocale);
    }
    onSummary?.(this.summarize(range, frames));
    const rows: string[] = [];
    for (let row = range.from.row; row <= range.to.row; row++) {
      const cells: string[] = [];
      for (let column = range.from.column; column <= range.to.column; column++) cells.push(encodeWorkbookTSVCell(String(this.lookupFrame(frames, row, column)?.value ?? "")));
      rows.push(cells.join("\t"));
    }
    return rows.join("\n");
  }
  async clipboardReady(): Promise<string> { return this.selectionRead; }
  async followHyperlink(nodeId?: string): Promise<void> {
    const sheetId = this.surface.sheetId, shared = this.session.getStyles().workbook;
    const link = workbookLinkAt(shared, sheetId, nodeId ? { nodeId } : ordered(this.selection).from);
    if (!link) throw new DocumentError("InvalidOperation", "此位置没有超链接。");
    const location = link.url ? undefined : link.location;
    if (!await this.options.onOpenHyperlink?.(link, sheetId))
      throw new DocumentError("InvalidOperation", "宿主未授权打开该链接。");
    if (this.disposed || !location) return;
    const current = this.session.getStyles().workbook;
    const target = workbookLinkTarget(current, sheetId, location);
    if (!target) throw new DocumentError("InvalidOperation", "超链接目标已失效。");
    if (target.sheetId !== this.surface.sheetId) await this.setSheet(target.sheetId);
    this.select({ from: target.from, to: target.to });
    await this.surface.scrollToCell(target.from.row, target.from.column);
  }
  async paste(text: string, options: WorkbookPasteOptions = {}, html?: string): Promise<void> {
    if (this.mode !== "edit") return;
    const sheetId = this.surface.sheetId, at = ordered(this.selection).from, target = { sheetId, row: at.row, column: at.column };
    const drawing = this.copiedObject;
    if (drawing && drawing.text === text) {
      if (options.mode && options.mode !== "all" || options.drawings === false)
        throw new DocumentError("InvalidOperation", "当前剪贴板只包含一个绘图。");
      await this.session.transferDrawing(drawing.sheetId, drawing.nodeId, target, drawing.cut);
      if (drawing.cut) this.copiedObject = undefined;
      this.selectDrawing(undefined);
      this.surface.invalidate(); await this.surface.settled(); return;
    }
    const internal = this.copied && text === this.copied.text ? this.copied : undefined;
    const grid = html && !internal ? parseWorkbookHTML(this.element.ownerDocument, html, this.options.maxClipboardCells ?? 100000) : undefined;
    if (this.cutRange && text === this.cutText) {
      if (options.mode && options.mode !== "all" || options.skipBlanks) throw new DocumentError("InvalidOperation", "剪切区域只能整体移动。");
      await this.session.cutRange(this.cutRange, target);
      this.cutRange = undefined; this.cutText = undefined; this.copied = undefined;
    } else if (internal) {
      const cells = await internal.cells;
      await this.session.pasteRange({ sheetId: internal.sheetId, from: internal.from, to: internal.to }, target, options, cells.map(item => item.cell));
    } else if (grid) await this.session.pasteGrid(target, grid, options);
    else {
      if (options.mode && !["all", "values", "formulas"].includes(options.mode)) throw new DocumentError("InvalidOperation", "纯文本剪贴板中没有格式、批注或规则。");
      const lines = parseWorkbookTSV(text, this.options.maxClipboardCells ?? 100000), edits: WorkbookV3CellEdit[] = [];
      if (lines.reduce((count, line) => count + line.length, 0) > (this.options.maxClipboardCells ?? 100000)) throw new Error("Clipboard exceeds its explicit cell budget.");
      let maxCol = 0;
      for (const [r, line] of lines.entries()) {
        if (at.row + r >= this.surface.axisMetrics.rowCount) throw new Error("Clipboard lies outside the worksheet.");
        if (line.length > maxCol) maxCol = line.length;
        for (let c = 0; c < line.length; c++) if (at.column + c >= this.surface.axisMetrics.columnCount) throw new Error("Clipboard lies outside the worksheet.");
      }
      const frames = lines.length && maxCol ? await this.readRangeFrames(sheetId, { from: at, to: { row: at.row + lines.length - 1, column: at.column + maxCol - 1 } }) ?? [] : [];
      for (const [r, line] of lines.entries()) for (const [c, value] of line.entries()) {
        if (!value && options.skipBlanks) continue;
        const row = at.row + r, column = at.column + c, styleId = this.lookupFrame(frames, row, column)?.styleId ?? 0;
        const input = options.mode === "values" && value.startsWith("=") ? { value } : cellInput(value);
        edits.push({ sheetId, row, column, cell: { ...input, ...(styleId ? { styleId } : {}) } });
      }
      if (edits.length) await this.session.setCells(edits);
    }
    this.surface.invalidate(); await this.surface.settled(); this.prepareClipboard();
  }
  async clear(): Promise<void> { await this.clearSelection("contents"); }
  async fill(source: WorkbookCanvasSelection, target: WorkbookCanvasSelection, options?: Partial<import("@doffi/core").WorkbookV3FillOptions>): Promise<void> {
    if (this.mode !== "edit") return;
    const from = ordered(source), to = ordered(target); if (this.selectionCellCount(from) > 250000 || this.selectionCellCount(to) > 250000) throw new DocumentError("ResourceLimitExceeded", "填充超过单步 250000 格预算。"); const axis = options?.axis ?? (to.from.row !== from.from.row || to.to.row !== from.to.row ? "row" : "column");
    let mode: "copy" | "series" = "copy";
    if (options?.mode === undefined) {
      const merges=(this.session.getStyles().workbook.sheets.find(sheet=>sheet.sheetId===this.surface.sheetId)!.metadata as unknown as {merges?:readonly import("@doffi/core").WorkbookRange[]})?.merges??[],other=axis==="row"?"column":"row",firstMerge=merges.find(merge=>merge.from.row===from.from.row&&merge.from.column===from.from.column),logicalLine=from.from[other]===from.to[other]||firstMerge?.to[other]===from.to[other];
      if(logicalLine){const unit=workbookSeriesUnit(from,merges,axis);if(from.to[axis]-from.from[axis]+1>=2*unit){const first=await this.session.getCell(this.surface.sheetId,from.from.row,from.from.column),second=await this.session.getCell(this.surface.sheetId,from.from.row+(axis==="row"?unit:0),from.from.column+(axis==="column"?unit:0));if(typeof first.value==="number"&&typeof second.value==="number"&&!first.formula&&!second.formula)mode="series";}}
    }
    await this.change(() => this.session.fillRange(this.surface.sheetId, from, to, {mode:options?.mode??mode,axis,format:options?.format??this.defaultFillFormat}));
  }
  async reviewBranch(branchId: `sug:${string}`, accept: boolean, hunkId?: string): Promise<void> { if (this.mode !== "edit") return; if (hunkId) await (accept ? this.session.acceptHunk(branchId, hunkId) : this.session.rejectHunk(branchId, hunkId)); else await (accept ? this.session.acceptBranch(branchId) : this.session.rejectBranch(branchId)); }
  async revertAgentRun(agentRunId: string): Promise<void> { if (this.mode === "edit") await this.session.revertAgentRun(agentRunId); }
  private renderReview(): void {
    if (this.disposed) return;
    const ops = this.session.suggestions(), branches = [...new Set(ops.map(op => op.branchId))], doc = this.element.ownerDocument;
    const selected = ordered(this.selection), hunk = branches.length ? ops.find(op => { if (op.payload.kind !== "map-set" || op.payload.key !== "cell") return false; const value = op.payload.value as unknown as { sheetId: string; row: number; column: number }; return value.sheetId === this.surface.sheetId && value.row >= selected.from.row && value.row <= selected.to.row && value.column >= selected.from.column && value.column <= selected.to.column; }) : undefined;
    const hunkId = hunk ? `${hunk.opId.actor}:${hunk.opId.seq}` : "";
    this.surface.setSuggestions(ops);
    const previous = this.lastReview;
    if (!this.review || previous && previous.mode === this.mode && previous.hunkId === hunkId &&
      previous.sheetId === this.surface.sheetId && previous.branches.length === branches.length &&
      previous.branches.every((id, index) => id === branches[index])) return;
    this.lastReview = { mode: this.mode, hunkId, branches, sheetId: this.surface.sheetId };
    const oldBranch = this.review.querySelector<HTMLInputElement>("[data-workbook-branch]")?.value, oldRun = this.review.querySelector<HTMLInputElement>("[data-workbook-run]")?.value ?? "";
    this.review.replaceChildren();
    const button = (label: string, action: () => Promise<void>): void => { const element = doc.createElement("button"); element.textContent = label; element.disabled = this.mode !== "edit"; element.onclick = () => { void action().catch(error => this.options.onError?.(error)); }; this.review?.append(element); };
    if (branches.length) {
      const branch = doc.createElement("input"); branch.dataset.workbookBranch = ""; branch.setAttribute("aria-label", "建议分支"); branch.style.width = "110px"; branch.value = oldBranch && branches.includes(oldBranch as BranchId) ? oldBranch : branches[0]!; this.review.append(branch);
      button("下一支", async () => { branch.value = branches[(branches.indexOf(branch.value as BranchId) + 1) % branches.length]!; });
      button("接受整支", () => this.reviewBranch(branch.value as `sug:${string}`, true)); button("拒绝整支", () => this.reviewBranch(branch.value as `sug:${string}`, false));
      if (hunk) { button("接受当前格", () => this.reviewBranch(hunk.branchId as `sug:${string}`, true, hunkId)); button("拒绝当前格", () => this.reviewBranch(hunk.branchId as `sug:${string}`, false, hunkId)); }
    }
    const run = doc.createElement("input"); run.dataset.workbookRun = ""; run.setAttribute("aria-label", "撤回 Agent 任务ID"); run.placeholder = "Agent 任务ID"; run.style.width = "110px"; run.value = oldRun; this.review.append(run); button("撤回任务", () => this.revertAgentRun(run.value));
  }
  private openFilter({ column, row, tableId }: WorkbookCanvasHit): void {
    const sheetId = this.surface.sheetId;
    const sheet = this.session.getStyles().workbook.sheets.find(sheet => sheet.sheetId === sheetId)!;
    const metadata = sheet.metadata as unknown as WorkbookSheet;
    const filter = tableId ? metadata.tables?.find(table => table.tableId === tableId)?.autoFilter : metadata.autoFilter;
    if (!filter) return;
    if (this.mode !== "edit") return; this.surface.element.querySelector("[data-workbook-filter]")?.remove(); const doc = this.element.ownerDocument, popup = doc.createElement("div"); popup.dataset.workbookFilter = ""; popup.style.cssText = "position:absolute;right:18px;top:28px;z-index:5;background:white;border:1px solid #bbc4cf;padding:8px;display:flex;gap:4px";
    const input = doc.createElement("input"); input.setAttribute("aria-label", "筛选值"); const button = (label: string, action: () => Promise<unknown>): void => { const element = doc.createElement("button"); element.textContent = label; element.onclick = () => { void action().then(() => popup.remove()).catch(error => this.options.onError?.(error)); }; popup.append(element); };
    const revision = this.session.previewRevision;
    const ensureCurrent = () => {
      if (this.surface.sheetId !== sheetId || this.session.previewRevision !== revision)
        throw new DocumentError("RevisionConflict", "数据区域已更改，请重新打开筛选。");
    };
    const apply = async (clear: boolean) => {
      ensureCurrent();
      const columns: WorkbookAutoFilter["columns"] = filter.columns.filter(item => item.column !== column);
      if (!clear) columns.push({ column, hiddenButton: false, showButton: true,
        criterion: { kind: "values", values: input.value ? [input.value] : [], dates: [], blank: !input.value } });
      columns.sort((a, b) => a.column - b.column);
      await this.session.applyFilter(sheetId, { ...filter, columns }, tableId);
    };
    const cell = this.surface.cellRect(row, column);
    if (cell) {
      popup.style.right = "auto";
      popup.style.left = Math.max(0, Math.min(cell.x, this.surface.element.clientWidth - 370)) + "px";
      popup.style.top = Math.max(0, Math.min(cell.y + cell.height, this.surface.element.clientHeight - 64)) + "px";
    }
    popup.append(input); button("筛选", () => apply(false)); button("清除", () => apply(true));
    for (const [label, descending] of [["升序", false], ["降序", true]] as const) button(label, async () => {
      ensureCurrent();
      const { from, to } = filter.range;
      await this.session.sortRange({ sheetId, from: { ...from, row: from.row + 1 }, to }, column, descending);
    });
    button("关闭", async () => {}); this.surface.element.append(popup); input.focus();
  }
  async settled(): Promise<void> { await this.ready; await this.queue; while (this.inputCommits.size) await Promise.all([...this.inputCommits]); await this.surface.settled(); }
  async dispose(): Promise<void> { if (this.disposed) return; this.disposed = true; this.clipboardToken++; this.clipboard = ""; this.copied = undefined; this.copiedObject = undefined; this.cutRange = undefined; this.cutText = undefined; this.selectionRead = Promise.resolve(""); if (this.presenceTimer !== undefined) { this.element.ownerDocument.defaultView!.clearTimeout(this.presenceTimer); this.presenceTimer = undefined; } this.cancelEdit(); this.cleanup.splice(0).forEach(fn => fn()); this.peers.clear(); this.review?.replaceChildren(); this.listeners.clear(); this.surface.dispose(); this.element.replaceChildren(); this.element.remove(); if (this.options.disposeSession) await this.session.dispose(); }
}
export function mountWorkbookEditor(container: HTMLElement, session: WorkbookKernelSession, options?: WorkbookV3EditorOptions): WorkbookEditorController { return new WorkbookEditorController(container, session, options); }
