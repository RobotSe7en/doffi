import { copyWorkbookFormula, workbookTileId } from "@doffi/core";
import type { ActorPresence, BranchId, WorkbookKernelSession, WorkbookV3Cell, WorkbookV3Range } from "@doffi/core";
import { CanvasWorkbookSurface, DecodedWorkbookViewport } from "@doffi/render";
import type { CanvasWorkbookSurfaceOptions, WorkbookCanvasHit, WorkbookCanvasSelection } from "@doffi/render";
import { encodeWorkbookTSVCell, parseWorkbookTSV } from "./clipboard.js";
import { FloatingWorkbookEditor } from "./floating-editor.js";
const MAX_PREFETCH_CELLS = 1024;
const VIEWPORT_READ_ROWS = 256;
const VIEWPORT_READ_COLS = 128;
export interface WorkbookV3CellEdit { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookV3Cell }
/** The UI depends on document commands, never mutable tile/geometry storage.
 * Every batch remains one compensating session transaction. */
interface WorkbookV3UISession extends WorkbookKernelSession {
  setCells(edits: readonly WorkbookV3CellEdit[], options?: { readonly branchId?: BranchId; readonly agentRunId?: string }): Promise<readonly string[]>;
  findCellEdge(sheetId: string, row: number, column: number, dr: -1 | 0 | 1, dc: -1 | 0 | 1): Promise<{ row: number; column: number }>;
  setAxisSize(sheetId: string, axis: "row" | "column", index: number, pixels: number): Promise<readonly string[]>;
}
export interface WorkbookV3EditorOptions extends CanvasWorkbookSurfaceOptions {
  readonly mode?: "readonly" | "edit"; readonly disposeSession?: boolean; readonly maxClipboardCells?: number;
  readonly onSelectionChange?: (selection: WorkbookCanvasSelection) => void;
}
const ordered = (selection: WorkbookCanvasSelection): WorkbookCanvasSelection => ({ from: { row: Math.min(selection.from.row, selection.to.row), column: Math.min(selection.from.column, selection.to.column) }, to: { row: Math.max(selection.from.row, selection.to.row), column: Math.max(selection.from.column, selection.to.column) } });
const inputTarget = (target: EventTarget | null): boolean => { const element = target as HTMLElement | null; return !!element && typeof element.closest === "function" && !!element.closest("input,textarea,select,button,[contenteditable=true]"); };
const cellInput = (value: string): WorkbookV3Cell => value.startsWith("=") ? { value: null, formula: value } : value === "" ? { value: null } : /^(?:[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)$/i.test(value) && Number.isFinite(Number(value)) ? { value: Number(value) } : /^(TRUE|FALSE)$/i.test(value) ? { value: value.toUpperCase() === "TRUE" } : { value };
export class WorkbookV3Editor {
  readonly element: HTMLDivElement; readonly surface: CanvasWorkbookSurface; readonly ready: Promise<void>;
  private readonly session: WorkbookV3UISession; private readonly view: HTMLDivElement; private readonly sheetTabs: HTMLSelectElement; private readonly review: HTMLDivElement;
  private readonly cleanup: (() => void)[] = []; private readonly peers = new Map<string, ActorPresence>();
  private mode: "readonly" | "edit"; private floating: FloatingWorkbookEditor | undefined; private editGeneration = 0; private disposed = false;
  private clipboardError: unknown;
  private clipboard = ""; private clipboardToken = 0; private selectionRead: Promise<string> = Promise.resolve(""); private cutSelection: WorkbookV3Range | undefined;
  private reviewSignature = "";
  private presenceTimer: number | undefined;
  private gesture: { hit: WorkbookCanvasHit; startX: number; startY: number; selection: WorkbookCanvasSelection; pointerId: number; size?: number; deferred?: boolean } | undefined;
  private queue: Promise<void> = Promise.resolve();
  constructor(readonly container: HTMLElement, session: WorkbookKernelSession, readonly options: WorkbookV3EditorOptions = {}) {
    this.session = session as WorkbookV3UISession; this.mode = options.mode ?? "edit"; const doc = container.ownerDocument;
    this.element = doc.createElement("div"); this.element.dataset.workbookV3Editor = ""; this.element.style.cssText = "position:relative;display:flex;flex-direction:column;width:100%;height:100%;min-height:150px";
    this.view = doc.createElement("div"); this.view.style.cssText = "position:relative;flex:1;min-height:100px";
    const footer = doc.createElement("div"); footer.style.cssText = "display:flex;height:28px;align-items:center;gap:8px;background:#f2f4f6;font:12px sans-serif";
    this.sheetTabs = doc.createElement("select"); this.sheetTabs.setAttribute("aria-label", "切换工作表"); for (const sheet of session.getStyles().workbook.sheets) { const option = doc.createElement("option"); option.value = sheet.sheetId; option.textContent = sheet.name; this.sheetTabs.append(option); }
    this.review = doc.createElement("div"); this.review.dataset.workbookReview = ""; this.review.style.cssText = "position:absolute;right:18px;top:4px;z-index:3;display:flex;gap:4px;font:12px sans-serif";
    footer.append(this.sheetTabs); this.element.append(this.view, footer); container.append(this.element);
    this.surface = new CanvasWorkbookSurface(this.view, session, options); this.surface.element.append(this.review); this.sheetTabs.value = options.sheetId ?? session.getStyles().workbook.sheets[0]!.sheetId;
    this.surface.element.setAttribute("aria-readonly", String(this.mode === "readonly"));
    const listen = <K extends keyof HTMLElementEventMap>(element: HTMLElement, type: K, listener: (event: HTMLElementEventMap[K]) => void): void => { element.addEventListener(type, listener); this.cleanup.push(() => element.removeEventListener(type, listener)); };
    const run = (action: () => Promise<unknown>): void => { this.queue = this.queue.catch(() => {}).then(async () => { if (!this.disposed) await action(); }); void this.queue.catch(error => options.onError?.(error)); };
    listen(this.sheetTabs, "change", () => run(() => this.setSheet(this.sheetTabs.value)));
    listen(this.surface.element, "keydown", event => { if (inputTarget(event.target) || this.disposed) return; this.key(event, run); });
    listen(this.surface.element, "dblclick", event => { const hit = this.hit(event); if (hit?.region === "cell" && this.mode === "edit") run(() => this.beginEdit(hit.row, hit.column)); });
    listen(this.surface.element, "pointerdown", event => {
      if (event.button !== 0 || event.target !== this.surface.interactionCanvas) return;
      const hit = this.hit(event); if (!hit) return; event.preventDefault(); this.surface.element.focus();
      if (hit.region === "filterButton") { this.openFilter(hit.column); return; }
      this.cancelEdit(); const selection = this.surface.currentSelection;
      this.gesture = { hit, startX: event.clientX, startY: event.clientY, selection, pointerId: event.pointerId };
      if (hit.resize) { const index = hit.resize === "row" ? hit.row : hit.column; this.gesture.size = this.surface.axisSize(hit.resize, index) ?? (hit.resize === "row" ? this.surface.axisMetrics.defaultRowHeight : this.surface.axisMetrics.defaultColumnWidth); }
      else if (hit.region !== "fillHandle") this.select(hit.region === "corner" ? { from: { row: 0, column: 0 }, to: { row: this.surface.axisMetrics.rowCount - 1, column: this.surface.axisMetrics.columnCount - 1 } } : hit.region === "rowHeader" ? { from: { row: hit.row, column: 0 }, to: { row: hit.row, column: this.surface.axisMetrics.columnCount - 1 } } : hit.region === "colHeader" ? { from: { row: 0, column: hit.column }, to: { row: this.surface.axisMetrics.rowCount - 1, column: hit.column } } : { from: event.shiftKey ? selection.from : { row: hit.row, column: hit.column }, to: { row: hit.row, column: hit.column } });
      this.surface.interactionCanvas.setPointerCapture?.(event.pointerId);
    });
    listen(this.surface.interactionCanvas, "pointermove", event => {
      const gesture = this.gesture; if (!gesture || gesture.pointerId !== event.pointerId || gesture.hit.resize) return;
      const hit = this.hit(event); if (hit?.region === "cell" || hit?.region === "fillHandle") { gesture.deferred = true; this.select({ from: gesture.hit.region === "fillHandle" ? gesture.selection.from : this.surface.currentSelection.from, to: { row: hit.row, column: hit.column } }, { deferPrefetch: true }); }
      const box = this.surface.element.getBoundingClientRect(); if (event.clientY < box.top + 30) this.surface.scroller.scrollBy(0, -20); else if (event.clientY > box.bottom - 30) this.surface.scroller.scrollBy(0, 20);
    });
    listen(this.surface.interactionCanvas, "pointerup", event => {
      const gesture = this.gesture; this.gesture = undefined; if (!gesture || gesture.pointerId !== event.pointerId) return;
      if (gesture.deferred) this.prepareClipboard();
      if (this.mode !== "edit") return;
      if (gesture.hit.resize && gesture.size !== undefined) { const size = Math.max(0, gesture.size + (gesture.hit.resize === "row" ? event.clientY - gesture.startY : event.clientX - gesture.startX)); run(() => this.session.setAxisSize(this.surface.sheetId, gesture.hit.resize!, gesture.hit.resize === "row" ? gesture.hit.row : gesture.hit.column, size)); }
      else if (gesture.hit.region === "fillHandle") run(() => this.fill(gesture.selection, this.surface.currentSelection));
    });
    listen(this.surface.interactionCanvas, "pointercancel", () => { this.gesture = undefined; });
    listen(this.surface.element, "copy", event => { if (this.floating || inputTarget(event.target)) return; event.preventDefault(); if (this.clipboardError) { this.options.onError?.(this.clipboardError); return; } event.clipboardData?.setData("text/plain", this.clipboard); });
    listen(this.surface.element, "cut", event => { if (this.floating || inputTarget(event.target) || this.mode !== "edit") return; event.preventDefault(); if (this.clipboardError) { this.options.onError?.(this.clipboardError); return; } event.clipboardData?.setData("text/plain", this.clipboard); const selection = ordered(this.surface.currentSelection); this.cutSelection = { sheetId: this.surface.sheetId, ...selection }; });
    listen(this.surface.element, "paste", event => { if (this.floating || inputTarget(event.target) || this.mode !== "edit") return; const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); run(() => this.paste(text)); });
    const frame = (): void => this.floating?.reposition(); this.surface.element.addEventListener("workbook-v3-frame", frame); this.cleanup.push(() => this.surface.element.removeEventListener("workbook-v3-frame", frame));
    this.cleanup.push(session.onPresence(presence => { this.peers.set(presence.actorId, presence); this.surface.setPresence([...this.peers.values()]); }), session.onChange(() => { this.renderReview(); this.prepareClipboard(); }));
    this.ready = this.surface.ready.then(() => { this.renderReview(); this.prepareClipboard(); });
  }
  get currentMode(): "readonly" | "edit" { return this.mode; }
  get floatingEditor(): FloatingWorkbookEditor | undefined { return this.floating; }
  get selection(): WorkbookCanvasSelection { return this.surface.currentSelection; }
  setMode(mode: "readonly" | "edit"): void { if (mode !== "readonly" && mode !== "edit") throw new Error("Invalid editor mode."); if (mode === "readonly") this.cancelEdit(); this.mode = mode; this.surface.element.setAttribute("aria-readonly", String(mode === "readonly")); this.renderReview(); }
  private hit(event: MouseEvent): WorkbookCanvasHit | undefined { const box = this.surface.element.getBoundingClientRect(); return this.surface.hitTest(event.clientX - box.left, event.clientY - box.top); }
  select(selection: WorkbookCanvasSelection, options: { readonly deferPrefetch?: boolean } = {}): void {
    this.surface.setSelection(selection); this.options.onSelectionChange?.(selection);
    if (!options.deferPrefetch) this.prepareClipboard();
    this.renderReview();
    if (this.presenceTimer === undefined && !this.disposed) {
      this.presenceTimer = this.element.ownerDocument.defaultView!.setTimeout(() => {
        this.presenceTimer = undefined; if (this.disposed) return;
        const at = this.selection.to;
        this.session.sendPresence({ chunkId: workbookTileId(this.surface.sheetId, at.row >>> 8, at.column >>> 5), anchor: { kind: "cell-coord", sheetId: this.surface.sheetId, row: at.row, col: at.column }, status: "idle" });
      }, 40);
    }
  }
  async setSheet(sheetId: string): Promise<void> { this.cancelEdit(); this.cutSelection = undefined; await this.surface.setSheet(sheetId); this.sheetTabs.value = sheetId; this.renderReview(); this.prepareClipboard(); }
  async beginEdit(row: number = this.selection.to.row, column: number = this.selection.to.column, initial?: string): Promise<void> {
    if (this.disposed || this.mode !== "edit") return; this.cancelEdit(); const generation = ++this.editGeneration, sheetId = this.surface.sheetId, cell = await this.session.getCell(sheetId, row, column);
    await this.surface.scrollToCell(row, column); if (this.disposed || generation !== this.editGeneration) return;
    this.floating = new FloatingWorkbookEditor(this.surface.element, { origin: { row, column }, value: initial ?? cell.formula ?? String(cell.value ?? ""), rect: () => this.surface.cellRect(row, column), onCommit: async (value, movement, reverse) => {
      const next = cellInput(value); await this.session.setCell(sheetId, row, column, { ...next, ...(cell.styleId === undefined ? {} : { styleId: cell.styleId }) });
      this.cancelEdit(); this.surface.invalidate(); await this.surface.settled(); if (movement !== "none") await this.navigate(movement === "enter" ? reverse ? -1 : 1 : 0, movement === "tab" ? reverse ? -1 : 1 : 0, false); this.surface.element.focus();
    }, onCancel: () => { this.cancelEdit(); this.surface.element.focus(); }, onFormulaReferences: ranges => this.surface.setFormulaReferences(ranges), ...(this.options.onError ? { onError: this.options.onError } : {}) });
  }
  cancelEdit(): void { this.editGeneration++; this.floating?.dispose(); this.floating = undefined; }
  private key(event: KeyboardEvent, run: (action: () => Promise<unknown>) => void): void {
    const command = event.ctrlKey || event.metaKey, key = event.key.toLowerCase();
    if (command && ["c", "x", "v"].includes(key)) return;
    if (command && ["z", "y"].includes(key)) { if (this.mode === "edit") { event.preventDefault(); run(() => key === "y" || event.shiftKey ? this.session.redo() : this.session.undo()); } return; }
    if (command && key === "a") { event.preventDefault(); this.select({ from: { row: 0, column: 0 }, to: { row: this.surface.axisMetrics.rowCount - 1, column: this.surface.axisMetrics.columnCount - 1 } }); return; }
    const direction = ({ ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] } as Record<string, readonly number[]>)[event.key];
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
    const range = ordered(this.selection), count = (range.to.row - range.from.row + 1) * (range.to.column - range.from.column + 1);
    if (count > (this.options.maxClipboardCells ?? 100000)) { this.clipboard = ""; this.clipboardError = new Error("The selection exceeds the explicit clipboard/edit cell budget."); this.selectionRead = Promise.resolve(""); return; }
    if (count > MAX_PREFETCH_CELLS) { this.clipboard = ""; this.selectionRead = Promise.resolve(""); return; }
    this.selectionRead = Promise.resolve().then(() => this.readSelection(this.selection, () => token === this.clipboardToken && !this.disposed)).then(text => { if (token === this.clipboardToken && !this.disposed) this.clipboard = text; return text; }).catch(error => { if (token === this.clipboardToken) { this.clipboard = ""; this.clipboardError = error; } return ""; });
  }
  async copySelection(): Promise<string> { return this.readSelection(this.selection, () => !this.disposed); }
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
  private async readSelection(selection: WorkbookCanvasSelection, valid: () => boolean): Promise<string> {
    const range = this.bounded(selection), sheetId = this.surface.sheetId, frames = await this.readRangeFrames(sheetId, range, valid);
    if (!frames || !valid()) return "";
    const rows: string[] = [];
    for (let row = range.from.row; row <= range.to.row; row++) {
      const cells: string[] = [];
      for (let column = range.from.column; column <= range.to.column; column++) cells.push(encodeWorkbookTSVCell(String(this.lookupFrame(frames, row, column)?.value ?? "")));
      rows.push(cells.join("\t"));
    }
    return rows.join("\n");
  }
  async clipboardReady(): Promise<string> { return this.selectionRead; }
  async paste(text: string): Promise<void> {
    if (this.mode !== "edit") return;
    const sheetId = this.surface.sheetId, at = ordered(this.selection).from;
    if (this.cutSelection && text === this.clipboard) { const range = this.cutSelection; this.cutSelection = undefined; await this.session.cutRange(range, { sheetId, row: at.row, column: at.column }); }
    else {
      const lines = parseWorkbookTSV(text, this.options.maxClipboardCells ?? 100000), edits: WorkbookV3CellEdit[] = [];
      if (lines.reduce((count, line) => count + line.length, 0) > (this.options.maxClipboardCells ?? 100000)) throw new Error("Clipboard exceeds its explicit cell budget.");
      let maxCol = 0;
      for (const [r, line] of lines.entries()) {
        if (at.row + r >= this.surface.axisMetrics.rowCount) throw new Error("Clipboard lies outside the worksheet.");
        if (line.length > maxCol) maxCol = line.length;
        for (let c = 0; c < line.length; c++) if (at.column + c >= this.surface.axisMetrics.columnCount) throw new Error("Clipboard lies outside the worksheet.");
      }
      const frames = lines.length && maxCol ? await this.readRangeFrames(sheetId, { from: at, to: { row: at.row + lines.length - 1, column: at.column + maxCol - 1 } }) ?? [] : [];
      for (const [r, line] of lines.entries()) for (const [c, value] of line.entries()) { const row = at.row + r, column = at.column + c, styleId = this.lookupFrame(frames, row, column)?.styleId ?? 0; edits.push({ sheetId, row, column, cell: { ...cellInput(value), ...(styleId ? { styleId } : {}) } }); }
      await this.session.setCells(edits);
    }
    this.surface.invalidate(); await this.surface.settled(); this.prepareClipboard();
  }
  async clear(): Promise<void> {
    if (this.mode !== "edit") return;
    const range = this.bounded(), sheetId = this.surface.sheetId, frames = await this.readRangeFrames(sheetId, range) ?? [], edits: WorkbookV3CellEdit[] = [];
    for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) { const styleId = this.lookupFrame(frames, row, column)?.styleId ?? 0; edits.push({ sheetId, row, column, cell: { value: null, ...(styleId ? { styleId } : {}) } }); }
    await this.session.setCells(edits);
  }
  async fill(source: WorkbookCanvasSelection, target: WorkbookCanvasSelection): Promise<void> {
    if (this.mode !== "edit") return;
    const from = this.bounded(source), to = this.bounded(target), height = from.to.row - from.from.row + 1, width = from.to.column - from.from.column + 1, originals = new Map<string, WorkbookV3Cell>(), edits: WorkbookV3CellEdit[] = [], sheetId = this.surface.sheetId;
    const coordinates: { row: number; column: number }[] = [];
    for (let row = from.from.row; row <= from.to.row; row++) for (let column = from.from.column; column <= from.to.column; column++) coordinates.push({ row, column });
    for (let start = 0; start < coordinates.length; start += 64) {
      const batch = coordinates.slice(start, start + 64), values = await Promise.all(batch.map(at => this.session.getCell(sheetId, at.row, at.column)));
      for (let i = 0; i < batch.length; i++) originals.set(`${batch[i]!.row}.${batch[i]!.column}`, values[i]!);
    }
    for (let row = to.from.row; row <= to.to.row; row++) for (let column = to.from.column; column <= to.to.column; column++) {
      if (row >= from.from.row && row <= from.to.row && column >= from.from.column && column <= from.to.column) continue;
      const rr = from.from.row + ((row - from.from.row) % height + height) % height, cc = from.from.column + ((column - from.from.column) % width + width) % width, original = originals.get(`${rr}.${cc}`)!; let cell: WorkbookV3Cell = { ...original };
      if (original.formula) cell = { ...original, value: null, formula: copyWorkbookFormula(original.formula, { row: rr, column: cc }, { row, column }) };
      else if (typeof original.value === "number") {
        const vertical = height > 1 && width === 1, horizontal = width > 1 && height === 1, first = originals.get(`${from.from.row}.${from.from.column}`), second = originals.get(`${from.from.row + (vertical ? 1 : 0)}.${from.from.column + (horizontal ? 1 : 0)}`);
        if ((vertical || horizontal) && typeof first?.value === "number" && typeof second?.value === "number") cell = { ...original, value: first.value + (second.value - first.value) * (vertical ? row - from.from.row : column - from.from.column) };
      }
      edits.push({ sheetId, row, column, cell });
    }
    await this.session.setCells(edits); this.surface.invalidate(); await this.surface.settled();
  }
  async reviewBranch(branchId: `sug:${string}`, accept: boolean, hunkId?: string): Promise<void> { if (this.mode !== "edit") return; if (hunkId) await (accept ? this.session.acceptHunk(branchId, hunkId) : this.session.rejectHunk(branchId, hunkId)); else await (accept ? this.session.acceptBranch(branchId) : this.session.rejectBranch(branchId)); }
  async revertAgentRun(agentRunId: string): Promise<void> { if (this.mode === "edit") await this.session.revertAgentRun(agentRunId); }
  private renderReview(): void {
    if (this.disposed) return;
    const ops = this.session.suggestions(), branches = [...new Set(ops.map(op => op.branchId))], doc = this.element.ownerDocument;
    const selected = ordered(this.selection), hunk = branches.length ? ops.find(op => { if (op.payload.kind !== "map-set" || op.payload.key !== "cell") return false; const value = op.payload.value as unknown as { sheetId: string; row: number; column: number }; return value.sheetId === this.surface.sheetId && value.row >= selected.from.row && value.row <= selected.to.row && value.column >= selected.from.column && value.column <= selected.to.column; }) : undefined;
    const hunkId = hunk ? `${hunk.opId.actor}:${hunk.opId.seq}` : "";
    this.surface.setSuggestions(ops);
    const signature = JSON.stringify([this.mode, branches, hunkId, this.surface.sheetId]);
    if (signature === this.reviewSignature) return;
    this.reviewSignature = signature;
    const oldBranch = this.review.querySelector<HTMLInputElement>("[data-workbook-branch]")?.value, oldRun = this.review.querySelector<HTMLInputElement>("[data-workbook-run]")?.value ?? "";
    this.review.replaceChildren();
    const button = (label: string, action: () => Promise<void>): void => { const element = doc.createElement("button"); element.textContent = label; element.disabled = this.mode !== "edit"; element.onclick = () => { void action().catch(error => this.options.onError?.(error)); }; this.review.append(element); };
    if (branches.length) {
      const branch = doc.createElement("input"); branch.dataset.workbookBranch = ""; branch.setAttribute("aria-label", "建议分支"); branch.style.width = "110px"; branch.value = oldBranch && branches.includes(oldBranch as BranchId) ? oldBranch : branches[0]!; this.review.append(branch);
      button("下一支", async () => { branch.value = branches[(branches.indexOf(branch.value as BranchId) + 1) % branches.length]!; });
      button("接受整支", () => this.reviewBranch(branch.value as `sug:${string}`, true)); button("拒绝整支", () => this.reviewBranch(branch.value as `sug:${string}`, false));
      if (hunk) { button("接受当前格", () => this.reviewBranch(hunk.branchId as `sug:${string}`, true, hunkId)); button("拒绝当前格", () => this.reviewBranch(hunk.branchId as `sug:${string}`, false, hunkId)); }
    }
    const run = doc.createElement("input"); run.dataset.workbookRun = ""; run.setAttribute("aria-label", "撤回 Agent 任务ID"); run.placeholder = "Agent 任务ID"; run.style.width = "110px"; run.value = oldRun; this.review.append(run); button("撤回任务", () => this.revertAgentRun(run.value));
  }
  private openFilter(column: number): void {
    if (this.mode !== "edit") return; this.surface.element.querySelector("[data-workbook-filter]")?.remove(); const doc = this.element.ownerDocument, popup = doc.createElement("div"); popup.dataset.workbookFilter = ""; popup.style.cssText = "position:absolute;right:18px;top:28px;z-index:5;background:white;border:1px solid #bbc4cf;padding:8px;display:flex;gap:4px";
    const input = doc.createElement("input"); input.setAttribute("aria-label", "筛选值"); const button = (label: string, action: () => Promise<unknown>): void => { const element = doc.createElement("button"); element.textContent = label; element.onclick = () => { void action().then(() => popup.remove()).catch(error => this.options.onError?.(error)); }; popup.append(element); };
    popup.append(input); button("筛选", () => this.session.filterRows(this.surface.sheetId, column, { operator: "eq", value: cellInput(input.value).value })); button("清除", () => this.session.clearFilter(this.surface.sheetId));
    for (const [label, descending] of [["升序", false], ["降序", true]] as const) button(label, async () => { const sheet = this.session.getStyles().workbook.sheets.find(sheet => sheet.sheetId === this.surface.sheetId)!, metadata = sheet.metadata as unknown as { autoFilter?: { range: WorkbookCanvasSelection } }, range = metadata?.autoFilter?.range ?? ordered(this.selection); await this.session.sortRange({ sheetId: sheet.sheetId, ...range, from: { ...range.from, row: metadata?.autoFilter ? range.from.row + 1 : range.from.row } }, column, descending); });
    button("关闭", async () => {}); this.surface.element.append(popup); input.focus();
  }
  async settled(): Promise<void> { await this.ready; await this.queue; await this.surface.settled(); }
  async dispose(): Promise<void> { if (this.disposed) return; this.disposed = true; this.clipboardToken++; if (this.presenceTimer !== undefined) { this.element.ownerDocument.defaultView!.clearTimeout(this.presenceTimer); this.presenceTimer = undefined; } this.cancelEdit(); this.cleanup.splice(0).forEach(fn => fn()); this.peers.clear(); this.review.replaceChildren(); this.surface.dispose(); this.element.replaceChildren(); this.element.remove(); if (this.options.disposeSession) await this.session.dispose(); }
}
export function mountWorkbookV3Editor(container: HTMLElement, session: WorkbookKernelSession, options?: WorkbookV3EditorOptions): WorkbookV3Editor { return new WorkbookV3Editor(container, session, options); }
