import { clipboardRasters } from "./clipboard-images.js";
import { bindWordMargin, wordMarginPage } from "./line-selection.js";
import { wordParagraphContentEnd } from "@doffi/core";
import { parseWordV3Clipboard, wordV3ClipboardContent, wordV3ClipboardHtml } from "./clipboard.js";
import type { WordV3PasteData } from "./clipboard.js";
import type { WordClipboardContent, WordPasteMode, WordKernelSession, WordFormat } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { wordV3DomBoundary, wordV3DomPage, wordV3DomPoint, wordV3NativeSelection, type WordV3Point, WordV3Selection } from "./selection.js";
import type { WordV3Commands } from "./commands.js";
import { wordV3SelectionFormat, wordV3TableContext, wordV3TableCells, wordV3ListState } from "./state.js";
import type { WordV3Pins } from "./table-resize.js";
export interface WordV3InputHost {
  readonly session: WordKernelSession; readonly canvas: VirtualizedWordCanvas; readonly selection: WordV3Selection; readonly pins: WordV3Pins;
  readonly editable: boolean;
  readonly commands: WordV3Commands;
  compositionChanged(): void;
  readonly typingFormat?: WordFormat | undefined;
  advanceTyping?(point: WordV3Point): void;
  clearTypingFormat?(): void;
  run<T>(work: () => Promise<T>): Promise<T>;
  changedSelection(): void;
  toggleMark(key: "bold" | "italic" | "underline"): Promise<void>;
  request?(request: "link" | "find" | "replace" | "print" | "goto" | "font" | "paste-special"): void;
  refresh(): Promise<void>;
  error(error: unknown): void;
}
interface PendingSelection { readonly selection: WordV3Selection; readonly page: number | undefined }
type NativeEndpoints = Pick<Selection, "anchorNode" | "anchorOffset" | "focusNode" | "focusOffset">;
interface NativeSegment { readonly point: WordV3Point; readonly element: HTMLElement; readonly before: string; readonly from: number; readonly to: number; readonly pageIndex?: number }
/** Events never mutate a second document model: native DOM is a transient IME buffer. */
export class WordV3Input {
  private readonly unsubs: (() => void)[] = [];
  private segment: NativeSegment | undefined;
  private composition: NativeSegment | undefined;
  private endingComposition = false;
  private compositionActive = false;
  private disposed = false;
  private selectionSuspensions = 0;
  private pendingPlainTextPasteUntil = 0;
  private suspendedNative: NativeEndpoints | undefined;
  private pendingSelection: PendingSelection | undefined;
  private inputPoint: WordV3Point | undefined;
  private rememberNative(native: Selection | null): void {
    this.suspendedNative = native ? { anchorNode: native.anchorNode, anchorOffset: native.anchorOffset, focusNode: native.focusNode, focusOffset: native.focusOffset } : undefined;
  }
  suspendSelection(): () => void {
    if (!this.selectionSuspensions) this.rememberNative(wordV3NativeSelection(this.host.canvas.stage));
    this.selectionSuspensions++;
    return () => {
      this.selectionSuspensions--;
      if (!this.selectionSuspensions) {
        this.suspendedNative = undefined;
        this.inputPoint = undefined;
        if (this.pendingSelection) this.applyPending(this.pendingSelection);
      }
    };
  }
  constructor(readonly host: WordV3InputHost) {
    const stage = host.canvas.stage, doc = stage.ownerDocument;
    const listen = (target: EventTarget, name: string, callback: EventListener): void => { target.addEventListener(name, callback); this.unsubs.push(() => target.removeEventListener(name, callback)); };
    listen(stage, "beforeinput", event => this.beforeInput(event as InputEvent));
    listen(stage, "input", () => this.input());
    listen(stage, "compositionstart", () => this.startComposition());
    listen(stage, "compositionend", () => this.endComposition());
    listen(stage, "keydown", event => this.keydown(event as KeyboardEvent));
    listen(stage, "pointerup", () => { if(host.editable && !this.composing && host.commands.formatPainterMode!=="off") {this.capture();void host.commands.applyFormatPainter().then(()=>host.changedSelection(),error=>host.error(error));} });
    this.unsubs.push(bindWordMargin(stage, host.selection, () => !this.composing, () => { this.restore(); host.changedSelection(); }, error => host.error(error)));
    listen(stage, "pointerdown", event => this.pointerdown(event as PointerEvent));
    listen(stage, "focusout", event => { if (!stage.contains((event as FocusEvent).relatedTarget as Node | null)) host.pins.release("focus"); });
    listen(doc, "selectionchange", () => { if (!this.composing && this.capture()) host.changedSelection(); });
    listen(stage, "copy", event => this.clipboard(event as ClipboardEvent, false));
    listen(stage, "cut", event => this.clipboard(event as ClipboardEvent, true));
    listen(stage, "paste", event => {
      const e = event as ClipboardEvent; e.preventDefault();
      const plain = this.pendingPlainTextPasteUntil >= Date.now(); this.pendingPlainTextPasteUntil = 0;
      if (!host.editable || this.composing) return; this.capture();
      const text = e.clipboardData?.getData("text/plain") ?? "";
      const data = plain ? { text } : { text,html:e.clipboardData?.getData("text/html")??"",images:Array.from(e.clipboardData?.files??[]) };
      this.execute(() => this.paste(data, plain ? "plainText" : "keepSource"));
    });
  }
  get composing(): boolean { return this.compositionActive || !!this.composition || this.endingComposition; }
  private applyPending(pending: PendingSelection): void {
    if (this.pendingSelection === pending) this.pendingSelection = undefined;
    try {
      const range = pending.selection.range!;
      this.host.selection.set(range.anchor, range.focus);
      if (this.host.editable) this.host.pins.pin("focus", range.focus, pending.page);
    } finally { pending.selection.clear(); }
  }
  private execute(work: () => Promise<unknown>): void {
    // A new caret chosen while an earlier command is repainting belongs to
    // this queued edit. The earlier restore must not consume or overwrite it.
    const pending = this.pendingSelection; this.pendingSelection = undefined;
    const task = this.host.run(pending ? () => { this.applyPending(pending); return work(); } : work);
    void task.catch(error => { pending?.selection.clear(); this.host.error(error); });
  }
  capture(): boolean {
    const stage = this.host.canvas.stage, native = wordV3NativeSelection(stage);
    const root = stage.getRootNode() as ShadowRoot;
    if (!native || root.activeElement !== stage && !stage.contains(root.activeElement)) return false;
    if (this.selectionSuspensions) {
      const previous = this.suspendedNative;
      // Rapid typing sees the old DOM until the previous refresh finishes.
      // Ignore that unchanged caret and the container boundaries exposed by
      // detached pages. Keep only a new, explicit source selection.
      if (previous && previous.anchorNode === native.anchorNode && previous.anchorOffset === native.anchorOffset &&
          previous.focusNode === native.focusNode && previous.focusOffset === native.focusOffset) return false;
      if (!native.anchorNode?.parentElement?.closest("[data-word-source-node]") ||
          !native.focusNode?.parentElement?.closest("[data-word-source-node]")) return false;
    }
    const anchor = wordV3DomPoint(stage, native.anchorNode, native.anchorOffset), focus = wordV3DomPoint(stage, native.focusNode, native.focusOffset);
    if (!anchor || !focus) return false;
    if (this.selectionSuspensions) {
      const valid = (point: WordV3Point): boolean => point.offset <= (this.host.session.getChunk(point.chunkId)?.nodes.get(point.nodeId)?.text?.length ?? -1);
      if (!valid(anchor) || !valid(focus)) return false;
      const selection = this.pendingSelection?.selection ?? new WordV3Selection(this.host.session);
      selection.set(anchor, focus);
      this.pendingSelection = { selection, page: wordV3DomPage(native.focusNode) };
      this.rememberNative(native);
      return false;
    }
    this.host.selection.set(anchor, focus); if (this.host.editable) this.host.pins.pin("focus", focus, wordV3DomPage(native.focusNode)); return true;
  }
  restore(): void {
    if (this.pendingSelection && !this.composing) this.applyPending(this.pendingSelection);
    const range = this.host.selection.range; if (!range || this.composing) return;
    const anchor = wordV3DomBoundary(this.host.canvas.stage, range.anchor, this.host.pins.pageForPoint(range.anchor)), focus = wordV3DomBoundary(this.host.canvas.stage, range.focus, this.host.pins.pageForPoint(range.focus));
    const native = wordV3NativeSelection(this.host.canvas.stage);
    if (!native) return;
    if (anchor && focus) native.setBaseAndExtent(anchor.node, anchor.offset, focus.node, focus.offset);
    // A virtual range may span an unmounted endpoint. An older native caret is
    // not its DOM projection and must not overwrite it on selectionchange.
    else native.removeAllRanges();
    if (this.selectionSuspensions) this.rememberNative(native);
  }
  /** Only the current committed input can scroll a mounted caret. Undo, remote
   * edits, large logical selections and later paints have no input point. */
  revealInputCaret(point: WordV3Point, boundary: { node: Node; offset: number }): boolean {
    const typed = this.inputPoint;
    if (!typed || this.composing || typed.nodeId !== point.nodeId || typed.chunkId !== point.chunkId || typed.offset !== point.offset) return false;
    const { stage, element } = this.host.canvas;
    const caret = stage.ownerDocument.createRange();
    caret.setStart(boundary.node, boundary.offset); caret.collapse(true);
    // A run styled as display:contents has no box. The native caret does.
    const rect = caret.getBoundingClientRect(), box = element.getBoundingClientRect();
    if (!rect.height) return false;
    const top = box.top + element.clientTop, bottom = top + element.clientHeight;
    const left = box.left + element.clientLeft, right = left + element.clientWidth;
    const dy = rect.top < top ? rect.top - top - rect.height : rect.bottom > bottom ? rect.bottom - bottom + rect.height : 0;
    const dx = rect.left < left ? rect.left - left - rect.height : rect.right > right ? rect.right - right + rect.height : 0;
    if (dy) element.scrollTop += dy;
    if (dx) element.scrollLeft += dx;
    return !!(dx || dy);
  }
  private nativeSegment(): NativeSegment | undefined {
    this.capture();
    if (this.pendingSelection) this.applyPending(this.pendingSelection);
    const point = this.host.selection.range?.focus; if (!point) return undefined;
    const boundary = wordV3DomBoundary(this.host.canvas.stage, point, this.host.pins.pageForPoint(point)), parent = boundary?.node.nodeType === 1 ? boundary.node as HTMLElement : boundary?.node.parentElement;
    const element = parent?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li,blockquote"); if (!element) return undefined;
    const spans = [...element.querySelectorAll<HTMLElement>("[data-word-source-node]")].filter(e => e.dataset.wordSourceNode === point.nodeId), from = Math.min(point.offset, ...spans.map(e => Number(e.dataset.wordFrom))), to = Math.max(point.offset, ...spans.map(e => Number(e.dataset.wordTo)));
    const node = this.host.session.getChunk(point.chunkId)?.nodes.get(point.nodeId); if (!node) return undefined;
    return { point, element, from, to, before: node.text!.slice(from, to), ...(wordV3DomPage(element) === undefined ? {} : { pageIndex: wordV3DomPage(element)! }) };
  }
  private startComposition(): void {
    if (!this.host.editable) return;
    this.composition = this.nativeSegment(); this.compositionActive = true; this.segment = undefined;
    if (this.composition) this.host.pins.pin("composition", this.composition.point, this.composition.pageIndex);
    this.host.compositionChanged();
  }
  private endComposition(): void {
    const segment = this.composition; this.compositionActive = false; if (!segment) { this.host.compositionChanged(); return; }
    this.composition = undefined; this.endingComposition = true;
    this.execute(async () => {
      try { await this.reconcile(segment); } finally { this.endingComposition = false; this.host.pins.release("composition"); this.host.compositionChanged(); }
    });
  }
  private async reconcile(segment: NativeSegment): Promise<void> {
    if (this.disposed || !segment.element.isConnected) return;
    const source = this.host.session.getChunk(segment.point.chunkId)?.nodes.get(segment.point.nodeId);
    const extract = (node: Node): string => {
      if (node.nodeType === 3) return node.textContent ?? "";
      if (node.nodeType !== 1) return "";
      const element = node as HTMLElement;
      if (element.dataset.wordSourceNode) {
        if (element.dataset.wordSourceNode !== segment.point.nodeId) return "";
        const from = Number(element.dataset.wordFrom), to = Number(element.dataset.wordTo);
        if (source?.runs?.some(run => run.embed && run.from <= from && run.to >= to)) return source.text!.slice(from, to);
      }
      return [...node.childNodes].map(extract).join("");
    };
    const after = extract(segment.element), before = segment.before;
    if (after === before) return;
    let left = 0, right = 0;
    while (left < before.length && left < after.length && before[left] === after[left]) left++;
    // Never split a UTF-16 surrogate pair in the common prefix/suffix.
    if (left && left < before.length && /[\uDC00-\uDFFF]/.test(before[left]!)) left--;
    while (right < before.length - left && right < after.length - left && before[before.length - 1 - right] === after[after.length - 1 - right]) right++;
    if (right && /[\uDC00-\uDFFF]/.test(before[before.length - right]!)) right--;
    const format = this.host.typingFormat;
    await this.host.session.replaceText(segment.point, segment.from + left, segment.to - right, after.slice(left, after.length - right), format ? { format } : {});
    const point = { ...segment.point, offset: segment.from + after.length - right }; this.host.selection.set(point); if (format) this.host.advanceTyping?.(point);
    if (!this.composing) this.inputPoint = point;
  }
  private input(): void {
    if (!this.host.editable || this.composing) return;
    const segment = this.segment; this.segment = undefined;
    if (segment) this.execute(() => this.reconcile(segment));
  }
  private beforeInput(event: InputEvent): void {
    if (!this.host.editable) { event.preventDefault(); return; }
    if (this.composing || event.isComposing) return;
    this.capture();
    const kind = event.inputType;
    if (kind === "insertFromPaste") { event.preventDefault(); return; }
    if (kind === "insertText" || kind === "insertReplacementText") { if (event.data !== null) { event.preventDefault(); this.execute(() => this.replace(event.data!)); } else this.segment = this.nativeSegment(); }
    else if (kind === "insertParagraph" || kind === "insertLineBreak") { event.preventDefault(); this.execute(() => this.split()); }
    else if (kind === "deleteContentBackward" || kind === "deleteContentForward" || kind === "deleteByCut") { event.preventDefault(); this.execute(() => this.remove(kind === "deleteContentBackward")); }
    else if (kind === "historyUndo" || kind === "historyRedo") { event.preventDefault(); this.execute(() => kind === "historyUndo" ? this.host.session.undo() : this.host.session.redo()); }
    else if (kind === "formatBold" || kind === "formatItalic" || kind === "formatUnderline") {
      event.preventDefault();
      const key = kind === "formatBold" ? "bold" : kind === "formatItalic" ? "italic" : "underline";
      void this.host.toggleMark(key).catch(error => this.host.error(error));
    }
    else if (kind.startsWith("format") || kind.startsWith("insertOrdered") || kind.startsWith("insertUnordered")) { event.preventDefault(); this.host.error(new Error("Use a Word semantic formatting or numbering command for this input type.")); }
    else this.segment = this.nativeSegment();
  }
  private async replace(text: string): Promise<void> {
    const ordered = this.host.selection.ordered(); if (!ordered) return;
    const [from, to] = ordered;
    const format = this.host.typingFormat;
    if (from.chunkId === to.chunkId && from.nodeId === to.nodeId) await this.host.session.replaceText(from, from.offset, to.offset, text, format ? { format } : {});
    else await this.host.selection.replace(text);
    const node = this.host.session.getChunk(from.chunkId)?.nodes.get(from.nodeId);
    const point = { ...from, offset: Math.min(from.offset + text.length, node ? wordParagraphContentEnd(node) : from.offset + text.length) }; this.host.selection.set(point); if (format) this.host.advanceTyping?.(point);
    if (text) this.inputPoint = point;
  }
  private async split(): Promise<void> {
    const ordered = this.host.selection.ordered(); if (!ordered) return;
    if (this.host.selection.compare(ordered[0], ordered[1])) await this.host.selection.delete();
    const format = this.host.typingFormat, point = this.host.selection.range!.focus, id = await this.host.session.splitParagraph(point, point.offset);
    const next = { chunkId: point.chunkId, nodeId: id, offset: 0 }; this.host.selection.set(next); if (format) this.host.advanceTyping?.(next);
    this.inputPoint = next;
    this.host.pins.release("focus");
  }
  private async adjacent(point: WordV3Point, backward: boolean): Promise<WordV3Point | undefined> {
    const descriptors = this.host.session.getStyles().word.chunks.filter(d => d.sectionIndex !== undefined), start = descriptors.findIndex(d => d.chunkId === point.chunkId);
    for (let i = start; i >= 0 && i < descriptors.length; i += backward ? -1 : 1) {
      const id = descriptors[i]!.chunkId; await this.host.session.ensureChunksLoaded([id]);
      const nodes = [...this.host.session.getChunk(id)!.nodes.values()].filter(n => n.text !== undefined);
      const index = i === start ? nodes.findIndex(n => n.nodeId === point.nodeId) + (backward ? -1 : 1) : backward ? nodes.length - 1 : 0, node = nodes[index];
      if (node) return { chunkId: id, nodeId: node.nodeId, offset: backward ? node.text!.length : 0 };
    }
    return undefined;
  }
  private async remove(backward: boolean): Promise<void> {
    const ordered = this.host.selection.ordered(); if (!ordered) return;
    if (this.host.selection.compare(ordered[0], ordered[1])) { await this.host.selection.delete(); return; }
    const point = ordered[0], node = await this.host.session.readParagraph(point), length = node.text!.length;
    if (backward && point.offset > 0 || !backward && point.offset < length) {
      let from = backward ? point.offset - 1 : point.offset, to = backward ? point.offset : point.offset + 1;
      if (backward && from > 0 && /[\uDC00-\uDFFF]/.test(node.text![from]!)) from--;
      if (!backward && to < length && /[\uD800-\uDBFF]/.test(node.text![to - 1]!)) to++;
      await this.host.session.deleteText(point, from, to); this.host.selection.set({ ...point, offset: from });
    } else {
      const other = await this.adjacent(point, backward); if (!other) return;
      await this.host.session.mergeParagraphs(backward ? other : point, backward ? point : other);
      this.host.selection.set(backward ? other : point); this.host.pins.release("focus");
    }
  }
  private keydown(event: KeyboardEvent): void {
    if (["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown", "Home", "End", "PageUp", "PageDown"].includes(event.key)) this.host.clearTypingFormat?.();
    if (this.composing || event.isComposing || event.keyCode === 229) return;
    const modifier = event.metaKey || event.ctrlKey, key = event.key.toLowerCase();
    const invoke = (work: () => Promise<unknown>): void => { event.preventDefault(); this.capture(); void work().catch(error => this.host.error(error)); };
    const commands = this.host.commands;
    if (event.key === "Escape") { this.host.commands.setFormatPainter("off"); this.host.changedSelection(); return; }
    if (this.host.editable && modifier && !event.altKey && !event.shiftKey && key === "d") {event.preventDefault();this.host.request?.("font");}
    else if (this.host.editable && modifier && event.altKey && key === "v") {event.preventDefault();this.host.request?.("paste-special");}
    else if (this.host.editable && event.key === "Tab") {event.preventDefault();this.capture();this.execute(async()=>{const context=this.host.selection.range?.focus;if(!context)return;const cell=wordV3TableContext(this.host.session,context);if(cell){const table=this.host.session.getChunk(cell.chunkId)?.nodes.get(cell.tableId),cells=table?wordV3TableCells(table).cells:[],at=cells.findIndex(c=>c.node.nodeId===cell.cellNodeId),next=cells[at+(event.shiftKey?-1:1)];if(next){const find=(node:import("@doffi/core").WordNodeView):import("@doffi/core").WordNodeView|undefined=>node.text!==undefined?node:node.children.map(find).find(Boolean);const paragraph=find(next.node);if(paragraph){this.host.selection.set({chunkId:cell.chunkId,nodeId:paragraph.nodeId,offset:0});this.host.changedSelection();this.restore();}}return;}const node=this.host.session.getChunk(context.chunkId)?.nodes.get(context.nodeId),list=node?wordV3ListState(this.host.session,node):undefined;if(context.offset===0&&list?.numberingId){await this.host.session.setListNumbering(await this.host.commands.paragraphTargets(),list.numberingId,Math.max(0,Math.min(8,list.level+(event.shiftKey?-1:1))));return;}await this.host.session.insertTab(context,context.offset);this.host.selection.set({...context,offset:context.offset+1});this.host.changedSelection();});}
    else if (modifier && !event.altKey && !event.shiftKey && (key === "p" || key === "g")) { event.preventDefault(); this.host.request?.(key === "p" ? "print" : "goto"); }
    else if (this.host.editable && modifier && event.key === "Enter") invoke(() => commands.insertPageBreak());
    else if (this.host.editable && modifier && !event.altKey && ["e", "l", "r", "j"].includes(key)) invoke(() => commands.setParagraphProperties({ align: key === "e" ? "center" : key === "l" ? "left" : key === "r" ? "right" : "justify" }));
    else if (this.host.editable && modifier && ["[", "]"].includes(key)) invoke(() => {
      const pending = this.host.typingFormat, raw = pending && Object.prototype.hasOwnProperty.call(pending, "fontSize") ? pending.fontSize : wordV3SelectionFormat(this.host.session, this.host.selection.range)?.fontSize;
      const size = typeof raw === "number" ? raw : raw ? parseFloat(raw) * (/px$/i.test(raw) ? .75 : 1) : 12;
      return commands.setFontSize(Math.min(1638, Math.max(1, (Number.isFinite(size) ? size : 12) + (key === "]" ? 1 : -1))));
    });
    else if (this.host.editable && modifier && event.altKey && !event.shiftKey && (["1", "2", "3"].includes(key) || /^Digit[123]$/.test(event.code))) invoke(() => commands.setParagraphStyle("Heading" + (/^Digit[123]$/.test(event.code) ? event.code.slice(-1) : key)));
    else if (this.host.editable && modifier && event.shiftKey && key === "n") invoke(() => commands.setParagraphStyle(this.host.session.getStyles().word.metadata.word?.styles.find(style => style.default && style.kind === "paragraph")?.styleId ?? "Normal"));
    else if (this.host.editable && modifier && !event.altKey && ["1", "2", "5"].includes(key)) invoke(() => commands.setParagraphProperties({ lineHeight: key === "5" ? 1.5 : Number(key) }));
    else if (this.host.editable && modifier && !event.altKey && event.shiftKey && key === "c") { event.preventDefault(); this.capture(); commands.copyKeyboardFormat(); }
    else if (modifier && key === "v" && event.shiftKey) { if (this.host.editable && commands.hasKeyboardFormat) { this.pendingPlainTextPasteUntil=0; invoke(() => commands.pasteKeyboardFormat()); } else this.pendingPlainTextPasteUntil = Date.now() + 500; }
    else if (modifier && (key === "f" || key === "h" || this.host.editable && key === "k")) { event.preventDefault(); this.host.request?.(key === "k" ? "link" : key === "h" ? "replace" : "find"); }
    else if (this.host.editable && modifier && ["b", "i", "u"].includes(key)) {
      event.preventDefault(); this.capture();
      void this.host.toggleMark(key === "b" ? "bold" : key === "i" ? "italic" : "underline").catch(error => this.host.error(error));
    }
    else if (modifier && key === "a") { event.preventDefault(); this.execute(async () => { await this.host.selection.selectAll(); this.host.changedSelection(); this.restore(); }); }
    else if (this.host.editable && modifier && (key === "z" || key === "y")) { event.preventDefault(); this.execute(() => key === "y" || event.shiftKey ? this.host.session.redo() : this.host.session.undo()); }
    else if (this.host.editable && event.key === "Enter") { event.preventDefault(); this.capture(); this.execute(() => this.split()); }
    else if (this.host.editable && (event.key === "Backspace" || event.key === "Delete")) { event.preventDefault(); this.capture(); this.execute(() => this.remove(event.key === "Backspace")); }
  }
  private pointerdown(event: PointerEvent): void {
    if (wordMarginPage(event)) return;
    this.host.clearTypingFormat?.();
    const target = (event.composedPath()[0] as Node), native = wordV3NativeSelection(this.host.canvas.stage);
    if (!this.host.canvas.stage.contains(target)) return;
    const view = this.host.canvas.stage.ownerDocument as Document & { caretRangeFromPoint?(x: number, y: number): Range | null; caretPositionFromPoint?(x: number, y: number): { offsetNode: Node; offset: number } | null };
    const hit = view.caretRangeFromPoint?.(event.clientX, event.clientY), position = view.caretPositionFromPoint?.(event.clientX, event.clientY);
    let point = wordV3DomPoint(this.host.canvas.stage, hit?.startContainer ?? position?.offsetNode ?? native?.focusNode ?? target, hit?.startOffset ?? position?.offset ?? native?.focusOffset ?? 0);
    if (!point) {
      const element = target.nodeType === 1 ? target as Element : target.parentElement, span = element?.closest<HTMLElement>("[data-word-source-node]");
      if (span) {
        const walker = view.createTreeWalker(span, 4);
        let distance = Infinity;
        for (let text = walker.nextNode(); text; text = walker.nextNode()) for (let offset = 0; offset <= text.textContent!.length; offset++) {
          const probe = view.createRange(); probe.setStart(text, offset); probe.collapse(true); const rect = probe.getClientRects()[0]; if (!rect) continue;
          const next = Math.abs(event.clientX - rect.left) + Math.abs(event.clientY - (rect.top + rect.height / 2)) * 2;
          if (next < distance) { distance = next; point = wordV3DomPoint(this.host.canvas.stage, text, offset); }
        }
      }
    }
    if (!point) return;
    if (event.shiftKey && this.host.selection.range) { event.preventDefault(); this.host.selection.extend(point); this.host.changedSelection(); }
    else { this.host.selection.set(point); if (this.host.editable) this.host.pins.pin("focus", point, wordV3DomPage(target)); }
  }
  private clipboard(event: ClipboardEvent, cut: boolean): void {
    if (cut && !this.host.editable) { event.preventDefault(); return; }
    if (!this.host.selection.range || this.composing) return;
    event.preventDefault();
    const prepared = this.host.selection.clipboardText();
    if (prepared !== undefined && event.clipboardData) {
      event.clipboardData.setData("text/plain", prepared);
      const content = wordV3ClipboardContent(this.host.session, this.host.selection);
      if (content) event.clipboardData.setData("text/html", wordV3ClipboardHtml(content));
      if (cut) this.execute(() => this.host.selection.delete());
      return;
    }
    this.execute(async () => {
      const text = await this.host.selection.text(), document = this.host.canvas.element.ownerDocument;
      // Legacy synchronous copy remains available in LAN HTTP. A temporary
      // textarea carries plain text only and is removed before returning.
      const textarea = document.createElement("textarea"); textarea.value = text;
      textarea.style.cssText = "position:fixed;left:-10000px;top:0"; document.body.append(textarea);
      try { textarea.select(); if (!document.execCommand("copy")) throw new Error("Clipboard access requires a new user copy gesture after the range finishes loading."); }
      finally { textarea.remove(); this.restore(); }
      if (cut) await this.host.selection.delete();
    });
  }

  async paste(data: WordV3PasteData | WordClipboardContent | string, mode: WordPasteMode = "keepSource"): Promise<void> {
    if (!this.host.editable) throw new Error("Word paste requires edit mode.");
    if (this.composing) throw new Error("Finish IME composition before pasting.");
    const range = this.host.selection.range; if (!range) return;
    const files = mode !== "plainText" && typeof data === "object" && "images" in data ? data.images : undefined;
    const images = files?.length ? await clipboardRasters(files) : [];
    if (this.disposed || !this.host.editable || this.composing) return;
    const content = parseWordV3Clipboard(data, this.host.canvas.stage.ownerDocument,images);
    const point = await this.host.session.pasteContent(range, content, { mode });
    this.host.selection.set(point); this.host.pins.release("focus"); this.host.changedSelection();
  }

  dispose(): void { this.disposed = true; this.suspendedNative = undefined; this.pendingSelection?.selection.clear(); this.pendingSelection = undefined; this.segment = undefined; this.composition = undefined; this.compositionActive = false; this.endingComposition = false; for (const unsub of this.unsubs) unsub(); this.host.pins.release("composition"); this.host.pins.release("focus"); }
}
