import { DocumentError, SlideTextIndex, isDocumentTextBoundary } from "@doffi/core";
import type { ItemId, PresentationAtomicEdit, PresentationKernelSession, PresentationNodeTarget, PresentationTextFormat, SlideChunkView, SlideNodeView } from "@doffi/core";
import { presentationV3ReadTextFormat } from "./state.js";
import type { PresentationV3TextFormatState } from "./state.js";
export interface PresentationTextInputOptions { readonly onSelectionChange?: () => void; readonly onCommit?: () => void; readonly onError?: (error: unknown) => void; readonly onClose?: () => void; readonly onCompositionEnd?: () => void }
export interface PresentationTextSelection { readonly from: number; readonly to: number }
function contentText(root: HTMLElement): string {
  const read = (node: Node): string => {
    if (node.nodeType === 3) return node.textContent ?? "";
    if (node.nodeType !== 1) return "";
    const element = node as HTMLElement;
    if (element.tagName === "BR") return "\n";
    return [...element.childNodes].map(read).join("") + (element.tagName === "DIV" && element !== root && !element.dataset.nodeId && element.nextSibling ? "\n" : "");
  };
  return read(root).replace(/\r\n?/g, "\n");
}
function diff(before: string, after: string): { from: number; to: number; text: string } {
  let from = 0, to = before.length, end = after.length;
  while (from < Math.min(to, end) && before[from] === after[from]) from++;
  while (to > from && end > from && before[to - 1] === after[end - 1]) { to--; end--; }
  while (from > 0 && (!isDocumentTextBoundary(before, from) || !isDocumentTextBoundary(after, from))) from--;
  while (to < before.length && !isDocumentTextBoundary(before, to)) to++;
  while (end < after.length && !isDocumentTextBoundary(after, end)) end++;
  return { from, to, text: after.slice(from, end) };
}
const key = (id: ItemId): string => id.actor + ":" + id.seq;
/** A transient native input buffer. All authoritative text and formatting goes
 * through the Session; permanent identities map edits past concurrent inserts. */
export class PresentationV3TextInput {
  private readonly off: (() => void)[] = [];
  private composing = false;
  private closed = false;
  private queue = Promise.resolve();
  private formatQueue = Promise.resolve();
  private base = "";
  private observedBuffer = "";
  private bufferEpoch = 0;
  private pendingHistory = 0;
  private needsReconcile = false;
  private items: readonly ItemId[] = [];
  constructor(readonly element: HTMLElement, readonly session: PresentationKernelSession, readonly target: PresentationNodeTarget, readonly options: PresentationTextInputOptions = {}) {
    this.base = this.node().text ?? ""; this.observedBuffer = this.base; this.items = this.identities(); element.contentEditable = "true"; element.spellcheck = false; element.dataset.presentationEditing = "true"; element.style.outline = "1px solid #2563eb";
    const start = (): void => { this.bufferEpoch++; this.composing = true; this.options.onSelectionChange?.(); };
    const end = (): void => { this.composing = false; this.capture(true); void this.queue.then(() => this.options.onCompositionEnd?.()).catch(error => this.options.onError?.(error)); };
    const input = (event: Event): void => { if (!this.composing && !(event as InputEvent).isComposing) this.capture(true); };
    const keydown = (event: KeyboardEvent): void => { event.stopPropagation(); if ((event.ctrlKey || event.metaKey) && ["z", "y"].includes(event.key.toLowerCase()) && !this.composing) { event.preventDefault(); void this.history(event.key.toLowerCase() === "y" || event.shiftKey); return; } if (event.key === "Escape" && !this.composing) { event.preventDefault(); void this.finish(); } if ((event.ctrlKey || event.metaKey) && ["b", "i", "u"].includes(event.key.toLowerCase())) { event.preventDefault(); const field = event.key.toLowerCase() === "b" ? "bold" : event.key.toLowerCase() === "i" ? "italic" : "underline"; void this.toggleFormat(field).catch(error => this.options.onError?.(error)); } };
    const paste = (event: ClipboardEvent): void => { const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); const selection = this.selection(); this.replaceNative(selection, text); this.capture(true); };
    this.listen("compositionstart", start); this.listen("compositionend", end); this.listen("input", input); this.listen("keydown", keydown); this.listen("paste", paste);
    const selectionChanged = (): void => { if (!this.closed) this.options.onSelectionChange?.(); };
    element.ownerDocument.addEventListener("selectionchange", selectionChanged);
    this.off.push(() => element.ownerDocument.removeEventListener("selectionchange", selectionChanged));
    const root = element.getRootNode();
    if (root !== element.ownerDocument) { root.addEventListener("selectionchange", selectionChanged); this.off.push(() => root.removeEventListener("selectionchange", selectionChanged)); }
    element.focus();
  }
  private listen<T extends keyof HTMLElementEventMap>(name: T, listener: (event: HTMLElementEventMap[T]) => void): void { this.element.addEventListener(name, listener as EventListener); this.off.push(() => this.element.removeEventListener(name, listener as EventListener)); }
  private node(): SlideNodeView { const node = this.session.getSlide(this.target.chunkId)?.nodes.get(this.target.nodeId); if (!node) throw new DocumentError("RevisionConflict", "The editing text node was removed."); return node; }
  private identities(view: SlideChunkView = this.session.getSlide(this.target.chunkId)!): readonly ItemId[] {
    const current = this.session.getSlide(this.target.chunkId);
    const index = view === current ? this.session.loadedChunk(this.target.chunkId).index : new SlideTextIndex(view.projection);
    const result: ItemId[] = [];
    const visit = (node: SlideNodeView): void => { if (node.from !== undefined && node.to !== undefined) { for (let i = node.from; i < node.to; i++) result.push(index.itemAt(i)); } else node.children.forEach(visit); }; const node = view.nodes.get(this.target.nodeId); if (!node) throw new DocumentError("RevisionConflict", "The editing text node was removed."); visit(node); return result;
  }
  private async applyMapped(build: (view: SlideChunkView, current: readonly ItemId[]) => readonly PresentationAtomicEdit[]): Promise<{ readonly before: readonly ItemId[]; readonly after: readonly ItemId[] }> {
    for (let attempt = 0; attempt < 8; attempt++) {
      const view = this.session.getSlide(this.target.chunkId);
      if (!view) throw new DocumentError("RevisionConflict", "The editing slide was removed.");
      const current = this.identities(view), commands = build(view, current);
      try {
        await this.session.applyAtomicEdits(commands, { expectedProjections: [view.projection] });
        return { before: current, after: this.identities() };
      } catch (error) {
        if (!(error instanceof DocumentError) || error.code !== "RevisionConflict" || error.message !== "Presentation projection changed before atomic commit." || attempt === 7) throw error;
      }
    }
    throw new DocumentError("RevisionConflict", "Text projection kept changing during the bounded input retries.");
  }
  private capture(native = false): void {
    if (this.closed || this.composing) return;
    if (native) this.bufferEpoch++;
    const after = contentText(this.element), epoch = this.bufferEpoch;
    if (after === this.observedBuffer && (!native || !this.pendingHistory && !this.needsReconcile)) return;
    this.observedBuffer = after;
    this.queue = this.queue.catch(() => {}).then(async () => {
      if (this.closed) return;
      if (after === this.base) { if (this.needsReconcile) this.reconcile(epoch); return; }
      const patch = diff(this.base, after), previous = this.items;
      const committed = await this.applyMapped((_view, current) => {
        const positions = new Map(current.map((id, i) => [key(id), i])), left = previous.slice(0, patch.from).reverse().find(id => positions.has(key(id))), right = previous.slice(patch.to).find(id => positions.has(key(id))), selected = previous.slice(patch.from, patch.to).map(id => positions.get(key(id))).filter((n): n is number => n !== undefined);
        const from = selected.length ? Math.min(...selected) : left && positions.has(key(left)) ? positions.get(key(left))! + 1 : right && positions.has(key(right)) ? positions.get(key(right))! : 0;
        const ranges: { from: number; to: number }[] = [];
        for (const at of selected.sort((a, b) => a - b)) { const last = ranges[ranges.length - 1]; if (last?.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
        return ranges.length <= 1 ? [{ kind: "replaceText", target: this.target, from, to: ranges[0]?.to ?? from, text: patch.text }] : [...ranges.slice().reverse().map(range => ({ kind: "replaceText" as const, target: this.target, ...range, text: "" })), ...(patch.text ? [{ kind: "replaceText" as const, target: this.target, from, to: from, text: patch.text }] : [])];
      });
      const currentIds = new Set(committed.before.map(key)), inserted = committed.after.filter(id => id.actor === this.session.options.actorId && !currentIds.has(key(id)));
      this.base = after; this.items = [...previous.slice(0, patch.from), ...inserted, ...previous.slice(patch.to)]; if (this.needsReconcile) this.reconcile(epoch); this.options.onCommit?.();
    }).catch(error => {
      this.observedBuffer = this.base;
      this.options.onError?.(error);
    });
  }
  private nativeSelection(): Selection | null {
    const root = this.element.getRootNode() as ShadowRoot & { getSelection?: () => Selection | null };
    return root.getSelection?.() ?? this.element.ownerDocument.getSelection();
  }
  getFormatState(): PresentationV3TextFormatState {
    const selected = this.selection(), view = this.session.getSlide(this.target.chunkId)!;
    return presentationV3ReadTextFormat(view, this.target.nodeId, selected.from, selected.to, node => {
      const leaf = [...this.element.querySelectorAll<HTMLElement>("[data-presentation-text-leaf]")].find(element => element.dataset.presentationTextLeaf === node.nodeId) ?? this.element;
      const style = this.element.ownerDocument.defaultView!.getComputedStyle(leaf);
      return { bold: style.fontWeight === "bold" || Number(style.fontWeight) >= 600, italic: style.fontStyle === "italic" || style.fontStyle === "oblique", underline: style.textDecorationLine.split(" ").includes("underline") };
    });
  }
  toggleFormat(field: "bold" | "italic" | "underline"): Promise<void> {
    const work = this.formatQueue.catch(() => {}).then(async () => {
      if (this.composing || this.closed) return;
      this.capture(); await this.queue;
      await this.format({ [field]: !this.getFormatState()[field] }); this.options.onSelectionChange?.();
    });
    this.formatQueue = work.catch(() => {}); return work;
  }
  selection(): PresentationTextSelection {
    const selection = this.nativeSelection(); if (!selection?.rangeCount) return { from: 0, to: this.base.length };
    const range = selection.getRangeAt(0); if (!this.element.contains(range.startContainer) || !this.element.contains(range.endContainer)) return { from: 0, to: this.base.length };
    const before = range.cloneRange(); before.selectNodeContents(this.element); before.setEnd(range.startContainer, range.startOffset); const from = before.toString().length;
    return { from, to: from + range.toString().length };
  }
  private replaceNative(selection: PresentationTextSelection, text: string): void {
    const current = contentText(this.element); this.element.textContent = current.slice(0, selection.from) + text + current.slice(selection.to); const node = this.element.firstChild;
    if (node) { const range = this.element.ownerDocument.createRange(); range.setStart(node, Math.min(node.textContent?.length ?? 0, selection.from + text.length)); range.collapse(true); const nativeSelection = this.nativeSelection(); nativeSelection?.removeAllRanges(); nativeSelection?.addRange(range); }
  }
  async format(format: PresentationTextFormat): Promise<void> {
    if (this.composing) return; this.capture(); await this.queue; const selected = this.selection(), items = this.items.slice(selected.from, selected.to);
    await this.applyMapped((_view, current) => {
      const positions = new Map(current.map((id, index) => [key(id), index])), offsets = items.map(id => positions.get(key(id))).filter((at): at is number => at !== undefined).sort((a, b) => a - b), ranges: { from: number; to: number }[] = [];
      for (const at of offsets) { const last = ranges[ranges.length - 1]; if (last?.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
      return ranges.map(range => ({ kind: "formatText", target: this.target, ...range, format }));
    });
    const selection = this.nativeSelection(), range = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
    if (!range || range.collapsed || !this.element.contains(range.commonAncestorContainer)) return;
    const span = this.element.ownerDocument.createElement("span");
    if (format.bold !== undefined) span.style.fontWeight = format.bold ? "bold" : "normal";
    if (format.italic !== undefined) span.style.fontStyle = format.italic ? "italic" : "normal";
    if (format.underline !== undefined) span.style.textDecorationLine = format.underline ? "underline" : "none";
    if (typeof format.color === "string") span.style.color = format.color;
    if (format.fontSize !== undefined && format.fontSize !== null) span.style.fontSize = String(format.fontSize) + (typeof format.fontSize === "number" ? "pt" : "");
    span.append(range.extractContents()); range.insertNode(span); range.selectNodeContents(span); selection?.removeAllRanges(); selection?.addRange(range);
  }
  private reconcile(epoch: number): void {
    if (this.closed || this.composing || epoch !== this.bufferEpoch) return;
    const selected = this.selection(), current = this.identities(), positions = new Map(current.map((id, index) => [key(id), index])), left = this.items.slice(0, selected.from).reverse().find(id => positions.has(key(id))), right = this.items.slice(selected.from).find(id => positions.has(key(id)));
    let at = left ? positions.get(key(left))! + 1 : right ? positions.get(key(right))! : Math.min(selected.from, current.length);
    this.base = this.node().text ?? ""; this.items = current; this.observedBuffer = this.base; this.element.textContent = this.base; this.needsReconcile = false;
    while (at > 0 && !isDocumentTextBoundary(this.base, at)) at--;
    const node = this.element.firstChild; if (node) { const range = this.element.ownerDocument.createRange(); range.setStart(node, Math.min(at, this.base.length)); range.collapse(true); const selection = this.nativeSelection(); selection?.removeAllRanges(); selection?.addRange(range); }
  }
  private history(redo: boolean): Promise<void> {
    if (this.closed || this.composing) return Promise.resolve();
    this.capture(); const epoch = this.bufferEpoch; this.pendingHistory++;
    const work = this.queue.catch(() => {}).then(async () => {
      if (this.closed) return;
      await (redo ? this.session.redo() : this.session.undo());
      this.needsReconcile = true; this.reconcile(epoch); this.options.onCommit?.();
    }).finally(() => { this.pendingHistory--; });
    this.queue = work.catch(error => { this.options.onError?.(error); });
    return work;
  }
  async idle(): Promise<void> { await this.queue; await this.formatQueue; }
  get isComposing(): boolean { return this.composing; }
  get isClosed(): boolean { return this.closed; }
  async finish(shouldClose: () => boolean = () => true): Promise<void> { if (this.closed || this.composing || !shouldClose()) return; this.capture(); await this.queue.catch(() => {}); await this.formatQueue; if (this.composing || !shouldClose()) return; this.dispose(); this.options.onClose?.(); }
  dispose(): void { if (this.closed) return; this.closed = true; for (const off of this.off.splice(0)) off(); this.element.removeAttribute("contenteditable"); this.element.removeAttribute("data-presentation-editing"); this.element.style.outline = ""; }
}
