import { DocumentError, SlideTextIndex, isDocumentTextBoundary } from "@doffi/core";
import type { ItemId, PresentationKernelSession, PresentationNodeTarget, PresentationTextFormat, SlideNodeView } from "@doffi/core";
export interface PresentationTextInputOptions { readonly onCommit?: () => void; readonly onError?: (error: unknown) => void; readonly onClose?: () => void; readonly onCompositionEnd?: () => void }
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
  private base = "";
  private items: readonly ItemId[] = [];
  constructor(readonly element: HTMLElement, readonly session: PresentationKernelSession, readonly target: PresentationNodeTarget, readonly options: PresentationTextInputOptions = {}) {
    this.base = this.node().text ?? ""; this.items = this.identities(); element.contentEditable = "true"; element.spellcheck = false; element.dataset.presentationEditing = "true"; element.style.outline = "1px solid #2563eb";
    const start = (): void => { this.composing = true; };
    const end = (): void => { this.composing = false; this.capture(); void this.queue.then(() => this.options.onCompositionEnd?.()).catch(error => this.options.onError?.(error)); };
    const input = (event: Event): void => { if (!this.composing && !(event as InputEvent).isComposing) this.capture(); };
    const keydown = (event: KeyboardEvent): void => { event.stopPropagation(); if ((event.ctrlKey || event.metaKey) && ["z", "y"].includes(event.key.toLowerCase()) && !this.composing) { event.preventDefault(); void this.history(event.key.toLowerCase() === "y" || event.shiftKey); return; } if (event.key === "Escape" && !this.composing) { event.preventDefault(); void this.finish(); } if ((event.ctrlKey || event.metaKey) && ["b", "i", "u"].includes(event.key.toLowerCase())) { event.preventDefault(); const field = event.key.toLowerCase() === "b" ? "bold" : event.key.toLowerCase() === "i" ? "italic" : "underline"; void this.format({ [field]: true }); } };
    const paste = (event: ClipboardEvent): void => { const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); const selection = this.selection(); this.replaceNative(selection, text); this.capture(); };
    this.listen("compositionstart", start); this.listen("compositionend", end); this.listen("input", input); this.listen("keydown", keydown); this.listen("paste", paste);
    element.focus();
  }
  private listen<T extends keyof HTMLElementEventMap>(name: T, listener: (event: HTMLElementEventMap[T]) => void): void { this.element.addEventListener(name, listener as EventListener); this.off.push(() => this.element.removeEventListener(name, listener as EventListener)); }
  private node(): SlideNodeView { const node = this.session.getSlide(this.target.chunkId)?.nodes.get(this.target.nodeId); if (!node) throw new DocumentError("RevisionConflict", "The editing text node was removed."); return node; }
  private identities(): readonly ItemId[] {
    const view = this.session.getSlide(this.target.chunkId)!, index = new SlideTextIndex(view.projection), result: ItemId[] = [];
    const visit = (node: SlideNodeView): void => { if (node.from !== undefined && node.to !== undefined) { for (let i = node.from; i < node.to; i++) result.push(index.itemAt(i)); } else node.children.forEach(visit); }; visit(this.node()); return result;
  }
  private capture(): void {
    if (this.closed || this.composing) return;
    const after = contentText(this.element);
    this.queue = this.queue.then(async () => {
      if (this.closed || after === this.base) return;
      const patch = diff(this.base, after), previous = this.items;
      const current = this.identities(), positions = new Map(current.map((id, i) => [key(id), i]));
      const left = previous[patch.from - 1], right = previous[patch.to], selected = previous.slice(patch.from, patch.to).map(id => positions.get(key(id))).filter((n): n is number => n !== undefined);
      const from = selected.length ? Math.min(...selected) : left && positions.has(key(left)) ? positions.get(key(left))! + 1 : right && positions.has(key(right)) ? positions.get(key(right))! : 0;
      // Delete exact surviving original fragments; concurrent insertions remain.
      const ranges: { from: number; to: number }[] = [];
      for (const at of selected.sort((a, b) => a - b)) { const last = ranges[ranges.length - 1]; if (last && last.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
      if (ranges.length <= 1) await this.session.replaceText(this.target, from, ranges[0]?.to ?? from, patch.text);
      else await this.session.applyAtomicEdits([...ranges.slice().reverse().map(range => ({ kind: "replaceText" as const, target: this.target, from: range.from, to: range.to, text: "" })), ...(patch.text ? [{ kind: "replaceText" as const, target: this.target, from, to: from, text: patch.text }] : [])]);
      const currentIds = new Set(current.map(key)), inserted = this.identities().filter(id => !currentIds.has(key(id)));
      this.base = after; this.items = [...previous.slice(0, patch.from), ...inserted, ...previous.slice(patch.to)]; this.options.onCommit?.();
    }).catch(error => { this.options.onError?.(error); throw error; });
    void this.queue.catch(() => {});
  }
  selection(): PresentationTextSelection {
    const selection = this.element.ownerDocument.getSelection(); if (!selection?.rangeCount) return { from: 0, to: this.base.length };
    const range = selection.getRangeAt(0); if (!this.element.contains(range.startContainer) || !this.element.contains(range.endContainer)) return { from: 0, to: this.base.length };
    const before = range.cloneRange(); before.selectNodeContents(this.element); before.setEnd(range.startContainer, range.startOffset); const from = before.toString().length;
    return { from, to: from + range.toString().length };
  }
  private replaceNative(selection: PresentationTextSelection, text: string): void {
    const current = contentText(this.element); this.element.textContent = current.slice(0, selection.from) + text + current.slice(selection.to); const node = this.element.firstChild;
    if (node) { const range = this.element.ownerDocument.createRange(); range.setStart(node, Math.min(node.textContent?.length ?? 0, selection.from + text.length)); range.collapse(true); const nativeSelection = this.element.ownerDocument.getSelection(); nativeSelection?.removeAllRanges(); nativeSelection?.addRange(range); }
  }
  async format(format: PresentationTextFormat): Promise<void> {
    if (this.composing) return; this.capture(); await this.queue; const selected = this.selection(), positions = new Map(this.identities().map((id, index) => [key(id), index])), offsets = this.items.slice(selected.from, selected.to).map(id => positions.get(key(id))).filter((at): at is number => at !== undefined).sort((a, b) => a - b), ranges: { from: number; to: number }[] = [];
    for (const at of offsets) { const last = ranges[ranges.length - 1]; if (last?.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
    await this.session.applyAtomicEdits(ranges.map(range => ({ kind: "formatText", target: this.target, ...range, format })));
    const selection = this.element.ownerDocument.getSelection(), range = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
    if (!range || range.collapsed || !this.element.contains(range.commonAncestorContainer)) return;
    const span = this.element.ownerDocument.createElement("span");
    if (format.bold !== undefined) span.style.fontWeight = format.bold ? "bold" : "normal";
    if (format.italic !== undefined) span.style.fontStyle = format.italic ? "italic" : "normal";
    if (format.underline !== undefined) span.style.textDecorationLine = format.underline ? "underline" : "none";
    if (typeof format.color === "string") span.style.color = format.color;
    if (format.fontSize !== undefined && format.fontSize !== null) span.style.fontSize = String(format.fontSize) + (typeof format.fontSize === "number" ? "pt" : "");
    span.append(range.extractContents()); range.insertNode(span); range.selectNodeContents(span); selection?.removeAllRanges(); selection?.addRange(range);
  }
  private async history(redo: boolean): Promise<void> {
    this.capture(); await this.queue; const selected = this.selection(); await (redo ? this.session.redo() : this.session.undo());
    this.base = this.node().text ?? ""; this.items = this.identities(); this.element.textContent = this.base;
    const node = this.element.firstChild; if (node) { let at = Math.min(selected.from, this.base.length); while (at > 0 && !isDocumentTextBoundary(this.base, at)) at--; const range = this.element.ownerDocument.createRange(); range.setStart(node, at); range.collapse(true); const selection = this.element.ownerDocument.getSelection(); selection?.removeAllRanges(); selection?.addRange(range); }
    this.options.onCommit?.();
  }
  async idle(): Promise<void> { await this.queue; }
  get isComposing(): boolean { return this.composing; }
  async finish(): Promise<void> { if (this.closed || this.composing) return; this.capture(); await this.queue; this.dispose(); this.options.onClose?.(); }
  dispose(): void { if (this.closed) return; this.closed = true; for (const off of this.off.splice(0)) off(); this.element.removeAttribute("contenteditable"); this.element.removeAttribute("data-presentation-editing"); this.element.style.outline = ""; }
}
