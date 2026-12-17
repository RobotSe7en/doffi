import { presentationClipboardRuns, type PresentationTextRun } from "@doffi/core";
import { PresentationV3SceneBuilder, renderPresentationV3TextContent, isPresentationV3GeneratedNode, presentationV3FieldSourceText } from "@doffi/render";
import { DocumentError, SlideTextIndex, isDocumentTextBoundary } from "@doffi/core";
import type { ItemId, PresentationAtomicEdit, PresentationKernelSession, PresentationNodeTarget, PresentationTextFormat, SlideChunkView, SlideNodeView } from "@doffi/core";
import { presentationV3ReadTextFormat, presentationV3FormatFromScene } from "./state.js";
import type { PresentationV3TextFormatState } from "./state.js";
export interface PresentationTextInputOptions { readonly onSelectionChange?: () => void; readonly onCommit?: (formatChanged?: boolean) => void; readonly onError?: (error: unknown) => void; readonly onClose?: () => void; readonly onEscape?: () => void; readonly onCompositionEnd?: () => void }
export interface PresentationTextSelection { readonly from: number; readonly to: number }
const emptyCaretNodes = new WeakSet<Node>();
function contentText(root: HTMLElement): string {
  const read = (node: Node): string => {
    if (isPresentationV3GeneratedNode(node) || emptyCaretNodes.has(node)) return "";
    const field = presentationV3FieldSourceText(node); if (field !== undefined) return field;
    if (node.nodeType === 3) return node.textContent ?? "";
    if (node.nodeType !== 1) return "";
    const element = node as HTMLElement;
    if (element.tagName === "BR") return "\n";
    return [...element.childNodes].map(read).join("") + (element.tagName === "DIV" && element !== root && !element.dataset.nodeId && element.nextSibling ? "\n" : "");
  };
  return read(root).replace(/\r\n?/g, "\n");
}
function contentOffset(root: HTMLElement, target: Node, offset: number): number {
  let at = 0, found: number | undefined;
  const visit = (node: Node): void => {
    if (found !== undefined) return;
    if (isPresentationV3GeneratedNode(node) || emptyCaretNodes.has(node)) { if (node === target || node.contains(target)) found = at; return; }
    const field = presentationV3FieldSourceText(node);
    if (field !== undefined) { if (node === target || node.contains(target)) found = at + (offset ? field.length : 0); else at += field.length; return; }
    if (node === target) { found = at + (node.nodeType === 3 ? offset : [...node.childNodes].slice(0, offset).reduce((sum, child) => sum + contentTextNode(child), 0)); return; }
    if (node.nodeType === 3) { at += node.textContent?.length ?? 0; return; }
    if (node.nodeType !== 1) return;
    if ((node as Element).tagName === "BR") { at++; return; }
    for (const child of [...node.childNodes]) visit(child);
    const element = node as HTMLElement; if (element.tagName === "DIV" && element !== root && !element.dataset.nodeId && element.nextSibling) at++;
  };
  const contentTextNode = (node: Node): number => isPresentationV3GeneratedNode(node) || emptyCaretNodes.has(node) ? 0 : presentationV3FieldSourceText(node)?.length ?? (node.nodeType === 3 ? node.textContent?.length ?? 0 : node.nodeType === 1 && (node as Element).tagName === "BR" ? 1 : [...node.childNodes].reduce((sum, child) => sum + contentTextNode(child), 0));
  visit(root); return found ?? at;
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
  private typingFormat: PresentationTextFormat = {};
  private sceneBuilder: PresentationV3SceneBuilder | undefined;
  private formatScene: import("@doffi/render").PresentationV3Scene | undefined;
  private formatStyles: import("@doffi/core").PresentationStyles | undefined;
  private lastSelection: PresentationTextSelection | undefined;
  private items: readonly ItemId[] = [];
  constructor(readonly element: HTMLElement, readonly session: PresentationKernelSession, readonly target: PresentationNodeTarget, readonly options: PresentationTextInputOptions = {}) {
    this.base = this.node().text ?? ""; this.observedBuffer = this.base; this.items = this.identities(); element.contentEditable = "true"; element.spellcheck = false; element.dataset.presentationEditing = "true"; element.style.outline = "1px solid #2563eb"; this.ensureEmptyParagraphs();
    const unpin = session.protectReadChunks?.(() => new Set([this.target.chunkId]));
    if (unpin) this.off.push(unpin);
    const start = (): void => { this.bufferEpoch++; this.composing = true; this.options.onSelectionChange?.(); };
    const end = (): void => { this.composing = false; this.capture(true); void this.queue.then(() => this.options.onCompositionEnd?.()).catch(error => this.options.onError?.(error)); };
    const input = (event: Event): void => {
      if (this.composing || (event as InputEvent).isComposing) return;
      if ((event as InputEvent).inputType?.startsWith("delete")) {
        // Chromium leaves a placeholder break when the last visible
        // character is deleted. Do not commit it as a real line break.
        const node = this.nativeSelection()?.anchorNode;
        const current = node?.nodeType === 1 ? node as Element : node?.parentElement;
        const paragraph = current?.closest<HTMLElement>("p,li,h1,h2,h3,h4,h5,h6");
        const br = paragraph?.querySelector<HTMLBRElement>(":scope > br:not([data-node-id])");
        if (paragraph && br && element.contains(paragraph) && contentText(paragraph) === "\n")
          emptyCaretNodes.add(br);
      }
      this.capture(true);
    };
    const keydown = (event: KeyboardEvent): void => {
      event.stopPropagation(); if (this.composing || event.isComposing) return;
      if ((event.ctrlKey || event.metaKey) && ["z", "y"].includes(event.key.toLowerCase())) { event.preventDefault(); void this.history(event.key.toLowerCase() === "y" || event.shiftKey); return; }
      if (event.key === "Escape") {
        event.preventDefault();
        if (this.options.onEscape) this.options.onEscape();
        else void this.finish();
        return;
      }
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a") { event.preventDefault(); this.typingFormat = {}; this.select({ from: 0, to: contentText(this.element).length }); this.options.onSelectionChange?.(); return; }
      if ((event.ctrlKey || event.metaKey) && ["b", "i", "u"].includes(event.key.toLowerCase())) { event.preventDefault(); const field = event.key.toLowerCase() === "b" ? "bold" : event.key.toLowerCase() === "i" ? "italic" : "underline"; void this.toggleFormat(field).catch(error => this.options.onError?.(error)); }
      if (event.key === "Enter" && !event.shiftKey) { event.preventDefault(); void this.editParagraph(false).catch(error => this.options.onError?.(error)); }
      if (event.key === "Backspace") { const selected = this.selection(), paragraph = this.paragraphAtSelection(); if (selected.from === selected.to && paragraph.index > 0 && selected.from === paragraph.start) { event.preventDefault(); void this.editParagraph(true).catch(error => this.options.onError?.(error)); } }
    };
    const beforeinput = (event: InputEvent): void => { if (!this.composing && !event.isComposing && event.inputType === "insertParagraph") { event.preventDefault(); void this.editParagraph(false).catch(error => this.options.onError?.(error)); } };
    const copy = (event: ClipboardEvent): void => {
      if (this.composing || !event.clipboardData) return;
      const selection = this.selection(), native = this.nativeSelection();
      if (selection.from === selection.to || !native?.rangeCount) return;
      event.preventDefault(); event.stopPropagation();
      const text = contentText(this.element).slice(selection.from, selection.to);
      event.clipboardData.setData("text/plain",text);
      const box = this.element.ownerDocument.createElement("div");
      const root = native.getRangeAt(0).commonAncestorContainer;
      const styled = box.ownerDocument.createElement("span");
      const css = box.ownerDocument.defaultView!.getComputedStyle((root.nodeType === 1 ? root : root.parentElement) as Element);
      for (const key of ["font-family","font-size","color","font-weight","font-style","text-decoration-line"]) styled.style.setProperty(key,css.getPropertyValue(key));
      styled.append(native.getRangeAt(0).cloneContents());
      box.append(styled);
      const runs = presentationClipboardRuns(box.innerHTML);
      const safe = this.element.ownerDocument.createElement("div");
      for (const run of runs) {
        const span = this.element.ownerDocument.createElement("span"), f = run.format;
        if (f.bold !== undefined) span.style.fontWeight = f.bold ? "bold" : "normal";
        if (f.italic !== undefined) span.style.fontStyle = f.italic ? "italic" : "normal";
        if (f.color) span.style.color = f.color;
        if (f.fontSize) span.style.fontSize = f.fontSize+"pt";
        if (f.ascii) span.style.fontFamily = f.ascii;
        span.style.textDecorationLine = [f.underline ? "underline" : "", f.strike ? "line-through" : ""].join(" ").trim();
        span.textContent = run.text; safe.append(span);
      }
      event.clipboardData.setData("text/html",safe.innerHTML);
      if (event.type === "cut") { this.replaceNative(selection,""); this.capture(true); }
    };
    const paste = (event: ClipboardEvent): void => {
      if (!event.clipboardData) return;
      event.preventDefault(); event.stopPropagation();
      if (this.composing) return;
      const runs = presentationClipboardRuns(event.clipboardData.getData("text/html"));
      const text = runs.length ? runs.map(r=>r.text).join("") : event.clipboardData.getData("text/plain");
      if (!text) return;
      const selection = this.selection();
      this.replaceNative(selection,text);
      this.capture(true,runs.length ? {...selection, text, runs} : undefined);
    };
    this.listen("copy",copy); this.listen("cut",copy);
    this.listen("beforeinput", beforeinput); this.listen("compositionstart", start); this.listen("compositionend", end); this.listen("input", input); this.listen("keydown", keydown); this.listen("paste", paste);
    const selectionChanged = (): void => { if (!this.closed) { const selected = this.selection(); if (!this.composing && this.lastSelection && (selected.from !== this.lastSelection.from || selected.to !== this.lastSelection.to)) this.typingFormat = {}; this.lastSelection = selected; this.options.onSelectionChange?.(); } };
    element.ownerDocument.addEventListener("selectionchange", selectionChanged);
    this.off.push(() => element.ownerDocument.removeEventListener("selectionchange", selectionChanged));
    const root = element.getRootNode();
    if (root !== element.ownerDocument) { root.addEventListener("selectionchange", selectionChanged); this.off.push(() => root.removeEventListener("selectionchange", selectionChanged)); }
    element.focus();
    // A non-editable list marker can leave the editing host focused without
    // a DOM range. In that state the browser drops typed characters.
    const selection = this.nativeSelection();
    if (!selection?.rangeCount || !element.contains(selection.anchorNode))
      this.select({ from: 0, to: 0 }, 0);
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
  private capture(native = false, pasted?: PresentationTextSelection & {text:string; runs: readonly PresentationTextRun[]}): void {
    if (this.closed || this.composing) return;
    if (native) this.bufferEpoch++;
    const after = contentText(this.element), epoch = this.bufferEpoch, capturedFormat = Object.keys(this.typingFormat).length ? { ...this.typingFormat } : undefined, paragraphNodeId = this.nativeParagraphNodeId();
    const anchor = this.nativeSelection()?.anchorNode, role = (anchor?.nodeType === 1 ? anchor as Element : anchor?.parentElement)?.closest<HTMLElement>("[data-office-font-role]")?.dataset.officeFontRole;
    if (!pasted && after === this.observedBuffer && (!native || !this.pendingHistory && !this.needsReconcile)) return;
    this.observedBuffer = after;
    this.queue = this.queue.catch(() => {}).then(async () => {
      if (this.closed) return;
      if (!pasted && after === this.base) { if (this.needsReconcile) this.reconcile(epoch); return; }
      const rich = pasted && this.base.slice(0,pasted.from)+pasted.text+this.base.slice(pasted.to) === after ? pasted : undefined;
      const patch = rich ?? diff(this.base, after), previous = this.items, format = rich ? undefined : capturedFormat;
      const committed = await this.applyMapped((_view, current) => {
        const positions = new Map(current.map((id, i) => [key(id), i])), left = previous.slice(0, patch.from).reverse().find(id => positions.has(key(id))), right = previous.slice(patch.to).find(id => positions.has(key(id))), selected = previous.slice(patch.from, patch.to).map(id => positions.get(key(id))).filter((n): n is number => n !== undefined);
        // Preserve safely mappable concurrent changes. If the entire source
        // was replaced, offset zero would attach stale input to unrelated text.
        if (!left && !right && !selected.length && (previous.length || current.length) && patch.text)
          throw new DocumentError("RevisionConflict", "输入期间文档已变化，无法定位原选区，请重新输入。");
        const from = selected.length ? Math.min(...selected) : left && positions.has(key(left)) ? positions.get(key(left))! + 1 : right && positions.has(key(right)) ? positions.get(key(right))! : 0;
        const ranges: { from: number; to: number }[] = [];
        for (const at of selected.sort((a, b) => a - b)) { const last = ranges[ranges.length - 1]; if (last?.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
        return ranges.length <= 1 ? [{ kind: "replaceText", target: this.target, from, to: ranges[0]?.to ?? from, text: patch.text, ...(rich ? {runs:rich.runs} : {}), ...(format ? { format } : {}), ...(paragraphNodeId ? { paragraphNodeId } : {}) }] : [...ranges.slice().reverse().map(range => ({ kind: "replaceText" as const, target: this.target, ...range, text: "" })), ...(patch.text ? [{ kind: "replaceText" as const, target: this.target, from, to: from, text: patch.text, ...(rich ? {runs:rich.runs} : {}), ...(format ? { format } : {}), ...(paragraphNodeId ? { paragraphNodeId } : {}) }] : [])];
      });
      const currentIds = new Set(committed.before.map(key)), inserted = committed.after.filter(id => id.actor === this.session.options.actorId && !currentIds.has(key(id)));
      const sameScript = role === "ascii" && !/[^\u0000-\u007f]/u.test(patch.text + this.base.slice(Math.max(0, patch.from - 1), Math.min(this.base.length, patch.to + 1)));
      this.base = after; this.items = [...previous.slice(0, patch.from), ...inserted, ...previous.slice(patch.to)];
      // Preserve the native caret only when the source and editable DOM remain
      // equivalent. Other scripts conservatively rebuild their font-role spans.
      const autoFit = this.element.dataset.presentationTextAutoFit;
      const equivalent = !rich && !capturedFormat && !this.needsReconcile && autoFit !== "normal" && autoFit !== "shape" && sameScript && !this.element.querySelector("div:not([data-node-id]),br:not([data-node-id])") && committed.after.length === this.items.length && committed.after.every((id, index) => key(id) === key(this.items[index]!));
      this.needsReconcile = !equivalent; if (!equivalent) this.reconcile(epoch); this.options.onCommit?.(!!capturedFormat);
    }).catch(error => {
      this.observedBuffer = this.base;
      if (error instanceof DocumentError && error.code === "RevisionConflict" &&
          this.session.getSlide(this.target.chunkId)?.nodes.has(this.target.nodeId)) this.reconcile(epoch);
      this.options.onError?.(error);
    });
  }
  private nativeSelection(): Selection | null {
    const root = this.element.getRootNode() as ShadowRoot & { getSelection?: () => Selection | null };
    return root.getSelection?.() ?? this.element.ownerDocument.getSelection();
  }
  getFormatState(): PresentationV3TextFormatState {
    const selected = this.selection(), view = this.session.getSlide(this.target.chunkId)!;
    const source = presentationV3ReadTextFormat(view, this.target.nodeId, selected.from, selected.to, node => this.sourceFormat(node));
    const typing = Object.fromEntries(Object.entries(this.typingFormat).filter(([, value]) => value !== null)); if (typeof typing.fontSize === "string") typing.fontSize = parseFloat(typing.fontSize);
    return selected.from === selected.to ? { ...source, ...typing, ...(this.typingFormat.ascii ? { fontFamily: this.typingFormat.ascii.replace(/^"|"$/g, ""), ascii: this.typingFormat.ascii.replace(/^"|"$/g, ""), hAnsi: this.typingFormat.ascii.replace(/^"|"$/g, "") } : {}) } as PresentationV3TextFormatState : source;
  }
  sourceFormat(node: SlideNodeView): PresentationV3TextFormatState {
    const view = this.session.getSlide(this.target.chunkId)!, styles = this.session.getStyles(); this.sceneBuilder ??= new PresentationV3SceneBuilder(styles);
    if (this.formatScene?.view !== view || this.formatStyles !== styles) { this.formatScene = this.sceneBuilder.build(view, styles); this.formatStyles = styles; }
    return presentationV3FormatFromScene(this.formatScene, node);
  }
  toggleFormat(field: "bold" | "italic" | "underline" | "strike"): Promise<void> {
    const work = this.formatQueue.catch(() => {}).then(async () => {
      if (this.composing || this.closed) return;
      this.capture(); await this.queue;
      await this.format({ [field]: !this.getFormatState()[field] }); this.options.onSelectionChange?.();
    });
    this.formatQueue = work.catch(() => {}); return work;
  }
  selection(): PresentationTextSelection {
    const selection = this.nativeSelection(); if (!selection?.rangeCount) return this.lastSelection ?? { from: 0, to: this.base.length };
    const range = selection.getRangeAt(0); if (!this.element.contains(range.startContainer) || !this.element.contains(range.endContainer)) return this.lastSelection ?? { from: 0, to: this.base.length };
    const from = contentOffset(this.element, range.startContainer, range.startOffset);
    return { from, to: contentOffset(this.element, range.endContainer, range.endOffset) };
  }
  private caret(at: number, root: HTMLElement = this.element): { node: Node; offset: number } {
    const walker = this.element.ownerDocument.createTreeWalker(root, 1 | 4, { acceptNode: node => {
      if (isPresentationV3GeneratedNode(node) || emptyCaretNodes.has(node)) return 2;
      for (let parent = node.parentNode; parent && parent !== root; parent = parent.parentNode) if (presentationV3FieldSourceText(parent) !== undefined) return 2;
      return 1;
    } }); let last: Text | undefined;
    for (let current = walker.nextNode(); current; current = walker.nextNode()) {
      const field = presentationV3FieldSourceText(current);
      if (field !== undefined) {
        if (at <= field.length) return { node: current.parentNode!, offset: [...current.parentNode!.childNodes].indexOf(current as ChildNode) + (at > 0 ? 1 : 0) };
        at -= field.length; continue;
      }
      if (current.nodeType === 3) { const text = current as Text; if (at <= text.length) return { node: text, offset: Math.max(0, at) }; at -= text.length; last = text; }
      else if ((current as Element).tagName === "BR") { if (at <= 1) return { node: current.parentNode!, offset: [...current.parentNode!.childNodes].findIndex(child => child === current) + (at ? 1 : 0) }; at--; }
    }
    if (last) return { node: last, offset: last.length };
    // An empty bulleted paragraph starts with a generated non-editable
    // marker. Offset zero before that marker can jump to the preceding line.
    const br = [...root.childNodes].findIndex(node => emptyCaretNodes.has(node));
    return { node: root, offset: Math.max(0, br) };
  }
  private select(selected: PresentationTextSelection, paragraphIndex?: number): void {
    const range = this.element.ownerDocument.createRange(), paragraphs = [...this.element.querySelectorAll<HTMLElement>("p,li,h1,h2,h3,h4,h5,h6")];
    if (paragraphIndex !== undefined && paragraphs[paragraphIndex]) { const paragraph = paragraphs[paragraphIndex]!, offset = paragraphs.slice(0, paragraphIndex).reduce((sum, node) => sum + contentText(node).length, 0), length = contentText(paragraph).length, start = this.caret(Math.max(0, Math.min(length, selected.from - offset)), paragraph), end = this.caret(Math.max(0, Math.min(length, selected.to - offset)), paragraph); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset); }
    else { const start = this.caret(selected.from), end = this.caret(selected.to); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset); }
    const selection = this.nativeSelection(); selection?.removeAllRanges(); selection?.addRange(range); this.lastSelection = selected;
  }
  private replaceNative(selected: PresentationTextSelection, text: string): void {
    const range = this.element.ownerDocument.createRange(), start = this.caret(selected.from), end = this.caret(selected.to); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset); range.deleteContents(); const node = this.element.ownerDocument.createTextNode(text); range.insertNode(node); this.select({ from: selected.from + text.length, to: selected.from + text.length });
  }
  private renderSource(selected: PresentationTextSelection, paragraphIndex?: number): void {
    const view = this.session.getSlide(this.target.chunkId)!, styles = this.session.getStyles(); this.sceneBuilder ??= new PresentationV3SceneBuilder(styles);
    this.formatScene = this.sceneBuilder.build(view, styles); this.formatStyles = styles; renderPresentationV3TextContent(this.element, this.formatScene, this.node()); this.ensureEmptyParagraphs();
    this.base = this.node().text ?? ""; this.items = this.identities(); this.observedBuffer = this.base; this.select(selected, paragraphIndex);
  }
  private ensureEmptyParagraphs(): void {
    for (const paragraph of this.element.querySelectorAll<HTMLElement>("p,li,h1,h2,h3,h4,h5,h6")) if (!contentText(paragraph) && ![...paragraph.querySelectorAll("br")].some(node => emptyCaretNodes.has(node))) {
      const br = paragraph.ownerDocument.createElement("br"); emptyCaretNodes.add(br); br.dataset.presentationEmptyCaret = "true"; paragraph.append(br);
    }
  }
  async format(format: PresentationTextFormat): Promise<void> {
    if (this.composing || this.closed) return; this.capture(); await this.queue; const selected = this.selection(), items = this.items.slice(selected.from, selected.to);
    if (selected.from === selected.to) { this.typingFormat = { ...this.typingFormat, ...format, ...(format.ascii !== undefined ? { hAnsi: format.ascii } : {}) }; this.options.onSelectionChange?.(); return; }
    await this.applyMapped((_view, current) => {
      const positions = new Map(current.map((id, index) => [key(id), index])), offsets = items.map(id => positions.get(key(id))).filter((at): at is number => at !== undefined).sort((a, b) => a - b), ranges: { from: number; to: number }[] = [];
      for (const at of offsets) { const last = ranges[ranges.length - 1]; if (last?.to === at) last.to++; else ranges.push({ from: at, to: at + 1 }); }
      return ranges.map(range => ({ kind: "formatText", target: this.target, ...range, format }));
    });
    this.renderSource(selected); this.options.onCommit?.(true);
  }
  async clearFormat(): Promise<void> {
    if (this.composing || this.closed) return; this.capture(); await this.queue; const selected = this.selection();
    if (selected.from === selected.to) { this.typingFormat = { bold: false, italic: false, underline: false, strike: false, underlineStyle: "none", verticalAlign: "baseline", fontVariant: "normal", textTransform: "none", letterSpacing: 0, color: null, fontSize: null, ascii: null, hAnsi: null, eastAsia: null, cs: null }; this.options.onSelectionChange?.(); return; }
    await this.session.clearTextFormat(this.target, selected.from, selected.to); this.renderSource(selected); this.options.onCommit?.(true);
  }
  private nativeParagraphNodeId(): string | undefined { const selection = this.nativeSelection(), range = selection?.rangeCount ? selection.getRangeAt(0) : undefined, node = range?.startContainer.nodeType === 1 ? range.startContainer as Element : range?.startContainer.parentElement; return node?.closest<HTMLElement>("p,li,h1,h2,h3,h4,h5,h6")?.dataset.nodeId; }
  paragraphAtSelection(): { index: number; start: number } {
    const selected = this.selection(), range = this.nativeSelection()?.rangeCount ? this.nativeSelection()!.getRangeAt(0) : undefined, native = range?.startContainer.nodeType === 1 ? range.startContainer as Element : range?.startContainer.parentElement, current = native?.closest("p,li,h1,h2,h3,h4,h5,h6"), paragraphs = [...this.element.querySelectorAll("p,li,h1,h2,h3,h4,h5,h6")];
    let start = 0; for (const [index, paragraph] of paragraphs.entries()) { const length = contentText(paragraph as HTMLElement).length; if (paragraph === current || !current && selected.from <= start + length) return { index, start }; start += length; } return { index: 0, start: 0 };
  }
  paragraphIndices(): readonly number[] {
    const selected = this.selection(), paragraphs: SlideNodeView[] = [], visit = (node: SlideNodeView): void => { if (["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(node.tagName)) paragraphs.push(node); else node.children.forEach(visit); }; visit(this.node());
    if (selected.from === selected.to) return [this.paragraphAtSelection().index];
    let offset = 0; return paragraphs.flatMap((node, index) => { const start = offset; offset += node.text?.length ?? 0; return offset > selected.from && start < selected.to ? [index] : []; });
  }
  private editParagraph(merge: boolean): Promise<void> {
    const work = this.formatQueue.catch(() => {}).then(async () => {
      if (this.closed || this.composing) return; this.capture(); await this.queue;
      const selected = this.selection(), paragraph = this.paragraphAtSelection();
      if (merge) await this.session.mergeParagraphs(this.target, paragraph.index);
      else await this.session.applyAtomicEdits([{ kind: "splitParagraph", target: this.target, offset: selected.from, to: selected.to, paragraphIndex: paragraph.index }]);
      this.renderSource({ from: selected.from, to: selected.from }, merge ? undefined : paragraph.index + 1); this.options.onCommit?.(); this.options.onSelectionChange?.();
    }); this.formatQueue = work.catch(() => {}); return work;
  }
  refreshSource(): void { this.renderSource(this.selection()); this.options.onCommit?.(true); }
  private reconcile(epoch: number): void {
    if (this.closed || this.composing || epoch !== this.bufferEpoch) return;
    const selected = this.selection(), paragraph = this.paragraphAtSelection(), current = this.identities(), positions = new Map(current.map((id, index) => [key(id), index])), left = this.items.slice(0, selected.from).reverse().find(id => positions.has(key(id))), right = this.items.slice(selected.from).find(id => positions.has(key(id)));
    let at = left ? positions.get(key(left))! + 1 : right ? positions.get(key(right))! : Math.min(selected.from, current.length);
    this.base = this.node().text ?? ""; this.items = current; this.observedBuffer = this.base; this.needsReconcile = false;
    while (at > 0 && !isDocumentTextBoundary(this.base, at)) at--;
    this.renderSource({ from: at, to: at }, paragraph.index);
  }
  private history(redo: boolean): Promise<void> {
    if (this.closed || this.composing) return Promise.resolve();
    this.capture(); const epoch = this.bufferEpoch; this.pendingHistory++;
    const work = this.queue.catch(() => {}).then(async () => {
      if (this.closed) return;
      await (redo ? this.session.redo() : this.session.undo());
      this.needsReconcile = true; this.reconcile(epoch); this.options.onCommit?.(true);
    }).finally(() => { this.pendingHistory--; });
    this.queue = work.catch(error => { this.options.onError?.(error); });
    return work;
  }
  focusSelection(): void { const selected = this.lastSelection ?? this.selection(); this.element.focus({ preventScroll: true }); this.select(selected); }
  async idle(): Promise<void> { for (;;) { const input = this.queue, format = this.formatQueue; await input; await format; if (input === this.queue && format === this.formatQueue) break; } if (this.needsReconcile && !this.composing && contentText(this.element) === this.base) this.reconcile(this.bufferEpoch); }
  get isComposing(): boolean { return this.composing; }
  get isClosed(): boolean { return this.closed; }
  async finish(shouldClose: () => boolean = () => true): Promise<void> { if (this.closed || this.composing || !shouldClose()) return; this.capture(); await this.queue.catch(() => {}); await this.formatQueue; if (this.composing || !shouldClose()) return; this.dispose(); this.options.onClose?.(); }
  dispose(): void { if (this.closed) return; this.closed = true; for (const off of this.off.splice(0)) off(); this.element.removeAttribute("contenteditable"); this.element.removeAttribute("data-presentation-editing"); this.element.style.outline = ""; this.typingFormat = {}; this.items = []; this.base = this.observedBuffer = ""; this.lastSelection = undefined; this.formatScene = undefined; this.formatStyles = undefined; this.sceneBuilder = undefined; }
}
