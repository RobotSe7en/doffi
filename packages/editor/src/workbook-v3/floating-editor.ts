import { parseWorkbookFormula } from "@doffi/core";
import type { WorkbookFormulaExpression, WorkbookRange } from "@doffi/core";
import type { WorkbookCanvasRect } from "@doffi/render";
export interface FloatingWorkbookEditorOptions {
  readonly value: string; readonly origin: { readonly row: number; readonly column: number }; readonly rect: () => WorkbookCanvasRect | undefined;
  readonly onCommit: (value: string, movement: "enter" | "tab" | "none", reverse: boolean) => Promise<void>;
  readonly onCancel: () => void; readonly onChange?: (value: string) => void; readonly onFormulaReferences?: (ranges: readonly WorkbookRange[]) => void;
  readonly onError?: (error: unknown) => void;
}
/** A single transient textarea owns the browser's native IME buffer. Neither
 * scrolling, remote redraw nor composition can recreate its DOM node. */
export class FloatingWorkbookEditor {
  readonly element: HTMLTextAreaElement;
  private composing = false; private commitTask: Promise<void> | undefined; private disposed = false; private readonly cleanup: (() => void)[] = [];
  constructor(readonly host: HTMLElement, readonly options: FloatingWorkbookEditorOptions) {
    this.element = host.ownerDocument.createElement("textarea"); this.element.dataset.workbookFloatingEditor = ""; this.element.setAttribute("aria-label", "编辑单元格"); this.element.value = options.value;
    this.element.style.cssText = "position:absolute;z-index:4;box-sizing:border-box;resize:none;border:2px solid #19764b;outline:none;padding:1px 2px;margin:0;background:#fff;color:#20252d;font:14.667px sans-serif;overflow:auto;white-space:pre-wrap";
    const listen = <K extends keyof HTMLElementEventMap>(type: K, listener: (event: HTMLElementEventMap[K]) => void): void => { this.element.addEventListener(type, listener); this.cleanup.push(() => this.element.removeEventListener(type, listener)); };
    listen("compositionstart", () => { this.composing = true; }); listen("compositionend", () => { this.composing = false; this.references(); this.options.onChange?.(this.element.value); });
    listen("input", () => { this.references(); this.options.onChange?.(this.element.value); });
    listen("keydown", event => {
      if (this.composing || event.isComposing || event.keyCode === 229) return;
      if (event.key === "Escape") { event.preventDefault(); event.stopPropagation(); this.options.onCancel(); }
      else if (event.key === "Enter" && !event.altKey || event.key === "Tab") { event.preventDefault(); event.stopPropagation(); void this.commit(event.key === "Tab" ? "tab" : "enter", event.shiftKey).catch(error => this.options.onError?.(error)); }
      else event.stopPropagation();
    });
    host.append(this.element); this.reposition(); this.element.focus(); this.element.setSelectionRange(this.element.value.length, this.element.value.length); this.references();
  }
  get isComposing(): boolean { return this.composing; }
  setValue(value: string): void {
    if (this.disposed || this.composing || this.element.value === value) return;
    this.element.value = value; this.references(); this.options.onChange?.(value);
  }
  reposition(): void {
    if (this.disposed) return; const rect = this.options.rect(); this.element.style.visibility = rect ? "visible" : "hidden";
    if (rect) { this.element.style.left = rect.x + "px"; this.element.style.top = rect.y + "px"; this.element.style.width = Math.max(30, rect.width) + "px"; this.element.style.height = Math.max(22, rect.height) + "px"; }
  }
  private references(): void {
    const ranges: WorkbookRange[] = [];
    if (this.element.value.startsWith("=")) {
      const origin = this.options.origin;
      const coordinate = (cell: Extract<WorkbookFormulaExpression, { kind: "cell" }>): { row: number; column: number } => ({ row: cell.absoluteRow ? cell.row : origin.row + cell.row, column: cell.absoluteColumn ? cell.column : origin.column + cell.column });
      const add = (from: { row: number; column: number }, to = from): void => { if ([from, to].every(at => at.row >= 0 && at.row < 1048576 && at.column >= 0 && at.column < 16384)) ranges.push({ from: { row: Math.min(from.row, to.row), column: Math.min(from.column, to.column) }, to: { row: Math.max(from.row, to.row), column: Math.max(from.column, to.column) } }); };
      const visit = (node: WorkbookFormulaExpression): void => {
        if (node.kind === "cell" && !node.sheet) add(coordinate(node));
        else if (node.kind === "range" && !node.from.sheet && !node.to.sheet) add(coordinate(node.from), coordinate(node.to));
        else if (node.kind === "unary") visit(node.operand);
        else if (node.kind === "binary") { visit(node.left); visit(node.right); }
        else if (node.kind === "call") for (const argument of node.arguments) if (argument) visit(argument);
      };
      try { visit(parseWorkbookFormula(this.element.value, origin)); } catch { /* An unfinished input is retained verbatim until commit validation. */ }
    }
    this.options.onFormulaReferences?.(ranges);
  }
  commit(movement: "enter" | "tab" | "none" = "none", reverse = false): Promise<void> {
    if (this.commitTask) return this.commitTask;
    if (this.disposed || this.composing) return Promise.resolve();
    const value = this.element.value;
    const task = Promise.resolve().then(() => this.options.onCommit(value, movement, reverse)).finally(() => { if (this.commitTask === task) this.commitTask = undefined; });
    this.commitTask = task; return task;
  }

  dispose(): void { if (this.disposed) return; this.disposed = true; this.cleanup.splice(0).forEach(fn => fn()); this.element.remove(); this.options.onFormulaReferences?.([]); }
}
