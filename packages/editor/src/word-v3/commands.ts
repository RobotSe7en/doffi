import type { ItemRangeAnchor, MovableContainerAnchor, WordFormat, WordKernelSession, WordNodeTarget, WordParagraphProperties } from "@doffi/core";
import type { WordV3Selection } from "./selection.js";
export class WordV3Commands {
  constructor(readonly session: WordKernelSession, readonly selection: WordV3Selection, private readonly run: <T>(work: () => Promise<T>) => Promise<T>) {}
  async format(format: WordFormat | "clear"): Promise<void> { await this.run(async () => { await this.session.formatTextRanges((await this.selection.parts()).filter(part => part.to > part.from).map(part => ({ target: { chunkId: part.chunkId, nodeId: part.node.nodeId }, from: part.from, to: part.to })), format); }); }
  formatText(target: WordNodeTarget, from: number, to: number, format: WordFormat | "clear"): Promise<void> { return this.run(() => this.session.formatText(target, from, to, format)); }
  setParagraphStyle(target: WordNodeTarget, styleId: string): Promise<void> { return this.run(() => this.session.setParagraphStyle(target, styleId)); }
  heading(target: WordNodeTarget, level: 1 | 2 | 3 | 4 | 5 | 6): Promise<void> { return this.setParagraphStyle(target, "Heading" + level); }
  setParagraphProperties(target: WordNodeTarget, properties: WordParagraphProperties): Promise<void> { return this.run(() => this.session.setParagraphProperties(target, properties)); }
  setListNumbering(target: WordNodeTarget, numberingId: string | null, level = 0): Promise<void> { return this.run(() => this.session.setListNumbering(target, numberingId, level)); }
  insertTable(after: WordNodeTarget, rows: number, columns: number): Promise<string> { return this.run(() => this.session.insertTable(after, rows, columns)); }
  insertTableRow(target: WordNodeTarget, index: number): Promise<string> { return this.run(() => this.session.insertTableRow(target, index)); }
  deleteTableRow(target: WordNodeTarget, index: number): Promise<void> { return this.run(() => this.session.deleteTableRow(target, index)); }
  insertTableColumn(target: WordNodeTarget, index: number, width = 72): Promise<void> { return this.run(() => this.session.insertTableColumn(target, index, width)); }
  deleteTableColumn(target: WordNodeTarget, index: number): Promise<void> { return this.run(() => this.session.deleteTableColumn(target, index)); }
  mergeTableCells(target: WordNodeTarget, fromRow: number, fromCol: number, toRow: number, toCol: number): Promise<void> { return this.run(() => this.session.mergeTableCells(target, fromRow, fromCol, toRow, toCol)); }
  splitTableCell(target: WordNodeTarget): Promise<void> { return this.run(() => this.session.splitTableCell(target)); }
  setTableColumnWidths(target: WordNodeTarget, widths: readonly number[]): Promise<void> { return this.run(() => this.session.setTableColumnWidths(target, widths)); }
  setTableRowHeight(target: WordNodeTarget, height: number, rule: "atLeast" | "exact" = "atLeast"): Promise<void> { return this.run(() => this.session.setTableRowHeight(target, height, rule)); }
  insertImage(target: WordNodeTarget, offset: number, bytes: Uint8Array, mimeType: string, dimensions: { width?: number; height?: number } = {}): Promise<string> { return this.run(() => this.session.insertImage(target, offset, bytes, mimeType, dimensions)); }
  insertPageBreak(target: WordNodeTarget, offset: number): Promise<void> { return this.run(() => this.session.insertPageBreak(target, offset)); }
  insertField(target: WordNodeTarget, offset: number, instruction: string, result = ""): Promise<void> { return this.run(() => this.session.insertField(target, offset, instruction, result)); }
  reviewRevisions(ids: readonly string[] | "all", decision: "accept" | "reject"): Promise<void> { return this.run(() => this.session.reviewRevisions(ids, decision)); }
  addAnnotation(anchor: ItemRangeAnchor | MovableContainerAnchor, body: string): Promise<string> { return this.run(() => this.session.addAnnotation(anchor, body)); }
  updateAnnotation(id: string, changes: { body?: string; status?: "open" | "resolved" | "closed" | "needs_reanchor" }): Promise<void> { return this.run(() => this.session.updateAnnotation(id, changes)); }
  resolveAnnotation(id: string, resolved = true): Promise<void> { return this.run(() => this.session.resolveAnnotation(id, resolved)); }
  removeAnnotation(id: string): Promise<void> { return this.run(() => this.session.removeAnnotation(id)); }
  undo(): Promise<boolean> { return this.run(() => this.session.undo()); }
  redo(): Promise<boolean> { return this.run(() => this.session.redo()); }
}
