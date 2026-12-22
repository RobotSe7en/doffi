import { wordNodeChunk } from "@doffi/core";
import { lexer } from "css-tree";
import { DocumentError, wordStage3MarkKeys } from "@doffi/core";
import { tokenizeWordFieldArgs } from "@doffi/render";
import { wordV3ListState, wordV3NodePath, wordV3SelectionFormat, wordV3TableCells, wordV3TableContext } from "./state.js";
import type { WordV3Fields } from "./fields.js";
import type { WordV3Point } from "./selection.js";
import type { ItemRangeAnchor, MovableContainerAnchor, WordFormat, WordKernelSession, WordNodeTarget, WordParagraphProperties, WordTabStops, WordStyleInput, WordNumberingInput } from "@doffi/core";
import type { WordV3Selection } from "./selection.js";
export class WordV3Commands {
  private pendingTyping: { key: string; format: WordFormat } | undefined;
  private caretKey(point = this.selection.range?.focus): string | undefined { const range = this.selection.range; return point && range && this.selection.compare(range.anchor, range.focus) === 0 ? JSON.stringify([point.chunkId, point.nodeId, point.offset]) : undefined; }
  get typingFormat(): WordFormat | undefined { return this.pendingTyping?.key === this.caretKey() ? this.pendingTyping?.format : undefined; }
  advanceTyping(point: WordV3Point): void { if (this.pendingTyping) this.pendingTyping.key = JSON.stringify([point.chunkId, point.nodeId, point.offset]); }
  clearTypingFormat(): void { this.pendingTyping = undefined; }
  constructor(readonly session: WordKernelSession, readonly selection: WordV3Selection, private readonly run: <T>(work: () => Promise<T>) => Promise<T>, private readonly fields?: () => WordV3Fields) {}
  format(format: WordFormat | "clear"): Promise<void> { return this.run(() => this.applySelectionFormat(format)); }
  private async applySelectionFormat(format: WordFormat | "clear"): Promise<void> {
    const caret = this.caretKey();
    if (caret) {
      const value = format === "clear" ? Object.fromEntries(wordStage3MarkKeys.map(key => [key, null])) : format;
      if (format === "clear") { const defaults = wordV3SelectionFormat(this.session, this.selection.range, undefined, false); if (defaults) for (const key of ["bold", "italic", "underline", "strike", "color", "background", "fontSize"] as const) Object.assign(value, { [key]: defaults[key] }); }
      this.pendingTyping = { key: caret, format: { ...this.typingFormat, ...value } }; return;
    }
    this.clearTypingFormat();
    const ranges = [];
    for (const part of (await this.selection.parts()).filter(value => value.to > value.from)) {
      const point = await this.logicalPoint({ chunkId: part.chunkId, nodeId: part.node.nodeId, offset: part.from });
      ranges.push({ target: { chunkId: point.chunkId, nodeId: point.nodeId }, from: point.offset, to: point.offset + part.to - part.from });
    }
    if(format==="clear") await this.session.clearFormatting(ranges,{resetParagraph:true}); else await this.session.formatTextRanges(ranges,format);
  }
  private async logicalPoint(point: WordV3Point): Promise<WordV3Point> {
    let current = point, offset = point.offset;
    const visited = new Set<string>();
    while (true) {
      await this.session.ensureChunksLoaded([current.chunkId]);
      const node = this.session.getChunk(current.chunkId)?.nodes.get(current.nodeId);
      if (!node) throw new DocumentError("InvalidOperation", "The selected paragraph is absent.");
      const ref = node.properties.continuationOf as unknown as { chunkId: string; nodeId: string } | undefined;
      if (!ref) return { chunkId: current.chunkId, nodeId: current.nodeId, offset };
      const key = JSON.stringify([ref.chunkId, ref.nodeId]); if (visited.has(key)) throw new DocumentError("InvalidOperation", "A Word continuation has a cycle."); visited.add(key);
      await this.session.ensureChunksLoaded([ref.chunkId]);
      offset += this.session.getChunk(ref.chunkId)?.nodes.get(ref.nodeId)?.text?.length ?? 0; current = { ...ref, offset: 0 };
    }
  }
  async paragraphTargets(): Promise<readonly WordNodeTarget[]> { const targets:WordNodeTarget[]=[],seen=new Set<string>();for(const part of await this.selection.parts()){const point=await this.logicalPoint({chunkId:part.chunkId,nodeId:part.node.nodeId,offset:0}),key=point.chunkId+":"+point.nodeId;if(!seen.has(key)){seen.add(key);targets.push(point);}}if(!targets.length)targets.push(await this.logicalPoint(this.focus()));return targets; }
  async ranges():Promise<readonly {target:WordNodeTarget;from:number;to:number}[]>{const ranges=[];for(const part of await this.selection.parts()){const point=await this.logicalPoint({chunkId:part.chunkId,nodeId:part.node.nodeId,offset:part.from});ranges.push({target:point,from:point.offset,to:point.offset+part.to-part.from});}return ranges;}
  setParagraphTabStops(config:WordTabStops):Promise<void>{return this.run(async()=>this.session.setParagraphTabStops(await this.paragraphTargets(),config));}
  formatParagraphMark(format:WordFormat):Promise<void>{return this.run(async()=>this.session.formatParagraphMark(await this.paragraphTargets(),format));}
  changeCase(mode:"sentence"|"lower"|"upper"|"title"|"toggle"):Promise<void>{return this.run(async()=>{const ranges=await this.ranges(),point=this.focus();await this.session.changeCase(ranges.length?ranges:[{target:point,from:point.offset,to:point.offset}],mode);});}
  applyStyle(styleId:string):Promise<void>{return this.run(async()=>this.session.applyStyle(await this.paragraphTargets(),styleId,{clearDirectFormatting:true,ranges:await this.ranges()}));}
  setSelectedList(numberingId:string|null,level=0,options?:{restart?:boolean;continuePrevious?:boolean;includeFollowingGroup?:boolean}):Promise<void>{return this.run(async()=>this.session.setListNumbering(await this.paragraphTargets(),numberingId,level,options));}
  defineWordStyle(input:WordStyleInput):Promise<void>{return this.run(()=>this.session.defineWordStyle(input));}
  defineWordNumbering(input:WordNumberingInput,image?:{bytes:Uint8Array;mimeType?:string}):Promise<void>{return this.run(()=>this.session.defineWordNumbering(input,image));}
  private keyboardFormat: {format:WordFormat;paragraph:WordParagraphProperties} | undefined;
  get hasKeyboardFormat(): boolean { return !!this.keyboardFormat; }
  copyKeyboardFormat(): void { this.keyboardFormat = this.captureFormatSnapshot(); }
  pasteKeyboardFormat(): Promise<void> { const snapshot = this.keyboardFormat; return this.run(async () => { if (snapshot) await this.session.applyFormatSnapshot(await this.ranges(), await this.paragraphTargets(), snapshot); }); }
  private painter: {format:WordFormat;paragraph:WordParagraphProperties} | undefined;
  formatPainterMode:"off"|"once"|"sticky"="off";
  private captureFormatSnapshot(): {format:WordFormat;paragraph:WordParagraphProperties} | undefined {
    const state=wordV3SelectionFormat(this.session,this.selection.range); if(!state)return undefined;
    return {format:Object.fromEntries(wordStage3MarkKeys.filter(key=>key!=="hyperlink"&&state[key]!==undefined).map(key=>[key,state[key]])) as WordFormat,paragraph:{properties:Object.fromEntries(Object.entries(state.paragraphProperties).filter(([key])=>/^(?:margin-|text-indent|text-align|line-height|break-|widows|orphans|border|background-color|--word-(?:paragraph|contextual|kinsoku|word-wrap|auto-space|overflow-punctuation|top-line|distributed|line-rule))/.test(key)))}};
  }
  setFormatPainter(mode:"off"|"once"|"sticky"):void { this.painter=mode==="off"?undefined:this.captureFormatSnapshot();this.formatPainterMode=this.painter?mode:"off"; }
  async applyFormatPainter():Promise<void>{if(!this.painter||this.formatPainterMode==="off")return;const snapshot=this.painter;await this.run(async()=>this.session.applyFormatSnapshot(await this.ranges(),await this.paragraphTargets(),snapshot));if(this.formatPainterMode==="once")this.setFormatPainter("off");}
  private focus(): WordV3Point { const point = this.selection.range?.focus; if (!point) throw new DocumentError("InvalidOperation", "Select a Word paragraph first."); return point; }
  async toggleMark(key: "bold" | "italic" | "underline" | "strike"): Promise<void> {
    return this.run(() => { const pending = this.typingFormat, active = pending && Object.prototype.hasOwnProperty.call(pending, key) ? pending[key] === true : wordV3SelectionFormat(this.session, this.selection.range)?.[key] ?? false; return this.applySelectionFormat(key === "underline" ? { underline: !active, underlineStyle: !active ? "single" : "none" } : { [key]: !active }); });
  }
  setFontFamily(family: string): Promise<void> {
    if (!family.trim() || /[;{}\u0000-\u001f]/.test(family)) return Promise.reject(new DocumentError("InvalidOperation", "Invalid font family."));
    const value = JSON.stringify(family.trim()); return this.format({ ascii: value, hAnsi: value, eastAsia: value, cs: value });
  }
  setFontSize(size: number | string): Promise<void> {
    if (typeof size === "number" ? !Number.isFinite(size) || size <= 0 || size > 1638 : !/^\d+(?:\.\d+)?(?:pt|px)$/.test(size) || Number.parseFloat(size) <= 0) return Promise.reject(new DocumentError("InvalidOperation", "Invalid font size."));
    return this.format({ fontSize: size });
  }
  private color(value: string | null): void { if (value !== null && (/[;{}!]|var\(/i.test(value) || lexer.matchProperty("color", value).error)) throw new DocumentError("InvalidOperation", "Invalid text color."); }
  setTextColor(color: string | null): Promise<void> { this.color(color); return this.format({ color }); }
  setHighlightColor(background: string | null): Promise<void> { this.color(background); return this.format({ background }); }
  clearFormatting(): Promise<void> { return this.format("clear"); }
  setHyperlink(url: string | null): Promise<void> {
    if (url !== null && !/^(?:https?:|mailto:)/i.test(url)) return Promise.reject(new DocumentError("InvalidOperation", "A hyperlink must use http, https or mailto."));
    return this.format({ hyperlink: url });
  }
  formatText(target: WordNodeTarget, from: number, to: number, format: WordFormat | "clear"): Promise<void> { return this.run(() => this.session.formatText(target, from, to, format)); }
  setParagraphStyle(styleId: string): Promise<void>;
  setParagraphStyle(target: WordNodeTarget, styleId: string): Promise<void>;
  setParagraphStyle(targetOrStyle: WordNodeTarget, styleId?: string): Promise<void> {
    return this.run(async () => { const target = styleId === undefined ? await this.paragraphTargets() : targetOrStyle; await this.session.setParagraphStyle(target, styleId ?? targetOrStyle as string); });
  }
  heading(target: WordNodeTarget, level: 1 | 2 | 3 | 4 | 5 | 6): Promise<void> { return this.setParagraphStyle(target, "Heading" + level); }
  setParagraphProperties(properties: WordParagraphProperties): Promise<void>;
  setParagraphProperties(target: WordNodeTarget, properties: WordParagraphProperties): Promise<void>;
  setParagraphProperties(targetOrProperties: WordNodeTarget | WordParagraphProperties, properties?: WordParagraphProperties): Promise<void> {
    return this.run(async () => {
      const point = properties === undefined ? await this.logicalPoint(this.focus()) : typeof targetOrProperties === "string" ? { chunkId: wordNodeChunk(this.session.getStyles().word, targetOrProperties) ?? this.session.loadedChunkIds.find(id => this.session.getChunk(id)?.nodes.has(targetOrProperties))!, nodeId: targetOrProperties, offset: 0 } : { ...targetOrProperties as Exclude<WordNodeTarget, string>, offset: 0 };
      const target = properties === undefined ? await this.paragraphTargets() : await this.logicalPoint(point);
      await this.session.setParagraphProperties(target, properties ?? targetOrProperties as WordParagraphProperties);
    });
  }
  toggleList(kind: "bullet" | "decimal" | null): Promise<void> {
    return this.run(async () => {
      const target = await this.logicalPoint(this.focus()), node = this.session.getChunk(target.chunkId)!.nodes.get(target.nodeId)!, list = wordV3ListState(this.session, node);
      const definitions = this.session.getStyles().word.metadata.word?.numbering ?? [], current = definitions.find(value => value.numberingId === list.numberingId);
      const format = current?.levels.find(level => level.level === list.level)?.format;
      const clear = kind === null || (kind === "decimal" ? !!format && format !== "bullet" && format !== "none" : format === kind);
      const id = clear ? null : definitions.find(value => value.levels[0]?.format === kind)?.numberingId ?? "doffi-" + kind;
      await this.session.setListNumbering(await this.paragraphTargets(), id, clear ? 0 : list.level);
    });
  }
  indentList(delta: number): Promise<void> {
    return this.run(async () => {
      if (!Number.isInteger(delta)) throw new DocumentError("InvalidOperation", "List indentation must be an integer.");
      const target = await this.logicalPoint(this.focus()), node = this.session.getChunk(target.chunkId)!.nodes.get(target.nodeId)!, list = wordV3ListState(this.session, node), id = list.numberingId;
      if (!id) {const state=wordV3SelectionFormat(this.session,this.selection.range),left=parseFloat(state?.paragraphProperties["margin-left"]??"0")||0;await this.session.setParagraphProperties(await this.paragraphTargets(),{properties:{"margin-left":(left+delta*24)+"pt"}});return;}
      await this.session.setListNumbering(await this.paragraphTargets(), list.level === 0 && delta < 0 ? null : id, Math.max(0, Math.min(8, list.level + delta)));
    });
  }
  insertTableAtSelection(rows: number, cols: number): Promise<string> {
    return this.run(async () => {
      const focus = this.focus(), view = this.session.getChunk(focus.chunkId)!;
      const outerTable = wordV3NodePath(view, focus.nodeId).find(node => node.kind === "table");
      const after = outerTable ? { chunkId: focus.chunkId, nodeId: outerTable.nodeId } : await this.logicalPoint(focus);
      return this.session.insertTable(after, rows, cols);
    });
  }
  private tableContext() { const context = wordV3TableContext(this.session, this.selection.range?.focus); if (!context) throw new DocumentError("InvalidOperation", "Select a table cell first."); return context; }
  insertRowRelative(position: "before" | "after"): Promise<string> {
    return this.run(() => { const cell = this.tableContext(); return this.session.insertTableRow({ chunkId: cell.chunkId, nodeId: cell.tableId }, cell.row + (position === "after" ? cell.rowSpan : 0)); });
  }
  insertColumnRelative(position: "before" | "after"): Promise<void> {
    return this.run(() => { const cell = this.tableContext(); return this.session.insertTableColumn({ chunkId: cell.chunkId, nodeId: cell.tableId }, cell.col + (position === "after" ? cell.colSpan : 0)); });
  }
  deleteCurrentRow(): Promise<void> { return this.run(() => { const cell = this.tableContext(); return this.session.deleteTableRow({ chunkId: cell.chunkId, nodeId: cell.tableId }, cell.row); }); }
  deleteCurrentColumn(): Promise<void> { return this.run(() => { const cell = this.tableContext(); return this.session.deleteTableColumn({ chunkId: cell.chunkId, nodeId: cell.tableId }, cell.col); }); }
  splitCurrentCell(): Promise<void> { return this.run(() => { const cell = this.tableContext(); return this.session.splitTableCell({ chunkId: cell.chunkId, nodeId: cell.cellNodeId }); }); }
  mergeSelectedCells(): Promise<void> {
    return this.run(() => {
      const range = this.selection.range, a = wordV3TableContext(this.session, range?.anchor), b = wordV3TableContext(this.session, range?.focus);
      if (!a || !b || a.tableId !== b.tableId || a.chunkId !== b.chunkId) throw new DocumentError("InvalidOperation", "Select one rectangular table region.");
      const fromRow = Math.min(a.row, b.row), fromCol = Math.min(a.col, b.col), toRow = Math.max(a.row + a.rowSpan, b.row + b.rowSpan) - 1, toCol = Math.max(a.col + a.colSpan, b.col + b.colSpan) - 1;
      const table = this.session.getChunk(a.chunkId)!.nodes.get(a.tableId)!, cells = wordV3TableCells(table).cells.filter(cell => cell.row <= toRow && cell.row + cell.rowSpan > fromRow && cell.col <= toCol && cell.col + cell.colSpan > fromCol);
      if (cells.length < 2 || cells.some(cell => cell.row < fromRow || cell.col < fromCol || cell.row + cell.rowSpan > toRow + 1 || cell.col + cell.colSpan > toCol + 1) || cells.reduce((total, cell) => total + cell.rowSpan * cell.colSpan, 0) !== (toRow - fromRow + 1) * (toCol - fromCol + 1)) throw new DocumentError("InvalidOperation", "Selected cells do not form a complete rectangle.");
      return this.session.mergeTableCells({ chunkId: a.chunkId, nodeId: a.tableId }, fromRow, fromCol, toRow, toCol);
    });
  }
  insertImageFile(file: File): Promise<string> {
    return this.run(async () => { const point = await this.logicalPoint(this.focus()), mimeType = file.type || ({ png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", webp: "image/webp", gif: "image/gif", svg: "image/svg+xml" } as Record<string, string>)[file.name.split(".").pop()?.toLowerCase() ?? ""];
      if (!mimeType?.startsWith("image/")) throw new DocumentError("InvalidOperation", "Choose an image file.");
      return this.session.insertImage(point, point.offset, new Uint8Array(await file.arrayBuffer()), mimeType);
    });
  }
  refreshDirectory(fieldNodeId: string): Promise<unknown> {
    if (!this.fields) return Promise.reject(new DocumentError("InvalidOperation", "Directory commands require a mounted Word editor."));
    const records = this.session.loadedChunkIds.flatMap(id => this.session.getChunk(id)!.records), removed = new Set(records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[]));
    const fields = [...this.session.getStyles().word.metadata.word?.fields ?? [], ...records.filter(record => record.field === "fields").map(record => record.value as unknown as { nodeId: string; instruction: string })];
    const field = [...fields].reverse().find(value => value.nodeId === fieldNodeId && !removed.has(value.nodeId)), args = tokenizeWordFieldArgs(field?.instruction ?? ""), kind = args[0]?.toUpperCase();
    if (kind === "TOC") return args.some(arg => arg.toLowerCase() === "\\c") ? this.fields().refreshDirectoryField(fieldNodeId) : this.fields().refreshToc(fieldNodeId);
    if (["INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "")) return this.fields().refreshDirectoryField(fieldNodeId);
    return Promise.reject(new DocumentError("InvalidOperation", "The selected field is not a directory."));
  }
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
  insertPageBreak(): Promise<void>;
  insertPageBreak(target: WordNodeTarget, offset: number): Promise<void>;
  insertPageBreak(target?: WordNodeTarget, offset?: number): Promise<void> { return this.run(async () => { const point = target === undefined ? await this.logicalPoint(this.focus()) : undefined; await this.session.insertPageBreak(target ?? point!, offset ?? point!.offset); }); }
  insertField(target: WordNodeTarget, offset: number, instruction: string, result = ""): Promise<void> { return this.run(() => this.session.insertField(target, offset, instruction, result)); }
  reviewRevisions(ids: readonly string[] | "all", decision: "accept" | "reject"): Promise<void> { return this.run(() => this.session.reviewRevisions(ids, decision)); }
  addAnnotation(anchor: ItemRangeAnchor | MovableContainerAnchor, body: string): Promise<string> { return this.run(() => this.session.addAnnotation(anchor, body)); }
  updateAnnotation(id: string, changes: { body?: string; status?: "open" | "resolved" | "closed" | "needs_reanchor" }): Promise<void> { return this.run(() => this.session.updateAnnotation(id, changes)); }
  resolveAnnotation(id: string, resolved = true): Promise<void> { return this.run(() => this.session.resolveAnnotation(id, resolved)); }
  removeAnnotation(id: string): Promise<void> { return this.run(() => this.session.removeAnnotation(id)); }
  undo(): Promise<boolean> { return this.run(() => this.session.undo()); }
  redo(): Promise<boolean> { return this.run(() => this.session.redo()); }
}
