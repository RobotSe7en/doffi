import { useEffect, useMemo, useRef, useState } from "react";
import { tokenizeWordFieldArgs } from "@doffi/render";
import type { WordNodeView } from "@doffi/core";
import type { WordV3Editor, WordV3EditorState } from "@doffi/editor";

function paragraph(node: WordNodeView): WordNodeView | undefined {
  if (node.text !== undefined && !Object.prototype.hasOwnProperty.call(node.attributes, "data-word-native-object")) return node;
  for (const child of node.children) { const found = paragraph(child); if (found) return found; }
  return undefined;
}
function familyName(value: string | null | undefined): string { return (value ?? "").replace(/^['"]|['"]$/g, ""); }
function fontPoints(value: string | number | null | undefined): number { const size = typeof value === "number" ? value : Number.parseFloat(value ?? "12"); return Number.isFinite(size) ? typeof value === "string" && /px$/.test(value) ? size * .75 : size : 12; }
function colorValue(value: string | null | undefined, fallback: string): string { return /^#[\da-f]{6}$/i.test(value ?? "") ? value! : fallback; }

export function WordRibbon({ editor, state, disabled, linkRequest, commentsVisible, reviewVisible, onComments, onReview, onFind, run }: {
  readonly editor: WordV3Editor; readonly state: WordV3EditorState; readonly disabled: boolean;
  readonly linkRequest: number; readonly commentsVisible: boolean; readonly reviewVisible: boolean;
  readonly onComments: (visible: boolean) => void; readonly onReview: (visible: boolean) => void;
  readonly onFind: (replacing: boolean) => void;
  readonly run: (work: () => Promise<unknown>, restoreFocus?: boolean) => Promise<void>;
}) {
  const imageInput = useRef<HTMLInputElement>(null), format = state.selection, [rows, setRows] = useState(2), [columns, setColumns] = useState(2);
  const [fontSize, setFontSize] = useState("12"), [directoryId, setDirectoryId] = useState(""), [linkOpen, setLinkOpen] = useState(false), [url, setUrl] = useState("");
  const fontSizeInput = useRef<HTMLInputElement>(null);
  useEffect(() => { if (fontSizeInput.current !== document.activeElement) { setFontSize(String(fontPoints(format?.fontSize))); } }, [format?.fontSize, format?.paragraphId]);
  useEffect(() => { if (linkRequest) { setUrl(editor.getState().selection?.hyperlink ?? ""); setLinkOpen(true); } }, [linkRequest, editor]);
  const fields = useMemo(() => {
    const records = editor.session.loadedChunkIds.flatMap(id => editor.session.getChunk(id)!.records), removed = new Set(records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[]));
    const entries = new Map([...editor.session.getStyles().word.metadata.word?.fields ?? [], ...records.filter(record => record.field === "fields").map(record => record.value as unknown as { nodeId: string; instruction: string })].map(field => [field.nodeId, field]));
    return [...entries.values()].flatMap(field => { const args = tokenizeWordFieldArgs(field.instruction), kind = args[0]?.toUpperCase(); return !removed.has(field.nodeId) && ["TOC", "INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "") ? [{ id: field.nodeId, label: kind === "TOC" ? args.some(arg => arg.toLowerCase() === "\\c") ? "图表目录" : "目录" : kind === "INDEX" ? "索引" : kind === "TOA" ? "引文目录" : "参考文献" }] : []; });
  }, [editor, state.counts]);
  const selectedField = fields.some(field => field.id === directoryId) ? directoryId : fields[0]?.id ?? "";
  const family = familyName(format?.fontFamily), families = [...new Set([family, "宋体", "黑体", "仿宋", "楷体", "Arial", "Calibri", "Times New Roman"].filter(Boolean))];
  const defaultStyleId = editor.session.getStyles().word.metadata.word?.styles.find(style => style.kind === "paragraph" && style.default)?.styleId ?? "Normal";
  const styleValue = format?.styleId === defaultStyleId ? "正文" : format?.styleId ?? "正文", knownStyle = ["正文", "Heading1", "Heading2", "Heading3"].includes(styleValue);
  const list = state.availableNumbering.find(value => value.numberingId === format?.numberingId)?.kind;
  async function tableAction(work: () => Promise<unknown>): Promise<void> {
    const before = editor.getState().inTable, beforeRange = editor.selection.range;
    await work();
    if (editor.selection.range !== beforeRange && editor.getState().selection?.collapsed === false) return;
    if (!before) return;
    if (editor.selection.range !== beforeRange && editor.getState().selection && editor.session.getChunk(before.chunkId)?.nodes.has(before.cellNodeId)) return;
    const table = editor.session.getChunk(before.chunkId)?.nodes.get(before.tableId); if (!table) return;
    const sourceRows = table.children.flatMap(child => child.kind === "row" ? [child] : child.children.filter(node => node.kind === "row")), row = sourceRows[Math.min(before.row, sourceRows.length - 1)];
    const cells = row?.children.filter(node => node.kind === "cell") ?? [], selected = cells[Math.min(before.col, cells.length - 1)], target = selected && paragraph(selected) || paragraph(table);
    if (target) { editor.selection.set({ chunkId: before.chunkId, nodeId: target.nodeId, offset: 0 }); editor.changedSelection(); }
  }
  async function insertTable(): Promise<void> {
    const id = await editor.commands.insertTableAtSelection(rows, columns), chunkId = editor.session.loadedChunkIds.find(value => editor.session.getChunk(value)?.nodes.has(id));
    const table = chunkId ? editor.session.getChunk(chunkId)?.nodes.get(id) : undefined, target = table && paragraph(table);
    if (chunkId && target) { editor.selection.set({ chunkId, nodeId: target.nodeId, offset: 0 }); editor.changedSelection(); await editor.canvas.jumpToNode(id, chunkId); }
  }
  function commitFontSize(): void { const value = Number(fontSize); if (Number.isFinite(value) && value > 0 && String(value) !== String(fontPoints(format?.fontSize))) void run(() => editor.commands.setFontSize(value)); }
  const noSelection = !format, noTextSelection = !format || format.collapsed;
  const paragraphNode = format ? editor.session.getChunk(format.chunkId)?.nodes.get(format.paragraphId) : undefined, rawLineHeight = paragraphNode?.properties["css:line-height"], lineHeight = typeof rawLineHeight === "string" ? rawLineHeight : "";
  const lineHeights = [...new Set(["1", "1.15", "1.5", "2", "2.5", "3", lineHeight].filter(Boolean))];
  return <section className="word-wb-ribbon" aria-label="Word 功能区" onPointerDown={event => { if ((event.target as Element).closest("button")) event.preventDefault(); }}>
    <fieldset disabled={disabled}>
      <div className="word-wb-ribbon-group"><div className="word-wb-group-controls">
        <button type="button" disabled={!state.canUndo} onClick={() => void run(() => editor.commands.undo())}>撤销</button><button type="button" disabled={!state.canRedo} onClick={() => void run(() => editor.commands.redo())}>重做</button>
        <label>样式<select aria-label="段落样式" value={styleValue} disabled={noSelection} onChange={event => { const value = event.currentTarget.value; void run(() => editor.commands.setParagraphStyle(value)); }}><option value="正文">正文</option><option value="Heading1">标题 1</option><option value="Heading2">标题 2</option><option value="Heading3">标题 3</option>{!knownStyle && <option value={styleValue}>{styleValue}</option>}</select></label>
      </div><span className="word-wb-group-caption">历史与样式</span></div>
      <div className="word-wb-ribbon-group word-wb-font-group"><div className="word-wb-group-controls">
        <select aria-label="字体" value={family} disabled={noSelection} onChange={event => { const value = event.currentTarget.value; void run(() => editor.commands.setFontFamily(value)); }}>{!family && <option value="">默认字体</option>}{families.map(value => <option key={value} value={value}>{value}</option>)}</select>
        <input ref={fontSizeInput} className="word-wb-size-input" type="number" min="1" max="1638" step="0.5" aria-label="字号" value={fontSize} disabled={noSelection} onChange={event => setFontSize(event.currentTarget.value)} onBlur={commitFontSize} onKeyDown={event => { if (event.key === "Enter") { event.preventDefault(); event.currentTarget.blur(); } }} />
        <button type="button" className="word-wb-bold" aria-label="加粗" aria-pressed={format?.bold ?? false} disabled={noSelection} onClick={() => void run(() => editor.commands.toggleMark("bold"))}>B</button><button type="button" className="word-wb-italic" aria-label="斜体" aria-pressed={format?.italic ?? false} disabled={noSelection} onClick={() => void run(() => editor.commands.toggleMark("italic"))}>I</button><button type="button" className="word-wb-underline" aria-label="下划线" aria-pressed={format?.underline ?? false} disabled={noSelection} onClick={() => void run(() => editor.commands.toggleMark("underline"))}>U</button><button type="button" className="word-wb-strike" aria-label="删除线" aria-pressed={format?.strike ?? false} disabled={noSelection} onClick={() => void run(() => editor.commands.toggleMark("strike"))}>S</button>
        <label className="word-wb-color-label">字色<input aria-label="文字颜色" type="color" value={colorValue(format?.color, "#000000")} disabled={noSelection} onChange={event => { const value = event.currentTarget.value; void run(() => editor.commands.setTextColor(value)); }} /></label><label className="word-wb-color-label">高亮<input aria-label="高亮颜色" type="color" value={colorValue(format?.background, "#ffff00")} disabled={noSelection} onChange={event => { const value = event.currentTarget.value; void run(() => editor.commands.setHighlightColor(value)); }} /></label>
        <button type="button" disabled={noSelection} onClick={() => void run(() => editor.commands.setHighlightColor(null))}>清除高亮</button><button type="button" disabled={noTextSelection} onClick={() => void run(() => editor.commands.clearFormatting())}>清除格式</button>
      </div><span className="word-wb-group-caption">字体</span></div>
      <div className="word-wb-ribbon-group"><div className="word-wb-group-controls">
        {([['left', '左对齐'], ['center', '居中'], ['right', '右对齐'], ['justify', '两端对齐']] as const).map(([align, label]) => <button key={align} type="button" disabled={noSelection} aria-pressed={format?.align === align} onClick={() => void run(() => editor.commands.setParagraphProperties({ align }))}>{label}</button>)}
        <label>行距<select aria-label="行距" value={lineHeight} disabled={noSelection} onChange={event => { const value = Number(event.currentTarget.value); if (value) void run(() => editor.commands.setParagraphProperties({ lineHeight: value })); }}><option value="">默认</option>{lineHeights.map(value => <option key={value} value={value}>{value}{/^[\d.]+$/.test(value) ? " 倍" : ""}</option>)}</select></label>
        <button type="button" disabled={noSelection} aria-pressed={list === "bullet"} onClick={() => void run(() => editor.commands.toggleList("bullet"))}>无序列表</button><button type="button" disabled={noSelection} aria-pressed={list === "decimal"} onClick={() => void run(() => editor.commands.toggleList("decimal"))}>有序列表</button>
        <button type="button" disabled={!format?.numberingId} onClick={() => void run(() => editor.commands.indentList(-1))}>减少列表缩进</button><button type="button" disabled={!format?.numberingId} onClick={() => void run(() => editor.commands.indentList(1))}>增加列表缩进</button>
      </div><span className="word-wb-group-caption">段落与列表</span></div>
      <div className="word-wb-ribbon-group"><div className="word-wb-group-controls">
        <label>行<input className="word-wb-mini-input" aria-label="表格行数" type="number" min="1" max="100" value={rows} onChange={event => setRows(Number(event.currentTarget.value))} /></label><label>列<input className="word-wb-mini-input" aria-label="表格列数" type="number" min="1" max="100" value={columns} onChange={event => setColumns(Number(event.currentTarget.value))} /></label><button type="button" disabled={noSelection} onClick={() => void run(insertTable)}>插入表格</button>
        <button type="button" disabled={noSelection} onClick={() => imageInput.current?.click()}>插入图片</button><input ref={imageInput} className="word-wb-file-input" aria-label="Word 插入图片" type="file" accept=".png,.jpg,.jpeg,.gif,.webp,.svg" onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void run(() => editor.commands.insertImageFile(file)); }} />
        <button type="button" disabled={noSelection} onClick={() => void run(() => editor.commands.insertPageBreak())}>插入分页符</button><button type="button" disabled={noTextSelection} onClick={() => { setUrl(format?.hyperlink ?? ""); setLinkOpen(true); }}>插入链接</button>
      </div><span className="word-wb-group-caption">插入</span></div>
      {state.inTable && <div className="word-wb-ribbon-group word-wb-table-tools" aria-label="表格工具"><div className="word-wb-group-controls">
        <button type="button" onClick={() => void run(() => tableAction(() => editor.commands.insertRowRelative("before")))}>在上方插入行</button><button type="button" onClick={() => void run(() => tableAction(() => editor.commands.insertRowRelative("after")))}>在下方插入行</button><button type="button" onClick={() => void run(() => tableAction(() => editor.commands.deleteCurrentRow()))}>删除当前行</button>
        <button type="button" onClick={() => void run(() => tableAction(() => editor.commands.insertColumnRelative("before")))}>在左侧插入列</button><button type="button" onClick={() => void run(() => tableAction(() => editor.commands.insertColumnRelative("after")))}>在右侧插入列</button><button type="button" onClick={() => void run(() => tableAction(() => editor.commands.deleteCurrentColumn()))}>删除当前列</button>
        <button type="button" disabled={format?.collapsed} onClick={() => void run(() => tableAction(() => editor.commands.mergeSelectedCells()))}>合并单元格</button><button type="button" disabled={state.inTable.rowSpan === 1 && state.inTable.colSpan === 1} onClick={() => void run(() => tableAction(() => editor.commands.splitCurrentCell()))}>拆分单元格</button>
      </div><span className="word-wb-group-caption">表格 · {state.inTable.row + 1} 行 {state.inTable.col + 1} 列</span></div>}
      <div className="word-wb-ribbon-group"><div className="word-wb-group-controls">
        <select aria-label="文档目录" value={selectedField} disabled={!fields.length} onChange={event => setDirectoryId(event.currentTarget.value)}>{!fields.length && <option value="">未发现目录</option>}{fields.map((field, index) => <option key={field.id} value={field.id}>{field.label} {index + 1}</option>)}</select>
        <button type="button" onClick={() => void run(async () => { await editor.session.ensureChunksLoaded(editor.session.getStyles().word.chunks.map(chunk => chunk.chunkId)); await editor.refresh(); }, false)}>扫描目录</button><button type="button" disabled={!selectedField} onClick={() => void run(() => editor.commands.refreshDirectory(selectedField))}>更新目录</button>
        <button type="button" disabled={!format || format.collapsed} onClick={() => { onComments(true); editor.annotations.openComposer(); }}>添加批注</button><button type="button" aria-pressed={commentsVisible} onClick={() => onComments(!commentsVisible)}>显示批注</button><button type="button" aria-pressed={reviewVisible} onClick={() => onReview(!reviewVisible)}>修订面板</button><button type="button" onClick={() => onFind(false)}>查找</button><button type="button" onClick={() => onFind(true)}>替换</button>
      </div><span className="word-wb-group-caption">目录与审阅</span></div>
    </fieldset>
    {linkOpen && <form className="word-wb-link" role="dialog" aria-label="编辑链接" onSubmit={event => { event.preventDefault(); void run(async () => { await editor.commands.setHyperlink(url.trim() || null); setLinkOpen(false); }); }}><label>链接地址<input autoFocus aria-label="链接地址" type="text" value={url} placeholder="https:// 或 mailto:" onChange={event => setUrl(event.currentTarget.value)} /></label><div><button type="submit" disabled={noTextSelection}>应用链接</button><button type="button" disabled={noTextSelection} onClick={() => void run(async () => { await editor.commands.setHyperlink(null); setLinkOpen(false); })}>移除链接</button><button type="button" onClick={() => setLinkOpen(false)}>取消链接</button></div></form>}
  </section>;
}
