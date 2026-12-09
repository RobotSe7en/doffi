import { useEffect, useRef, useState } from "react";
import { createOpaqueId, createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "@doffi/core";
import type { KernelValue, WorkbookKernelSession } from "@doffi/core";
import { mountWorkbookV3Editor } from "@doffi/editor";
import type { WorkbookV3EditorState } from "@doffi/editor";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "@doffi/office";
import { loadWordWebFonts } from "@doffi/render";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { blankWorkbookStyleLabels, initializeBlankWorkbook } from "./workbook/blank-xlsx.js";
import { WorkbookRibbon } from "./workbook/WorkbookRibbon.js";
import type { WorkbookWorkbenchAction } from "./workbook/WorkbookRibbon.js";
import { FormulaBar } from "./workbook/FormulaBar.js";
import { SheetTabsBar } from "./workbook/SheetTabsBar.js";
import { WorkbookFindBar } from "./workbook/WorkbookFindBar.js";
import { WorkbookStatusBar } from "./workbook/WorkbookStatusBar.js";
import "./workbook/workbench.css";

type Editor = ReturnType<typeof mountWorkbookV3Editor>;
interface Opened { readonly store: InMemoryWorkbookChunkStore; readonly session: WorkbookKernelSession; editor?: Editor; unsubscribe?: () => void }
const examples = [["01-values-text.xlsx", "数值与文本"], ["02-styles-dates.xlsx", "样式与日期"], ["03-structure.xlsx", "行列与合并"], ["04-formulas-names.xlsx", "公式与名称"], ["05-native-table.xlsx", "原生表格"], ["06-rules-validation.xlsx", "条件格式与验证"], ["07-three-charts.xlsx", "基础图表"], ["08-images-shapes.xlsx", "图片与形状"], ["09-classic-notes.xlsx", "经典批注"], ["10-modern-threads.xlsx", "现代批注"], ["11-print-layout.xlsx", "打印布局"], ["12-multi-sheet-filter.xlsx", "多表筛选"], ["13-date-1904.xlsx", "1904 日期"], ["14-preserved-formulas.xlsx", "公式保真"], ["15-ten-thousand-rows.xlsx", "一万行数据"], ["16-sparse-far-cell.xlsx", "稀疏远端单元格"]] as const;
const previewIssueLabels: Readonly<Record<string, string>> = {
  "reference-error": "部分图表引用已失效。", "unresolved-reference": "部分图表引用暂时无法解析。", "non-scalar-label": "部分图表标签没有可显示的单一值。",
  "stale-cell": "部分图表数据尚未重新计算。", "unavailable-cell": "部分图表数据无法计算。", "imported-cell": "部分图表数据只有来源文件的历史结果。", "error-point": "部分图表数据包含错误值。",
  "negative-pie-magnitude": "饼图按负数的绝对值绘制，标签保留原始符号。", "drawing-text-overflow": "部分对象文字超出其边界。", "approximate-shadow": "部分对象阴影采用近似效果。", "chart-label-overflow": "部分图表标签超出其边界。", "chart-title-overflow": "部分图表标题超出其边界。",
};

function sameWorkbookState(a: WorkbookV3EditorState | undefined, b: WorkbookV3EditorState): boolean {
  if (!a) return false;
  return a.mode === b.mode && a.canUndo === b.canUndo && a.canRedo === b.canRedo && a.activeSheetId === b.activeSheetId && a.address === b.address && a.editing === b.editing && a.composing === b.composing && a.formulaInput === b.formulaInput
    && a.selection.from.row === b.selection.from.row && a.selection.from.column === b.selection.from.column && a.selection.to.row === b.selection.to.row && a.selection.to.column === b.selection.to.column
    && a.summary.totalCells === b.summary.totalCells && a.summary.truncated === b.summary.truncated && a.summary.count === b.summary.count && a.summary.numericCount === b.summary.numericCount && a.summary.sum === b.summary.sum && a.summary.average === b.summary.average && a.summary.min === b.summary.min && a.summary.max === b.summary.max
    && a.sheets.length === b.sheets.length && a.sheets.every((sheet, i) => { const other = b.sheets[i]!; return sheet.sheetId === other.sheetId && sheet.name === other.name && sheet.rowCount === other.rowCount && sheet.columnCount === other.columnCount; });
}

export function WorkbookV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const host = useRef<HTMLDivElement>(null), active = useRef<Opened | undefined>(undefined), generation = useRef(0), mode = useRef<"readonly" | "edit">("readonly"), clipboard = useRef<string | undefined>(undefined), formulaDraft = useRef<string | undefined>(undefined);
  const queue = useRef<Promise<void>>(Promise.resolve()), pending = useRef(0);
  const [fontMessages, setFontMessages] = useState<readonly string[]>([]);
  const [previewMessages, setPreviewMessages] = useState<readonly string[]>([]);
  const [busy, setBusy] = useState(true), [error, setError] = useState(""), [name, setName] = useState("新建工作簿.xlsx"), [editor, setEditor] = useState<Editor | undefined>(undefined), [state, setState] = useState<WorkbookV3EditorState | undefined>(undefined), [styles, setStyles] = useState<readonly KernelValue[]>([]), [blank, setBlank] = useState(true), [activeStyle, setActiveStyle] = useState(0), [revision, setRevision] = useState(0), [finding, setFinding] = useState(false), [hasClipboard, setHasClipboard] = useState(false);
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  async function release(value: Opened | undefined): Promise<void> { if (value) { value.unsubscribe?.(); await value.editor?.dispose(); await value.session.dispose(); } }
  async function open(file?: File): Promise<void> {
    if (file && file.size > 64 * 1024 * 1024) { report(new Error("文件不得超过 64 MiB。")); return; }
    const token = ++generation.current; pending.current = 0; setBusy(true); setError(""); setFontMessages([]); setPreviewMessages([]); setFinding(false); setEditor(undefined); setState(undefined); setStyles([]); clipboard.current = undefined; formulaDraft.current = undefined; setHasClipboard(false); mode.current = "readonly";
    const old = active.current; active.current = undefined; let next: Opened | undefined;
    try {
      await release(old); const documentId = createOpaqueId(), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file) await importXlsxToChunkedPackage(new Uint8Array(await file.arrayBuffer()), store, { documentId });
      else await initializeBlankWorkbook(store, documentId);
      if (token !== generation.current || !host.current) return;
      next = { store, session: createWorkbookKernelSession({ actorId: "playground-human", store, clientOptions: {} }) }; await next.session.open();
      if (token !== generation.current || !host.current) { await release(next); return; }
      if (file) { const css = next.session.getStyles().themeCss.toLowerCase(), requested = new Set(wordWebFonts.flatMap(font => [font.family, ...font.aliases].filter(family => css.includes(family.toLowerCase())))); await loadWordWebFonts(document, wordWebFonts, requested); }
      if (token !== generation.current || !host.current) { await release(next); return; }
      active.current = next;
      next.editor = mountWorkbookV3Editor(host.current, next.session, { mode: "readonly", chrome: { footer: false, review: false }, onSheetChange: () => { if (token === generation.current) { setPreviewMessages([]); setFontMessages([]); } }, onError: failure => { if (token === generation.current) report(failure); }, onDiagnostic: issue => {
        const message = previewIssueLabels[issue.reason]; if (token === generation.current && message) setPreviewMessages(previous => previous.includes(message) ? previous : [...previous, message]);
      }, onFontDiagnostics: fonts => {
        if (token !== generation.current) return;
        const substitutions = [...new Set(fonts.filter(font => font.substituted).map(font => `${font.requestedFamily} → ${font.selectedFamily}`))], missing = [...new Set(fonts.flatMap(font => font.missingCharacters))], messages: string[] = [];
        if (substitutions.length) messages.push(`对象预览使用了替代字体：${substitutions.slice(0, 5).join("；")}${substitutions.length > 5 ? `（共 ${substitutions.length} 项）` : ""}`);
        if (missing.length) messages.push(`部分文字缺少字形：${missing.slice(0, 16).join("")}${missing.length > 16 ? `（共 ${missing.length} 个字符）` : ""}`);
        if (fonts.some(font => !font.glyphAuditComplete)) messages.push("当前环境未完成全部字形检查。");
        setFontMessages(previous => previous.length === messages.length && previous.every((message, index) => message === messages[index]) ? previous : messages);
      } });
      const update = (snapshot: WorkbookV3EditorState): void => { if (token === generation.current) setState(previous => sameWorkbookState(previous, snapshot) ? previous : snapshot); };
      const offState = next.editor.subscribe(update), session = next.session;
      const offSource = session.onChange(() => { if (token === generation.current) { setRevision(value => value + 1); setStyles(session.getStyles().workbook.styles); setPreviewMessages([]); } }); next.unsubscribe = () => { offState(); offSource(); };
      await next.editor.ready;
      if (token === generation.current) { setEditor(next.editor); setState(next.editor.getState()); setStyles(session.getStyles().workbook.styles); setRevision(value => value + 1); setActiveStyle(0); setBlank(!file); setName(file?.name ?? "新建工作簿.xlsx"); setBusy(false); }
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; const old = active.current; active.current = undefined; void release(old).catch(() => {}); }; }, []);
  const run: WorkbookWorkbenchAction = (action, options) => {
    const value = active.current, token = generation.current; if (!value?.editor) return;
    pending.current++; setBusy(true); setError("");
    queue.current = queue.current.catch(() => {}).then(async () => {
      if (token !== generation.current || active.current !== value) return;
      if (value.editor!.floatingEditor?.isComposing) throw new Error("请先完成当前输入。");
      await value.editor!.settled();
      if (options?.commitInput !== false) {
        if (formulaDraft.current !== undefined) { await value.editor!.commitFormulaInput(formulaDraft.current); formulaDraft.current = undefined; }
        else await value.editor!.floatingEditor?.commit();
      }
      await value.editor!.settled();
      if (token !== generation.current || active.current !== value) return;
      await action(); await value.editor!.settled(); await value.editor!.clipboardReady();
      if (token === generation.current && active.current === value) { const snapshot = value.editor!.getState(); setState(previous => sameWorkbookState(previous, snapshot) ? previous : snapshot); }
    }).catch(failure => { if (token === generation.current && active.current === value) report(failure); })
      .finally(() => { if (token === generation.current && active.current === value) { pending.current--; setBusy(pending.current > 0); } });
  };
  function changeMode(): void { const value = active.current?.editor; if (!value || busy) return; const next = mode.current === "edit" ? "readonly" : "edit"; if (value.floatingEditor?.isComposing) { report(new Error("请先完成当前输入。")); return; } const apply = async (): Promise<void> => { value.setMode(next); mode.current = next; setState(value.getState()); }; if (mode.current === "edit") run(apply); else void apply(); }
  async function loadExample(example: string): Promise<void> { const token = generation.current; setBusy(true); setError(""); try { const response = await fetch("xlsx/" + example); if (!response.ok) throw new Error("示例文档加载失败。"); const bytes = await response.arrayBuffer(); if (token === generation.current) await open(new File([bytes], example, { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" })); } catch (failure) { if (token === generation.current) { report(failure); setBusy(false); } } }
  async function prepareOutput(value: Opened): Promise<void> { await value.editor?.settled(); if (value.editor?.floatingEditor?.isComposing) throw new Error("请完成当前输入后保存。"); if (formulaDraft.current !== undefined) { await value.editor!.commitFormulaInput(formulaDraft.current); formulaDraft.current = undefined; } else await value.editor?.floatingEditor?.commit(); await value.editor?.settled(); await value.session.flush(); }
  async function save(): Promise<void> { const value = active.current; if (!value || busy) return; setBusy(true); setError(""); try { await prepareOutput(value); const result = await exportChunkedPackageToXlsx(value.store); downloadBytes(result.bytes, name.replace(/\.xlsx$/i, "") + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); } catch (failure) { report(failure); } finally { if (active.current === value) setBusy(false); } }
  async function output(format: "pdf" | "png", print = false): Promise<void> { const value = active.current; if (!value || busy) return; setBusy(true); setError(""); try { await prepareOutput(value); await renderV3Output(value.store, name, format, print); } catch (failure) { report(failure); } finally { if (active.current === value) setBusy(false); } }
  return <main className="v3-workbench workbook-wb-root">
    <header className="workbook-wb-header">
      <span className="workbook-wb-logo" aria-hidden="true">X</span><strong>Workbook</strong><span className="workbook-wb-document" title={name}>{name}</span>
      <button className="workbook-wb-mode-button" disabled={busy} onClick={changeMode}>{state?.mode === "edit" ? "切换查看" : "切换编辑"}</button>
      <button disabled={busy} onClick={() => void open()}>新建工作簿</button>
      <label className="workbook-wb-open" aria-disabled={busy}>打开 XLSX<input className="workbook-wb-file" aria-label="Workbook v3 打开 XLSX" type="file" accept=".xlsx" disabled={busy} onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file); }} /></label>
      <select aria-label="工作簿示例" value="" disabled={busy} onChange={event => { if (event.currentTarget.value) void loadExample(event.currentTarget.value); }}><option value="">示例文档</option>{examples.map(([file, label]) => <option key={file} value={file}>{label}</option>)}</select>
      <div className="workbook-wb-header-actions"><button disabled={busy} onClick={() => void save()}>下载 XLSX</button><button disabled={busy} onClick={() => void output("pdf", true)}>打印预览</button><button disabled={busy} onClick={() => void output("pdf")}>下载 PDF</button><button disabled={busy} onClick={() => void output("png")}>下载 PNG</button><button onClick={onBack}>返回首页</button></div>
    </header>
    <WorkbookRibbon key={name + String(blank)} editor={editor} state={state} busy={busy} styles={styles} {...(blank ? { styleLabels: blankWorkbookStyleLabels } : {})} activeStyle={activeStyle} run={run} onFind={() => setFinding(value => !value)} onCopy={cut => run(async () => { clipboard.current = cut ? await editor!.cutSelection() : await editor!.copySelection(); setHasClipboard(true); })} onPaste={() => run(() => editor!.paste(clipboard.current ?? ""))} hasClipboard={hasClipboard} />
    <FormulaBar editor={editor} state={state} busy={busy} revision={revision} run={run} onStyle={setActiveStyle} onError={report} onDraft={value => { formulaDraft.current = value; }} />
    {busy && <div className="workbook-wb-progress" role="status">正在处理工作簿…</div>}{error && <div className="workbook-wb-error" role="alert">{error}<button aria-label="关闭错误" onClick={() => setError("")}>×</button></div>}
    <div className="workbook-wb-stage"><div ref={host} className="workbook-wb-canvas" aria-label="Workbook v3 文档画布" onPasteCapture={event => { const value = active.current?.editor, target = event.target as HTMLElement | null; if (!value || pending.current === 0 || mode.current !== "edit" || value.floatingEditor || target && typeof target.closest === "function" && target.closest("input,textarea,select,button,[contenteditable=true]")) return; const text = event.clipboardData?.getData("text/plain"); if (text === undefined) return; event.preventDefault(); event.stopPropagation(); event.nativeEvent.stopPropagation(); run(() => value.paste(text)); }} onCopy={event => { if (event.defaultPrevented) { clipboard.current = event.clipboardData.getData("text/plain"); setHasClipboard(true); } }} onCut={event => { if (event.defaultPrevented) { clipboard.current = event.clipboardData.getData("text/plain"); setHasClipboard(true); } }} />{finding && editor && <WorkbookFindBar key={state?.activeSheetId} editor={editor} run={run} onClose={() => setFinding(false)} onError={report} />}</div>
    {fontMessages.length + previewMessages.length > 0 && <details className="workbook-wb-font-notes"><summary>对象预览提示（{fontMessages.length + previewMessages.length}）</summary>{[...fontMessages, ...previewMessages].map(message => <p key={message}>{message}</p>)}</details>}
    <SheetTabsBar editor={editor} state={state} busy={busy} run={run} /><WorkbookStatusBar state={state} />
  </main>;
}
