import { useEffect, useRef, useState } from "react";
import { createOpaqueId, createWordDocument, createWordChunkPlan, createWordKernelSession, encodeChunkManifest, encodeChunkSnapshot, InMemoryChunkStore, openDocument } from "@doffi/core";
import type { WordKernelSession } from "@doffi/core";
import { mountWordV3Editor } from "@doffi/editor";
import type { WordV3EditorState, WordV3OutlineItem } from "@doffi/editor";
import { WordRibbon } from "./word/WordRibbon.js";
import { WordOutlinePanel } from "./word/WordOutlinePanel.js";
import { WordFindBar } from "./word/WordFindBar.js";
import { WordStatusBar } from "./word/WordStatusBar.js";
import "./word/workbench.css";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { renderWordV3Print } from "@doffi/render";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";

type Editor = ReturnType<typeof mountWordV3Editor>;
interface OpenedWord { readonly store: InMemoryChunkStore; readonly session: WordKernelSession; editor?: Editor; unsubscribe?: () => void }

const examples = [
  ["01-text-numbering.docx", "文字与编号"], ["02-table-merges.docx", "表格与合并"], ["03-images.docx", "图片"],
  ["04-styles-sections.docx", "样式与分节"], ["05-long-page-break.docx", "长文档与分页"], ["06-links-tabs.docx", "链接与制表符"],
  ["07-fields.docx", "字段与目录"], ["08-comments-revisions.docx", "批注与修订"], ["09-chinese-fonts.docx", "中文字体"],
] as const;
function sameState(a: WordV3EditorState | undefined, b: WordV3EditorState): boolean {
  return !!a && a.mode === b.mode && a.canUndo === b.canUndo && a.canRedo === b.canRedo && a.pageIndex === b.pageIndex && a.pageCount === b.pageCount && a.zoom === b.zoom && a.outline === b.outline && a.counts === b.counts && a.availableNumbering === b.availableNumbering && JSON.stringify(a.selection) === JSON.stringify(b.selection) && JSON.stringify(a.inTable) === JSON.stringify(b.inTable);
}
/** Host chrome stays outside the single virtual document canvas. */
export function WordV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const host = useRef<HTMLDivElement>(null);
  const current = useRef<OpenedWord | undefined>(undefined);
  const generation = useRef(0);
  const mode = useRef<"readonly" | "edit">("readonly");
  const [editing, setEditing] = useState(false);
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState("");
  const [name, setName] = useState("新建文档.docx");
  const [editor, setEditor] = useState<Editor | undefined>(undefined), [state, setState] = useState<WordV3EditorState | undefined>(undefined);
  const [pending, setPending] = useState(0), [outlineOpen, setOutlineOpen] = useState(true), [findMode, setFindMode] = useState<"find" | "replace" | undefined>(undefined);
  const [commentsVisible, setCommentsVisible] = useState(true), [reviewVisible, setReviewVisible] = useState(false), [linkRequest, setLinkRequest] = useState(0);
  const fetchAbort = useRef<AbortController | undefined>(undefined);
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));

  async function release(opened: OpenedWord | undefined): Promise<void> {
    if (!opened) return;
    opened.unsubscribe?.(); await opened.editor?.dispose(); await opened.session.dispose();
  }
  async function open(file?: File, example?: string): Promise<void> {
    if (file && file.size > 64 * 1024 * 1024) { report(new Error("文件不得超过 64 MiB。")); return; }
    mode.current = "readonly"; setEditing(false);
    const token = ++generation.current; fetchAbort.current?.abort(); const controller = new AbortController(); fetchAbort.current = controller;
    setBusy(true); setPending(0); setError(""); setEditor(undefined); setState(undefined); setFindMode(undefined); setReviewVisible(false); setCommentsVisible(true); setLinkRequest(0);
    const old = current.current; current.current = undefined;
    let next: OpenedWord | undefined;
    try {
      await release(old);
      const documentId = createOpaqueId();
      const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file || example) {
        const response = example ? await fetch(example, { signal: controller.signal }) : undefined;
        if (response && !response.ok) throw new Error("示例文档加载失败。");
        const bytes = file ? await file.arrayBuffer() : await response!.arrayBuffer();
        await importDocxToChunkedPackage(new Uint8Array(bytes), store, { documentId });
      } else {
        const plan = createWordChunkPlan(openDocument(createWordDocument({ documentId }), { kind: "document" }));
        await store.writeManifest(encodeChunkManifest(plan.manifest));
        await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
        for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock), snapshot.textCheckpoint?.clock ?? 0));
      }
      if (token !== generation.current || !host.current) return;
      next = { store, session: createWordKernelSession({ actorId: "playground-human", store, clientOptions: { inlineFallback: true } }) };
      await next.session.open();
      if (token !== generation.current || !host.current) { await release(next); return; }
      current.current = next;
      next.editor = mountWordV3Editor(host.current, { session: next.session, mode: mode.current, canvas: { fonts: wordWebFonts }, onRequest: request => { if (token !== generation.current) return; if (request === "link") setLinkRequest(value => value + 1); else if (request === "find" || request === "replace") setFindMode(request); }, onError: failure => { if (token === generation.current) report(failure); } });
      await next.editor.ready;
      if (token === generation.current) {
        const mounted = next.editor;
        next.unsubscribe = mounted.subscribe(snapshot => { if (token === generation.current) setState(previous => sameState(previous, snapshot) ? previous : snapshot); });
        mounted.review.element.style.display = "none";
        setEditor(mounted); setName(file?.name ?? example ?? "新建文档.docx"); setBusy(false);
      }
    } catch (failure) {
      if (current.current === next) current.current = undefined;
      await release(next).catch(() => {});
      if (token === generation.current) { report(failure); setBusy(false); }
    }
  }
  useEffect(() => {
    void open(initialFile);
    return () => { generation.current++; fetchAbort.current?.abort(); const previous = current.current; current.current = undefined; void release(previous).catch(() => {}); };
  }, []);
  function changeMode(): void {
    const next = mode.current === "edit" ? "readonly" : "edit";
    try { current.current?.editor?.setMode(next); mode.current = next; setEditing(next === "edit"); }
    catch (failure) { report(failure); }
  }
  async function execute(work: () => Promise<unknown>, restoreFocus = true): Promise<void> {
    const value = current.current, token = generation.current; if (!value?.editor) return;
    setPending(count => count + 1); setError("");
    try {
      await work(); await value.editor.idle();
      if (current.current === value && restoreFocus && value.editor.editable) { value.editor.canvas.stage.focus(); value.editor.input.restore(); }
      if (current.current === value) setState(value.editor.getState());
    } catch (failure) { if (token === generation.current) report(failure); }
    finally { if (token === generation.current) setPending(count => Math.max(0, count - 1)); }
  }
  function showComments(visible: boolean): void { setCommentsVisible(visible); const mounted = current.current?.editor; if (mounted) mounted.annotations.element.style.display = visible ? "" : "none"; }
  function showReview(visible: boolean): void {
    setReviewVisible(visible); const mounted = current.current?.editor; if (!mounted) return;
    mounted.review.element.style.display = visible ? "" : "none";
    if (visible) void execute(() => mounted.review.open(), false);
  }
  function navigateOutline(item: WordV3OutlineItem): void { const mounted = current.current?.editor; if (mounted) void execute(() => mounted.canvas.jumpToNode(item.nodeId, item.chunkId), false); }
  function changeZoom(factor: number): void { const mounted = current.current?.editor; if (mounted) void execute(() => mounted.setZoom(factor), false); }
  async function save(): Promise<void> {
    const active = current.current;
    if (!active?.editor || busy) return;
    setBusy(true); setError("");
    try {
      await active.editor.idle(); await active.session.flush();
      const result = await exportChunkedPackageToDocx(active.store);
      downloadBytes(result.bytes, name.replace(/\.docx$/i, "") + ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    } catch (failure) { report(failure); }
    finally { if (current.current === active) setBusy(false); }
  }
  async function print(): Promise<void> {
    const value = current.current;
    if (!value?.editor || busy) return;
    const popup = window.open("", "_blank");
    if (!popup) { report(new Error("请允许弹出打印预览窗口。")); return; }
    popup.document.title = name + " · 打印预览"; popup.document.body.style.cssText = "margin:0;background:#eef1f5";
    const status = popup.document.createElement("p"); status.textContent = "正在准备全部打印页…"; popup.document.body.append(status);
    setBusy(true); setError("");
    try {
      await value.editor.idle();
      const printed = await renderWordV3Print(value.session, { document: popup.document, fonts: wordWebFonts });
      if (popup.closed) { printed.dispose(); return; }
      const css = popup.document.createElement("style");
      css.textContent = "@media print{.word-v3-print-controls{display:none!important}body{background:white!important}}" + printed.pages.map((page, index) => { const setup = printed.layout.page(index).setup, id = "word-v3-print-" + index; page.style.setProperty("page", id); return `@page ${id}{size:${setup.width}pt ${setup.height}pt;margin:0}`; }).join("");
      popup.document.head.append(css); status.remove();
      const controls = popup.document.createElement("div"); controls.className = "word-v3-print-controls"; controls.style.cssText = "position:sticky;top:0;z-index:10;padding:12px;background:white;display:flex;gap:16px";
      const button = popup.document.createElement("button"); button.textContent = "打印 / 另存为 PDF"; button.onclick = () => popup.print();
      const count = popup.document.createElement("span"); count.dataset.printPages = String(printed.pages.length); count.textContent = "共 " + printed.pages.length + " 页"; controls.append(button, count); popup.document.body.prepend(controls);
      popup.addEventListener("beforeunload", () => printed.dispose(), { once: true });
    } catch (failure) { status.textContent = "打印准备失败：" + (failure instanceof Error ? failure.message : String(failure)); report(failure); }
    finally { if (current.current === value) setBusy(false); }
  }
  async function output(format: "pdf" | "png", print = false): Promise<void> { const value = current.current; if (!value || busy) return; setBusy(true); setError(""); try { await value.editor?.idle(); await value.session.flush(); await renderV3Output(value.store, name, format, print); } catch (failure) { report(failure); } finally { if (current.current === value) setBusy(false); } }
  return <main className="v3-workbench word-wb-shell">
    <header className="word-wb-header">
      <span className="word-wb-brand" aria-hidden="true">W</span><strong>Word</strong><span className="word-wb-document-name" title={name}>{name}</span>
      <button className="word-wb-mode-button" disabled={busy} onClick={changeMode}>{editing ? "切换查看" : "切换编辑"}</button>
      <label className="word-wb-open-file" tabIndex={busy ? -1 : 0} onKeyDown={event => { if (event.key === "Enter" || event.key === " ") { event.preventDefault(); event.currentTarget.querySelector<HTMLInputElement>("input")?.click(); } }}>打开 DOCX<input className="word-wb-file-input" aria-label="Word v3 打开 DOCX" type="file" accept=".docx" disabled={busy} onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file); }} /></label>
      <button disabled={busy} onClick={() => void open()}>新建文档</button>
      <select aria-label="Word 示例文档" value="" disabled={busy} onChange={event => { const path = event.currentTarget.value; if (path) void open(undefined, path); }}><option value="">示例文档</option>{examples.map(([path, label]) => <option key={path} value={path}>{label}</option>)}</select>
      <span className="word-wb-header-spacer" />
      <button disabled={busy} onClick={() => void save()}>下载 DOCX</button><button disabled={busy} onClick={() => void print()}>打印预览</button>
      <button disabled={busy} onClick={() => void output("pdf")}>下载 PDF</button><button disabled={busy} onClick={() => void output("png")}>下载 PNG</button><button onClick={onBack}>返回首页</button>
    </header>
    <div className="word-wb-view-tools"><button type="button" aria-pressed={outlineOpen} onClick={() => setOutlineOpen(value => !value)}>大纲</button><button type="button" disabled={busy} onClick={() => setFindMode("find")}>查找替换</button><span>{editing ? "编辑文档" : "查看文档"}</span>{pending > 0 && <span role="status">正在应用…</span>}</div>
    {editor && state && editing && <WordRibbon editor={editor} state={state} disabled={busy || pending > 0} linkRequest={linkRequest} commentsVisible={commentsVisible} reviewVisible={reviewVisible} onComments={showComments} onReview={showReview} onFind={replacing => setFindMode(replacing ? "replace" : "find")} run={execute} />}
    {busy && <p className="word-wb-message" role="status">正在准备文档…</p>}
    {error && <p className="word-wb-error" role="alert">{error}<button type="button" aria-label="关闭错误提示" onClick={() => setError("")}>×</button></p>}
    <div className="word-wb-body">
      {outlineOpen && <WordOutlinePanel items={state?.outline ?? []} onNavigate={navigateOutline} onClose={() => setOutlineOpen(false)} />}
      <div className="word-wb-document"><div ref={host} className="word-wb-canvas" aria-label="Word v3 文档画布" />
        {editor && findMode && <WordFindBar editor={editor} replacing={findMode === "replace"} onReplacing={value => setFindMode(value ? "replace" : "find")} onClose={() => setFindMode(undefined)} onError={report} />}
      </div>
    </div>
    <WordStatusBar state={state} zoom={state?.zoom ?? 1} disabled={busy || pending > 0} onZoom={changeZoom} />
  </main>;
}
