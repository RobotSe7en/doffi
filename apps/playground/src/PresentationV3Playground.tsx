import { useEffect, useRef, useState } from "react";
import { createOpaqueId, createPresentationKernelSession, InMemoryChunkStore, createPresentation, createPresentationChunkPlan, openDocument, encodeChunkManifest, encodeChunkSnapshot } from "@doffi/core";
import type { PresentationKernelSession } from "@doffi/core";
import { mountPresentationV3Editor } from "@doffi/editor";
import type { PresentationV3Editor, PresentationV3EditorState } from "@doffi/editor";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "@doffi/office";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { PresentationRibbon } from "./presentation/PresentationRibbon.js";
import { SlideThumbRail } from "./presentation/SlideThumbRail.js";
import { InspectorPanel } from "./presentation/InspectorPanel.js";
import { NotesBar } from "./presentation/NotesBar.js";
import "./presentation/workbench.css";
interface Opened { readonly store: InMemoryChunkStore; readonly session: PresentationKernelSession; editor?: PresentationV3Editor; off?: () => void }
const examples = [
  ["01-rich-text.pptx", "富文本与字体"], ["02-theme-placeholders.pptx", "主题与占位符"], ["03-masters-layouts.pptx", "母版与版式"], ["04-shapes.pptx", "预设形状"], ["05-groups.pptx", "组合对象"], ["06-connectors.pptx", "连接线"], ["07-images.pptx", "图片"], ["08-table-merges.pptx", "表格与合并"], ["09-charts.pptx", "三类图表"], ["10-notes.pptx", "演讲者备注"], ["11-classic-comments.pptx", "经典批注"], ["12-modern-comments.pptx", "现代批注"], ["13-multi-slide.pptx", "多页演示文稿"],
] as const;
export function PresentationV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const host = useRef<HTMLDivElement>(null), active = useRef<Opened | undefined>(undefined), generation = useRef(0), mode = useRef<"readonly" | "edit">("readonly"), queue = useRef<Promise<unknown>>(Promise.resolve()), composing = useRef(false);
  const [busy, setBusy] = useState(true), [editing, setEditing] = useState(false), [error, setError] = useState(""), [name, setName] = useState("新建演示文稿.pptx");
  const [editor, setEditor] = useState<PresentationV3Editor | undefined>(undefined), [state, setState] = useState<PresentationV3EditorState | undefined>(undefined), [commentsOpen, setCommentsOpen] = useState(false), [notesComposing, setNotesComposing] = useState(false), [example, setExample] = useState("");
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  const run = (work: () => Promise<unknown> | void): void => {
    const token = generation.current;
    queue.current = queue.current.catch(() => {}).then(async () => {
      if (token !== generation.current) return;
      if (composing.current || active.current?.editor?.getState().textEditing?.composing) throw new Error("请先完成当前中文输入。");
      await work(); await active.current?.editor?.idle();
    }).catch(failure => { if (token === generation.current) report(failure); });
  };
  async function release(value: Opened | undefined): Promise<void> { if (value) { value.off?.(); value.editor?.dispose(); await value.session.dispose(); } }
  async function open(file?: File): Promise<void> {
    if (file && file.size > 64 * 1024 * 1024) { report(new Error("文件不得超过 64 MiB。")); return; }
    const token = ++generation.current; setBusy(true); setError(""); setEditor(undefined); setState(undefined); mode.current = "readonly"; setEditing(false); setCommentsOpen(false); const old = active.current; active.current = undefined; let next: Opened | undefined;
    try {
      await release(old); const documentId = createOpaqueId(), store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file) await importPptxToChunkedPackage(new Uint8Array(await file.arrayBuffer()), store, { documentId });
      else { const plan = createPresentationChunkPlan(openDocument(createPresentation({ documentId }), { kind: "presentation" })); await store.writeManifest(encodeChunkManifest(plan.manifest)); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock))); }
      if (token !== generation.current || !host.current) return;
      next = { store, session: createPresentationKernelSession({ actorId: "playground-human", store, clientOptions: { inlineFallback: true } }) }; await next.session.open();
      if (token !== generation.current || !host.current) { await release(next); return; }
      active.current = next;
      const mounted = mountPresentationV3Editor(host.current, next.session, { mode: "readonly", thumbnails: false, chrome: { toolbar: false, notes: false, collaboration: false }, stage: { fonts: wordWebFonts }, onError: failure => { if (token === generation.current) report(failure); } });
      next.editor = mounted; next.off = mounted.subscribe(snapshot => { if (token === generation.current) { setState(snapshot); setEditing(snapshot.mode === "edit"); } }); setEditor(mounted); await mounted.ready;
      if (token === generation.current) { setName(file?.name ?? "新建演示文稿.pptx"); setBusy(false); }
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; const old = active.current; active.current = undefined; void release(old).catch(() => {}); }; }, []);
  useEffect(() => {
    const keydown = (event: KeyboardEvent): void => { if (!event.defaultPrevented && event.key === "F5" && active.current?.editor) { event.preventDefault(); event.stopPropagation(); run(() => active.current?.editor?.setPresentationMode(true, true)); } };
    window.addEventListener("keydown", keydown, true); return () => window.removeEventListener("keydown", keydown, true);
  }, []);
  function changeMode(): void {
    if (composing.current || active.current?.editor?.getState().textEditing?.composing) { report(new Error("请先完成当前中文输入。")); return; }
    try { const next = mode.current === "edit" ? "readonly" : "edit"; active.current?.editor?.setMode(next); mode.current = next; setEditing(next === "edit"); } catch (failure) { report(failure); }
  }
  async function save(): Promise<void> {
    const value = active.current; if (!value || busy) return; setBusy(true); setError("");
    try { await value.editor?.finishTextEdit(); await value.editor?.idle(); await value.session.flush(); const result = await exportChunkedPackageToPptx(value.store); downloadBytes(result.bytes, name.replace(/\.pptx$/i, "") + ".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"); }
    finally { if (active.current === value) setBusy(false); }
  }
  async function output(format: "pdf" | "png", print = false): Promise<void> {
    const value = active.current; if (!value || busy) return; setBusy(true); setError("");
    try { await value.editor?.finishTextEdit(); await value.editor?.idle(); await value.session.flush(); await renderV3Output(value.store, name, format, print); }
    finally { if (active.current === value) setBusy(false); }
  }
  async function openExample(path: string): Promise<void> {
    if (!path) return; const token = generation.current; setBusy(true); setError("");
    try { const response = await fetch("pptx/" + path); if (!response.ok) throw new Error("示例文稿加载失败。"); const blob = await response.blob(); if (token === generation.current) await open(new File([blob], path, { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" })); }
    catch (failure) { if (token === generation.current) { report(failure); setBusy(false); } }
  }
  const inputComposing = notesComposing || !!state?.textEditing?.composing;
  const disabled = busy || inputComposing || !editor || state?.mode !== "edit", chunkId = state?.slides[state.activeSlideIndex]?.chunkId;
  return <main className="v3-workbench ppt-wb-app">
    <header className="ppt-wb-header"><strong className="ppt-wb-brand">Presentation v3</strong><span className="ppt-wb-name" title={name}>{name}</span>
      <button type="button" className="ppt-wb-mode" disabled={busy} onClick={changeMode}>{editing ? "切换查看" : "切换编辑"}</button>
      <button type="button" disabled={busy} onClick={() => run(() => open())}>新建演示文稿</button><label className="ppt-wb-upload">打开 PPTX<input className="ppt-wb-file-input" aria-label="Presentation v3 打开 PPTX" type="file" accept=".pptx" disabled={busy} onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) { setExample(""); run(() => open(file)); } }} /></label>
      <select aria-label="Presentation 示例文稿" value={example} disabled={busy} onChange={event => { const path = event.currentTarget.value; setExample(path); run(() => openExample(path)); }}><option value="">选择示例文稿</option>{examples.map(([path, title]) => <option key={path} value={path}>{title}</option>)}</select>
      <button type="button" disabled={busy} onClick={() => run(save)}>下载 PPTX</button><button type="button" disabled={busy} onClick={() => run(() => output("pdf", true))}>打印预览</button><button type="button" disabled={busy} onClick={() => run(() => output("pdf"))}>下载 PDF</button><button type="button" disabled={busy} onClick={() => run(() => output("png"))}>下载 PNG</button><button type="button" onClick={onBack}>返回首页</button>
    </header>
    <PresentationRibbon editor={editor} state={state} busy={busy || inputComposing} run={run} onComments={() => setCommentsOpen(value => !value)} />
    {busy && <p role="status" className="ppt-wb-message">正在准备演示文稿…</p>}{error && <p role="alert" className="ppt-wb-message ppt-wb-error">{error}</p>}
    <div className="ppt-wb-body"><SlideThumbRail editor={editor} state={state} disabled={disabled} run={run} onError={report} /><div className="ppt-wb-center"><div ref={host} aria-label="Presentation v3 文档画布" className="ppt-wb-canvas" /><NotesBar chunkId={chunkId} value={state?.notes ?? ""} disabled={busy || !editor || state?.mode !== "edit" || !!state?.textEditing?.composing} onComposingChange={value => { composing.current = value; setNotesComposing(value); }} onCommit={(id, text) => { const session = active.current?.session; if (session) run(() => session.setNotes(id, text)); }} /><div className="ppt-wb-status" role="status"><span>第 {(state?.activeSlideIndex ?? -1) + 1} / {state?.slideCount ?? 0} 页</span><span>已选 {state?.selectedObjects.length ?? 0} 个对象</span><span>视图 {Math.round((state?.zoom ?? 1) * 100)}%</span><span>{state?.comments.length ?? 0} 条批注</span><span>{editing ? "编辑模式" : "查看模式"}</span></div></div><InspectorPanel editor={editor} state={state} disabled={disabled} commentsOpen={commentsOpen} onComments={() => setCommentsOpen(value => !value)} run={run} /></div>
  </main>;
}
