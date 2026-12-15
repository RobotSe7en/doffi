import { useEffect, useMemo, useRef, useState } from "react";
import { createOpaqueId, createPresentationKernelSession, InMemoryChunkStore, createPresentation, createPresentationChunkPlan, openDocument, encodeChunkManifest, encodeChunkSnapshot } from "@doffi/core";
import type { KernelMessageEndpoint, PresentationKernelSession } from "@doffi/core";
import type { PresentationV3WorkbenchInstance } from "@doffi/editor/react";
import { PresentationWorkbench } from "@doffi/editor/react";
import { DEFAULT_OFFICE_FILE_BYTES, importPptxToChunkedPackage, exportChunkedPackageToPptx, importPptxInWorker, exportPptxInWorker } from "@doffi/office";
import { proposePresentationEdit } from "./presentation-proposal.js";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { V3HostControls, V3HostFileInput } from "./V3HostControls.js";
function codecWorker(): KernelMessageEndpoint {
  return new Worker(new URL("./presentation/pptx-codec-worker.ts", import.meta.url), { type: "module" }) as unknown as KernelMessageEndpoint;
}
interface OpenedPresentation { readonly store: InMemoryChunkStore; readonly session: PresentationKernelSession; workbench?: PresentationV3WorkbenchInstance }
const examples = [
  ["01-rich-text.pptx", "富文本与字体"], ["02-theme-placeholders.pptx", "主题与占位符"], ["03-masters-layouts.pptx", "母版与版式"], ["04-shapes.pptx", "预设形状"], ["05-groups.pptx", "组合对象"], ["06-connectors.pptx", "连接线"], ["07-images.pptx", "图片"], ["08-table-merges.pptx", "表格与合并"], ["09-charts.pptx", "三类图表"], ["10-notes.pptx", "演讲者备注"], ["11-classic-comments.pptx", "经典批注"], ["12-modern-comments.pptx", "现代批注"], ["13-multi-slide.pptx", "多页演示文稿"],
] as const;
/** The host owns authorized bytes, codecs, fonts and session lifetime. */
export function PresentationV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const active = useRef<OpenedPresentation | undefined>(undefined), generation = useRef(0), abort = useRef<AbortController | undefined>(undefined);
  const [opened, setOpened] = useState<OpenedPresentation | undefined>(undefined), [mode, setMode] = useState<"readonly" | "edit">("readonly"), [busy, setBusy] = useState(true), [name, setName] = useState("新建演示文稿.pptx"), [error, setError] = useState("");
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  async function release(value: OpenedPresentation | undefined): Promise<void> { if (value) { try { await value.workbench?.dispose(); } finally { await value.session.dispose(); } } }
  async function open(file?: File, example?: string): Promise<void> {
    if (file && file.size > DEFAULT_OFFICE_FILE_BYTES) { report(new Error(`文件不得超过 ${DEFAULT_OFFICE_FILE_BYTES / 1024 / 1024} MiB。`)); return; }
    const token = ++generation.current; abort.current?.abort(); const controller = new AbortController(); abort.current = controller;
    setBusy(true); setError(""); setMode("edit"); setOpened(undefined); const previous = active.current; active.current = undefined; let next: OpenedPresentation | undefined;
    try {
      await release(previous);
      if (controller.signal.aborted) return;
      const documentId = createOpaqueId(), store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file || example) {
        const response = example ? await fetch("pptx/" + example, { signal: controller.signal }) : undefined;
        if (response && !response.ok) throw new Error("示例文档加载失败。");
        // Keep validated Office-only parts (e.g. a handout master) for native export.
        const bytes = new Uint8Array(file ? await file.arrayBuffer() : await response!.arrayBuffer());
        if (controller.signal.aborted) return;
        const options = { documentId, mode: "compatible" as const };
        if (typeof Worker === "undefined") await importPptxToChunkedPackage(bytes, store, options);
        else await importPptxInWorker(codecWorker(), bytes, store, { ...options, signal: controller.signal });
      } else {
        const plan = createPresentationChunkPlan(openDocument(createPresentation({ documentId }), { kind: "presentation" })); await store.writeManifest(encodeChunkManifest(plan.manifest)); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
        for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(snapshot.stateCheckpoint?.clock ?? 0, ...snapshot.operations.map(op => op.clock)));
      }
      if (token !== generation.current) return;
      next = { store, session: createPresentationKernelSession({ actorId: "playground-human", store, clientOptions: { inlineFallback: true } }) }; await next.session.open();
      if (token !== generation.current) { await release(next).catch(() => {}); return; }
      active.current = next; setName(file?.name ?? example ?? "新建演示文稿.pptx"); setOpened(next);
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; abort.current?.abort(); const value = active.current; active.current = undefined; void release(value).catch(() => {}); }; }, []);
  async function save(): Promise<void> {
    const value = active.current, signal = abort.current?.signal;
    if (!value || !signal) return;
    setBusy(true); setError("");
    try {
      await value.workbench?.editor.finishTextEdit();
      await value.workbench?.editor.idle();
      if (signal.aborted) return;
      await value.session.flush();
      if (signal.aborted || active.current !== value) return;
      const result = typeof Worker === "undefined" ? await exportChunkedPackageToPptx(value.store)
        : await exportPptxInWorker(codecWorker(), value.store, { signal });
      if (active.current === value) downloadBytes(result.bytes, name.replace(/\.pptx$/i, "") + ".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation");
    }
    catch (failure) { if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  async function output(format: "pdf" | "png", print = false): Promise<void> {
    const value = active.current; if (!value) return;
    const popup = print ? window.open("", "_blank") : undefined;
    if (print && !popup) { report(new Error("请允许弹出打印窗口。")); return; }
    setBusy(true); setError("");
    try {
      if (print) await value.workbench?.flush();
      else { await value.workbench?.editor.finishTextEdit(); await value.workbench?.editor.idle(); }
      await value.session.flush();
      if (active.current === value) await renderV3Output(value.store, name, format, print, popup); else popup?.close();
    } catch (failure) { popup?.close(); if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  const callbacksRef = useRef({ open, save, output, onBack }); callbacksRef.current = { open, save, output, onBack };
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const hostActions = useMemo(() => ({
    canEditPresentationDefinitions: true,
    onRequestPresentationProposal: async (request:Parameters<typeof proposePresentationEdit>[1]) => {
      const current = active.current;
      if (!current || current.workbench?.editor.stage.activeChunkId !== request.chunkId) throw new Error("当前页已变化，请重新提交。");
      await proposePresentationEdit(current.session,request);
    },
    onNew: () => callbacksRef.current.open(), onOpen: () => fileInputRef.current?.click(), onOpenFile: (file: File) => callbacksRef.current.open(file),
    onExportNative: () => callbacksRef.current.save(), onExportPdf: () => callbacksRef.current.output("pdf"), onExportPng: () => callbacksRef.current.output("png"), onPrint: () => callbacksRef.current.output("pdf", true), onBack: () => callbacksRef.current.onBack(), headerExtras: <V3HostControls fileInputRef={fileInputRef} kind="Presentation" extension="pptx" exampleLabel="Presentation 示例文稿" examples={examples} busy={busy}
      onFile={file => { void callbacksRef.current.open(file); }} onExample={path => { void callbacksRef.current.open(undefined, path); }} />,
  }), [busy]);
  return <main className="v3-workbench" style={{ height: "100dvh", minHeight: 0, position: "relative" }}>
    <V3HostFileInput fileInputRef={fileInputRef} kind="Presentation" extension="pptx" busy={busy} onFile={file => { void callbacksRef.current.open(file); }} />
    {opened && <PresentationWorkbench fonts={wordWebFonts} session={opened.session} title={name} mode={mode} busy={busy} stage={{ fonts: wordWebFonts }} onModeChange={setMode} onError={report}
      onWorkbenchChange={workbench => { if (!workbench) return; opened.workbench = workbench; void workbench.ready.then(() => { if (active.current === opened && opened.workbench === workbench) setBusy(false); }, failure => { if (active.current === opened && opened.workbench === workbench) { report(failure); setBusy(false); } }); }}
      hostActions={hostActions} />}
    {!opened && <div role="status">正在准备文档…<button onClick={onBack}>返回首页</button><button onClick={() => void open()}>新建演示文稿</button></div>}
    {error && <div role="alert" style={{ position: "absolute", bottom: 32, left: 8, right: 8, zIndex: 20, background: "#fff0f0", color: "#9b1c1c", padding: 8 }}>{error}<button aria-label="关闭错误提示" onClick={() => setError("")}>×</button></div>}
  </main>;
}
