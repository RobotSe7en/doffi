import { useEffect, useMemo, useRef, useState } from "react";
import { createOpaqueId, createWordDocument, createWordChunkPlan, createWordKernelSession, encodeChunkManifest, encodeChunkSnapshot, InMemoryChunkStore, openDocument } from "@doffi/core";
import type { KernelMessageEndpoint, WordKernelSession } from "@doffi/core";
import { loadWordV3DefaultTemplate } from "@doffi/editor";
import type { WordV3WorkbenchInstance } from "@doffi/editor/react";
import { WordWorkbench } from "@doffi/editor/react";
import { DEFAULT_OFFICE_FILE_BYTES, exportChunkedPackageToDocx, importDocxToChunkedPackage, importDocxInWorker, exportDocxInWorker } from "@doffi/office";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { V3HostControls, V3HostFileInput } from "./V3HostControls.js";
import { readWordV3ComparisonDocument } from "./word-v3-comparison.js";
function codecWorker(): KernelMessageEndpoint {
  return new Worker(new URL("./word/docx-codec-worker.ts", import.meta.url), { type: "module" }) as unknown as KernelMessageEndpoint;
}
interface OpenedWord { readonly store: InMemoryChunkStore; readonly session: WordKernelSession; workbench?: WordV3WorkbenchInstance }
const examples = [
  ["01-text-numbering.docx", "文字与编号"], ["02-table-merges.docx", "表格与合并"], ["03-images.docx", "图片"],
  ["04-styles-sections.docx", "样式与分节"], ["05-long-page-break.docx", "长文档与分页"], ["06-links-tabs.docx", "链接与制表符"],
  ["07-fields.docx", "字段与目录"], ["08-comments-revisions.docx", "批注与修订"], ["09-chinese-fonts.docx", "中文字体"],
] as const;
/** The host owns authorized bytes, codecs, fonts and session lifetime. */
export function WordV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const active = useRef<OpenedWord | undefined>(undefined), generation = useRef(0), abort = useRef<AbortController | undefined>(undefined);
  const [opened, setOpened] = useState<OpenedWord | undefined>(undefined), [mode, setMode] = useState<"readonly" | "edit">("readonly"), [busy, setBusy] = useState(true), [name, setName] = useState("新建文档.docx"), [error, setError] = useState("");
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  async function release(value: OpenedWord | undefined): Promise<void> { if (value) { try { await value.workbench?.dispose(); } finally { await value.session.dispose(); } } }
  async function open(file?: File, example?: string): Promise<void> {
    if (file && file.size > DEFAULT_OFFICE_FILE_BYTES) { report(new Error(`文件不得超过 ${DEFAULT_OFFICE_FILE_BYTES / 1024 / 1024} MiB。`)); return; }
    const token = ++generation.current; abort.current?.abort(); const controller = new AbortController(); abort.current = controller;
    setBusy(true); setError(""); setMode("edit"); setOpened(undefined); const previous = active.current; active.current = undefined; let next: OpenedWord | undefined;
    try {
      await release(previous);
      if (controller.signal.aborted) return;
      const documentId = createOpaqueId(), store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file || example) {
        const response = example ? await fetch(example, { signal: controller.signal }) : undefined;
        if (response && !response.ok) throw new Error("示例文档加载失败。");
        const bytes = new Uint8Array(file ? await file.arrayBuffer() : await response!.arrayBuffer());
        if (controller.signal.aborted) return;
        const options = { documentId };
        if (typeof Worker === "undefined") await importDocxToChunkedPackage(bytes, store, options);
        else await importDocxInWorker(codecWorker(), bytes, store, { ...options, signal: controller.signal });
      } else {
        let defaults: ReturnType<typeof loadWordV3DefaultTemplate>;
        try { defaults = loadWordV3DefaultTemplate(window.localStorage); } catch (failure) { if (token === generation.current) report(failure); }
        const plan = createWordChunkPlan(openDocument(createWordDocument({ documentId, ...(defaults ? {pageSetup: defaults.pageSetup} : {}) }), { kind: "document" })); await store.writeManifest(encodeChunkManifest(plan.manifest)); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
        for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock), snapshot.stateCheckpoint?.clock ?? 0));
        if (defaults?.theme && !controller.signal.aborted) {
          const initializer = createWordKernelSession({actorId:"playground-default-template",store,clientOptions:{inlineFallback:true}});
          try { await initializer.open(); await initializer.setWordOptions({theme: defaults.theme}); await initializer.flush(); }
          finally { await initializer.dispose(); }
        }
      }
      if (token !== generation.current) return;
      next = { store, session: createWordKernelSession({ actorId: "playground-human", store, clientOptions: { inlineFallback: true } }) }; await next.session.open();
      if (token !== generation.current) { await release(next).catch(() => {}); return; }
      active.current = next; setName(file?.name ?? example ?? "未命名文档"); setOpened(next);
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; abort.current?.abort(); const value = active.current; active.current = undefined; void release(value).catch(() => {}); }; }, []);
  async function save(): Promise<void> {
    const value = active.current, signal = abort.current?.signal;
    if (!value || !signal) return;
    setBusy(true); setError("");
    try {
      await value.workbench?.editor.idle();
      if (signal.aborted) return;
      await value.session.flush();
      if (signal.aborted || active.current !== value) return;
      const result = typeof Worker === "undefined" ? await exportChunkedPackageToDocx(value.store)
        : await exportDocxInWorker(codecWorker(), value.store, { signal });
      if (active.current === value) downloadBytes(result.bytes, name.replace(/\.docx$/i, "") + ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    }
    catch (failure) { if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  async function output(format: "pdf" | "png"): Promise<void> {
    const value = active.current; if (!value) return; setBusy(true); setError("");
    try { await value.workbench?.editor.idle(); await value.session.flush(); if (active.current === value) await renderV3Output(value.store, name, format); }
    catch (failure) { if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  const callbacksRef = useRef({ open, save, output, onBack }); callbacksRef.current = { open, save, output, onBack };
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const hostActions = useMemo(() => ({ onNew: () => callbacksRef.current.open(), onOpen: () => fileInputRef.current?.click(), onOpenFile: (file: File) => callbacksRef.current.open(file),
    onRequestWordProposal: async (target: {chunkId:string;nodeId:string;offset:number}) => {
      const current=active.current;
      if (!current?.workbench?.editor.editable || current.workbench.editor.input.composing) return;
      const agentRunId=createOpaqueId();
      await current.session.insertText(target,target.offset,"（建议补充说明）",{branchId:`sug:${agentRunId}`,agentRunId});
    },
    onExportNative: () => callbacksRef.current.save(), onExportPdf: () => callbacksRef.current.output("pdf"), onExportPng: () => callbacksRef.current.output("png"), onBack: () => callbacksRef.current.onBack(), headerExtras: <V3HostControls fileInputRef={fileInputRef} kind="Word" extension="docx" exampleLabel="Word 示例文档" examples={examples} busy={busy}
      onFile={file => { void callbacksRef.current.open(file); }} onExample={path => { void callbacksRef.current.open(undefined, path); }} />,
  }), [busy]);
  return <main className="v3-workbench" style={{ height: "100dvh", minHeight: 0, position: "relative" }}>
    <V3HostFileInput fileInputRef={fileInputRef} kind="Word" extension="docx" busy={busy} onFile={file => { void callbacksRef.current.open(file); }} />
    {opened && <WordWorkbench fonts={wordWebFonts} session={opened.session} title={name} mode={mode} busy={busy} canvas={{ fonts: wordWebFonts, macPointScale: /^Mac/.test(navigator.platform) }} onModeChange={setMode} onError={report}
      onWorkbenchChange={workbench => { if (!workbench) return; opened.workbench = workbench; void workbench.ready.then(() => { if (active.current === opened && opened.workbench === workbench) setBusy(false); }, failure => { if (active.current === opened && opened.workbench === workbench) { report(failure); setBusy(false); } }); }}
      onReadComparisonDocument={(file, signal) => readWordV3ComparisonDocument(file, signal, DEFAULT_OFFICE_FILE_BYTES)} hostActions={hostActions} />}
    {!opened && <div role="status">正在准备文档…<button onClick={onBack}>返回首页</button><button onClick={() => void open()}>新建文档</button></div>}
    {error && <div role="alert" style={{ position: "absolute", bottom: 32, left: 8, right: 8, zIndex: 20, background: "#fff0f0", color: "#9b1c1c", padding: 8 }}>{error}<button aria-label="关闭错误提示" onClick={() => setError("")}>×</button></div>}
  </main>;
}
