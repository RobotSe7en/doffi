import { useEffect, useRef, useState } from "react";
import { createOpaqueId, createPresentationKernelSession, InMemoryChunkStore, createPresentation, createPresentationChunkPlan, openDocument, encodeChunkManifest, encodeChunkSnapshot } from "@doffi/core";
import type { PresentationKernelSession } from "@doffi/core";
import { mountPresentationV3Editor } from "@doffi/editor";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "@doffi/office";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";

type Editor = ReturnType<typeof mountPresentationV3Editor>;
interface Opened { readonly store: InMemoryChunkStore; readonly session: PresentationKernelSession; editor?: Editor }
export function PresentationV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const host = useRef<HTMLDivElement>(null), active = useRef<Opened | undefined>(undefined), generation = useRef(0), mode = useRef<"readonly" | "edit">("readonly");
  const [busy, setBusy] = useState(true), [editing, setEditing] = useState(false), [error, setError] = useState(""), [name, setName] = useState("新建演示文稿.pptx");
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  async function release(value: Opened | undefined): Promise<void> { if (value) { value.editor?.dispose(); await value.session.dispose(); } }
  async function open(file?: File): Promise<void> {
    if (file && file.size > 64 * 1024 * 1024) { report(new Error("文件不得超过 64 MiB。")); return; }
    const token = ++generation.current; setBusy(true); setError(""); const old = active.current; active.current = undefined; let next: Opened | undefined;
    try {
      await release(old); const documentId = createOpaqueId(), store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file) await importPptxToChunkedPackage(new Uint8Array(await file.arrayBuffer()), store, { documentId });
      else { const plan = createPresentationChunkPlan(openDocument(createPresentation({documentId}), {kind:"presentation"})); await store.writeManifest(encodeChunkManifest(plan.manifest)); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock))); } if (token !== generation.current || !host.current) return;
      next = { store, session: createPresentationKernelSession({ actorId: "playground-human", store, clientOptions: { inlineFallback: true } }) }; await next.session.open();
      if (token !== generation.current || !host.current) { await release(next); return; }
      active.current = next; next.editor = mountPresentationV3Editor(host.current, next.session, { mode: mode.current, stage: { fonts: wordWebFonts }, onError: report }); await next.editor.ready;
      if (token === generation.current) { setName(file?.name ?? "新建演示文稿.pptx"); setBusy(false); }
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; const old = active.current; active.current = undefined; void release(old).catch(() => {}); }; }, []);
  function changeMode(): void { const next = mode.current === "edit" ? "readonly" : "edit"; active.current?.editor?.setMode(next); mode.current = next; setEditing(next === "edit"); }
  async function history(redo: boolean): Promise<void> { try { const value = active.current; if (!value) return; await value.editor?.idle(); if (redo) await value.session.redo(); else await value.session.undo(); await value.editor?.idle(); } catch (failure) { report(failure); } }
  async function save(): Promise<void> { const value = active.current; if (!value || busy) return; setBusy(true); setError(""); try { await value.editor?.finishTextEdit(); await value.editor?.idle(); await value.session.flush(); const result = await exportChunkedPackageToPptx(value.store); downloadBytes(result.bytes, name.replace(/\.pptx$/i, "") + ".pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation"); } catch (failure) { report(failure); } finally { if (active.current === value) setBusy(false); } }
  async function output(format: "pdf" | "png", print = false): Promise<void> { const value = active.current; if (!value || busy) return; setBusy(true); setError(""); try { await value.editor?.finishTextEdit(); await value.editor?.idle(); await value.session.flush(); await renderV3Output(value.store, name, format, print); } catch (failure) { report(failure); } finally { if (active.current === value) setBusy(false); } }
  return <main style={{ height: "100vh", display: "flex", flexDirection: "column", background: "#eef1f5", color: "#1b2738" }}>
    <header style={{ display: "flex", alignItems: "center", gap: 16, padding: "12px 20px", background: "white", flexWrap: "wrap" }}>
      <strong>Presentation v3</strong><span>{name}</span><label>打开 PPTX <input aria-label="Presentation v3 打开 PPTX" type="file" accept=".pptx" disabled={busy} onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file); }} /></label>
      <button disabled={busy} onClick={changeMode}>{editing ? "切换查看" : "切换编辑"}</button><button disabled={busy || !editing} onClick={() => void history(false)}>撤销</button><button disabled={busy || !editing} onClick={() => void history(true)}>重做</button><button disabled={busy} onClick={() => void save()}>下载 PPTX</button><button disabled={busy} onClick={() => void output("pdf")}>下载 PDF</button><button disabled={busy} onClick={() => void output("png")}>下载 PNG</button><button disabled={busy} onClick={() => void output("pdf", true)}>打印预览</button><button onClick={onBack}>返回首页</button>
    </header>
    {busy && <p role="status">正在准备演示文稿…</p>}{error && <p role="alert" style={{ color: "#b42318" }}>{error}</p>}<div ref={host} aria-label="Presentation v3 文档画布" style={{ flex: 1, minHeight: 0 }} />
  </main>;
}
