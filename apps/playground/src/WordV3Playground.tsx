import { useEffect, useRef, useState } from "react";
import { createOpaqueId, createWordDocument, createWordChunkPlan, createWordKernelSession, encodeChunkManifest, encodeChunkSnapshot, InMemoryChunkStore, openDocument } from "@doffi/core";
import type { WordKernelSession } from "@doffi/core";
import { mountWordV3Editor } from "@doffi/editor";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { downloadBytes } from "./download.js";
import { wordWebFonts } from "./word-web-fonts.js";

type Editor = ReturnType<typeof mountWordV3Editor>;
interface OpenedWord { readonly store: InMemoryChunkStore; readonly session: WordKernelSession; editor?: Editor }

/** Optional independent route; the default workspace continues to use its V1 session. */
export function WordV3Playground() {
  const host = useRef<HTMLDivElement>(null);
  const current = useRef<OpenedWord | undefined>(undefined);
  const generation = useRef(0);
  const mode = useRef<"readonly" | "edit">("readonly");
  const [editing, setEditing] = useState(false);
  const [busy, setBusy] = useState(true);
  const [error, setError] = useState("");
  const [name, setName] = useState("新建文档.docx");
  const fallback = new URL(window.location.href); fallback.searchParams.delete("word-v3");
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));

  async function release(opened: OpenedWord | undefined): Promise<void> {
    if (!opened) return;
    await opened.editor?.dispose(); await opened.session.dispose();
  }
  async function open(file?: File): Promise<void> {
    const token = ++generation.current;
    setBusy(true); setError("");
    const old = current.current; current.current = undefined;
    let next: OpenedWord | undefined;
    try {
      await release(old);
      const documentId = createOpaqueId();
      const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file) {
        await importDocxToChunkedPackage(new Uint8Array(await file.arrayBuffer()), store, { documentId });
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
      next.editor = mountWordV3Editor(host.current, { session: next.session, mode: mode.current, canvas: { fonts: wordWebFonts }, onError: failure => { if (token === generation.current) report(failure); } });
      await next.editor.ready;
      if (token === generation.current) { setName(file?.name ?? "新建文档.docx"); setBusy(false); }
    } catch (failure) {
      if (current.current === next) current.current = undefined;
      await release(next).catch(() => {});
      if (token === generation.current) { report(failure); setBusy(false); }
    }
  }
  useEffect(() => {
    void open();
    return () => { generation.current++; const previous = current.current; current.current = undefined; void release(previous).catch(() => {}); };
  }, []);
  function changeMode(): void {
    const next = mode.current === "edit" ? "readonly" : "edit";
    try { current.current?.editor?.setMode(next); mode.current = next; setEditing(next === "edit"); }
    catch (failure) { report(failure); }
  }
  async function history(redo: boolean): Promise<void> {
    const active = current.current;
    if (!active?.editor || busy) return;
    try { if (redo) await active.session.redo(); else await active.session.undo(); await active.editor.idle(); }
    catch (failure) { report(failure); }
  }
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
  return <main style={{ height: "100vh", display: "flex", flexDirection: "column", background: "#eef1f5", color: "#1b2738" }}>
    <header style={{ display: "flex", alignItems: "center", gap: 16, padding: "12px 20px", background: "white", flexWrap: "wrap" }}>
      <strong>Word v3</strong><span>{name}</span>
      <label>打开 DOCX <input aria-label="Word v3 打开 DOCX" type="file" accept=".docx" disabled={busy} onChange={event => { const file = event.currentTarget.files?.[0]; event.currentTarget.value = ""; if (file) void open(file); }} /></label>
      <button disabled={busy} onClick={changeMode}>{editing ? "切换查看" : "切换编辑"}</button>
      <button disabled={busy || !editing} onClick={() => void history(false)}>撤销</button>
      <button disabled={busy || !editing} onClick={() => void history(true)}>重做</button>
      <button disabled={busy} onClick={() => void save()}>下载 DOCX</button>
      <a href={fallback.pathname + fallback.search + fallback.hash}>返回默认工作台</a>
    </header>
    {busy && <p role="status" style={{ margin: "8px 20px" }}>正在准备文档…</p>}
    {error && <p role="alert" style={{ margin: "8px 20px", color: "#b42318" }}>{error}</p>}
    <div ref={host} aria-label="Word v3 文档画布" style={{ flex: 1, minHeight: 0 }} />
  </main>;
}
