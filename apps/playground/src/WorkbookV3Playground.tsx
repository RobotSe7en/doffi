import { useEffect, useMemo, useRef, useState } from "react";
import { createOpaqueId, createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "@doffi/core";
import type { WorkbookLink, WorkbookKernelSession, KernelMessageEndpoint } from "@doffi/core";
import type { WorkbookV3WorkbenchInstance } from "@doffi/editor/react";
import { WorkbookWorkbench } from "@doffi/editor/react";
import { DEFAULT_OFFICE_FILE_BYTES, importXlsxInWorker, exportXlsxInWorker } from "@doffi/office";
import { downloadBytes } from "./download.js";
import { renderV3Output } from "./v3-output.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { V3HostControls, V3HostFileInput } from "./V3HostControls.js";
import { blankWorkbookStyleLabels, initializeBlankWorkbook } from "./workbook/blank-xlsx.js";
function codecWorker(): KernelMessageEndpoint {
  return new Worker(new URL("./workbook/xlsx-codec-worker.ts", import.meta.url), {type: "module"}) as unknown as KernelMessageEndpoint;
}
interface OpenedWorkbook { readonly store: InMemoryWorkbookChunkStore; readonly session: WorkbookKernelSession; workbench?: WorkbookV3WorkbenchInstance }
const examples = [["01-values-text.xlsx", "数值与文本"], ["02-styles-dates.xlsx", "样式与日期"], ["03-structure.xlsx", "行列与合并"], ["04-formulas-names.xlsx", "公式与名称"], ["05-native-table.xlsx", "原生表格"], ["06-rules-validation.xlsx", "条件格式与验证"], ["07-three-charts.xlsx", "基础图表"], ["08-images-shapes.xlsx", "图片与形状"], ["09-classic-notes.xlsx", "经典批注"], ["10-modern-threads.xlsx", "现代批注"], ["11-print-layout.xlsx", "打印布局"], ["12-multi-sheet-filter.xlsx", "多表筛选"], ["13-date-1904.xlsx", "1904 日期"], ["14-preserved-formulas.xlsx", "公式保真"], ["15-ten-thousand-rows.xlsx", "一万行数据"], ["16-sparse-far-cell.xlsx", "稀疏远端单元格"]] as const;
/** The host owns authorized bytes, codecs, fonts and session lifetime. */
export function WorkbookV3Playground({ initialFile, onBack }: { readonly initialFile?: File; readonly onBack: () => void }) {
  const active = useRef<OpenedWorkbook | undefined>(undefined), generation = useRef(0), abort = useRef<AbortController | undefined>(undefined);
  const [opened, setOpened] = useState<OpenedWorkbook | undefined>(undefined), [mode, setMode] = useState<"readonly" | "edit">("readonly"), [busy, setBusy] = useState(true), [name, setName] = useState("新建工作簿.xlsx"), [error, setError] = useState(""), [blank, setBlank] = useState(true);
  const report = (failure: unknown): void => setError(failure instanceof Error ? failure.message : String(failure));
  async function release(value: OpenedWorkbook | undefined): Promise<void> { if (value) { await value.workbench?.dispose(); await value.session.dispose(); } }
  async function open(file?: File, example?: string): Promise<void> {
    if (file && file.size > DEFAULT_OFFICE_FILE_BYTES) { report(new Error(`文件不得超过 ${DEFAULT_OFFICE_FILE_BYTES / 1024 / 1024} MiB。`)); return; }
    const token = ++generation.current; abort.current?.abort(); const controller = new AbortController(); abort.current = controller;
    setBusy(true); setError(""); setMode("edit"); setOpened(undefined); const previous = active.current; active.current = undefined; let next: OpenedWorkbook | undefined;
    try {
      await release(previous); const documentId = createOpaqueId(), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      if (file || example) {
        const response = example ? await fetch("xlsx/" + example, { signal: controller.signal }) : undefined;
        if (response && !response.ok) throw new Error("示例文档加载失败。");
        const bytes = new Uint8Array(file ? await file.arrayBuffer() : await response!.arrayBuffer());
        await importXlsxInWorker(codecWorker(), bytes, store, { documentId, signal: controller.signal });
      } else {
        await initializeBlankWorkbook(store, documentId);
      }
      if (token !== generation.current) return;
      next = { store, session: createWorkbookKernelSession({ actorId: "playground-human", store, clientOptions: {} }) }; await next.session.open();
      if (token !== generation.current) { await release(next); return; }
      setBlank(!file && !example); active.current = next; setName(file?.name ?? example ?? "新建工作簿.xlsx"); setOpened(next);
    } catch (failure) { if (active.current === next) active.current = undefined; await release(next).catch(() => {}); if (token === generation.current) { report(failure); setBusy(false); } }
  }
  useEffect(() => { void open(initialFile); return () => { generation.current++; abort.current?.abort(); const value = active.current; active.current = undefined; void release(value).catch(() => {}); }; }, []);
  async function save(): Promise<void> {
    const value = active.current; if (!value) return; setBusy(true); setError("");
    try { await value.workbench?.editor.settled(); await value.session.flush(); const result = await exportXlsxInWorker(codecWorker(), value.store, {repairThreadPlaceholders:true,...(abort.current ? {signal:abort.current.signal} : {})}); if (active.current === value) downloadBytes(result.bytes, name.replace(/\.xlsx$/i, "") + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"); }
    catch (failure) { if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  async function output(format: "pdf" | "png", print = false): Promise<void> {
    const value = active.current; if (!value) return;
    const popup = print ? window.open("", "_blank") : undefined;
    if (print && !popup) { report(new Error("请允许弹出打印窗口。")); return; }
    setBusy(true); setError("");
    try {
      if (print) await value.workbench?.flush();
      else { await value.workbench?.editor.settled(); }
      await value.session.flush();
      if (active.current === value) await renderV3Output(value.store, name, format, print, popup); else popup?.close();
    } catch (failure) { popup?.close(); if (active.current === value) report(failure); } finally { if (active.current === value) setBusy(false); }
  }
  const callbacksRef = useRef({ open, save, output, onBack }); callbacksRef.current = { open, save, output, onBack };
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const hostActions = useMemo(() => ({ onNew: () => callbacksRef.current.open(), onOpen: () => fileInputRef.current?.click(), onOpenFile: (file: File) => callbacksRef.current.open(file),
    onExportNative: () => callbacksRef.current.save(), onExportPdf: () => callbacksRef.current.output("pdf"), onExportPng: () => callbacksRef.current.output("png"), onPrint: () => callbacksRef.current.output("pdf", true), onBack: () => callbacksRef.current.onBack(), headerExtras: <V3HostControls fileInputRef={fileInputRef} kind="Workbook" extension="xlsx" exampleLabel="工作簿示例" examples={examples} busy={busy}
      onFile={file => { void callbacksRef.current.open(file); }} onExample={path => { void callbacksRef.current.open(undefined, path); }} />,
  }), [busy]);
  return <main className="v3-workbench" style={{ height: "100dvh", minHeight: 0, position: "relative" }}>
    <V3HostFileInput fileInputRef={fileInputRef} kind="Workbook" extension="xlsx" busy={busy} onFile={file => { void callbacksRef.current.open(file); }} />
    {opened && <WorkbookWorkbench macPointScale={/^Mac/.test(navigator.platform)} onOpenHyperlink={openWorkbookLink} fonts={wordWebFonts} session={opened.session} title={name} mode={mode} busy={busy} {...(blank ? { styleLabels: blankWorkbookStyleLabels } : {})} onModeChange={setMode} onError={report}
      onWorkbenchChange={workbench => { if (!workbench) return; opened.workbench = workbench; void workbench.ready.then(() => { if (active.current === opened && opened.workbench === workbench) setBusy(false); }, failure => { if (active.current === opened && opened.workbench === workbench) { report(failure); setBusy(false); } }); }}
      hostActions={hostActions} />}
    {!opened && <div role="status">正在准备文档…<button onClick={onBack}>返回首页</button><button onClick={() => void open()}>新建工作簿</button></div>}
    {error && <div role="alert" style={{ position: "absolute", bottom: 32, left: 8, right: 8, zIndex: 20, background: "#fff0f0", color: "#9b1c1c", padding: 8 }}>{error}<button aria-label="关闭错误提示" onClick={() => setError("")}>×</button></div>}
  </main>;
}

// Local references stay inside the editor. External navigation is always a
// user action and receives neither a handle to the host nor its referrer.
export function openWorkbookLink(link: WorkbookLink): boolean {
  if (!link.url) return !!link.location;
  let target: URL;
  try { target = new URL(link.url); } catch { return false; }
  if (!["https:", "http:", "mailto:"].includes(target.protocol) || target.username || target.password) return false;
  if (!window.confirm("在外部打开以下链接？\n" + target.href)) return false;
  window.open(target.href, "_blank", "noopener,noreferrer");
  return true;
}
