import { lazy, Suspense, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import {
  createWordDocument,
  createPresentation,
  createDocumentSession,
  createOpaqueId,
  DocumentError,
  openDocument,
} from "@doffi/core";
import type {
  ContentDocumentModel as DocumentModel,
  DocumentSession,
  PageSetup,
  WordTheme,
} from "@doffi/core";
import { DEFAULT_MAX_ZIP_BYTES } from "@doffi/office";
import { disposeOfficeOpenWorker, importOfficeInWorker } from "./open-docx.js";
import type { OfficeOpenProgress } from "./open-docx.js";
import type { DocxExportReport, OfficeImportProgress, PptxExportReport, XlsxExportProgress } from "@doffi/office";
import { loadStoredWordDefaultTemplate } from "@doffi/editor";
import type {
  DocumentWorkbenchView,
  PresentationWorkbenchView,
  WorkbookRemoteEditorView,
  EditorCommandState,
  TextFormatState,
  DocumentTextCommand,
  WordPageZoomMode,
} from "@doffi/editor";
import { DocumentWorkbench, PresentationWorkbench } from "@doffi/editor/react";
import { reportFiles, sampleProposal, presentationFiles, presentationProposal } from "./samples.js";
import { base64ToBytes, bytesToBase64 } from "./base64.js";
import {
  disposeOfficeExportWorker,
  exportCurrentDocx,
  exportCurrentPptx,
  exportCurrentZip,
} from "./office-export.js";
import { workbookTextCommandProperties } from "./workbook-text-command.js";
import { wordWebFonts } from "./word-web-fonts.js";
import { adaptWordSampleProposal } from "./word-proposal.js";
import { docxDiagnosticsEnabled, docxDiagnosticsNotice, reportDocx, retainDocx } from "./docx-diagnostics.js";
import { downloadBytes } from "./download.js";
import { Icon } from "./icons.js";
import { openWorkbookFile } from "./open-workbook.js";
import type { HostedWorkbook, OpenedWorkspaceDocument } from "./open-workbook.js";
import { WorkbookPane } from "./WorkbookPane.js";
import { SlideShow } from "./SlideShow.js";
import { WorkbookPrintOptions } from "./WorkbookPrintOptions.js";
import type { WorkbookSelectedCells } from "./WorkbookPrintOptions.js";
import type { WorkbookOutputOptions, WorkbookOutputResult } from "./workbook-output.js";
import { WelcomeScreen } from "./WelcomeScreen.js";
import { OfficeWorkspace } from "@doffi/editor/react";
import type { OfficeActions } from "@doffi/editor/react";
import { brandLogo } from "./brand.js";
import {
  ImmersiveReaderOverlay,
  SplitDocumentPane,
  WordCompareDialog,
  printHtmlDocument,
} from "./WordParityOverlays.js";
type WorkspaceFile = {
  id: string;
  name: string;
  kind: "word" | "presentation" | "workbook";
  detail: string;
};
interface WorkbookCandidate {
  document: HostedWorkbook;
  accept(): void;
  reject(error: Error): void;
}
const examples: WorkspaceFile[] = [
  { id: "report", name: "季度项目报告", kind: "word", detail: "批注与智能体协作样例" },
  { id: "docx", name: "文字与编号.docx", kind: "word", detail: "Word 原生文件样例" },
  { id: "presentation", name: "项目进展演示", kind: "presentation", detail: "PPT 编辑与协作样例" },
  {
    id: "pptx",
    name: "多页演示文稿.pptx",
    kind: "presentation",
    detail: "PowerPoint 原生文件样例",
  },
  { id: "xlsx", name: "一万行工作簿.xlsx", kind: "workbook", detail: "Excel 工作簿 · 20 万单元格" },
];
const BUILTIN_EXAMPLE_IDS = new Set(examples.map((item) => item.id));
const MAX_CACHED_DOCUMENTS = 6;
const sample = import.meta.env.BASE_URL + "01-text-numbering.docx";

interface ActiveDocumentMeta {
  readonly documentId: string;
  readonly isPresentation: boolean;
  readonly hasAnnotations: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
}

function sameDocumentMeta(a: ActiveDocumentMeta | undefined, b: ActiveDocumentMeta): boolean {
  return (
    a !== undefined &&
    a.documentId === b.documentId &&
    a.isPresentation === b.isPresentation &&
    a.hasAnnotations === b.hasAnnotations &&
    a.canUndo === b.canUndo &&
    a.canRedo === b.canRedo
  );
}

function exportFilename(sourceName: string | undefined, ext: string, fallback: string): string {
  const base = (sourceName ?? "")
    .replace(/\.(?:docx|pptx|xlsx|zip)$/i, "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .trim();
  return (base || fallback) + "." + ext;
}

const WordV3Playground = lazy(() => import("./WordV3Playground.js").then(module => ({ default: module.WordV3Playground })));

const WorkbookV3Playground = lazy(() => import("./WorkbookV3Playground.js").then(module => ({ default: module.WorkbookV3Playground })));
const PresentationV3Playground = lazy(() => import("./PresentationV3Playground.js").then(module => ({ default: module.PresentationV3Playground })));

export function App() {
  const params = new URLSearchParams(window.location.search);
  if (params.get("word-v3") === "1") return <Suspense fallback={<p role="status">正在打开 Word v3…</p>}><WordV3Playground /></Suspense>;
  if (params.get("workbook-v3") === "1") return <Suspense fallback={<p role="status">正在打开 Workbook v3…</p>}><WorkbookV3Playground /></Suspense>;
  if (params.get("presentation-v3") === "1") return <Suspense fallback={<p role="status">正在打开 Presentation v3…</p>}><PresentationV3Playground /></Suspense>;
  return <DefaultWorkspace />;
}

function DefaultWorkspace() {
  const [home, setHome] = useState(true);
  const [libraryVisible, setLibraryVisible] = useState(() => {
    try {
      return localStorage.getItem("doffi:library") === "open";
    } catch {
      return false;
    }
  });
  const [officeTab, setOfficeTab] = useState("开始");
  const preferredEditing = (): boolean => {
    try {
      return localStorage.getItem("doffi:editing") !== "preview";
    } catch {
      return true;
    }
  };
  const [editing, setEditing] = useState(preferredEditing);
  const [nativeCommands, setNativeCommands] = useState<readonly EditorCommandState[]>([]);
  const [hasDocumentSelection, setHasDocumentSelection] = useState(false);
  const [textFormat, setTextFormat] = useState<TextFormatState>({ enabled: false });
  const workbookEditor = useRef<WorkbookRemoteEditorView>(undefined);
  const [changingMode, setChangingMode] = useState(false);
  const [zoom, setZoom] = useState(1);
  const [pageZoomMode, setPageZoomMode] = useState<WordPageZoomMode>();
  const [draftMode, setDraftMode] = useState(false);
  const [focusMode, setFocusMode] = useState(false);
  const [showGridlines, setShowGridlines] = useState(false);
  const [immersiveReader, setImmersiveReader] = useState(false);
  const [splitWindow, setSplitWindow] = useState(false);
  const [compareOpen, setCompareOpen] = useState(false);
  const pendingFitRef = useRef<WordPageZoomMode>(undefined);
  const [slideShowStartId, setSlideShowStartId] = useState<string>();
  const [commentsVisible, setCommentsVisible] = useState(false);
  const [pageCount, setPageCount] = useState(0);
  const [files, setFiles] = useState(examples);
  const [activeId, setActiveId] = useState("");
  const [search, setSearch] = useState("");
  const [filter, setFilter] = useState<"all" | WorkspaceFile["kind"]>("all");
  const opened = useRef(new Map<string, OpenedWorkspaceDocument>());
  const sessions = useRef(new Map<DocumentModel, DocumentSession>());
  const docxCaptures = useRef(new WeakMap<DocumentModel, string>());
  const fileInput = useRef<HTMLInputElement>(null);
  const [model, setModel] = useState<DocumentModel>();
  const [workbook, setWorkbook] = useState<HostedWorkbook>();
  const [workbookTick, refreshWorkbookMetadata] = useState(0);
  const [candidate, setCandidate] = useState<WorkbookCandidate>();
  const [progress, setProgress] = useState<OfficeImportProgress | OfficeOpenProgress>();
  const loadRef = useRef<AbortController>(undefined);
  const activeDocument = useRef<OpenedWorkspaceDocument>(undefined);
  // The workspace owns one inactive preview alongside its cached Worker.
  // Keeping this view retains its local-font row index across format switches.
  const lastWorkbookPane = useRef<HostedWorkbook>(undefined);
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);
  const [layout, setLayout] = useState<"pages" | "continuous">(() => {
    try {
      return localStorage.getItem("doffi:layout") === "continuous" ? "continuous" : "pages";
    } catch {
      return "pages";
    }
  });
  const mainRef = useRef<HTMLElement>(null);
  const [docMeta, setDocMeta] = useState<ActiveDocumentMeta>();
  const sessionMetaRef = useRef<{
    documentId: string;
    isPresentation: boolean;
    revision: number;
    annotationCount: number;
  }>(undefined);
  const pageCountTimerRef = useRef<number | undefined>(undefined);
  const templateAbortRef = useRef<AbortController | undefined>(undefined);
  const sessionRef = useRef<DocumentSession>(undefined);
  const presentationRef = useRef<PresentationWorkbenchView>(undefined);
  const workbenchRef = useRef<DocumentWorkbenchView>(undefined);
  const [session, setSession] = useState<DocumentSession>();
  const [submitted, setSubmitted] = useState(false);
  const generation = useRef(0);
  const [exporting, setExporting] = useState<"pdf" | "png" | "docx" | "pptx" | "xlsx" | "zip">();
  const [exportProgress, setExportProgress] = useState<XlsxExportProgress>();
  const [workbookPrint, setWorkbookPrint] = useState<{ format: "pdf" | "png"; revision: number; selection: WorkbookSelectedCells | undefined }>();
  const [workbookReport, setWorkbookReport] = useState<{
    name: string;
    report: NonNullable<WorkbookOutputResult["report"]>;
  }>();
  const [pptxReport, setPptxReport] = useState<PptxExportReport>();
  const isPresentation = Boolean(docMeta?.isPresentation);
  const [docxReport, setDocxReport] = useState<DocxExportReport>();
  const exportRef = useRef<{
    controller: AbortController;
    session: DocumentSession | HostedWorkbook;
    revision: number;
  }>(undefined);

  function syncMainAttributes(
    info:
      | {
          readonly documentId: string;
          readonly revision: number;
          readonly annotationCount: number;
          readonly sheetCount?: number | undefined;
        }
      | undefined,
  ): void {
    const main = mainRef.current;
    if (!main) return;
    if (!info) {
      main.removeAttribute("data-document-id");
      main.removeAttribute("data-revision");
      main.removeAttribute("data-annotation-count");
      main.removeAttribute("data-sheet-count");
      return;
    }
    main.setAttribute("data-document-id", info.documentId);
    main.setAttribute("data-revision", String(info.revision));
    main.setAttribute("data-annotation-count", String(info.annotationCount));
    if (info.sheetCount !== undefined) main.setAttribute("data-sheet-count", String(info.sheetCount));
    else main.removeAttribute("data-sheet-count");
  }

  useLayoutEffect(() => {
    if (workbook) {
      const snap = workbook.snapshot();
      syncMainAttributes({
        documentId: snap.manifest.documentId,
        revision: snap.manifest.revision,
        annotationCount: snap.annotations.length,
        sheetCount: snap.metadata.workbook.sheets.length,
      });
    } else if (sessionMetaRef.current) {
      syncMainAttributes(sessionMetaRef.current);
    } else {
      syncMainAttributes(undefined);
    }
  }, [workbook, workbookTick, model, docMeta]);

  function clearPageCountTimer(): void {
    if (pageCountTimerRef.current !== undefined) {
      clearTimeout(pageCountTimerRef.current);
      pageCountTimerRef.current = undefined;
    }
  }

  function disposeCachedDocument(doc: OpenedWorkspaceDocument): void {
    if (doc.kind === "workbook") {
      if (!doc.disposed) doc.dispose();
      return;
    }
    const existing = sessions.current.get(doc);
    if (existing) {
      existing.dispose();
      sessions.current.delete(doc);
    }
  }

  function cacheOpenedDocument(id: string, doc: OpenedWorkspaceDocument): void {
    const cache = opened.current;
    const previous = cache.get(id);
    cache.delete(id);
    cache.set(id, doc);
    if (previous && previous !== doc) {
      const stillReferenced = [...cache.values()].includes(previous);
      if (!stillReferenced) disposeCachedDocument(previous);
    }
    if (cache.size <= MAX_CACHED_DOCUMENTS) return;
    for (const [candidateId, candidateDoc] of cache) {
      if (cache.size <= MAX_CACHED_DOCUMENTS) break;
      if (
        candidateId === id ||
        candidateDoc === doc ||
        candidateDoc === activeDocument.current ||
        candidateDoc === lastWorkbookPane.current
      ) {
        continue;
      }
      cache.delete(candidateId);
      const stillReferenced = [...cache.values()].includes(candidateDoc);
      if (!stillReferenced) disposeCachedDocument(candidateDoc);
    }
  }

  useEffect(() => {
    try {
      localStorage.setItem("doffi:library", libraryVisible ? "open" : "closed");
    } catch {
      /* Optional host preference. */
    }
  }, [libraryVisible]);
  useEffect(() => {
    setSubmitted(false);
    setDocxReport(undefined);
    setPptxReport(undefined);
    setPageCount(0);
    clearPageCountTimer();
    if (!model) {
      setSession(undefined);
      sessionRef.current = undefined;
      sessionMetaRef.current = undefined;
      setDocMeta(undefined);
      return;
    }
    const nextSession =
      sessions.current.get(model) ??
      createDocumentSession(model, {
        sessionLimits: {
          maxHistorySteps: 500,
          maxHistoryBytes: 512 * 1024 * 1024,
          maxCandidateBytes: 256 * 1024 * 1024,
        },
      });
    sessions.current.set(model, nextSession);
    sessionRef.current = nextSession;
    setSession(nextSession);
    const initialSnap = nextSession.snapshot();
    const initialHistory = nextSession.history();
    const initialPres = Boolean(initialSnap.metadata.presentation);
    sessionMetaRef.current = {
      documentId: initialSnap.manifest.documentId,
      isPresentation: initialPres,
      revision: initialSnap.manifest.revision,
      annotationCount: initialSnap.annotations.length,
    };
    setDocMeta({
      documentId: initialSnap.manifest.documentId,
      isPresentation: initialPres,
      hasAnnotations: initialSnap.annotations.length > 0,
      canUndo: initialHistory.undoSteps > 0,
      canRedo: initialHistory.redoSteps > 0,
    });
    syncMainAttributes({
      documentId: initialSnap.manifest.documentId,
      revision: initialSnap.manifest.revision,
      annotationCount: initialSnap.annotations.length,
    });
    const unsubscribe = nextSession.subscribe((event) => {
      if (event.type === "error") return;
      const snap = nextSession.snapshot();
      const revision = snap.manifest.revision;
      const annotationCount = snap.annotations.length;
      const hist = nextSession.history();
      sessionMetaRef.current = {
        documentId: snap.manifest.documentId,
        isPresentation: initialPres,
        revision,
        annotationCount,
      };
      syncMainAttributes({
        documentId: snap.manifest.documentId,
        revision,
        annotationCount,
      });
      const nextMeta: ActiveDocumentMeta = {
        documentId: snap.manifest.documentId,
        isPresentation: initialPres,
        hasAnnotations: annotationCount > 0,
        canUndo: hist.undoSteps > 0,
        canRedo: hist.redoSteps > 0,
      };
      setDocMeta((prev) => (sameDocumentMeta(prev, nextMeta) ? prev : nextMeta));
      setPptxReport((report) => (!report || report.revision === revision ? report : undefined));
      setDocxReport((report) => (!report || report.revision === revision ? report : undefined));
      if (exportRef.current?.session === nextSession && exportRef.current.revision !== revision) {
        exportRef.current.controller.abort();
      }
      clearPageCountTimer();
      pageCountTimerRef.current = window.setTimeout(() => {
        pageCountTimerRef.current = undefined;
        const view = initialPres ? presentationRef.current : workbenchRef.current;
        if (!view || sessionRef.current !== nextSession) return;
        void view.ready
          .then(() => {
            if (sessionRef.current !== nextSession) return;
            const next = view.layout()?.pages.length ?? 0;
            setPageCount((prev) => (prev === next ? prev : next));
          })
          .catch(() => {});
      }, 150);
    });
    return () => {
      clearPageCountTimer();
      unsubscribe();
      if (exportRef.current?.session === nextSession) {
        exportRef.current.controller.abort();
        exportRef.current = undefined;
        setExporting(undefined);
      }
      if (sessionRef.current === nextSession) sessionRef.current = undefined;
    };
  }, [model]);
  useEffect(
    () => () => {
      generation.current++;
      clearPageCountTimer();
      templateAbortRef.current?.abort();
      templateAbortRef.current = undefined;
      loadRef.current?.abort();
      loadRef.current = undefined;
      exportRef.current?.controller.abort();
      exportRef.current = undefined;
      disposeOfficeExportWorker();
      disposeOfficeOpenWorker();
      for (const s of sessions.current.values()) s.dispose();
      sessions.current.clear();
      for (const document of opened.current.values())
        if (document.kind === "workbook") document.dispose();
      opened.current.clear();
      lastWorkbookPane.current = undefined;
    },
    [],
  );
  function activate(next: DocumentModel, file: WorkspaceFile): void {
    setOfficeTab("开始");
    setEditing(next.kind === "document" && preferredEditing());
    setNativeCommands([]);
    setTextFormat({ enabled: false });
    setHasDocumentSelection(false);
    setZoom(1);
    setPageCount(0);
    if (next === model) {
      const view = next.snapshot().metadata.presentation
        ? presentationRef.current
        : workbenchRef.current;
      if (view)
        void (async () => {
          if ("setEditing" in view) await view.setEditing(preferredEditing());
          else await view.ready;
          if (activeDocument.current !== next) return;
          if ("editor" in view) setZoom(view.editor.zoom());
          else view.setZoom(1);
          setPageCount(view.layout()?.pages.length ?? 0);
          setHasDocumentSelection(Boolean(view.selection()));
          if ("editor" in view) {
            setNativeCommands(view.editor.commands());
            setTextFormat(view.editor.formatState());
          } else setTextFormat(view.formatState());
        })().catch((reason) => setError(reason.message));
    }
    setHome(false);
    window.scrollTo(0, 0);
    activeDocument.current = next;
    setWorkbook(undefined);
    setCandidate(undefined);
    cacheOpenedDocument(file.id, next);
    setFiles((current) =>
      current.some((item) => item.id === file.id) ? current : [...current, file],
    );
    setActiveId(file.id);
    setModel(next);
  }
  function canLeaveWorkbook(): boolean {
    const current = activeDocument.current;
    if (current?.kind === "workbook" && current.pendingInput) {
      setError("请先确认或取消当前单元格输入或操作，再切换文档。");
      return false;
    }
    return true;
  }
  function leaveExport(): void {
    exportRef.current?.controller.abort();
    exportRef.current = undefined;
    setExporting(undefined);
    setExportProgress(undefined);
    setWorkbookPrint(undefined);
    setWorkbookReport(undefined);
  }
  function beginLoad(): { current: number; controller: AbortController } | undefined {
    if (!canLeaveWorkbook()) return;
    const current = ++generation.current;
    loadRef.current?.abort();
    const controller = new AbortController();
    loadRef.current = controller;
    leaveExport();
    setLoading(true);
    setProgress(undefined);
    setError("");
    return { current, controller };
  }
  function stageWorkbook(
    document: HostedWorkbook,
    file: WorkspaceFile,
    current: number,
    signal: AbortSignal,
  ): Promise<void> {
    if (signal.aborted || current !== generation.current)
      return Promise.reject(new DocumentError("OperationCancelled", "已取消读取。"));
    return new Promise((resolve, reject) => {
      let settled = false;
      const finish = (error?: Error): void => {
        if (settled) return;
        settled = true;
        signal.removeEventListener("abort", cancel);
        setCandidate((value) => (value === next ? undefined : value));
        if (error) {
          reject(error);
          return;
        }
        activeDocument.current = document;
        lastWorkbookPane.current = document;
        cacheOpenedDocument(file.id, document);
        setFiles((files) =>
          files.some((item) => item.id === file.id)
            ? files
            : [...files, { ...file, kind: "workbook" }],
        );
        setOfficeTab("开始");
        setEditing(false);
        setZoom(1);
        setNativeCommands([]);
        setTextFormat({ enabled: false });
        setHome(false);
        window.scrollTo(0, 0);
        setActiveId(file.id);
        setWorkbook(document);
        setModel(undefined);
        sessionMetaRef.current = undefined;
        setDocMeta(undefined);
        setSession(undefined);
        sessionRef.current = undefined;
        setDocxReport(undefined);
        setPptxReport(undefined);
        setSubmitted(false);
        resolve();
      };
      const cancel = (): void => finish(new DocumentError("OperationCancelled", "已取消读取。"));
      const next: WorkbookCandidate = {
        document,
        accept() {
          if (current === generation.current && !signal.aborted) finish();
        },
        reject: finish,
      };
      signal.addEventListener("abort", cancel, { once: true });
      setCandidate(next);
    });
  }
  function cancelLoad(): void {
    generation.current++;
    loadRef.current?.abort();
    loadRef.current = undefined;
    setLoading(false);
    setProgress(undefined);
    setError("已取消读取。");
  }
  async function load(
    bytes: Promise<ArrayBuffer>,
    kind: "docx" | "pptx" | "xlsx" | "package",
    file: WorkspaceFile,
    localUpload = false,
  ): Promise<void> {
    const started = beginLoad();
    if (!started) {
      void bytes.catch(() => {});
      return;
    }
    const { current, controller } = started;
    let next: OpenedWorkspaceDocument | undefined;
    const diagnose = kind === "docx" && localUpload && docxDiagnosticsEnabled;
    let captureId: string | undefined, docxPhase: "import" | "open-document" = "import";
    let phaseStarted = 0;
    try {
      const value = new Uint8Array(await bytes);
      if (controller.signal.aborted || current !== generation.current) return;
      if (kind === "docx") {
        if (diagnose) captureId = await retainDocx(value, controller.signal);
        if (controller.signal.aborted || current !== generation.current) return;
        phaseStarted = performance.now();
        const files = await importOfficeInWorker(value, "docx", createOpaqueId(), createOpaqueId(), controller.signal, {
          transfer: !diagnose,
          onProgress: (value) => { if (current === generation.current) setProgress(value); },
        });
        if (controller.signal.aborted || current !== generation.current) return;
        docxPhase = "open-document";
        phaseStarted = performance.now();
        setProgress({ label: "正在建立文档模型…" });
        next = openDocument(files, { kind: "document" });
        if (captureId) {
          docxCaptures.current.set(next, captureId);
          reportDocx(captureId, docxPhase, phaseStarted, { annotations: next.snapshot().annotations.length });
        }
      } else if (kind === "pptx") {
        const files = await importOfficeInWorker(value, "pptx", createOpaqueId(), createOpaqueId(), controller.signal, {
          transfer: !diagnose,
          onProgress: (value) => { if (current === generation.current) setProgress(value); },
        });
        if (controller.signal.aborted || current !== generation.current) return;
        setProgress({ label: "正在建立文档模型…" });
        next = openDocument(files, { kind: "presentation" });
      } else {
        next = await openWorkbookFile(value, kind, createOpaqueId(), createOpaqueId(), {
          signal: controller.signal,
          onProgress(value) {
            if (current === generation.current) setProgress(value);
          },
          onFailure(error) {
            if (activeDocument.current === next) setError(error.message);
          },
        });
      }
      if (current === generation.current && !controller.signal.aborted) {
        if (next.kind === "workbook") {
          setProgress(undefined);
          await stageWorkbook(next, file, current, controller.signal);
        } else
          activate(next, {
            ...file,
            kind: next.snapshot().metadata.presentation ? "presentation" : "word",
          });
      }
    } catch (reason) {
      if (captureId) reportDocx(captureId, docxPhase, phaseStarted, { error: reason });
      if (current === generation.current)
        setError(
          (reason instanceof DocumentError
            ? [
                reason.code,
                reason.message,
                ...reason.details.map((item) => item.path.join(" / ")),
              ].join(" · ")
            : "无法读取文件。") + (captureId ? ` · 诊断编号 ${captureId}` : diagnose ? " · 诊断副本未保存" : ""),
        );
    } finally {
      if (next?.kind === "workbook" && opened.current.get(file.id) !== next) next.dispose();
      if (current === generation.current) {
        setLoading(false);
        setProgress(undefined);
        if (loadRef.current === controller) loadRef.current = undefined;
      }
    }
  }
  async function runSessionExport(
    kind: "zip" | "docx" | "pptx" | "pdf" | "png",
    canceledMessage: string,
    changedMessage: string,
    failedMessage: string,
    task: (
      active: DocumentSession,
      identity: { readonly documentId: string; readonly revision: number },
      signal: AbortSignal,
    ) => Promise<void>,
  ): Promise<void> {
    const active = sessionRef.current;
    if (!active || exportRef.current) return;
    const current = generation.current;
    const identity = active.snapshot().manifest;
    const job = { controller: new AbortController(), session: active, revision: identity.revision };
    exportRef.current = job;
    setExporting(kind);
    if (kind === "docx") setDocxReport(undefined);
    if (kind === "pptx") setPptxReport(undefined);
    setError("");
    try {
      await task(active, identity, job.controller.signal);
    } catch (reason) {
      if (current === generation.current && exportRef.current === job) {
        setError(
          active.snapshot().manifest.revision !== identity.revision
            ? changedMessage
            : job.controller.signal.aborted
              ? canceledMessage
              : reason instanceof Error
                ? reason.message
                : failedMessage,
        );
      }
    } finally {
      if (exportRef.current === job) {
        exportRef.current = undefined;
        setExporting(undefined);
      }
    }
  }
  async function download(): Promise<void> {
    await runSessionExport(
      "zip",
      "已取消文档包导出。",
      "导出期间文档已变化，请重新导出。",
      "文档包导出失败。",
      async (active, identity, signal) => {
        const current = generation.current;
        const job = exportRef.current;
        const bytes = await exportCurrentZip(active.serialize(), createOpaqueId(), signal);
        if (current !== generation.current || exportRef.current !== job) return;
        if (active.snapshot().manifest.revision !== identity.revision) {
          throw new Error("导出期间文档已变化，请重新导出。");
        }
        downloadBytes(bytes, exportFilename(activeFile?.name, "zip", "document"), "application/zip");
      },
    );
  }
  async function openReport(presentation = false): Promise<void> {
    const started = beginLoad();
    if (!started) return;
    const { current, controller } = started;
    try {
      const files = await (presentation ? presentationFiles() : reportFiles());
      if (current === generation.current)
        activate(
          openDocument(files, { kind: presentation ? "presentation" : "document" }),
          examples[presentation ? 2 : 0]!,
        );
    } catch (reason) {
      if (current === generation.current)
        setError(reason instanceof Error ? reason.message : "报告读取失败");
    } finally {
      if (current === generation.current) {
        setLoading(false);
        if (loadRef.current === controller) loadRef.current = undefined;
      }
    }
  }
  function openFile(file: WorkspaceFile): void {
    const cached = opened.current.get(file.id);
    if (cached !== activeDocument.current && !canLeaveWorkbook()) return;
    if (cached) {
      opened.current.delete(file.id);
      opened.current.set(file.id, cached);
      if (cached.kind === "workbook") {
        if (cached.disposed) {
          setError("工作簿读取进程已停止，请重新选择原文件。");
          return;
        }
        if (cached === workbook) {
          setError("");
          setHome(false);
          return;
        }
        const started = beginLoad();
        if (!started) return;
        const { current, controller } = started;
        void stageWorkbook(cached, file, current, controller.signal)
          .catch((error) => {
            if (current === generation.current) setError(error.message);
          })
          .finally(() => {
            if (current === generation.current) {
              setLoading(false);
              loadRef.current = undefined;
            }
          });
        return;
      }
      generation.current++;
      loadRef.current?.abort();
      loadRef.current = undefined;
      leaveExport();
      setError("");
      setLoading(false);
      setProgress(undefined);
      activate(cached, file);
    } else if (file.id === "report" || file.id === "presentation") {
      void openReport(file.id === "presentation");
    } else if (BUILTIN_EXAMPLE_IDS.has(file.id)) {
      const url =
        file.id === "xlsx"
          ? import.meta.env.BASE_URL + "xlsx/15-ten-thousand-rows.xlsx"
          : file.id === "pptx"
            ? import.meta.env.BASE_URL + "pptx/13-multi-slide.pptx"
            : sample;
      void load(
        fetch(url).then((response) => {
          if (!response.ok) throw new Error("样例读取失败");
          return response.arrayBuffer();
        }),
        file.id === "xlsx" ? "xlsx" : file.id === "pptx" ? "pptx" : "docx",
        file,
      );
    } else {
      setError("该本地文档缓存已释放，请重新选择原文件打开。");
    }
  }
  async function downloadNativeOffice(kind: "docx" | "pptx"): Promise<void> {
    const label = kind.toUpperCase();
    const subject = kind === "pptx" ? "文稿" : "文档";
    await runSessionExport(
      kind,
      `已取消 ${label} 导出。`,
      `导出期间${subject}已变化，请重新导出。`,
      `${label} 导出失败。`,
      async (active, identity, signal) => {
        const current = generation.current;
        const job = exportRef.current;
        if (kind === "docx") {
          const result = await exportCurrentDocx(active.serialize(), createOpaqueId(), signal);
          if (current !== generation.current || exportRef.current !== job) return;
          if (
            result.report.documentId !== identity.documentId ||
            result.report.revision !== identity.revision
          ) {
            throw new Error("DOCX 导出结果与当前请求不匹配。");
          }
          if (active.snapshot().manifest.revision !== identity.revision) {
            throw new Error("导出期间文档已变化，请重新导出。");
          }
          downloadBytes(
            result.bytes,
            exportFilename(activeFile?.name, "docx", "document"),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          );
          setDocxReport(result.report);
        } else {
          const result = await exportCurrentPptx(active.serialize(), createOpaqueId(), signal);
          if (current !== generation.current || exportRef.current !== job) return;
          if (
            result.report.documentId !== identity.documentId ||
            result.report.revision !== identity.revision
          ) {
            throw new Error("PPTX 导出结果与当前请求不匹配。");
          }
          if (active.snapshot().manifest.revision !== identity.revision) {
            throw new Error("导出期间文稿已变化，请重新导出。");
          }
          downloadBytes(
            result.bytes,
            exportFilename(activeFile?.name, "pptx", "presentation"),
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
          );
          setPptxReport(result.report);
        }
      },
    );
  }
  async function loadSampleProposal(): Promise<void> {
    const current = generation.current;
    const pres = isPresentation;
    const targetView = pres ? presentationRef.current : workbenchRef.current;
    if (!targetView) return;
    try {
      if (pres) {
        const view = targetView as PresentationWorkbenchView;
        const proposal = await presentationProposal();
        if (current !== generation.current || presentationRef.current !== view) return;
        const request = view.request() ?? view.buildRequest();
        view.loadProposal(request, {
          ...proposal,
          requestId: request.requestId,
          documentId: request.documentId,
          baseRevision: request.baseRevision,
          annotationIds: request.annotations.map((annotation) => annotation.annotationId),
        });
      } else {
        const view = targetView as DocumentWorkbenchView;
        const proposal = await sampleProposal();
        if (current !== generation.current || workbenchRef.current !== view) return;
        const request = view.request() ?? view.buildRequest();
        view.loadProposal(request, adaptWordSampleProposal(proposal, request));
      }
    } catch (reason) {
      if (current === generation.current)
        setError(reason instanceof Error ? reason.message : "固定提案导入失败");
    }
  }
  async function downloadRendered(format: "pdf" | "png" = "pdf"): Promise<void> {
    const label = format.toUpperCase();
    await runSessionExport(
      format,
      `已取消 ${label} 导出。`,
      "导出期间文档已变化，请重新导出。",
      `${label} 导出失败。`,
      async (active, identity, signal) => {
        const current = generation.current;
        const job = exportRef.current;
        const taskId = createOpaqueId();
        const bytes = await exportCurrentZip(active.serialize(), createOpaqueId(), signal);
        if (current !== generation.current || exportRef.current !== job) return;
        const response = await fetch("/__doffi/convert", {
          method: "POST",
          signal,
          headers: { "Content-Type": "application/json", "X-Doffi-Dev": "1" },
          body: JSON.stringify({
            protocolVersion: 1,
            taskId,
            format,
            options: {
              timeoutMs: 120_000,
              limits: { maxNodes: 300_000, maxPages: 1024, maxPrintNodes: 1_500_000 },
            },
            input: {
              format: "document-package-zip",
              documentId: identity.documentId,
              bytesBase64: bytesToBase64(bytes),
            },
          }),
        });
        const result = await response.json();
        if (current !== generation.current || exportRef.current !== job) return;
        if (!response.ok || !result.ok)
          throw new Error(
            typeof result.error?.message === "string"
              ? result.error.message.slice(0, 256)
              : label + " 导出失败。",
          );
        if (
          result.protocolVersion !== 1 ||
          result.taskId !== taskId ||
          result.output?.mimeType !== (format === "pdf" ? "application/pdf" : "image/png") ||
          result.output.report?.documentId !== identity.documentId ||
          result.output.report?.revision !== identity.revision
        )
          throw new Error(label + " 导出结果与当前请求不匹配。");
        if (active.snapshot().manifest.revision !== identity.revision)
          throw new Error("导出期间文档已变化，请重新导出。");
        downloadBytes(
          base64ToBytes(result.output.bytesBase64),
          (isPresentation ? "presentation" : "document") + "." + format,
          format === "pdf" ? "application/pdf" : "image/png",
        );
      },
    );
  }
  function printWorkbook(format: "pdf" | "png"): void {
    if (!workbook || workbook.disposed || workbook.pendingInput || exportRef.current) return;
    setError("");
    const selection = workbookEditor.current?.selection()?.anchor;
    setWorkbookPrint({ format, revision: workbook.session.state().revision, selection: selection?.kind === "cells" ? selection : undefined });
  }
  async function downloadWorkbook(options: WorkbookOutputOptions): Promise<void> {
    const active = workbook;
    if (!active || activeDocument.current !== active || active.disposed || active.pendingInput || exportRef.current) return;
    const { revision } = active.session.state(), current = generation.current;
    const name = (activeFile?.name ?? "workbook").replace(/\.(?:xlsx|zip)$/i, "") + "." + options.format;
    const label = options.format === "zip" ? "文档包" : options.format.toUpperCase();
    const job = { controller: new AbortController(), session: active, revision };
    exportRef.current = job;
    setExporting(options.format);
    setWorkbookPrint(undefined);
    setWorkbookReport(undefined);
    setError("");
    try {
      const result = await active.export(options, job.controller.signal, setExportProgress);
      if (current !== generation.current || exportRef.current !== job) return;
      job.controller.signal.throwIfAborted();
      if (active.session.state().revision !== revision)
        throw new DocumentError("RevisionConflict", "导出期间工作簿已变化，请重新导出。");
      downloadBytes(result.bytes, name, result.mimeType);
      if (result.report) setWorkbookReport({ name, report: result.report });
    } catch (reason) {
      if (current === generation.current && exportRef.current === job)
        setError(job.controller.signal.aborted ? "已取消 " + label + " 导出。"
          : reason instanceof Error ? reason.message : label + " 导出失败。");
    } finally {
      if (exportRef.current === job) {
        exportRef.current = undefined;
        setExporting(undefined);
        setExportProgress(undefined);
      }
    }
  }
  const workbookOutputDisabled = !workbook || workbook.disposed || workbook.pendingInput || Boolean(exporting);
  const visibleWorkbookReport = workbookReport && workbook && !workbook.disposed
    && workbook.session.state().revision === workbookReport.report.revision ? workbookReport : undefined;
  const workbookClock = () => ({ now: { unixMilliseconds: Date.now(), utcOffsetMinutes: -new Date().getTimezoneOffset() } });
  const activeFile = useMemo(() => files.find((file) => file.id === activeId), [files, activeId]);
  const visibleFiles = useMemo(
    () =>
      files.filter(
        (file) =>
          (filter === "all" || file.kind === filter) &&
          (file.name + file.detail).toLowerCase().includes(search.toLowerCase()),
      ),
    [files, filter, search],
  );
  const exampleLabels: Record<string, string> = {
    report: "打开报告协作样例",
    docx: "打开 DOCX 样例",
    presentation: "打开 PPT 协作样例",
    pptx: "打开 PPTX 样例",
    xlsx: "打开一万行 XLSX 样例",
  };
  const progressLabels = {
    zip: "解包",
    metadata: "读取工作簿",
    worksheet: "读取工作表",
    content: "读取对象与批注",
    validate: "校验工作簿",
  };
  const progressMessage = progress
    ? "label" in progress
      ? progress.label + (progress.percent === undefined ? "" : ` · ${progress.percent}%`)
      : `${progressLabels[progress.phase]} · ${progress.completed} / ${progress.total}`
    : candidate ? "正在准备工作簿预览…" : "正在读取…";
  useEffect(() => {
    const view = isPresentation ? presentationRef.current : workbenchRef.current;
    if (!view || workbook) return;
    let current = true;
    void view.ready
      .then(() => {
        if (!current) return;
        const next = view.layout()?.pages.length ?? 0;
        setPageCount((prev) => (prev === next ? prev : next));
      })
      .catch(() => {});
    return () => {
      current = false;
    };
  }, [model, editing, layout, workbook, isPresentation]);
  useEffect(() => {
    presentationRef.current?.setReviewVisible(officeTab === "审阅");
  }, [officeTab, model]);
  function changeLayout(value: "pages" | "continuous"): void {
    setDraftMode(false);
    setPageZoomMode(undefined);
    pendingFitRef.current = undefined;
    setLayout(value);
    setZoom(1);
    try {
      localStorage.setItem("doffi:layout", value);
    } catch {
      /* Optional host preference. */
    }
  }
  function changeDraftMode(enabled: boolean): void {
    setDraftMode(enabled);
    setPageZoomMode(undefined);
    pendingFitRef.current = undefined;
    setLayout(enabled ? "continuous" : "pages");
    setZoom(1);
  }
  function changePageZoomMode(mode: WordPageZoomMode): void {
    try {
      if (workbook || isPresentation) return;
      if (layout !== "pages" || draftMode) {
        pendingFitRef.current = mode;
        setDraftMode(false);
        setLayout("pages");
        setPageZoomMode(mode);
        return;
      }
      const view = workbenchRef.current;
      if (!view) return;
      const computed = view.fitPage(mode);
      setZoom(computed);
      setPageZoomMode(mode);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "页面缩放适配失败。");
    }
  }
  function changeZoom(value: number): void {
    try {
      if (workbook?.pendingInput) return;
      if (!workbook) (isPresentation ? presentationRef.current : workbenchRef.current)?.setZoom(value);
      setZoom(value);
      setPageZoomMode(undefined);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "缩放失败。");
    }
  }
  function startSlideShow(fromCurrent: boolean): void {
    const editor = presentationRef.current?.editor;
    const slides = session?.snapshot().metadata.presentation?.slides;
    if (!editor || !slides?.length) return;
    try {
      editor.finishInput();
      const start = fromCurrent ? editor.activeSlide() : (slides.find(slide => !slide.hidden) ?? slides[0]!).slideId;
      setSlideShowStartId(start);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "无法开始放映。");
    }
  }
  function fitSlide(): void {
    try {
      const editor = presentationRef.current?.editor;
      if (editor) setZoom(editor.fitSlide());
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "适应窗口失败。");
    }
  }
  async function changeEditing(value: boolean): Promise<void> {
    const view = workbenchRef.current;
    if (!view || changingMode) return;
    setChangingMode(true);
    try {
      await view.setEditing(value);
      if (workbenchRef.current === view) {
        setEditing(value);
        try {
          localStorage.setItem("doffi:editing", value ? "edit" : "preview");
        } catch {
          /* Optional preference. */
        }
      }
    } catch (reason) {
      if (workbenchRef.current === view)
        setError(reason instanceof Error ? reason.message : "切换编辑模式失败。");
    } finally {
      setChangingMode(false);
    }
  }
  function nativeEditor() {
    return workbook
      ? workbookEditor.current
      : isPresentation
        ? presentationRef.current?.editor
        : undefined;
  }
  function runNative(id: string): void {
    const editor = nativeEditor();
    if (!editor) return;
    setError("");
    void editor
      .executeCommand(id)
      .catch((reason) => setError(reason instanceof Error ? reason.message : "命令执行失败。"));
  }
  function runTextCommand(command: DocumentTextCommand): void | Promise<void> {
    setError("");
    try {
      if (workbook) {
        const editor = workbookEditor.current;
        if (!editor) return;
        const properties = workbookTextCommandProperties(editor.formatState(), command);
        return editor.formatCells(properties).catch((reason) => setError(reason.message));
      } else if (isPresentation) presentationRef.current?.editor.executeTextCommand(command);
      else workbenchRef.current?.executeTextCommand(command);
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "格式命令失败。");
    }
  }
  function clipboard(action: "copy" | "cut" | "paste", pasteMode?: "keepSource" | "mergeFormatting" | "plainText"): void {
    if (workbook) {
      runNative(action);
      return;
    }
    if (isPresentation) {
      void presentationRef.current?.editor.clipboard(action).catch((reason) => setError(reason.message));
      return;
    }
    void workbenchRef.current?.clipboard(action, pasteMode ? { pasteMode } : undefined).catch((reason) => setError(reason.message));
  }
  function triggerNativePrint(): void {
    try {
      if (workbook) {
        printWorkbook("pdf");
        return;
      }
      if (isPresentation) {
        void downloadRendered("pdf");
        return;
      }
      const view = workbenchRef.current;
      if (!view) throw new Error("请等待文档加载完成。");
      printHtmlDocument(view.printDocument());
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : "打印失败。");
    }
  }
  function toggleGridlines(): void {
    const next = !showGridlines;
    setShowGridlines(next);
    workbenchRef.current?.setShowGridlines(next);
  }
  const hasWorkbook = Boolean(workbook);
  const hasSession = Boolean(session);
  const hasExporting = Boolean(exporting);
  const hasPageCount = pageCount > 0;
  const hasAnnotations = Boolean(docMeta?.hasAnnotations);
  const workbookPendingInput = Boolean(workbook?.pendingInput);
  const workbookHistory = workbook ? workbook.session.state().history : undefined;
  const canUndo = workbookHistory ? workbookHistory.undoSteps > 0 : Boolean(docMeta?.canUndo);
  const canRedo = workbookHistory ? workbookHistory.redoSteps > 0 : Boolean(docMeta?.canRedo);
  const canFindNative = nativeCommands.some((command) => command.id === "find" && command.enabled);
  const canPasteFromClipboard = Boolean(navigator.clipboard?.read);
  const formatEnabled = Boolean(textFormat.enabled);
  const formatHasSelection = Boolean(textFormat.hasSelection);
  const formatEditingText = Boolean(textFormat.editingText);

  const latestHandlers = {
    runNative,
    runTextCommand,
    clipboard,
    triggerNativePrint,
    startSlideShow,
    fitSlide,
    changeLayout,
    changeDraftMode,
    changePageZoomMode,
    changeZoom,
    toggleGridlines,
    changeEditing,
    newWordDocument,
    newPresentation,
    download,
    downloadNativeOffice,
    downloadRendered,
    downloadWorkbook,
    printWorkbook,
    workbookClock,
    loadSampleProposal,
    canLeaveWorkbook,
    leaveExport,
    stepAnnotation(delta: -1 | 1) {
      try {
        setCommentsVisible(true);
        workbenchRef.current?.stepAnnotation(delta);
      } catch (reason) {
        setError(reason instanceof Error ? reason.message : "定位批注失败。");
      }
    },
    toggleResolvedAnnotation() {
      try {
        setCommentsVisible(true);
        workbenchRef.current?.toggleActiveAnnotationResolved();
      } catch (reason) {
        setError(reason instanceof Error ? reason.message : "切换批注解决状态失败。");
      }
    },
    removeActiveAnnotation() {
      try {
        setCommentsVisible(true);
        workbenchRef.current?.removeActiveAnnotation();
      } catch (reason) {
        setError(reason instanceof Error ? reason.message : "删除批注失败。");
      }
    },
    newComment() {
      setCommentsVisible(true);
      if (workbook) runNative("comments");
      else if (isPresentation) presentationRef.current?.startAnnotation();
      else {
        const view = workbenchRef.current;
        const chosen = view?.selection();
        if (!view) return;
        if (!chosen) {
          setError("请先在文档中选中要批注的文字或区域。");
          return;
        }
        void (async () => {
          await view.ready;
          view.startAnnotation(chosen);
        })().catch((reason) => setError(reason.message));
      }
    },
    setSelectionMode(mode: "text" | "node" | "region") {
      (isPresentation ? presentationRef.current : workbenchRef.current)?.setMode(mode);
    },
    updateFields() {
      try {
        workbenchRef.current?.updateFields();
      } catch (reason) {
        setError(reason instanceof Error ? reason.message : "更新字段失败。");
      }
    },
    objectFormat(properties: Readonly<Record<string, string>>) {
      try {
        presentationRef.current?.editor.formatObjects(properties);
      } catch (reason) {
        setError(reason instanceof Error ? reason.message : String(reason));
      }
    },
    undo() {
      if (workbook || isPresentation) runNative("undo");
      else {
        sessionRef.current?.undo();
        workbenchRef.current?.focus();
        void workbenchRef.current?.settled().then(() => workbenchRef.current?.focus());
      }
    },
    redo() {
      if (workbook || isPresentation) runNative("redo");
      else {
        sessionRef.current?.redo();
        workbenchRef.current?.focus();
        void workbenchRef.current?.settled().then(() => workbenchRef.current?.focus());
      }
    },
    goToPage(page: number) {
      void workbenchRef.current?.goToPage(page).catch((reason) => setError(reason.message));
    },
    goHome() {
      if (canLeaveWorkbook()) {
        leaveExport();
        setFocusMode(false);
        setHome(true);
        window.scrollTo(0, 0);
      }
    },
    toggleEditing() {
      void changeEditing(!editing);
    },
    find() {
      if (workbook || isPresentation) runNative("find");
      else void runTextCommand({ type: "word", action: "find" });
    },
  };
  const handlerRef = useRef(latestHandlers);
  handlerRef.current = latestHandlers;

  const handleRunNative = useCallback((id: string) => handlerRef.current.runNative(id), []);
  const handleRunTextCommand = useCallback(
    (command: DocumentTextCommand) => handlerRef.current.runTextCommand(command),
    [],
  );
  const handleObjectFormat = useCallback(
    (properties: Readonly<Record<string, string>>) => handlerRef.current.objectFormat(properties),
    [],
  );
  const handleChangeLayout = useCallback(
    (value: "pages" | "continuous") => handlerRef.current.changeLayout(value),
    [],
  );
  const handleChangeZoom = useCallback((value: number) => handlerRef.current.changeZoom(value), []);
  const handleChangePageZoomMode = useCallback(
    (mode: WordPageZoomMode) => handlerRef.current.changePageZoomMode(mode),
    [],
  );
  const handleChangeDraftMode = useCallback(
    (enabled: boolean) => handlerRef.current.changeDraftMode(enabled),
    [],
  );
  const handleToggleGridlines = useCallback(() => handlerRef.current.toggleGridlines(), []);
  const handleToggleImmersiveReader = useCallback(() => setImmersiveReader((v) => !v), []);
  const handleToggleSplitWindow = useCallback(() => setSplitWindow((v) => !v), []);
  const handleExitFocusMode = useCallback(() => setFocusMode(false), []);
  const handleGoToPage = useCallback((page: number) => handlerRef.current.goToPage(page), []);
  const handleFitSlide = useCallback(() => handlerRef.current.fitSlide(), []);
  const handleSlideShowCurrent = useCallback(() => handlerRef.current.startSlideShow(true), []);
  const handleHome = useCallback(() => handlerRef.current.goHome(), []);
  const handleToggleDocuments = useCallback(() => setLibraryVisible((value) => !value), []);
  const handleEditingChange = useCallback(() => handlerRef.current.toggleEditing(), []);
  const handleNewWord = useCallback(() => handlerRef.current.newWordDocument(), []);
  const handleNewPresentation = useCallback(() => handlerRef.current.newPresentation(), []);
  const handleFileTab = useCallback(() => setOfficeTab("文件"), []);
  const handleSelectionChange = useCallback(
    (selection: unknown) => setHasDocumentSelection(Boolean(selection)),
    [],
  );

  const actions: OfficeActions = useMemo(
    () => ({
      print: {
        run: () => handlerRef.current.triggerNativePrint(),
        disabled: loading || (!hasSession && !hasWorkbook),
      },
      compareDocx: {
        run: () => setCompareOpen(true),
        disabled: loading || isPresentation || hasWorkbook || !hasSession,
      },
      find: {
        run: () => handlerRef.current.find(),
        disabled: loading || (hasWorkbook || isPresentation ? !canFindNative : !hasSession),
      },
      fitSlide: {
        run: () => handlerRef.current.fitSlide(),
        disabled: !isPresentation || !hasSession || !hasPageCount,
      },
      slideShowFromStart: {
        run: () => handlerRef.current.startSlideShow(false),
        disabled: !isPresentation || !hasSession || !hasPageCount,
      },
      slideShowFromCurrent: {
        run: () => handlerRef.current.startSlideShow(true),
        disabled: !isPresentation || !hasSession || !hasPageCount,
      },
      copy: {
        run: () => handlerRef.current.clipboard("copy"),
        disabled: !formatEnabled || !formatHasSelection,
      },
      cut: {
        run: () => handlerRef.current.clipboard("cut"),
        disabled: !formatEnabled || !formatHasSelection,
      },
      paste: {
        run: () => handlerRef.current.clipboard("paste", "keepSource"),
        disabled: !formatEnabled || (isPresentation && !formatEditingText) || !canPasteFromClipboard,
        reason: !canPasteFromClipboard
          ? "浏览器限制读取剪贴板，请使用 Ctrl/⌘+V"
          : "请先进入文字编辑",
      },
      pasteMerge: {
        run: () => handlerRef.current.clipboard("paste", "mergeFormatting"),
        disabled: !formatEnabled || isPresentation || hasWorkbook || !canPasteFromClipboard,
      },
      pastePlain: {
        run: () => handlerRef.current.clipboard("paste", "plainText"),
        disabled: !formatEnabled || isPresentation || hasWorkbook || !canPasteFromClipboard,
      },
      prevComment: {
        run: () => handlerRef.current.stepAnnotation(-1),
        disabled: isPresentation || hasWorkbook || !hasAnnotations,
      },
      nextComment: {
        run: () => handlerRef.current.stepAnnotation(1),
        disabled: isPresentation || hasWorkbook || !hasAnnotations,
      },
      resolveComment: {
        run: () => handlerRef.current.toggleResolvedAnnotation(),
        disabled: isPresentation || hasWorkbook || !hasAnnotations,
      },
      deleteComment: {
        run: () => handlerRef.current.removeActiveAnnotation(),
        disabled: isPresentation || hasWorkbook || !hasAnnotations,
      },
      newComment: {
        run: () => handlerRef.current.newComment(),
        disabled:
          !hasWorkbook && !(editing && !isPresentation ? formatHasSelection : hasDocumentSelection),
      },
      open: { run: () => fileInput.current?.click() },
      ...(!hasWorkbook
        ? {
            package: {
              run: () => {
                void handlerRef.current.download();
              },
              disabled: !hasSession || hasExporting,
            },
            native: {
              run: () => {
                void handlerRef.current.downloadNativeOffice(isPresentation ? "pptx" : "docx");
              },
              disabled: !hasSession || hasExporting,
            },
            pdf: {
              run: () => {
                void handlerRef.current.downloadRendered();
              },
              disabled: !hasSession || hasExporting,
            },
            png: {
              run: () => {
                void handlerRef.current.downloadRendered("png");
              },
              disabled: !hasSession || hasExporting,
            },
            proposal: {
              run: () => {
                setOfficeTab("审阅");
                void handlerRef.current.loadSampleProposal();
              },
              disabled: !hasSession,
            },
          }
        : {
            package: {
              run: () => {
                void handlerRef.current.downloadWorkbook({ format: "zip" });
              },
              disabled: workbookOutputDisabled,
            },
            native: {
              run: () => {
                void handlerRef.current.downloadWorkbook({
                  format: "xlsx",
                  context: handlerRef.current.workbookClock(),
                });
              },
              disabled: workbookOutputDisabled,
            },
            pdf: { run: () => handlerRef.current.printWorkbook("pdf"), disabled: workbookOutputDisabled },
            png: { run: () => handlerRef.current.printWorkbook("png"), disabled: workbookOutputDisabled },
          }),
      undo: {
        run: () => handlerRef.current.undo(),
        disabled: !canUndo || workbookPendingInput,
      },
      redo: {
        run: () => handlerRef.current.redo(),
        disabled: !canRedo || workbookPendingInput,
      },
      ...(!hasWorkbook && (isPresentation || !editing)
        ? {
            textSelection: { run: () => handlerRef.current.setSelectionMode("text") },
            objectSelection: { run: () => handlerRef.current.setSelectionMode("node") },
            regionSelection: { run: () => handlerRef.current.setSelectionMode("region") },
          }
        : {}),
      fields: {
        run: () => handlerRef.current.updateFields(),
        disabled: isPresentation || hasWorkbook,
      },
      comments: {
        run: () => {
          if (hasWorkbook) handlerRef.current.runNative("comments");
          else setCommentsVisible((value) => !value);
        },
      },
      library: { run: () => setLibraryVisible((value) => !value) },
      preview: {
        run: () => {
          void handlerRef.current.changeEditing(false);
        },
        disabled: isPresentation || hasWorkbook,
      },
    }),
    [
      loading,
      hasSession,
      hasWorkbook,
      isPresentation,
      canFindNative,
      hasPageCount,
      formatEnabled,
      formatHasSelection,
      formatEditingText,
      canPasteFromClipboard,
      hasAnnotations,
      editing,
      hasDocumentSelection,
      hasExporting,
      workbookOutputDisabled,
      canUndo,
      canRedo,
      workbookPendingInput,
    ],
  );

  const officeKind: "workbook" | "presentation" | "document" = hasWorkbook
    ? "workbook"
    : isPresentation
      ? "presentation"
      : "document";
  const officeBusy = loading || changingMode;
  const activeTitle = activeFile?.name ?? "文档工作台";

  const titleBarProps = useMemo(
    () => ({
      title: activeTitle,
      kind: officeKind,
      actions,
      busy: officeBusy,
      editing,
      commentsVisible,
      onHome: handleHome,
      onToggleDocuments: handleToggleDocuments,
      documentsVisible: libraryVisible,
      ...(!hasWorkbook && !isPresentation ? { onEditingChange: handleEditingChange } : {}),
      onNewWord: handleNewWord,
      onNewPresentation: handleNewPresentation,
      onFile: handleFileTab,
    }),
    [
      activeTitle,
      officeKind,
      actions,
      officeBusy,
      editing,
      commentsVisible,
      libraryVisible,
      hasWorkbook,
      isPresentation,
      handleHome,
      handleToggleDocuments,
      handleEditingChange,
      handleNewWord,
      handleNewPresentation,
      handleFileTab,
    ],
  );

  const ribbonProps = useMemo(
    () => ({
      documentKey: activeFile?.id ?? "",
      webFonts: wordWebFonts,
      kind: officeKind,
      tab: officeTab,
      onTab: setOfficeTab,
      mode: (!hasWorkbook && !isPresentation && !editing ? "preview" : "edit") as "preview" | "edit",
      busy: officeBusy,
      actions,
      commands: nativeCommands,
      onCommand: handleRunNative,
      formatState: textFormat,
      onTextCommand: handleRunTextCommand,
      ...(isPresentation ? { onObjectFormat: handleObjectFormat } : {}),
      layout,
      onLayout: handleChangeLayout,
      zoom,
      onZoom: handleChangeZoom,
      enableWorkbookZoom: !workbookPendingInput,
      ...(!hasWorkbook && !isPresentation
        ? {
            pageZoomMode,
            onPageZoomMode: handleChangePageZoomMode,
            draftMode,
            onDraftMode: handleChangeDraftMode,
            focusMode,
            onFocusMode: setFocusMode,
            showGridlines,
            onToggleGridlines: handleToggleGridlines,
            immersiveReader,
            onToggleImmersiveReader: handleToggleImmersiveReader,
            splitWindow,
            onToggleSplitWindow: handleToggleSplitWindow,
          }
        : {}),
    }),
    [
      officeKind,
      officeTab,
      hasWorkbook,
      isPresentation,
      editing,
      officeBusy,
      actions,
      nativeCommands,
      handleRunNative,
      textFormat,
      handleRunTextCommand,
      handleObjectFormat,
      layout,
      handleChangeLayout,
      zoom,
      handleChangeZoom,
      workbookPendingInput,
      pageZoomMode,
      handleChangePageZoomMode,
      draftMode,
      handleChangeDraftMode,
      focusMode,
      showGridlines,
      handleToggleGridlines,
      immersiveReader,
      handleToggleImmersiveReader,
      splitWindow,
      handleToggleSplitWindow,
      activeFile?.id,
    ],
  );

  const statusBarProps = useMemo(
    () => ({
      kind: officeKind,
      pageCount,
      zoom,
      onZoom: handleChangeZoom,
      disabled: officeBusy || workbookPendingInput,
      layout,
      ...(!hasWorkbook && !isPresentation ? { onLayout: handleChangeLayout, onPage: handleGoToPage } : {}),
      ...(isPresentation ? { onFit: handleFitSlide, onSlideShow: handleSlideShowCurrent } : {}),
    }),
    [
      officeKind,
      pageCount,
      zoom,
      handleChangeZoom,
      officeBusy,
      workbookPendingInput,
      layout,
      hasWorkbook,
      isPresentation,
      handleChangeLayout,
      handleGoToPage,
      handleFitSlide,
      handleSlideShowCurrent,
    ],
  );
  function importFile(file: File): void {
    if (file.size > DEFAULT_MAX_ZIP_BYTES) {
      setError("文件超过 64 MiB，无法打开。");
      return;
    }
    const name = file.name.toLowerCase();
    if (!/\.(docx|pptx|xlsx|zip)$/.test(name)) {
      setError("请选择 DOCX、XLSX、PPTX 或 ZIP 文档包。");
      return;
    }
    void load(
      file.arrayBuffer(),
      name.endsWith(".docx")
        ? "docx"
        : name.endsWith(".pptx")
          ? "pptx"
          : name.endsWith(".xlsx")
            ? "xlsx"
            : "package",
      {
        id: createOpaqueId(),
        name: file.name,
        kind: name.endsWith(".xlsx")
          ? "workbook"
          : name.endsWith(".pptx")
            ? "presentation"
            : "word",
        detail:
          "本地导入 · " +
          (file.size < 1024 * 1024
            ? Math.max(1, Math.round(file.size / 1024)) + " KB"
            : (file.size / 1024 / 1024).toFixed(1) + " MB"),
      },
      true,
    );
  }
  function newWordDocument(): void {
    if (!canLeaveWorkbook()) return;
    generation.current++;
    leaveExport();
    loadRef.current?.abort();
    loadRef.current = undefined;
    setLoading(false);
    setProgress(undefined);
    let nextModel = openDocument(createWordDocument({ documentId: createOpaqueId() }), {
      kind: "document",
    });
    const savedTpl = loadStoredWordDefaultTemplate();
    if (savedTpl && (savedTpl.theme || savedTpl.pageSetup || savedTpl.name)) {
      const tempSession = createDocumentSession(nextModel);
      try {
        const snap = tempSession.snapshot();
        let rootNode =
          !snap.metadata.presentation && snap.metadata.sections[0]?.rootNodeId
            ? tempSession.getNode(snap.metadata.sections[0].rootNodeId)
            : undefined;
        while (rootNode?.parentNodeId) rootNode = tempSession.getNode(rootNode.parentNodeId);
        let rootId = rootNode?.nodeId;
        if (!rootId) {
          const rootMatch = /data-office-kind="document"[^>]*data-node-id="([^"]+)"|data-node-id="([^"]+)"[^>]*data-office-kind="document"/.exec(
            snap.html,
          );
          rootId = rootMatch?.[1] ?? rootMatch?.[2];
        }
        const ops: Parameters<typeof tempSession.prepare>[0]["operations"] = [];
        if (rootId && (savedTpl.theme || savedTpl.name)) {
          ops.push({
            op: "setWordOptions",
            nodeId: rootId,
            ...(savedTpl.theme ? { theme: savedTpl.theme } : {}),
            ...(savedTpl.name ? { template: { name: savedTpl.name } } : {}),
          });
        }
        if (savedTpl.pageSetup && !snap.metadata.presentation) {
          for (const section of snap.metadata.sections) {
            ops.push({
              op: "setWordSection",
              nodeId: section.rootNodeId,
              changes: { pageSetup: savedTpl.pageSetup },
            });
          }
        }
        if (ops.length) {
          tempSession.commit(
            tempSession.prepare({
              protocolVersion: 1,
              documentId: snap.manifest.documentId,
              baseRevision: snap.manifest.revision,
              operations: ops,
            }),
          );
          nextModel = openDocument(tempSession.serialize(), { kind: "document" });
        }
      } catch {
        // Ignore corrupt stored template and fall back to blank Word document.
      } finally {
        tempSession.dispose();
      }
    }
    activate(nextModel, {
      id: createOpaqueId(),
      name: "未命名文档",
      kind: "word",
      detail: "新建 Word 文档",
    });
    setError("");
  }
  async function importWordTemplateFile(file: File): Promise<{
    name: string;
    theme?: WordTheme;
    pageSetup?: PageSetup;
  }> {
    if (file.size > DEFAULT_MAX_ZIP_BYTES) {
      throw new DocumentError("InvalidOperation", "模板文件超过 64 MiB。");
    }
    templateAbortRef.current?.abort();
    const controller = new AbortController();
    templateAbortRef.current = controller;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      controller.signal.throwIfAborted();
      const pkg = await importOfficeInWorker(
        bytes,
        "docx",
        createOpaqueId(),
        createOpaqueId(),
        controller.signal,
      );
      controller.signal.throwIfAborted();
      const parsed = openDocument(pkg, { kind: "document" });
      const meta = parsed.snapshot().metadata;
      if (meta.presentation) {
        return { name: file.name };
      }
      return {
        name: file.name,
        ...(meta.word?.theme
          ? { theme: JSON.parse(JSON.stringify(meta.word.theme)) as WordTheme }
          : {}),
        pageSetup: JSON.parse(JSON.stringify(meta.pageSetup)) as PageSetup,
      };
    } finally {
      if (templateAbortRef.current === controller) templateAbortRef.current = undefined;
    }
  }
  function newPresentation(): void {
    if (!canLeaveWorkbook()) return;
    generation.current++;
    leaveExport();
    loadRef.current?.abort();
    loadRef.current = undefined;
    setLoading(false);
    setProgress(undefined);
    activate(
      openDocument(createPresentation({ documentId: createOpaqueId() }), { kind: "presentation" }),
      {
        id: createOpaqueId(),
        name: "未命名演示文稿",
        kind: "presentation",
        detail: "新建 PowerPoint 文稿",
      },
    );
    setError("");
  }
  return (
    <main
      ref={mainRef}
      data-office-tab={officeTab}
      data-loading={loading}
      className={
        "office-app" +
        (home ? " is-home" : "") +
        (!libraryVisible ? " library-hidden" : "") +
        (!workbook && !isPresentation
          ? " word-office"
          : isPresentation
            ? " presentation-office"
            : " workbook-office") +
        (!commentsVisible ? " hide-comments" : "")
      }
    >
      {home && <nav style={{ position: "absolute", top: 20, right: 24, zIndex: 4, display: "flex", gap: 16 }}><a href="?word-v3=1">试用 Word v3</a><a href="?workbook-v3=1">试用 Workbook v3</a><a href="?presentation-v3=1">试用 Presentation v3</a></nav>}
      {home && (
        <WelcomeScreen
          loading={loading}
          docxDiagnostics={docxDiagnosticsEnabled ? docxDiagnosticsNotice : undefined}
          onOpen={(id) => {
            const file = files.find((item) => item.id === id);
            if (file) openFile(file);
          }}
          onChooseFile={() => fileInput.current?.click()}
          onFile={importFile}
          onNewPresentation={newPresentation}
          onNewWord={newWordDocument}
        />
      )}
      {home && (loading || error) && (
        <div className="welcome-feedback" aria-label="文件读取状态">
          {loading && (
            <p role="status">
              {progressMessage}{" "}
              <button onClick={cancelLoad}>取消读取</button>
            </p>
          )}
          {error && <p role="alert">{error}</p>}
        </div>
      )}
      <aside className="document-sidebar" aria-label="文档列表" hidden={home || !libraryVisible || focusMode}>
        <a className="brand" href="./" aria-label="doffi Playground">
          <img className="brand-logo" src={brandLogo} alt="" width="1150" height="572" />
          <small>Playground</small>
        </a>
        <div className="library-heading">
          <span>工作空间</span>
          <span className="workspace-label">PLAYGROUND</span>
        </div>
        <label className="document-search">
          <Icon name="search" size={16} />
          <input
            aria-label="搜索文档"
            placeholder="搜索文档…"
            value={search}
            onChange={(event) => setSearch(event.currentTarget.value)}
          />
          <kbd>⌕</kbd>
        </label>
        <div className="library-title">
          <h2>我的文档</h2>
          <span>{files.length}</span>
        </div>
        <div className="document-filters" role="group" aria-label="筛选文档">
          {(
            [
              ["all", "全部"],
              ["word", "Word"],
              ["presentation", "PPT"],
              ["workbook", "Excel"],
            ] as const
          ).map(([value, label]) => (
            <button key={value} aria-pressed={filter === value} onClick={() => setFilter(value)}>
              {label}
            </button>
          ))}
        </div>
        <nav className="document-list" aria-label="打开文档">
          {visibleFiles.map((file) => (
            <button
              key={file.id}
              className={"document-item" + (activeId === file.id ? " active" : "")}
              aria-label={exampleLabels[file.id] ?? "打开 " + file.name}
              aria-current={activeId === file.id ? "page" : undefined}
              disabled={loading}
              onClick={() => openFile(file)}
            >
              <span className={"file-icon " + file.kind}>
                <Icon
                  name={
                    file.kind === "word" ? "file" : file.kind === "workbook" ? "grid" : "slides"
                  }
                  size={21}
                />
              </span>
              <span className="file-description">
                <strong>{file.name}</strong>
                <small>{file.detail}</small>
              </span>
              {activeId === file.id && <span className="active-indicator" />}
            </button>
          ))}
          {!visibleFiles.length && <p className="no-results">没有找到匹配的文档</p>}
        </nav>
        <div className="sidebar-note">
          <Icon name="comment" size={20} />
          <strong>一起完善这份文档</strong>
          <p>
            选中内容添加批注，
            <br />
            审阅并应用修改提案。
          </p>
          <span>
            DOCX <i /> XLSX <i /> PPTX
          </span>
        </div>
        <div className="sidebar-footer">
          <span className="avatar">D</span>
          <div>
            <strong>本地工作空间</strong>
            <small>{docxDiagnosticsEnabled ? "DOCX 临时诊断已开启" : "文档仅保留在当前页面"}</small>
          </div>
          <span className="connection-dot" />
        </div>
      </aside>
      <section
        className={"workspace" + (home && candidate ? " home-preparing" : "")}
        aria-label="文档工作区"
        hidden={home && !candidate}
        aria-hidden={home || undefined}
        inert={home}
      >
        <OfficeWorkspace
          focusMode={focusMode}
          onExitFocusMode={handleExitFocusMode}
          titleBar={titleBarProps}
          ribbon={ribbonProps}
          statusBar={statusBarProps}
        >

          <input
            ref={fileInput}
            className="file-input"
            hidden
            aria-label="打开文件"
            type="file"
            disabled={loading}
            accept=".docx,.pptx,.xlsx,.zip"
            onChange={(event) => {
              const file = event.currentTarget.files?.[0];
              if (file) importFile(file);
              event.currentTarget.value = "";
            }}
          />

        <div className="workspace-feedback">
          {docxDiagnosticsEnabled && <p className="document-status">{docxDiagnosticsNotice}</p>}
          {exporting && (
            <p role="status">
              正在导出 {exporting === "zip" ? "文档包" : exporting.toUpperCase()}
              {exportProgress && ` · ${{ calculate: "计算公式", worksheet: "写入工作表", package: "生成文件" }[exportProgress.phase]} ${exportProgress.completed} / ${exportProgress.total}`}…{" "}
              <button onClick={() => exportRef.current?.controller.abort()}>取消导出</button>
            </p>
          )}
          {workbook && workbookPrint && !workbookOutputDisabled && workbookPrint.revision === workbook.session.state().revision && (
            <WorkbookPrintOptions key={workbookPrint.format} format={workbookPrint.format} selection={workbookPrint.selection} snapshot={workbook.snapshot()}
              onClose={() => setWorkbookPrint(undefined)}
              onSubmit={(print, pageIndex) => {
                void downloadWorkbook({ format: workbookPrint.format,
                  print: { ...print, context: workbookClock(), ...(activeFile ? { fileName: activeFile.name } : {}) },
                  ...(pageIndex === undefined ? {} : { pageIndex }) });
              }} />
          )}
          {visibleWorkbookReport && (
            <section className="export-report" aria-label="工作簿导出报告">
              <p>已生成 {visibleWorkbookReport.name}。{"formulaCaches" in visibleWorkbookReport.report
                ? ` 原生批注 ${visibleWorkbookReport.report.exportedAnnotationIds.length} 条，导出损失 ${visibleWorkbookReport.report.losses.length} 项，未写入公式缓存 ${visibleWorkbookReport.report.formulaCaches.omitted} 项。`
                : ` 打印作业共 ${visibleWorkbookReport.report.pages.length} 页。${visibleWorkbookReport.report.formulaValues === "cached" ? "已使用保存的公式值。" : ""}`}</p>
              <button onClick={() => downloadBytes(new TextEncoder().encode(JSON.stringify(visibleWorkbookReport.report, null, 2)),
                visibleWorkbookReport.name + ".export-report.json", "application/json")}>下载导出报告</button>
            </section>
          )}
          {loading && (
            <p role="status">
              {progressMessage}{" "}
              <button onClick={cancelLoad}>取消读取</button>
            </p>
          )}
          {error && (
            <p className="error-message" role="alert" style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12 }}>
              <span>{error}</span>
              <button type="button" aria-label="关闭提示" onClick={() => setError("")} style={{ border: 0, background: "transparent", cursor: "pointer", fontSize: 15, lineHeight: 1, color: "inherit", padding: "0 4px" }}>×</button>
            </p>
          )}
          {submitted && (
            <p className="submission-message">
              <Icon name="check" size={16} />
              Playground 已接收批注请求；使用固定提案验证返回与应用。
            </p>
          )}
          {docxReport && (
            <section className="export-report" aria-label="DOCX 导出报告">
              <p>已生成 DOCX · 保留原生批注 {docxReport.exportedAnnotationIds.length} 条。</p>
              {docxReport.unexportedAnnotations.length > 0 && (
                <>
                  <p>
                    {docxReport.unexportedAnnotations.length} 条批注无法精确绑定到 Word
                    文字，已列入报告。下载文档包可完整保留这些批注。
                  </p>
                  <ul>
                    {docxReport.unexportedAnnotations.slice(0, 16).map((item) => (
                      <li key={item.annotationId}>
                        {item.annotationId}：
                        {
                          {
                            region: "矩形批注",
                            needs_reanchor: "需要重新定位",
                            disjoint: "不连续的文字范围",
                            cross_story: "跨正文或辅助内容的范围",
                            unrepresentable: "没有可精确绑定的文字范围",
                          }[item.reason]
                        }
                      </li>
                    ))}
                  </ul>
                  {docxReport.unexportedAnnotations.length > 16 && <p>其余批注详见完整报告。</p>}
                </>
              )}
              <button
                onClick={() =>
                  downloadBytes(
                    new TextEncoder().encode(JSON.stringify(docxReport, null, 2)),
                    "document.export-report.json",
                    "application/json",
                  )
                }
              >
                下载导出报告
              </button>
            </section>
          )}
          {pptxReport && (
            <section className="export-report" aria-label="PPTX 导出报告">
              <p>
                已生成 PPTX · 原生批注 {pptxReport.exportedAnnotationIds.length} 条 · 协作信息损失{" "}
                {pptxReport.annotationLosses.length} 项。
              </p>
              {pptxReport.unexportedAnnotations.length > 0 && (
                <p>
                  {pptxReport.unexportedAnnotations.length} 条批注没有可导出的幻灯片，详见完整报告。
                </p>
              )}
              {pptxReport.annotationLosses.length > 0 && (
                <p>部分批注锚点、格式或来源信息无法原样表示，下载文档包可完整保留。</p>
              )}
              <button
                onClick={() =>
                  downloadBytes(
                    new TextEncoder().encode(JSON.stringify(pptxReport, null, 2)),
                    "presentation.export-report.json",
                    "application/json",
                  )
                }
              >
                下载导出报告
              </button>
            </section>
          )}
        </div>
        {!model && !workbook && (
          <div className="empty-workspace">
            <div className="empty-paper">
              <div className="paper-lines">
                <i />
                <i />
                <i />
                <i />
              </div>
              <span className="empty-comment">
                <Icon name="comment" size={24} />
              </span>
            </div>
            <span className="empty-eyebrow">YOUR NEXT IDEA STARTS HERE</span>
            <h2>让文档成为协作的起点</h2>
            <p>
              从左侧选择一份样例，或打开自己的 Office 文档。
              <br />
              选中内容、写下批注，让每一个修改想法都有迹可循。
            </p>
            <div className="format-tags">
              <span>
                <i className="word-dot" />
                Word · DOCX
              </span>
              <span>
                <i className="ppt-dot" />
                PowerPoint · PPTX
              </span>
              <span>
                <i className="html-dot" />
                HTML 文档包
              </span>
            </div>
          </div>
        )}
        {(workbook || candidate || lastWorkbookPane.current) && (
          <div style={{ display: "contents" }}>
            <WorkbookPane
              document={(candidate?.document ?? workbook ?? lastWorkbookPane.current)!}
              preparing={!workbook}
              activation={candidate}
              zoom={workbook ? zoom : 1}
              onEditor={(document, view) => {
                if (activeDocument.current === document) {
                  workbookEditor.current = view;
                  setNativeCommands(view.commands());
                  setTextFormat(view.formatState());
                }
              }}
              onCommands={(document, commands) => {
                if (activeDocument.current === document) setNativeCommands(commands);
              }}
              onFormat={(document, state) => {
                if (activeDocument.current === document) setTextFormat(state);
              }}
              onReady={(document) => {
                if (candidate?.document === document) candidate.accept();
              }}
              onUpdate={(document) => {
                if (workbook === document) refreshWorkbookMetadata((value) => value + 1);
              }}
              onError={(document, error) => {
                if (candidate?.document === document) candidate.reject(error);
                else if (workbook === document) setError(error.message);
              }}
            />
          </div>
        )}
        {model && session && isPresentation && (
          <PresentationWorkbench
            session={session}
            wordWebFonts={wordWebFonts}
            appearance="workspace"
            annotationTrigger="command"
            className="preview"
            onSelectionChange={handleSelectionChange}
            onCommandStateChange={setNativeCommands}
            onFormatStateChange={setTextFormat}
            onViewChange={(view) => {
              presentationRef.current = view;
              if (view) {
                view.setReviewVisible(officeTab === "审阅");
                setNativeCommands(view.editor.commands());
                setTextFormat(view.editor.formatState());
                void view.ready
                  .then(() => {
                    if (presentationRef.current === view) {
                      setZoom(view.editor.zoom());
                      setPageCount(view.layout()?.pages.length ?? 0);
                    }
                  })
                  .catch(() => {});
              }
            }}
            onSubmitAnnotations={() => {
              setSubmitted(true);
            }}
            onError={(reason) => setError(reason.message)}
          />
        )}
        {isPresentation && session && slideShowStartId && (
          <SlideShow session={session} startId={slideShowStartId} onClose={() => setSlideShowStartId(undefined)} />
        )}
        {model && session && !isPresentation && (
          <>
            <DocumentWorkbench
              session={session}
              initialEditing={editing}
              wordWebFonts={wordWebFonts}
              appearance="workspace"
              annotationTrigger="command"
              layout={layout}
              draft={draftMode}
              showGridlines={showGridlines}
              onPrint={triggerNativePrint}
              onImportTemplateFile={importWordTemplateFile}
              className="preview"
              onSelectionChange={handleSelectionChange}
              onFormatStateChange={setTextFormat}
              onViewChange={(view) => {
                workbenchRef.current = view;
                if (view) {
                  const captureId = docxCaptures.current.get(model), started = performance.now();
                  void view.ready
                    .then(() => {
                      if (captureId) reportDocx(captureId, "preview", started, { annotations: session.getAnnotations().length });
                      if (workbenchRef.current === view) {
                        setPageCount(view.layout()?.pages.length ?? 0);
                        const pendingFit = pendingFitRef.current;
                        if (pendingFit && layout === "pages") {
                          pendingFitRef.current = undefined;
                          setZoom(view.fitPage(pendingFit));
                        }
                      }
                    })
                    .catch((reason) => {
                      if (captureId) reportDocx(captureId, "preview", started, { error: reason });
                    });
                }
              }}
              onSubmitAnnotations={() => {
                setSubmitted(true);
              }}
              onError={(reason) => setError(reason.message)}
            />
            {splitWindow && (
              <SplitDocumentPane
                model={session}
                onClose={() => setSplitWindow(false)}
              />
            )}
            {immersiveReader && (
              <ImmersiveReaderOverlay
                session={session}
                title={activeFile?.name ?? "当前文档"}
                onClose={() => setImmersiveReader(false)}
              />
            )}
            {compareOpen && (
              <WordCompareDialog
                currentModel={session}
                currentName={activeFile?.name ?? "当前文档"}
                onClose={() => setCompareOpen(false)}
                onResult={(comparedModel, label) => {
                  activate(comparedModel, {
                    id: createOpaqueId(),
                    name: label,
                    kind: "word",
                    detail: "文档比较 · 原生修订",
                  });
                  setOfficeTab("审阅");
                }}
              />
            )}
          </>
        )}

        </OfficeWorkspace>

      </section>
    </main>
  );
}
