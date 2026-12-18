import { PresentationDefinitionEditor, type DefinitionPage } from "./PresentationDefinitionEditor.js";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode } from "react";
import { DocumentError } from "@doffi/core";
import { ChartForm, source, type ChartSource } from "./PresentationChartEditor.js";
import { PresentationInspector } from "./PresentationInspector.js";
import { PresentationComments } from "./PresentationComments.js";
import { PresentationThumbnailStrip } from "@doffi/render";
import { OfficeDialog } from "../OfficeDialog.js";
import { RibbonTool } from "../RibbonPrimitives.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
export interface PresentationPanelHandle {
  readonly ready: Promise<void>;
  readonly commentsVisible: boolean;
  readonly notesVisible: boolean;
  toggleNotes(): void;
  flushNotes(): Promise<void>;
  toggleComments(force?: boolean): void;
  focusInspector(): void;
  focusChartData(): void;
  openSettings(page: DefinitionPage): void;
  openTableDialog(): void;
  openChartDialog(): void;
  dispose(): void;
}
export interface PresentationPanelsProps {
  readonly runtime: PresentationRuntime | null;
  readonly children?: ReactNode;
}
const useSafeLayoutEffect = typeof document === "undefined" ? useEffect : useLayoutEffect;
interface TableRequest {
  readonly selection: string;
  readonly chunkId: string | undefined;
  readonly id: number;
}
let nextDialog = 0;
export function PresentationPanels({ runtime, children }: PresentationPanelsProps): ReactElement {
  const rail = useRef<HTMLDivElement | null>(null),
    notes = useRef<HTMLTextAreaElement | null>(null),
    inspector = useRef<HTMLElement | null>(null),
    chartHost = useRef<HTMLDivElement | null>(null),
    noteOwner = useRef<string | undefined>(undefined),
    noteDirty = useRef(false),
    noteComposing = useRef(false),
    notePendingBlur = useRef(false),
    noteWrite = useRef<Promise<void>>(Promise.resolve()),
    disposed = useRef(false),
    latest = useRef(runtime),
    commentsVisible = useRef(false),
    [commentsOpen, setCommentsOpen] = useState(false),
    [mobileOpen, setMobileOpen] = useState(false),
    [notesOpen, setNotesOpen] = useState(false),
    notesVisible = useRef(false),
    [settings, setSettings] = useState<{ page: DefinitionPage; chunkId: string } | null>(null),
    [tableRequest, setTableRequest] = useState<TableRequest | null>(null),
    [chartRequest, setChartRequest] = useState<ChartSource | null>(null),
    chartSubmit = useRef<(() => Promise<void>) | null>(null);
  latest.current = runtime;
  const state = runtime?.state,
    chunkId = state?.slides[state.activeSlideIndex]?.chunkId,
    unavailable =
      !runtime ||
      runtime.unavailable() ||
      state?.mode !== "edit" ||
      !!state?.presenting ||
      !!state?.notesComposing ||
      !!state?.textEditing?.composing;
  const flushNotes = async (): Promise<void> => {
    const owner = noteOwner.current,
      text = notes.current?.value ?? "",
      r = latest.current;
    if (noteComposing.current || r?.editor.getState().notesComposing)
      throw new DocumentError("InvalidOperation", "请先完成备注组合输入。");
    if (!noteDirty.current || !owner || disposed.current || !r) {
      await noteWrite.current;
      return;
    }
    noteDirty.current = false;
    const task = noteWrite.current.then(async () => {
      if (!disposed.current) await r.editor.session.setNotes(owner, text);
    });
    noteWrite.current = task.catch(() => {});
    try {
      await task;
    } catch (error) {
      if (noteOwner.current === owner && notes.current?.value === text) noteDirty.current = true;
      throw error;
    }
  };
  useEffect(() => {
    if (!runtime || !rail.current) return;
    disposed.current = false;
    noteOwner.current = undefined;
    noteDirty.current = false;
    noteComposing.current = false;
    notePendingBlur.current = false;
    commentsVisible.current = false;
    setCommentsOpen(false);
    setMobileOpen(false);
    setTableRequest(null);
    setChartRequest(null);
    const viewport = () => {
      const size = runtime.editor.session.getStyles().presentation.metadata.presentation.size;
      const width = narrow.matches ? 68 : wide.matches ? 140 : 102;
      return { width, pitch: Math.max(narrow.matches ? 80 : 100, Math.round(width * size.height / size.width) + 18) };
    };
    const r = runtime,
      document = rail.current.ownerDocument,
      narrow = document.defaultView!.matchMedia("(max-width: 1100px)"),
      wide = document.defaultView!.matchMedia("(min-width: 1440px)"),
      strip = new PresentationThumbnailStrip(rail.current, r.editor.session, {
        ...viewport(),
        maxEntries: 64,
        maxBytes: 24000000,
        onSelect: (id) => {
          void r
            .run(async () => {
              await flushNotes();
              await r.editor.showSlide(id);
            }, false)
            .catch(r.report);
        },
        imageSource: (sha) =>
          Array.from(
            r.editor.stage.slide?.querySelectorAll<HTMLImageElement>("img[data-asset-sha256]") ?? [],
          ).find((image) => image.dataset.assetSha256 === sha && image.complete && image.naturalWidth > 0),
        onError: r.report,
      });
    let previousIndex = -1;
    let dragged: string | undefined;
    let marker: HTMLButtonElement | undefined;
    const clearDrop = (): void => {
      if (marker) marker.style.removeProperty("box-shadow");
      marker = undefined;
    };
    const dragEnd = (): void => { dragged = undefined; clearDrop(); };
    const atSlide = (e: DragEvent) =>
      (e.target as Element).closest<HTMLButtonElement>("button[data-slide-chunk-id]");
    const dragStart = (e: DragEvent): void => {
      const id = atSlide(e)?.dataset.slideChunkId;
      if (!id || r.state?.mode !== "edit" || r.unavailable() || !e.dataTransfer) {
        e.preventDefault();
        return;
      }
      dragged = id;
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("application/x-doffi-slide", id);
    };
    const after = (e: DragEvent, item: HTMLButtonElement): boolean => {
      const rect = item.getBoundingClientRect();
      return e.clientY >= rect.top + rect.height / 2;
    };
    const dragOver = (e: DragEvent): void => {
      const item = atSlide(e);
      clearDrop();
      if (!dragged || !item || r.state?.mode !== "edit") return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = "move";
      marker = item;
      item.style.boxShadow = "0 " + (after(e, item) ? 4 : -4) + "px 0 -1px #c43e1c";
    };
    const drop = (e: DragEvent): void => {
      const item = atSlide(e), source = dragged;
      dragEnd();
      if (!source || !item || source === item.dataset.slideChunkId || r.state?.mode !== "edit") return;
      e.preventDefault();
      const slides = r.editor.session.getSlides(), at = slides.findIndex(s => s.chunkId === item.dataset.slideChunkId);
      const from = slides.findIndex(s => s.chunkId === source);
      if (from < 0 || at < 0) return;
      const position = at + (after(e, item) ? 1 : 0);
      if (position === from || position === from + 1) return;
      const before = slides[position]?.chunkId;
      void r.run(async () => {
        await flushNotes();
        await r.editor.finishTextEdit();
        await r.editor.session.reorderSlide(source, before);
        await r.editor.showSlide(source);
      }).catch(r.report);
    };
    strip.element.addEventListener("dragstart", dragStart);
    strip.element.addEventListener("dragover", dragOver);
    strip.element.addEventListener("dragleave", clearDrop);
    strip.element.addEventListener("drop", drop);
    strip.element.addEventListener("dragend", dragEnd);
    const decorate = (): void => {
      const state = r.state,
        active = state?.slides[state.activeSlideIndex]?.chunkId;
      if (active) strip.setActive(active);
      const first = r.editor.session.getStyles().presentation.metadata.presentation.firstSlideNumber ?? 1;
      if (state && active && state.activeSlideIndex !== previousIndex && strip.element.clientHeight) {
        previousIndex = state.activeSlideIndex;
        const { pitch } = viewport();
        const top = pitch * previousIndex;
        const { scrollTop, clientHeight } = strip.element;
        if (top < scrollTop) strip.element.scrollTop = top;
        else if (top + pitch > scrollTop + clientHeight) strip.element.scrollTop = top + pitch - clientHeight;
      }
      const positions = new Map(state?.slides.map((slide, index) => [slide.chunkId, { slide, index }]));
      const catalog = new Map(r.editor.session.getSlides().map((slide) => [slide.chunkId, slide.slide]));
      for (const item of strip.element.querySelectorAll<HTMLButtonElement>("[data-slide-chunk-id]")) {
        const entry = positions.get(item.dataset.slideChunkId!);
        if (!entry) continue;
        item.draggable = state?.mode === "edit" && !state.presenting;
        const { slide, index } = entry;
        const caption = item.lastElementChild,
          title =
            String(first + index) +
            ". " +
            (() => {
              const source = catalog.get(slide.chunkId);
              return source
                ? (source.name ?? slide.title) + (source.hidden ? "（隐藏）" : "")
                : slide.title || "幻灯片";
            })();
        if (caption && caption.textContent !== title) caption.textContent = title;
        item.dataset.slideNumber = String(first + index);
        item.title = slide.title + (slide.commentCount ? ` · ${slide.commentCount} 条批注` : "");
        if (slide.commentCount) item.dataset.commentCount = String(slide.commentCount);
        else delete item.dataset.commentCount;
      }
    };
    const resizeStrip = (): void => {
      const { width, pitch } = viewport();
      previousIndex = -1;
      void strip
        .setViewport(width, pitch)
        .then(decorate)
        .catch(r.report);
    };
    narrow.addEventListener("change", resizeStrip);
    wide.addEventListener("change", resizeStrip);
    const observer = new document.defaultView!.MutationObserver(decorate);
    observer.observe(strip.element, { childList: true, subtree: true });
    // Stage images decode asynchronously. Reuse them after the first paint
    // without fetching other slides' images or retaining the decoded files.
    const stage = r.editor.stage, win = document.defaultView!;
    let imageFrame = 0;
    const imageLoaded = (event: Event): void => {
      if (imageFrame || !(event.target instanceof win.HTMLImageElement) || !event.target.dataset.assetSha256) return;
      const slide = stage.activeChunkId;
      imageFrame = win.requestAnimationFrame(() => {
        imageFrame = 0;
        if (slide && stage.activeChunkId === slide) strip.invalidate(slide);
      });
    };
    stage.root.addEventListener("load", imageLoaded, true);
    const off = r.editor.subscribe(decorate);
    let released = false;
    const dispose = (): void => {
      if (released) return;
      released = true;
      disposed.current = true;
      off();
      stage.root.removeEventListener("load", imageLoaded, true);
      win.cancelAnimationFrame(imageFrame);
      observer.disconnect();
      narrow.removeEventListener("change", resizeStrip);
      wide.removeEventListener("change", resizeStrip);
      dragEnd();
      strip.element.removeEventListener("dragstart", dragStart);
      strip.element.removeEventListener("dragover", dragOver);
      strip.element.removeEventListener("dragleave", clearDrop);
      strip.element.removeEventListener("drop", drop);
      strip.element.removeEventListener("dragend", dragEnd);
      strip.dispose();
      noteComposing.current = false;
    };
    const handle: PresentationPanelHandle = {
      ready: strip.ready.then(decorate),
      openSettings(page) {
        const chunkId = r.editor.stage.activeChunkId;
        if (chunkId) setSettings({ page, chunkId });
      },
      get commentsVisible() {
        return commentsVisible.current;
      },
      get notesVisible() {
        return notesVisible.current;
      },
      toggleNotes(): void {
        notesVisible.current = !notesVisible.current;
        setNotesOpen(notesVisible.current);
        r.refresh();
      },
      flushNotes,
      toggleComments(force): void {
        commentsVisible.current = force ?? !commentsVisible.current;
        setCommentsOpen(commentsVisible.current);
        if (commentsVisible.current) setMobileOpen(true);
        r.refresh();
      },
      focusInspector(): void {
        setMobileOpen(true);
        inspector.current?.focus({ preventScroll: true });
      },
      focusChartData(): void {
        setMobileOpen(true);
        chartHost.current?.scrollIntoView({ block: "nearest" });
        chartHost.current?.querySelector<HTMLInputElement>("input")?.focus();
      },
      openTableDialog(): void {
        setTableRequest({
          selection: r.state?.selectedObjects.map((object) => object.nodeId).join("\u0000") ?? "",
          chunkId: r.editor.stage.activeChunkId,
          id: ++nextDialog,
        });
      },
      openChartDialog(): void {
        const current = source(r.editor);
        if (!current) throw new DocumentError("InvalidOperation", "请选择一个图表。");
        setChartRequest(current);
      },
      dispose,
    };
    r.setPanel(handle);
    return dispose;
  }, [runtime]);
  useSafeLayoutEffect(() => {
    if (!state || !notes.current) return;
    if (noteOwner.current !== chunkId) {
      noteOwner.current = chunkId;
      notes.current.value = state.notes;
      noteDirty.current = false;
    } else if (
      !noteDirty.current &&
      !noteComposing.current &&
      notes.current !== (notes.current.getRootNode() as Document | ShadowRoot).activeElement
    )
      notes.current.value = state.notes;
  }, [state, chunkId]);
  const run = (work: () => void | Promise<unknown>, editing = true): void => {
    if (runtime) void runtime.run(work, editing).catch(runtime.report);
  };
  const chart = runtime && state ? source(runtime.editor, state) : undefined;
  return (
    <>
      <aside className="wb-ppt-rail" aria-label="幻灯片导航" hidden={state?.presenting}>
        <div className="wb-ppt-rail-actions">
          {runtime &&
            ["add-slide", "duplicate-slide", "delete-slide", "slide-up", "slide-down"].map((id) => (
              <RibbonTool key={id} commandId={id} target={runtime.registry} onError={runtime.report} />
            ))}
        </div>
        <div ref={rail} className="wb-ppt-thumbnails" />
      </aside>
      <div className="wb-ppt-center">
        {children}
        {!notesOpen && !state?.presenting && (
          <button type="button" className="wb-ppt-notes-prompt" disabled={unavailable}
            onClick={() => {
              notesVisible.current = true;
              setNotesOpen(true);
              runtime?.refresh();
              notes.current?.ownerDocument.defaultView?.requestAnimationFrame(() => notes.current?.focus());
            }}>
            {state?.notes.trim() || "单击此处添加备注"}
          </button>
        )}
        <section className="wb-ppt-notes" hidden={state?.presenting || !notesOpen}>
          <div className="wb-ppt-notes-header">
            演讲者备注<span>离开输入框后保存到当前页</span>
          </div>
          <textarea
            ref={notes}
            aria-label="演讲者备注"
            placeholder="单击此处添加备注"
            readOnly={state?.mode !== "edit" || state?.presenting}
            disabled={
              (!!runtime?.unavailable() && !noteComposing.current) || !!state?.textEditing?.composing || !chunkId
            }
            onInput={() => {
              noteDirty.current = true;
            }}
            onBlur={() => {
              if (noteComposing.current) {
                notePendingBlur.current = true;
                return;
              }
              if (noteDirty.current) run(flushNotes, false);
            }}
            onCompositionStart={() => {
              noteComposing.current = true;
              runtime?.editor.setExternalNotesComposing(true);
            }}
            onCompositionEnd={() => {
              noteComposing.current = false;
              runtime?.editor.setExternalNotesComposing(false);
              if (notePendingBlur.current) {
                notePendingBlur.current = false;
                if (noteDirty.current) run(flushNotes, false);
              }
            }}
          />
        </section>
      </div>
      <aside
        ref={inspector}
        className="wb-ppt-inspector"
        aria-label="对象属性检查器"
        tabIndex={-1}
        data-mobile-open={String(mobileOpen)}
        hidden={state?.presenting || !mobileOpen}
      >
        <h2>属性检查器</h2>
        <button
          type="button"
          aria-label="收起属性检查器"
          onClick={() => {
            setMobileOpen(false);
            runtime?.editor.element.focus();
          }}
        >
          收起属性检查器
        </button>
        <PresentationInspector runtime={runtime} unavailable={unavailable} />
        <div ref={chartHost}>
          {chart && runtime && (
            <ChartForm
              key={chart.chunkId + chart.chart.chartId}
              current={chart}
              runtime={runtime}
              disabled={unavailable}
              includeApply
            />
          )}
        </div>
        <PresentationComments
          key={chunkId}
          runtime={runtime}
          unavailable={unavailable}
          commentsOpen={commentsOpen}
        />
      </aside>
      {runtime && settings && (
        <PresentationDefinitionEditor
          initial={settings.page}
          runtime={runtime}
          chunkId={settings.chunkId}
          close={() => setSettings(null)}
        />
      )}
      {runtime && tableRequest && (
        <TableDialog
          key={tableRequest.id}
          runtime={runtime}
          request={tableRequest}
          onClose={() => setTableRequest(null)}
        />
      )}
      {runtime && chartRequest && (
        <OfficeDialog
          open
          title="编辑图表数据"
          onClose={() => setChartRequest(null)}
          selectionKey={() => runtime.key()}
          restoreFocus={(_submitted, changed) => {
            if (!changed && !runtime.disposed) runtime.editor.element.focus({ preventScroll: true });
          }}
          onSubmit={() => chartSubmit.current?.() ?? Promise.resolve()}
        >
          <ChartForm
            current={chart?.chunkId === chartRequest.chunkId && chart.chart.chartId === chartRequest.chart.chartId ? chart : chartRequest}
            runtime={runtime}
            disabled={false}
            includeApply={false}
            submitRef={chartSubmit}
          />
        </OfficeDialog>
      )}
    </>
  );
}
interface TableDialogProps {
  readonly runtime: PresentationRuntime;
  readonly request: TableRequest;
  readonly onClose: () => void;
}
function TableDialog({ runtime, request, onClose }: TableDialogProps): ReactElement {
  const rows = useRef<HTMLInputElement | null>(null),
    columns = useRef<HTMLInputElement | null>(null),
    inserted = useRef<string | undefined>(undefined);
  return (
    <OfficeDialog
      open
      title="插入表格"
      onClose={onClose}
      selectionKey={() => runtime.state?.selectedObjects.map((object) => object.nodeId).join("\u0000")}
      restoreFocus={(submitted, changed) => {
        const selection = runtime.state?.selectedObjects.map((object) => object.nodeId).join("\u0000");
        if ((!changed || (submitted && selection === inserted.current)) && !runtime.disposed)
          runtime.editor.element.focus({ preventScroll: true });
      }}
      onSubmit={async () => {
        const row = Number(rows.current!.value),
          column = Number(columns.current!.value);
        if (
          !Number.isInteger(row) ||
          row < 1 ||
          row > 100 ||
          !Number.isInteger(column) ||
          column < 1 ||
          column > 100
        )
          throw new DocumentError("InvalidOperation", "行列数须为 1～100 的整数。");
        await runtime.run(async () => {
          if (
            request.selection !== runtime.state?.selectedObjects.map((object) => object.nodeId).join("\u0000") ||
            request.chunkId !== runtime.editor.stage.activeChunkId
          )
            throw new DocumentError("RevisionConflict", "插入表格期间选区已改变。");
          inserted.current = await runtime.editor.insertTable(row, column);
        });
      }}
    >
      <label>
        表格行数
        <input ref={rows} type="number" aria-label="表格行数" min={1} max={100} required defaultValue="2" />
      </label>
      <label>
        表格列数
        <input ref={columns} type="number" aria-label="表格列数" min={1} max={100} required defaultValue="2" />
      </label>
    </OfficeDialog>
  );
}
