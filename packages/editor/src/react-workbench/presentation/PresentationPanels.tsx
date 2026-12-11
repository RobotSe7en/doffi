import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode } from "react";
import {
  createOpaqueId,
  DocumentError,
  PresentationDataSetSchema,
} from "@doffi/core";
import type {
  PresentationMetadata,
  SlideNodeView,
  SuggestionHunk,
} from "@doffi/core";
import { PresentationThumbnailStrip } from "@doffi/render";
import type {
  PresentationV3Editor,
  PresentationV3EditorState,
  PresentationV3ObjectSummary,
} from "../../presentation-v3/index.js";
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
  openTableDialog(): void;
  openChartDialog(): void;
  dispose(): void;
}
export interface PresentationPanelsProps {
  readonly runtime: PresentationRuntime | null;
  readonly children?: ReactNode;
}
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
type ChartData = Omit<PresentationMetadata["dataSets"][number], "dataSetId">;
interface ChartSource {
  readonly chunkId: string;
  readonly chart: PresentationMetadata["charts"][number];
  readonly data: PresentationMetadata["dataSets"][number];
}
function source(
  editor: PresentationV3Editor,
  state = editor.getState(),
): ChartSource | undefined {
  const chunkId = state.slides[state.activeSlideIndex]?.chunkId,
    view = chunkId ? editor.session.getSlide(chunkId) : undefined;
  if (!chunkId || !view || state.selectedObjects.length !== 1) return;
  const chart = (
      view.records.charts as unknown as
        | PresentationMetadata["charts"]
        | undefined
    )?.find((item) => item.nodeId === state.selectedObjects[0]?.nodeId),
    data = (
      view.records.dataSets as unknown as
        | PresentationMetadata["dataSets"]
        | undefined
    )?.find((item) => item.dataSetId === chart?.dataSetId);
  return chart && data ? { chunkId, chart, data } : undefined;
}
function validateChart(raw: unknown, current: ChartSource): ChartData {
  if (!raw || typeof raw !== "object" || Array.isArray(raw))
    throw new DocumentError(
      "InvalidOperation",
      "图表数据应为 categories 与 series 对象。",
    );
  const parsed = PresentationDataSetSchema.parse({
    ...raw,
    dataSetId: current.data.dataSetId,
  });
  if (
    !parsed.categories.length ||
    !parsed.series.length ||
    parsed.categories.length * parsed.series.length > 10000
  )
    throw new DocumentError(
      "ResourceLimitExceeded",
      "图表数据需包含分类和系列，且不超过 10000 个数值。",
    );
  if (
    parsed.series.some(
      (series) => series.values.length !== parsed.categories.length,
    )
  )
    throw new DocumentError(
      "InvalidOperation",
      "每个系列的数值个数必须与分类一致。",
    );
  if (
    current.chart.kind === "pie" &&
    (parsed.series.length !== 1 ||
      parsed.series[0]!.values.some((value) => value !== null && value < 0))
  )
    throw new DocumentError("InvalidOperation", "饼图须为单系列非负数值。");
  return { categories: parsed.categories, series: parsed.series };
}
function cloneData(data: ChartData): ChartData {
  return {
    categories: [...data.categories],
    series: data.series.map((series) => ({
      ...series,
      values: [...series.values],
    })),
  };
}
interface ChartFormProps {
  readonly current: ChartSource;
  readonly runtime: PresentationRuntime;
  readonly disabled: boolean;
  readonly includeApply: boolean;
  readonly submitRef?: { current: (() => Promise<void>) | null };
}
function ChartForm(props: ChartFormProps): ReactElement {
  const draft = useRef(cloneData(props.current.data)),
    dirty = useRef(false),
    signature = useRef(JSON.stringify(props.current.data)),
    json = useRef<HTMLTextAreaElement | null>(null),
    [, redraw] = useState(0),
    [gridVersion, setGridVersion] = useState(0),
    latest = useRef(props);
  latest.current = props;
  const syncJSON = (): void => {
    if (json.current)
      json.current.value = JSON.stringify(
        { categories: draft.current.categories, series: draft.current.series },
        null,
        2,
      );
  };
  useEffect(() => {
    const next = JSON.stringify(props.current.data);
    if (!dirty.current && signature.current !== next) {
      signature.current = next;
      draft.current = cloneData(props.current.data);
      syncJSON();
      setGridVersion((value) => value + 1);
    }
  }, [props.current.data]);
  const submit = async (): Promise<void> => {
    const config = latest.current;
    if (config.disabled)
      throw new DocumentError("InvalidOperation", "当前不能修改图表数据。");
    const data = validateChart(JSON.parse(json.current!.value), config.current);
    await config.runtime.run(async () => {
      const current = source(config.runtime.editor);
      if (
        !current ||
        current.chunkId !== config.current.chunkId ||
        current.chart.chartId !== config.current.chart.chartId
      )
        throw new DocumentError(
          "RevisionConflict",
          "图表数据编辑期间选区已改变。",
        );
      await config.runtime.editor.session.setChartData(
        config.current.chunkId,
        config.current.chart.chartId,
        data,
      );
    });
    dirty.current = false;
    signature.current = JSON.stringify({
      ...data,
      dataSetId: config.current.data.dataSetId,
    });
  };
  if (props.submitRef) props.submitRef.current = submit;
  const edit = (change: (next: ChartData) => void): void => {
    if (props.disabled) return;
    const next = cloneData(draft.current);
    change(next);
    draft.current = next;
    dirty.current = true;
    syncJSON();
    redraw((value) => value + 1);
  };
  const field = (
    label: string,
    value: string,
    change: (value: string) => void,
    type = "text",
  ): ReactElement => (
    <input
      aria-label={label}
      type={type}
      defaultValue={value}
      disabled={props.disabled}
      onInput={(event) => {
        change(event.currentTarget.value);
        dirty.current = true;
        syncJSON();
      }}
    />
  );
  return (
    <section data-doffi-chart-data="">
      <h2>图表数据</h2>
      <div className="wb-ppt-chart-grid">
        <table key={gridVersion}>
          <thead>
            <tr>
              <th>分类</th>
              {draft.current.series.slice(0, 8).map((series, i) => (
                <th key={series.seriesId}>
                  {field(`图表系列 ${i + 1} 名称`, series.name, (value) => {
                    draft.current.series[i]!.name = value;
                  })}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {draft.current.categories.slice(0, 80).map((value, row) => (
              <tr key={row}>
                <td>
                  {field(`图表分类 ${row + 1}`, value, (next) => {
                    draft.current.categories[row] = next;
                  })}
                </td>
                {draft.current.series.slice(0, 8).map((series, column) => (
                  <td key={series.seriesId}>
                    {field(
                      `图表系列 ${column + 1} 数值 ${row + 1}`,
                      series.values[row] === null ||
                        series.values[row] === undefined
                        ? ""
                        : String(series.values[row]),
                      (next) => {
                        draft.current.series[column]!.values[row] =
                          next === "" ? null : Number(next);
                      },
                      "number",
                    )}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
        {(draft.current.categories.length > 80 ||
          draft.current.series.length > 8) && (
          <p className="wb-ppt-muted">
            表格显示前 80 项分类与 8 个系列；完整数据可在高级编辑中修改。
          </p>
        )}
      </div>
      <div className="wb-ppt-chart-tools">
        <button
          type="button"
          disabled={props.disabled}
          onClick={() =>
            edit((next) => {
              if ((next.categories.length + 1) * next.series.length > 10000)
                return;
              next.categories.push("分类 " + (next.categories.length + 1));
              next.series.forEach((series) => series.values.push(null));
            })
          }
        >
          添加分类
        </button>
        <button
          type="button"
          disabled={props.disabled || draft.current.categories.length <= 1}
          onClick={() =>
            edit((next) => {
              next.categories.pop();
              next.series.forEach((series) => series.values.pop());
            })
          }
        >
          删除最后分类
        </button>
        <button
          type="button"
          disabled={
            props.disabled ||
            props.current.chart.kind === "pie" ||
            draft.current.categories.length *
              (draft.current.series.length + 1) >
              10000
          }
          onClick={() =>
            edit((next) => {
              next.series.push({
                seriesId: "series-" + createOpaqueId(),
                name: "系列 " + (next.series.length + 1),
                values: next.categories.map(() => null),
              });
            })
          }
        >
          添加系列
        </button>
        <button
          type="button"
          disabled={props.disabled || draft.current.series.length <= 1}
          onClick={() =>
            edit((next) => {
              next.series.pop();
            })
          }
        >
          删除最后系列
        </button>
      </div>
      {props.includeApply && (
        <button
          type="button"
          disabled={props.disabled}
          onClick={() => {
            void submit().catch(props.runtime.report);
          }}
        >
          应用图表数据
        </button>
      )}
      <details>
        <summary>高级数据 JSON</summary>
        <textarea
          ref={json}
          className="wb-ppt-chart-json"
          aria-label="图表数据 JSON"
          maxLength={100000}
          defaultValue={JSON.stringify(
            {
              categories: draft.current.categories,
              series: draft.current.series,
            },
            null,
            2,
          )}
          disabled={props.disabled}
          onInput={(event) => {
            dirty.current = true;
            try {
              draft.current = cloneData(
                validateChart(
                  JSON.parse(event.currentTarget.value),
                  props.current,
                ),
              );
              setGridVersion((value) => value + 1);
            } catch {
              /*Keep incomplete JSON editable until submit.*/
            }
          }}
        />
      </details>
    </section>
  );
}
interface PropertyFieldProps {
  readonly runtime: PresentationRuntime;
  readonly state: PresentationV3EditorState;
  readonly label: string;
  readonly read: (
    object: PresentationV3ObjectSummary,
  ) => string | number | boolean | null;
  readonly apply: (value: any) => Promise<void>;
  readonly type: "number" | "text" | "checkbox";
  readonly min?: number;
  readonly max?: number;
  readonly disabled: boolean;
}
function PropertyField(props: PropertyFieldProps): ReactElement {
  const ref = useRef<HTMLInputElement | null>(null),
    dirty = useRef(false),
    key = useRef(""),
    original = useRef<string | number | boolean | null | undefined>(undefined),
    latest = useRef(props);
  latest.current = props;
  const values = props.state.selectedObjects.map(props.read),
    mixed = values.some((value) => value !== values[0]),
    selection = props.state.selectedObjects
      .map((object) => object.nodeId)
      .join("\u0000");
  useSafeLayoutEffect(() => {
    const field = ref.current!;
    if (key.current !== selection) {
      key.current = selection;
      dirty.current = false;
    }
    if (
      dirty.current &&
      field === (field.getRootNode() as Document | ShadowRoot).activeElement
    )
      return;
    original.current = mixed ? undefined : values[0];
    if (props.type === "checkbox") {
      field.indeterminate = mixed;
      field.checked = !mixed && original.current === true;
    } else
      field.value =
        mixed || original.current === null || original.current === undefined
          ? ""
          : String(original.current);
  }, [props.state, mixed, selection]);
  const commit = (): void => {
    const field = ref.current!,
      config = latest.current;
    if (!dirty.current || field.disabled || config.runtime.disposed) return;
    dirty.current = false;
    const selected = config.runtime.state?.selectedObjects
      .map((object) => object.nodeId)
      .join("\u0000");
    if (selected !== key.current || !field.reportValidity()) return;
    const raw = field.value,
      value =
        config.type === "checkbox"
          ? field.checked
          : config.type === "number"
            ? Number(raw)
            : raw.trim() || null;
    if (config.type === "number" && (!raw || !Number.isFinite(value))) return;
    if (value === original.current) return;
    void config.runtime
      .run(async () => {
        if (
          selected !==
          config.runtime.state?.selectedObjects
            .map((object) => object.nodeId)
            .join("\u0000")
        )
          throw new DocumentError(
            "RevisionConflict",
            "属性编辑期间选区已改变。",
          );
        await config.apply(value);
      })
      .catch(config.runtime.report);
  };
  return (
    <label>
      {props.label}
      <input
        ref={ref}
        type={props.type}
        aria-label={props.label}
        min={props.min}
        max={props.max}
        step={props.type === "number" ? "any" : undefined}
        disabled={props.disabled || !values.length}
        data-mixed={String(mixed)}
        placeholder={mixed ? "混合" : props.type === "text" ? "无" : ""}
        onInput={() => {
          dirty.current = true;
        }}
        onChange={
          props.type === "checkbox"
            ? () => {
                dirty.current = true;
                commit();
              }
            : undefined
        }
        onBlur={commit}
        onKeyDown={(event) => {
          if (event.key === "Enter" && !event.nativeEvent.isComposing) {
            event.preventDefault();
            commit();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            dirty.current = false;
            event.currentTarget.blur();
            props.runtime.refresh();
          }
        }}
      />
    </label>
  );
}
interface TableRequest {
  readonly selection: string;
  readonly chunkId: string | undefined;
  readonly id: number;
}
let nextDialog = 0;
export function PresentationPanels({
  runtime,
  children,
}: PresentationPanelsProps): ReactElement {
  const rail = useRef<HTMLDivElement | null>(null),
    notes = useRef<HTMLTextAreaElement | null>(null),
    inspector = useRef<HTMLElement | null>(null),
    chartHost = useRef<HTMLDivElement | null>(null),
    commentDraft = useRef<HTMLTextAreaElement | null>(null),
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
    [draftText, setDraftText] = useState(""),
    [tableRequest, setTableRequest] = useState<TableRequest | null>(null),
    [chartRequest, setChartRequest] = useState<ChartSource | null>(null),
    chartSubmit = useRef<(() => Promise<void>) | null>(null);
  latest.current = runtime;
  const state = runtime?.state,
    chunkId = state?.slides[state.activeSlideIndex]?.chunkId,
    view =
      runtime && chunkId ? runtime.editor.session.getSlide(chunkId) : undefined,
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
      if (noteOwner.current === owner && notes.current?.value === text)
        noteDirty.current = true;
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
    const r = runtime,
      document = rail.current.ownerDocument,
      narrow = document.defaultView!.matchMedia("(max-width: 1100px)"),
      strip = new PresentationThumbnailStrip(rail.current, r.editor.session, {
        width: narrow.matches ? 68 : 102,
        pitch: narrow.matches ? 80 : 100,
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
            r.editor.stage.slide?.querySelectorAll<HTMLImageElement>(
              "img[data-asset-sha256]",
            ) ?? [],
          ).find(
            (image) =>
              image.dataset.assetSha256 === sha &&
              image.complete &&
              image.naturalWidth > 0,
          ),
        onError: r.report,
      });
    const decorate = (): void => {
      const state = r.state,
        active = state?.slides[state.activeSlideIndex]?.chunkId;
      if (active) strip.setActive(active);
      const positions = new Map(state?.slides.map((slide,index)=>[slide.chunkId,{slide,index}]));
      const catalog = new Map(r.editor.session.getSlides().map(slide=>[slide.chunkId,slide.slide]));
      for (const item of strip.element.querySelectorAll<HTMLButtonElement>(
        "[data-slide-chunk-id]",
      )) {
        const entry = positions.get(item.dataset.slideChunkId!);
        if (!entry) continue;
        const {slide,index} = entry;
        const caption = item.lastElementChild,
          title =
            String(index + 1) +
            ". " +
            (() => {
              const source = catalog.get(slide.chunkId);
              return source
                ? source.name + (source.hidden ? "（隐藏）" : "")
                : slide.title || "幻灯片";
            })();
        if (caption && caption.textContent !== title)
          caption.textContent = title;
        item.title =
          slide.title +
          (slide.commentCount ? ` · ${slide.commentCount} 条批注` : "");
        if (slide.commentCount)
          item.dataset.commentCount = String(slide.commentCount);
        else delete item.dataset.commentCount;
      }
    };
    const resizeStrip = (): void => { void strip.setViewport(narrow.matches ? 68 : 102,narrow.matches ? 80 : 100).then(decorate).catch(r.report); };
    narrow.addEventListener("change",resizeStrip);
    const observer = new document.defaultView!.MutationObserver(decorate);
    observer.observe(strip.element, { childList: true, subtree: true });
    const off = r.editor.subscribe(decorate);
    let released = false;
    const dispose = (): void => {
      if (released) return;
      released = true;
      disposed.current = true;
      off();
      observer.disconnect();
      narrow.removeEventListener("change",resizeStrip);
      strip.dispose();
      noteComposing.current = false;
    };
    const handle: PresentationPanelHandle = {
      ready: strip.ready.then(decorate),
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
          selection:
            r.state?.selectedObjects
              .map((object) => object.nodeId)
              .join("\u0000") ?? "",
          chunkId: r.editor.stage.activeChunkId,
          id: ++nextDialog,
        });
      },
      openChartDialog(): void {
        const current = source(r.editor);
        if (!current)
          throw new DocumentError("InvalidOperation", "请选择一个图表。");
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
      if (commentDraft.current) commentDraft.current.value = "";
      setDraftText("");
    } else if (
      !noteDirty.current &&
      !noteComposing.current &&
      notes.current !==
        (notes.current.getRootNode() as Document | ShadowRoot).activeElement
    )
      notes.current.value = state.notes;
  }, [state, chunkId]);
  const run = (work: () => void | Promise<unknown>, editing = true): void => {
    if (runtime) void runtime.run(work, editing).catch(runtime.report);
  };
  const objects =
      view?.objects.filter(
        (object) =>
          view.nodes.get(object.nodeId)?.parentId ===
          view.descriptor.rootNodeId,
      ) ?? [],
    text = (node: SlideNodeView | undefined): string =>
      node?.text ?? node?.children.map((child) => text(child)).join("") ?? "",
    chart = runtime && state ? source(runtime.editor, state) : undefined;
  const suggestions =
      view?.suggestions.filter((hunk) => hunk.status === "pending") ?? [],
    branches = new Map<string, SuggestionHunk[]>();
  for (const hunk of suggestions) {
    const values = branches.get(hunk.branchId) ?? [];
    values.push(hunk);
    branches.set(hunk.branchId, values);
  }
  const runs = runtime
    ? Object.entries(
        runtime.editor.session.getStyles().presentation.collaboration
          ?.agentRunChunks ?? {},
      ).filter(([, ids]) => !!view && ids.includes(view.chunkId))
    : [];
  return (
    <>
      <aside
        className="wb-ppt-rail"
        aria-label="幻灯片导航"
        hidden={state?.presenting}
      >
        <div className="wb-ppt-rail-heading">
          幻灯片<span>{state?.slideCount ?? 0}</span>
        </div>
        <div className="wb-ppt-rail-actions">
          {runtime &&
            [
              "add-slide",
              "duplicate-slide",
              "delete-slide",
              "slide-up",
              "slide-down",
            ].map((id) => (
              <RibbonTool
                key={id}
                commandId={id}
                target={runtime.registry}
                onError={runtime.report}
              />
            ))}
        </div>
        <div ref={rail} className="wb-ppt-thumbnails" />
      </aside>
      <div className="wb-ppt-center">
        {children}
        <section
          className="wb-ppt-notes"
          hidden={state?.presenting || !notesOpen}
        >
          <div className="wb-ppt-notes-header">
            演讲者备注<span>离开输入框后保存到当前页</span>
          </div>
          <textarea
            ref={notes}
            aria-label="演讲者备注"
            placeholder="添加演讲者备注…"
            readOnly={state?.mode !== "edit" || state?.presenting}
            disabled={
              (!!runtime?.unavailable() && !noteComposing.current) ||
              !!state?.textEditing?.composing ||
              !chunkId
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
        <label>
          当前页对象
          <select
            multiple
            size={4}
            aria-label="选择对象"
            value={state?.selectedObjects.map((object) => object.nodeId) ?? []}
            disabled={
              !!runtime?.unavailable() ||
              state?.presenting ||
              state?.notesComposing ||
              !!state?.textEditing?.composing
            }
            onChange={(event) => {
              const ids = Array.from(event.currentTarget.selectedOptions).map(
                (option) => option.value,
              );
              run(async () => {
                await runtime?.editor.finishTextEdit();
                runtime?.editor.select(ids);
              }, false);
            }}
          >
            {objects.map((object, index) => {
              const kind = {
                  text: "文本框",
                  geometry: "形状",
                  image: "图片",
                  connector: "连接线",
                  table: "表格",
                  chart: "图表",
                  group: "组合",
                }[object.kind],
                summary =
                  object.name || text(view?.nodes.get(object.nodeId)).trim();
              return (
                <option key={object.nodeId} value={object.nodeId}>
                  {index + 1}. {kind}
                  {summary ? " · " + summary.slice(0, 48) : ""}
                </option>
              );
            })}
          </select>
        </label>
        {runtime && state && (
          <section hidden={!state.selectedObjects.length}>
            <h2>位置与尺寸</h2>
            <div className="wb-ppt-fields">
              {(
                [
                  ["x", "对象 X"],
                  ["y", "对象 Y"],
                  ["width", "对象宽度"],
                  ["height", "对象高度"],
                  ["rotation", "对象旋转"],
                ] as const
              ).map(([key, label]) => (
                <PropertyField
                  key={key}
                  runtime={runtime}
                  state={state}
                  label={label}
                  read={(object) => object[key]}
                  apply={(value) =>
                    runtime.editor.setSelectionGeometry({ [key]: value })
                  }
                  type="number"
                  {...(key === "width" || key === "height"
                    ? { min: 0.01 }
                    : {})}
                  disabled={unavailable}
                />
              ))}
            </div>
            <div className="wb-ppt-flips">
              {(
                [
                  ["flipH", "水平翻转"],
                  ["flipV", "垂直翻转"],
                ] as const
              ).map(([key, label]) => (
                <PropertyField
                  key={key}
                  runtime={runtime}
                  state={state}
                  label={label}
                  read={(object) => object[key]}
                  apply={(value) =>
                    runtime.editor.setSelectionGeometry({ [key]: value })
                  }
                  type="checkbox"
                  disabled={unavailable}
                />
              ))}
            </div>
            <h3>填充与描边</h3>
            <PropertyField
              runtime={runtime}
              state={state}
              label="填充色"
              read={(object) => object.fillColor}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ fillColor: value })
              }
              type="text"
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="填充不透明度"
              read={(object) => object.fillOpacity}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ fillOpacity: value })
              }
              type="number"
              min={0}
              max={1}
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="描边色"
              read={(object) => object.strokeColor}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ strokeColor: value })
              }
              type="text"
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="描边线宽"
              read={(object) => object.strokeWidth}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ strokeWidth: value })
              }
              type="number"
              min={0}
              disabled={unavailable}
            />
            <button
              type="button"
              data-ppt-edit-control=""
              disabled={unavailable}
              onClick={() =>
                run(() => runtime.editor.setSelectionStyle({ fillColor: null }))
              }
            >
              清除填充
            </button>
            <button
              type="button"
              data-ppt-edit-control=""
              disabled={unavailable}
              onClick={() =>
                run(() =>
                  runtime.editor.setSelectionStyle({ strokeColor: null }),
                )
              }
            >
              清除描边
            </button>
            <p className="wb-ppt-muted">
              位置与尺寸单位 pt；旋转单位 °；描边宽度单位 px。
            </p>
          </section>
        )}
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
        <section
          className="wb-ppt-comments"
          aria-label="批注抽屉"
          hidden={!commentsOpen}
        >
          <h2>本页批注</h2>
          {state?.comments.map((annotation) => (
            <article
              key={annotation.annotationId}
              className="wb-ppt-comment"
              data-annotation-id={annotation.annotationId}
            >
              <p>{annotation.body}</p>
              <small>
                {
                  {
                    open: "待处理",
                    resolved: "已解决",
                    closed: "已关闭",
                    needs_reanchor: "待重新定位",
                  }[annotation.status]
                }
              </small>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() => {
                  if (runtime && view)
                    run(() =>
                      runtime.editor.session.updateAnnotation(
                        view.chunkId,
                        annotation.annotationId,
                        {
                          status:
                            annotation.status === "resolved"
                              ? "open"
                              : "resolved",
                        },
                      ),
                    );
                }}
              >
                {annotation.status === "resolved" ? "重新打开批注" : "解决批注"}
              </button>
            </article>
          ))}
          {!state?.comments.length && <p>当前页没有批注。</p>}
          <textarea
            ref={commentDraft}
            aria-label="新批注"
            maxLength={32767}
            placeholder="对所选对象或当前页添加批注…"
            disabled={unavailable}
            onInput={(event) => setDraftText(event.currentTarget.value)}
          />
          <button
            type="button"
            disabled={unavailable || !draftText.trim()}
            onClick={() => {
              const body = commentDraft.current?.value.trim(),
                snapshot = runtime?.editor.getState(),
                chunkId = snapshot?.slides[snapshot.activeSlideIndex]?.chunkId,
                view =
                  runtime && chunkId
                    ? runtime.editor.session.getSlide(chunkId)
                    : undefined;
              if (!body || !chunkId || !view || !runtime) return;
              const nodeId =
                snapshot!.selectedObjects[0]?.nodeId ??
                view.descriptor.rootNodeId;
              run(async () => {
                await runtime.editor.session.addAnnotation(
                  chunkId,
                  { kind: "node-item", nodeId },
                  body,
                );
                if (commentDraft.current?.value.trim() === body) {
                  commentDraft.current.value = "";
                  setDraftText("");
                }
              });
            }}
          >
            添加批注
          </button>
          <h2>协作建议</h2>
          {Array.from(branches).map(([branch, hunks]) => (
            <article
              key={branch}
              className="wb-ppt-comment"
              data-branch-id={branch}
            >
              <h3>建议 {branch.slice(4)}</h3>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() =>
                  run(() =>
                    runtime?.editor.acceptBranch(branch as `sug:${string}`),
                  )
                }
              >
                接受整支建议
              </button>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() =>
                  run(() =>
                    runtime?.editor.rejectBranch(branch as `sug:${string}`),
                  )
                }
              >
                拒绝整支建议
              </button>
              {hunks.map((hunk) => (
                <div key={hunk.hunkId} data-hunk-id={hunk.hunkId}>
                  文稿修改建议
                  <button
                    type="button"
                    data-ppt-edit-control=""
                    disabled={unavailable}
                    onClick={() => run(() => runtime?.editor.acceptHunk(hunk))}
                  >
                    接受建议
                  </button>
                  <button
                    type="button"
                    data-ppt-edit-control=""
                    disabled={unavailable}
                    onClick={() => run(() => runtime?.editor.rejectHunk(hunk))}
                  >
                    拒绝建议
                  </button>
                </div>
              ))}
            </article>
          ))}
          {runs.map(([id]) => (
            <div key={id}>
              Agent {id}
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() => run(() => runtime?.editor.revertAgentRun(id))}
              >
                撤回本次直写
              </button>
            </div>
          ))}
          {!suggestions.length && !runs.length && <p>没有待审建议。</p>}
        </section>
      </aside>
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
            if (!changed && !runtime.disposed)
              runtime.editor.element.focus({ preventScroll: true });
          }}
          onSubmit={() => chartSubmit.current?.() ?? Promise.resolve()}
        >
          <ChartForm
            current={chartRequest}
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
function TableDialog({
  runtime,
  request,
  onClose,
}: TableDialogProps): ReactElement {
  const rows = useRef<HTMLInputElement | null>(null),
    columns = useRef<HTMLInputElement | null>(null),
    inserted = useRef<string | undefined>(undefined);
  return (
    <OfficeDialog
      open
      title="插入表格"
      onClose={onClose}
      selectionKey={() =>
        runtime.state?.selectedObjects
          .map((object) => object.nodeId)
          .join("\u0000")
      }
      restoreFocus={(submitted, changed) => {
        const selection = runtime.state?.selectedObjects
          .map((object) => object.nodeId)
          .join("\u0000");
        if (
          (!changed || (submitted && selection === inserted.current)) &&
          !runtime.disposed
        )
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
          throw new DocumentError(
            "InvalidOperation",
            "行列数须为 1～100 的整数。",
          );
        await runtime.run(async () => {
          if (
            request.selection !==
              runtime.state?.selectedObjects
                .map((object) => object.nodeId)
                .join("\u0000") ||
            request.chunkId !== runtime.editor.stage.activeChunkId
          )
            throw new DocumentError(
              "RevisionConflict",
              "插入表格期间选区已改变。",
            );
          inserted.current = await runtime.editor.insertTable(row, column);
        });
      }}
    >
      <label>
        表格行数
        <input
          ref={rows}
          type="number"
          aria-label="表格行数"
          min={1}
          max={100}
          required
          defaultValue="2"
        />
      </label>
      <label>
        表格列数
        <input
          ref={columns}
          type="number"
          aria-label="表格列数"
          min={1}
          max={100}
          required
          defaultValue="2"
        />
      </label>
    </OfficeDialog>
  );
}
