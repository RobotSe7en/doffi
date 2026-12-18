import { OfficeIcon } from "../icons.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import { OfficeRibbonMenu } from "../OfficeRibbonMenu.js";
import { completeRibbonTabs } from "../ribbon-tabs.js";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import { SlideTransitions } from "./SlideTransitions.js";
import { DrawingPresetSchema } from "@doffi/core";
import type {
  PresentationWorkbenchProps,
  WorkbenchContextMenuItem,
  WorkbenchContextualTabSpec,
  WorkbenchTabSpec,
} from "../contracts.js";
import { OfficeChrome } from "../OfficeChrome.js";
import { OfficeMenu } from "../OfficeMenu.js";
import { RibbonGroup, RibbonRow, RibbonTool } from "../RibbonPrimitives.js";
import { useWorkbenchStyle } from "../style-inject.js";
import { createPresentationRuntime } from "./presentation-runtime.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
import { PresentationHomeTab } from "./PresentationHomeTab.js";
import { PresentationFind } from "./PresentationFind.js";
import { PresentationPanels } from "./PresentationPanels.js";
import { PresentationTextDialogs } from "./PresentationTextDialogs.js";
import type { PresentationTextDialogRequest } from "./PresentationTextDialogs.js";
import {
  presentationWorkbenchStyles,
  presentationRibbonStyles,
} from "./presentation-styles.js";
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
const shapeNames: Readonly<Record<string, string>> = {
  rect: "矩形",
  roundRect: "圆角矩形",
  ellipse: "椭圆",
  triangle: "三角形",
  diamond: "菱形",
  parallelogram: "平行四边形",
  trapezoid: "梯形",
  pentagon: "五边形",
  hexagon: "六边形",
  rightArrow: "右箭头",
  leftArrow: "左箭头",
  upArrow: "上箭头",
  downArrow: "下箭头",
  leftRightArrow: "双向箭头",
  chevron: "燕尾箭头",
  line: "直线",
  arc: "弧形",
};
export function PresentationWorkbench(
  props: PresentationWorkbenchProps,
): ReactElement {
  const root = useRef<HTMLElement | null>(null),
    host = useRef<HTMLDivElement | null>(null),
    image = useRef<HTMLInputElement | null>(null),
    replaceImage = useRef<HTMLInputElement | null>(null),
    open = useRef<HTMLInputElement | null>(null),
    latest = useRef(props),
    [mountedRuntime, setRuntime] = useState<PresentationRuntime | null>(null),
    [version, redraw] = useState(0),
    [findRequest, setFindRequest] = useState(0),
    [tab, setTab] = useState(props.activeTab ?? "home"),
    [dialog, setDialog] = useState<PresentationTextDialogRequest | null>(null),
    dialogId = useRef(0),
    [error, setError] = useState<string | null>(null),
    [context, setContext] = useState<{
      x: number;
      y: number;
      items: readonly WorkbenchContextMenuItem[];
    } | null>(null);
  latest.current = props;
  const runtime =
    mountedRuntime &&
    !mountedRuntime.disposed &&
    mountedRuntime.editor.session === props.session
      ? mountedRuntime
      : null;
  useWorkbenchStyle(
    root,
    "doffi-workbench-presentation",
    presentationWorkbenchStyles + presentationRibbonStyles,
  );
  useEffect(() => {
    if (!host.current || !root.current) return;
    let active = true;
    const mounted = createPresentationRuntime(
      host.current,
      root.current,
      latest.current,
      { image, replaceImage, open },
      (next) => {
        if (active) redraw(next);
      },
      setTab,
      (kind, fontTab) => {
        if (active)
          setDialog({
            kind,
            id: ++dialogId.current,
            ...(fontTab ? { tab: fontTab } : {}),
          });
      },
      setError,
      () => { if (active) setFindRequest(value => value + 1); },
    );
    setFindRequest(0);
    setRuntime(mounted);
    void mounted.instance.ready.catch((reason) => {
      if (active && !mounted.disposed) latest.current.onError?.(reason);
    });
    try {
      latest.current.onWorkbenchChange?.(mounted.instance);
      latest.current.onEditorChange?.(mounted.editor);
    } catch (reason) {
      active = false;
      void mounted.instance.dispose();
      throw reason;
    }
    return () => {
      active = false;
      void mounted.instance.dispose();
      latest.current.onWorkbenchChange?.(undefined);
      latest.current.onEditorChange?.(undefined);
    };
  }, [props.session]);
  useSafeLayoutEffect(() => {
    runtime?.updateProps(props);
  }, [
    runtime,
    props.title,
    props.mode,
    props.busy,
    props.fonts,
    props.missingFonts,
    props.hostActions,
    props.className,
    props.onModeChange,
    props.onError,
    props.onRequest,
    props.onSelectionChange,
    props.contextMenuExtensions,
  ]);
  useEffect(() => {
    if (props.activeTab !== undefined) setTab(props.activeTab);
  }, [props.activeTab]);
  useEffect(() => {
    runtime?.projected(version);
  });
  const state = runtime?.state,
    mode = state?.mode ?? props.mode ?? "edit",
    busy = runtime ? runtime.unavailable() : true,
    composing = !!state?.notesComposing || !!state?.textEditing?.composing,
    activeTable =
      !!state?.activeTableCell ||
      !!state?.selectedObjects.some((object) => object.type === "table"),
    activePicture =
      state?.selectedObjects.length === 1 &&
      state.selectedObjects[0]?.type === "image",
    activeChart =
      state?.selectedObjects.length === 1 &&
      state.selectedObjects[0]?.type === "chart",
    activeObject =
      !!state?.selectedObjects.length &&
      !state.selectedObjects.some(
        (object) => object.type === "table" || object.type === "chart",
      );
  const tools = (ids: readonly string[]): ReactElement[] =>
    runtime
      ? ids.map((id) => (
          <RibbonTool
            key={id}
            commandId={id}
            target={runtime.registry}
            onError={runtime.report}
          />
        ))
      : [];
  const numeric = (
    label: string,
    value: number,
    change: (value: number) => void,
    commandId?: string,
    max = 100,
  ): ReactElement => (
    <input
      type="number"
      aria-label={label}
      min={1}
      max={max}
      value={value}
      data-command-id={commandId}
      disabled={
        commandId
          ? !runtime?.registry
              .commands()
              .find((command) => command.id === commandId)?.enabled
          : busy || mode !== "edit" || !activeTable
      }
      onInput={(event) => {
        change(Number(event.currentTarget.value));
        runtime?.refresh();
      }}
      onChange={() => {}}
    />
  );
  const settings = runtime?.settings;
  const tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[] = [
    {
      id: "file",
      label: "文件",
      render: () => (
        <RibbonGroup title="文件" className="wb-ppt-two-rows">
          <RibbonRow className="ribbon-labeled-row">
            {tools(["open", "new", "export-native"])}
          </RibbonRow>
          <RibbonRow className="ribbon-labeled-row">
            {tools(["export-pdf", "export-png", "print"])}
          </RibbonRow>
        </RibbonGroup>
      ),
    },
    {
      id: "home",
      label: "开始",
      render: () => <PresentationHomeTab runtime={runtime} />,
    },
    {
      id: "insert",
      label: "插入",
      editOnly: true,
      render: () => (
        <OfficeRibbonCatalog
          kind="presentation"
          tab="插入"
          {...(runtime ? { target: runtime.registry } : {})}
          onError={(error) => runtime?.report(error)}
          renderCommand={(id, label, icon) =>
            id === "insertTable" ? (
              <OfficeRibbonMenu
                label="表格"
                icon="table"
                large
                disabled={
                  !runtime?.registry
                    .commands()
                    .find((c) => c.id === "insert-table")?.enabled
                }
              >
                <label>
                  行数
                  {numeric(
                    "表格行数",
                    settings?.quickRows ?? 2,
                    (value) => {
                      if (settings) settings.quickRows = value;
                    },
                    "insert-table",
                  )}
                </label>
                <label>
                  列数
                  {numeric(
                    "表格列数",
                    settings?.quickColumns ?? 2,
                    (value) => {
                      if (settings) settings.quickColumns = value;
                    },
                    "insert-table",
                  )}
                </label>
                {tools(["insert-table", "insert-table-dialog"])}
              </OfficeRibbonMenu>
            ) : id === "insertShape" ? (
              <OfficeRibbonMenu
                label={label}
                icon={icon}
                large
                disabled={busy || mode !== "edit"}
              >
                <label>
                  形状
                  <select
                    aria-label="形状预设"
                    value={settings?.preset ?? "rect"}
                    onChange={(event) => {
                      if (settings) {
                        settings.preset = DrawingPresetSchema.parse(
                          event.currentTarget.value,
                        );
                        runtime?.refresh();
                      }
                    }}
                  >
                    {DrawingPresetSchema.options.map((value) => (
                      <option key={value} value={value}>
                        {shapeNames[value] ?? value}
                      </option>
                    ))}
                  </select>
                </label>
                {tools(["insert-shape"])}
              </OfficeRibbonMenu>
            ) : id === "insertChart" ? (
              <OfficeRibbonMenu
                label={label}
                icon={icon}
                large
                disabled={busy || mode !== "edit"}
              >
                <label>
                  图表类型
                  <select
                    aria-label="图表类型"
                    value={settings?.chartKind ?? "column"}
                    onChange={(event) => {
                      if (settings) {
                        settings.chartKind = event.currentTarget.value as
                          | "column"
                          | "line"
                          | "pie";
                        runtime?.refresh();
                      }
                    }}
                  >
                    <option value="column">柱形图</option>
                    <option value="line">折线图</option>
                    <option value="pie">饼图</option>
                  </select>
                </label>
                {tools(["insert-chart"])}
              </OfficeRibbonMenu>
            ) : undefined
          }
        />
      ),
    },
    {
      id: "transitions",
      label: "切换",
      render: () => <SlideTransitions runtime={runtime} disabled={busy || composing || mode !== "edit"} />,
    },
    {
      id: "slideshow",
      label: "幻灯片放映",
      render: () => (
        <OfficeRibbonCatalog
          kind="presentation"
          tab="幻灯片放映"
          {...(runtime ? { target: runtime.registry } : {})}
          onError={(error) => runtime?.report(error)}
        />
      ),
    },
    {
      id: "review",
      label: "审阅",
      render: () => (
        <OfficeRibbonCatalog
          kind="presentation"
          tab="审阅"
          {...(runtime ? { target: runtime.registry } : {})}
          onError={(error) => runtime?.report(error)}
        />
      ),
    },
    {
      id: "view",
      label: "视图",
      render: () => (
        <OfficeRibbonCatalog
          kind="presentation"
          tab="视图"
          {...(runtime ? { target: runtime.registry } : {})}
          onError={(error) => runtime?.report(error)}
        />
      ),
    },
    {
      id: "table-layout",
      label: "表格布局",
      contextual: true,
      isVisible: () => mode === "edit" && activeTable,
      render: () => (
        <>
          <RibbonGroup title="行列" className="wb-ppt-two-rows">
            <RibbonRow>
              {tools([
                "table-row-before",
                "table-row-after",
                "table-delete-row",
              ])}
            </RibbonRow>
            <RibbonRow>
              {tools([
                "table-column-before",
                "table-column-after",
                "table-delete-column",
              ])}
            </RibbonRow>
          </RibbonGroup>
          <RibbonGroup title="合并与拆分" className="wb-ppt-two-rows">
            <RibbonRow>
              {numeric(
                "合并到行",
                settings?.mergeRow ?? 1,
                (value) => {
                  if (settings) settings.mergeRow = value;
                },
                undefined,
                10000,
              )}
              {numeric(
                "合并到列",
                settings?.mergeColumn ?? 2,
                (value) => {
                  if (settings) settings.mergeColumn = value;
                },
                undefined,
                10000,
              )}
            </RibbonRow>
            <RibbonRow>{tools(["table-merge", "table-split"])}</RibbonRow>
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "chart-design",
      label: "图表设计",
      contextual: true,
      isVisible: () => mode === "edit" && !!activeChart,
      render: () => (
        <RibbonGroup title="图表数据">
          {tools(["chart-data", "chart-data-focus"])}
        </RibbonGroup>
      ),
    },
    {
      id: "object-format",
      label: activePicture ? "图片格式" : "对象格式",
      contextual: true,
      isVisible: () => mode === "edit" && activeObject,
      render: () => (
        <>
          {activePicture && (
            <RibbonGroup title="图片">
              {tools(["replace-image", "crop-image"])}
            </RibbonGroup>
          )}
          <RibbonGroup title="对象排列" className="wb-ppt-two-rows">
            <RibbonRow>
              {tools([
                "front",
                "back",
                "forward",
                "backward",
                "align-left",
                "align-center",
                "align-right",
              ])}
            </RibbonRow>
            <RibbonRow>
              {tools([
                "align-top",
                "align-middle",
                "align-bottom",
                "flip-horizontal",
                "flip-vertical",
                "inspector",
              ])}
            </RibbonRow>
          </RibbonGroup>
        </>
      ),
    },
    ...(props.contextualTabExtensions ?? []),
  ];
  const firstNumber = runtime?.editor.session.getStyles().presentation.metadata.presentation.firstSlideNumber ?? 1;
  const status = (
    <>
      <span className="wb-status-summary">
        <span>{state && state.slideCount && state.activeSlideIndex >= 0
          ? `幻灯片 ${firstNumber + state.activeSlideIndex} / ${firstNumber === 1 ? state.slideCount : firstNumber + " .. " + (firstNumber + state.slideCount - 1)}`
          : state?.slideCount === 0 ? "0 张幻灯片" : "正在打开…"}</span>
        <span className="wb-ppt-language">简体中文(中国大陆)</span>
        <span className="wb-visually-hidden">
          {state && state.activeSlideIndex >= 0
            ? `${state.slideCount} 张幻灯片 · 第 ${state.activeSlideIndex + 1} / ${state.slideCount} 页 · 已选 ${state.selectedObjects.length} 个对象 · ${state.comments.length} 条批注 · ${mode === "edit" ? "编辑模式" : "查看模式"}`
            : ""}
        </span>
      </span>
      <div className="wb-status-controls wb-ppt-status-controls">
        <div className="wb-ppt-view-controls">
          {runtime && (
            <>
              <RibbonTool commandId="notes" ariaLabel="切换演讲者备注" icon="file" target={runtime.registry} onError={runtime.report} />
              {tools(["comments"])}
              <RibbonTool commandId="preview" icon="panel" target={runtime.registry} onError={runtime.report} />
            </>
          )}
        </div>
        <button
          type="button"
          aria-label="从当前幻灯片放映"
          disabled={busy}
          onClick={() =>
            void runtime?.registry
              .executeCommand("present-current")
              .catch(runtime.report)
          }
        >
          <OfficeIcon name="slides" size={15} />
        </button>
        <button
          type="button"
          aria-label="缩小"
          disabled={busy || (state?.zoom ?? 1) <= 0.25}
          onClick={() =>
            runtime?.editor.stage.setZoom(
              Math.max(0.25, (state?.zoom ?? 1) - 0.25),
            )
          }
        >
          −
        </button>
        <input
          type="range"
          aria-label="幻灯片缩放"
          min={25}
          max={400}
          step={1}
          value={Math.round((state?.zoom ?? 1) * 100)}
          disabled={busy}
          onChange={(event) =>
            runtime?.editor.stage.setZoom(
              Number(event.currentTarget.value) / 100,
            )
          }
        />
        <button
          type="button"
          aria-label="放大"
          disabled={busy || (state?.zoom ?? 1) >= 4}
          onClick={() =>
            runtime?.editor.stage.setZoom(
              Math.min(4, (state?.zoom ?? 1) + 0.25),
            )
          }
        >
          ＋
        </button>
        <span className="wb-zoom-number" aria-label="当前幻灯片缩放">
          {Math.round((state?.zoom ?? 1) * 100)}%
        </span>
        <button
          type="button"
          aria-label="幻灯片适应窗口"
          disabled={busy}
          onClick={() => runtime?.editor.stage.setZoom()}
        >
          <OfficeIcon name="slides" size={14} />
        </button>
      </div>
    </>
  );
  return (
    <OfficeChrome
      kind="presentation"
      rootRef={root}
      tabs={completeRibbonTabs(
        "presentation",
        tabs,
        runtime?.registry,
        (error) => runtime?.report(error),
        tab,
      )}
      mode={mode}
      activeTab={tab}
      onTabChange={setTab}
      composing={composing}
      busy={busy}
      status={status}
      {...(runtime ? { target: runtime.registry } : {})}
      {...(props.title === undefined ? {} : { title: props.title })}
      {...(props.className === undefined ? {} : { className: props.className })}
      {...(props.hostActions ? { hostActions: props.hostActions } : {})}
      onError={(reason) => runtime?.report(reason)}
      onModeChange={(next) => {
        void Promise.resolve(runtime?.instance.setMode(next)).catch((reason) =>
          runtime?.report(reason),
        );
      }}
    >
      <PresentationPanels runtime={runtime}>
        <div
          ref={host}
          className="wb-editor-host"
          aria-label="Presentation v3 文档画布"
          onContextMenu={(event) => {
            if (event.shiftKey || !runtime) return;
            const commands = runtime.registry.commands(),
              target = event.target as Element,
              items: WorkbenchContextMenuItem[] = [
                ...commands
                  .filter((command) =>
                    [
                      "copy",
                      "cut",
                      "paste",
                      "clone",
                      ...(activePicture ? ["replace-image", "crop-image"] : []),
                      "delete",
                      "comments",
                    ].includes(command.id),
                  )
                  .map((command) => ({
                    ...command,
                    run: () => runtime.registry.executeCommand(command.id),
                  })),
                ...(props.contextMenuExtensions ?? []).flatMap((extension) =>
                  extension({ kind: "presentation", target, mode, commands }),
                ),
              ];
            if (items.length) {
              event.preventDefault();
              setContext({ x: event.clientX, y: event.clientY, items });
            }
          }}
        />
      </PresentationPanels>
      {runtime && findRequest > 0 && !state?.presenting && (
        <PresentationFind runtime={runtime} request={findRequest} onClose={() => setFindRequest(0)} />
      )}
      {error && (
        <div className="wb-error" role="alert">
          {error}
        </div>
      )}
      <input
        ref={replaceImage}
        type="file"
        accept=".png,.jpg,.jpeg,.webp"
        className="wb-ppt-file"
        aria-label="替换图片文件"
        disabled={busy || mode !== "edit" || !activePicture}
        onChange={(event) => {
          const input = event.currentTarget, file = input.files?.[0];
          const { slide, picture } = input.dataset;
          input.value = "";
          if (file && runtime && slide && picture)
            void runtime.run(() => runtime.editor.replaceImageFile(file, { chunkId: slide, nodeId: picture })).catch(runtime.report);
        }}
      />
      <input
        ref={image}
        type="file"
        accept=".png,.jpg,.jpeg,.webp"
        className="wb-ppt-file"
        aria-label="插入图片文件"
        data-command-id="insert-image"
        disabled={
          !runtime?.registry
            .commands()
            .find((command) => command.id === "insert-image")?.enabled
        }
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file && runtime)
            void runtime
              .run(() => runtime.editor.insertImageFile(file))
              .catch(runtime.report);
        }}
      />
      <input
        ref={open}
        type="file"
        accept=".pptx"
        className="wb-ppt-file"
        aria-label="打开 PPTX 文件"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = "";
          if (file && runtime && latest.current.hostActions?.onOpenFile)
            void runtime
              .run(() => latest.current.hostActions!.onOpenFile!(file), false)
              .catch(runtime.report);
        }}
      />
      {runtime && (
        <PresentationTextDialogs
          runtime={runtime}
          request={dialog}
          onClose={() => setDialog(null)}
        />
      )}
      {context && (
        <OfficeMenu
          open
          position={context}
          items={context.items}
          label="对象菜单"
          onClose={() => setContext(null)}
          onError={(reason) => runtime?.report(reason)}
        />
      )}
    </OfficeChrome>
  );
}
