import { WorkbookComments } from "./WorkbookComments.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import { OfficeRibbonMenu } from "../OfficeRibbonMenu.js";
import { completeRibbonTabs } from "../ribbon-tabs.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import { OfficeChrome } from "../OfficeChrome.js";
import { RibbonGroup, RibbonTool } from "../RibbonPrimitives.js";
import type {
  WorkbookWorkbenchProps,
  WorkbenchMode,
  WorkbenchTabSpec,
} from "../contracts.js";
import { useWorkbenchStyle } from "../style-inject.js";
import { workbookWorkbenchStyles } from "./workbook-styles.js";
import { WorkbookController } from "./workbook-controller.js";
import { WorkbookHomeTab } from "./WorkbookHomeTab.js";
import {
  WorkbookFormulaBar,
  WorkbookSheetBar,
  WorkbookReviewBar,
  WorkbookDiagnostics,
  WorkbookFindPanel,
  WorkbookStatus,
  WorkbookDialogs,
} from "./WorkbookPanels.js";
export type {
  WorkbookWorkbenchProps,
  WorkbookV3WorkbenchInstance,
} from "../contracts.js";
export function WorkbookWorkbench(props: WorkbookWorkbenchProps): ReactElement {
  const root = useRef<HTMLElement | null>(null),
    host = useRef<HTMLDivElement | null>(null),
    latest = useRef(props),
    live = useRef<WorkbookController | null>(null),
    [controller, setController] = useState<WorkbookController | null>(null),
    [, redraw] = useState(0),
    [activeTab, setActiveTab] = useState(props.activeTab ?? "home");
  latest.current = props;
  useWorkbenchStyle(root, "doffi-workbench-workbook", workbookWorkbenchStyles);
  useEffect(() => {
    if (!host.current) return;
    let mounted = true;
    const c = new WorkbookController(
      host.current,
      props.session,
      () => latest.current,
      () => root.current,
      () => {
        if (mounted) redraw((value) => value + 1);
      },
      setActiveTab,
    );
    live.current = c;
    setController(c);
    const dispose = (): void => {
      mounted = false;
      if (live.current === c) live.current = null;
      void c.dispose().catch((error) => latest.current.onError?.(error));
    };
    void c.ready.catch((error) => {
      if (mounted && !c.disposed && live.current === c) c.report(error);
    });
    try {
      latest.current.onWorkbenchChange?.(c);
      latest.current.onEditorChange?.(c.editor);
    } catch (error) {
      dispose();
      throw error;
    }
    return () => {
      dispose();
      latest.current.onWorkbenchChange?.(undefined);
      latest.current.onEditorChange?.(undefined);
    };
  }, [props.session]);
  const previousMode = useRef<{
    session: WorkbookWorkbenchProps["session"];
    mode: WorkbenchMode | undefined;
  } | null>(null);
  useEffect(() => {
    const c = live.current,
      previous = previousMode.current;
    previousMode.current = { session: props.session, mode: props.mode };
    if (
      c &&
      previous?.session === props.session &&
      previous.mode !== props.mode &&
      props.mode !== undefined
    )
      void c.applyMode(props.mode, false).catch(c.report);
  }, [props.session, props.mode]);
  useEffect(() => {
    const c = live.current;
    if (c) c.refresh();
  }, [
    props.busy,
    props.fonts,
    props.missingFonts,
    props.hostActions,
    props.styleLabels,
  ]);
  useEffect(() => {
    live.current?.setAgentRuns(props.agentRunIds ?? []);
  }, [props.agentRunIds]);
  useEffect(() => {
    if (props.activeTab) setActiveTab(props.activeTab);
  }, [props.activeTab]);
  const c =
      controller && !controller.disposed && controller.session === props.session
        ? controller
        : null,
    mode = c?.mode ?? props.mode ?? "edit",
    onError = (error: unknown): void => {
      if (c) c.report(error);
      else latest.current.onError?.(error);
    };
  const controls = (ids: readonly string[]): ReactElement => (
    <>
      {ids.map((id) => (
        <RibbonTool
          key={id}
          commandId={id}
          {...(c ? { target: c } : {})}
          onError={onError}
        />
      ))}
    </>
  );
  const tabs: readonly WorkbenchTabSpec[] = [
    {
      id: "file",
      label: "文件",
      render: () => (
        <>
          <RibbonGroup title="文件">
            {controls([
              "new",
              "open",
              "export-native",
              "export-pdf",
              "export-png",
            ])}
          </RibbonGroup>
          <RibbonGroup title="打印">
            <RibbonTool
              commandId="print"
              label="预览并打印"
              {...(c ? { target: c } : {})}
              onError={onError}
            />
          </RibbonGroup>
        </>
      ),
    },
    {
      id: "home",
      label: "开始",
      render: () => (c ? <WorkbookHomeTab controller={c} /> : null),
    },
    {
      id: "data",
      label: "数据",
      editOnly: true,
      render: () => (
        <OfficeRibbonCatalog
          kind="workbook"
          tab="数据"
          target={c}
          onError={onError}
          renderCommand={(id, label, icon, large) =>
            id === "filters" && label === "筛选" ? (
              <OfficeRibbonMenu
                label={label}
                icon={icon}
                large={large}
                disabled={
                  !c ||
                  !c.commands().find((command) => command.id === "filter")
                    ?.enabled
                }
              >
                {c && (
                  <input
                    className="wb-book-filter"
                    aria-label="筛选值"
                    placeholder="留空使用活动格"
                    value={c.filterValue}
                    onChange={(event) => {
                      c.filterValue = event.currentTarget.value;
                      c.notify();
                    }}
                  />
                )}
                {controls(["filter", "filter-settings", "reapply-filter", "clear-filter"])}
              </OfficeRibbonMenu>
            ) : undefined
          }
        />
      ),
    },
    {
      id: "view",
      label: "视图",
      render: () => (
        <OfficeRibbonCatalog
          kind="workbook"
          tab="视图"
          target={c}
          onError={onError}
          renderCommand={(id, label, icon, large) =>
            id === "freezeMenu" ? (
              <OfficeRibbonMenu
                label={label}
                icon={icon}
                large={large}
                disabled={
                  !c ||
                  !c.commands().find((command) => command.id === "freeze")
                    ?.enabled
                }
              >
                {controls(["freeze", "unfreeze"])}
              </OfficeRibbonMenu>
            ) : undefined
          }
        />
      ),
    },
    ...(props.contextualTabExtensions ?? []),
  ];
  return (
    <OfficeChrome
      {...props}
      kind="workbook"
      mode={mode}
      busy={!!props.busy || !c?.initialized || !!c.registry.queue.pending}
      rootRef={root}
      {...(c ? { target: c } : {})}
      tabs={completeRibbonTabs("workbook", tabs, c, onError, activeTab)}
      activeTab={activeTab}
      composing={c?.composing ?? false}
      onTabChange={setActiveTab}
      onModeChange={(next) => {
        void live.current?.setMode(next).catch(onError);
      }}
      status={c ? <WorkbookStatus controller={c} /> : null}
    >
      <div className="wb-book-layout">
        {c?.error && (
          <div className="wb-book-diagnostic-error" role="alert">
            <span>{c.error}</span>
            <button
              type="button"
              aria-label="关闭错误"
              onClick={() => {
                c.error = null;
                c.notify();
              }}
            >
              ×
            </button>
          </div>
        )}
        {c && <WorkbookFormulaBar controller={c} />}
        <div className="wb-book-main">
          <div
            ref={host}
            className="wb-editor-host"
            aria-label="Workbook v3 文档画布"
          />
          {c?.selectedObject && <div role="toolbar" aria-label="绘图工具"
            style={{ position: "absolute", right: 20, top: 26, display: "flex", gap: 3, background: "white",
              border: "1px solid #d5d7dc", padding: 4, zIndex: 2 }}>
            {([["drawing-properties", "设置对象格式"], ["drawing-front", "置于顶层"], ["drawing-back", "置于底层"],
              ["hyperlinks", "链接"]] as const).map(([id, label]) =>
              <button key={id} type="button" disabled={c.mode !== "edit" && id !== "hyperlinks"}
                onClick={() => void c.registry.executeCommand(id).catch(onError)}>{label}</button>)}
          </div>}
          {c && <WorkbookFindPanel controller={c} />}
          {c && <WorkbookComments controller={c} />}
        </div>
        {c && (
          <>
            <WorkbookReviewBar controller={c} />
            <WorkbookDiagnostics controller={c} />
            <WorkbookSheetBar controller={c} />
            <WorkbookDialogs controller={c} />
          </>
        )}
        <input
          type="file"
          data-workbook-open-file=""
          aria-label="打开 XLSX 文件"
          hidden
          accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = "";
            const callback = latest.current.hostActions?.onOpenFile;
            if (file && callback && c)
              void c.run(() => callback(file)).catch(c.report);
          }}
        />
      </div>
    </OfficeChrome>
  );
}
