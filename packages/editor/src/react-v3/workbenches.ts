import { createElement, useEffect, useRef } from "react";
import type { ReactElement } from "react";
import { mountWordV3Workbench } from "../workbench-v3/word-workbench.js";
import { mountWorkbookV3Workbench } from "../workbench-v3/workbook-workbench.js";
import { mountPresentationV3Workbench } from "../workbench-v3/presentation-workbench.js";
import type { WorkbenchInstance, WorkbenchUpdate } from "../workbench-v3/contracts.js";
import type { WordWorkbenchProps, WorkbookWorkbenchProps, PresentationWorkbenchProps } from "./contracts.js";

function dynamicProps(props: WorkbenchUpdate, defaultTitle = "未命名"): WorkbenchUpdate {
  return {
    title: props.title ?? defaultTitle,
    ...(props.mode === undefined ? {} : { mode: props.mode }),
    busy: props.busy ?? false,
    ...(props.activeTab === undefined ? {} : { activeTab: props.activeTab }),
    hostActions: props.hostActions ?? {}, className: props.className ?? "",
  };
}
function disposeWorkbench(instance: WorkbenchInstance<unknown>, onError: ((error: unknown) => void) | undefined): void {
  try { void Promise.resolve(instance.dispose()).catch(onError ?? (() => {})); } catch (error) { onError?.(error); }
}
/** Effects own only the mounted workbench, never the host's Kernel session. */
export function WordWorkbench(props: WordWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountWordV3Workbench> | undefined>(undefined), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWordV3Workbench(container.current, { ...options, disposeSession: false, onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request) });
    instance.current = mounted; void mounted.ready.catch(report);
    try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { try { instance.current?.update(dynamicProps(props, "新建文档")); } catch (error) { latest.current.onError?.(error); } });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function WorkbookWorkbench(props: WorkbookWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountWorkbookV3Workbench> | undefined>(undefined), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { session, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWorkbookV3Workbench(container.current, session, { ...options, disposeSession: false,
      onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request),
      onSelectionChange: selection => latest.current.onSelectionChange?.(selection), onFrame: info => latest.current.onFrame?.(info),
      onSheetChange: sheet => latest.current.onSheetChange?.(sheet), onDiagnostic: issue => latest.current.onDiagnostic?.(issue), onFontDiagnostics: fonts => latest.current.onFontDiagnostics?.(fonts),
    });
    instance.current = mounted; void mounted.ready.catch(report); try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { try { instance.current?.update(dynamicProps(props)); instance.current?.setAgentRuns(props.agentRunIds ?? []); } catch (error) { latest.current.onError?.(error); } });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function PresentationWorkbench(props: PresentationWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountPresentationV3Workbench> | undefined>(undefined), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { session, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountPresentationV3Workbench(container.current, session, { ...options, onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request), onSelectionChange: selection => latest.current.onSelectionChange?.(selection) });
    instance.current = mounted; void mounted.ready.catch(report); try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { try { instance.current?.update(dynamicProps(props)); } catch (error) { latest.current.onError?.(error); } });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
