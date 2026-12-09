import { createElement, useEffect, useRef } from "react";
import type { ReactElement } from "react";
import { mountWordV3Workbench } from "../workbench-v3/word-workbench.js";
import { mountWorkbookV3Workbench } from "../workbench-v3/workbook-workbench.js";
import { mountPresentationV3Workbench } from "../workbench-v3/presentation-workbench.js";
import type { WorkbenchInstance, WorkbenchUpdate } from "../workbench-v3/contracts.js";
import type { WordWorkbenchProps, WorkbookWorkbenchProps, PresentationWorkbenchProps } from "./contracts.js";

function changedProps(previous: WorkbenchUpdate, props: WorkbenchUpdate, defaultTitle = "未命名"): WorkbenchUpdate {
  return {
    ...(props.fonts === previous.fonts ? {} : { fonts: props.fonts ?? [] }),
    ...(props.missingFonts === previous.missingFonts ? {} : { missingFonts: props.missingFonts ?? [] }),
    ...(props.title === previous.title ? {} : { title: props.title ?? defaultTitle }),
    ...(props.mode === previous.mode || props.mode === undefined ? {} : { mode: props.mode }),
    ...(props.busy === previous.busy ? {} : { busy: props.busy ?? false }),
    ...(props.activeTab === previous.activeTab || props.activeTab === undefined ? {} : { activeTab: props.activeTab }),
    ...(props.hostActions === previous.hostActions ? {} : { hostActions: props.hostActions ?? {} }),
  };
}
function disposeWorkbench(instance: WorkbenchInstance<unknown>, onError: ((error: unknown) => void) | undefined): void {
  try { void Promise.resolve(instance.dispose()).catch(onError ?? (() => {})); } catch (error) { onError?.(error); }
}
/** Effects own only the mounted workbench, never the host's Kernel session. */
export function WordWorkbench(props: WordWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountWordV3Workbench> | undefined>(undefined), latest = useRef(props), prevRef = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { className: _className, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWordV3Workbench(container.current, { ...options, disposeSession: false, onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request) });
    instance.current = mounted; prevRef.current = props; void mounted.ready.catch(report);
    try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => {
    const { className: _className, ...options } = props, update = changedProps(prevRef.current, options, "新建文档"); prevRef.current = props;
    try { if (Object.keys(update).length) instance.current?.update(update); } catch (error) { latest.current.onError?.(error); }
  }, [props.session, props.title, props.mode, props.busy, props.activeTab, props.hostActions, props.fonts, props.missingFonts]);
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function WorkbookWorkbench(props: WorkbookWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountWorkbookV3Workbench> | undefined>(undefined), latest = useRef(props), prevRef = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { session, className: _className, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWorkbookV3Workbench(container.current, session, { ...options, disposeSession: false,
      onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request),
      onSelectionChange: selection => latest.current.onSelectionChange?.(selection), onFrame: info => latest.current.onFrame?.(info),
      onSheetChange: sheet => latest.current.onSheetChange?.(sheet), onDiagnostic: issue => latest.current.onDiagnostic?.(issue), onFontDiagnostics: fonts => latest.current.onFontDiagnostics?.(fonts),
    });
    instance.current = mounted; prevRef.current = props; void mounted.ready.catch(report); try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => {
    const { className: _className, ...options } = props, previous = prevRef.current, update = changedProps(previous, options); prevRef.current = props;
    try { if (Object.keys(update).length) instance.current?.update(update); if (props.agentRunIds !== previous.agentRunIds) instance.current?.setAgentRuns(props.agentRunIds ?? []); } catch (error) { latest.current.onError?.(error); }
  }, [props.session, props.title, props.mode, props.busy, props.activeTab, props.hostActions, props.fonts, props.missingFonts, props.agentRunIds]);
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function PresentationWorkbench(props: PresentationWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountPresentationV3Workbench> | undefined>(undefined), latest = useRef(props), prevRef = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    let alive = true; const report = (error: unknown): void => { if (alive) latest.current.onError?.(error); };
    const { session, className: _className, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountPresentationV3Workbench(container.current, session, { ...options, onError: report, onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request), onSelectionChange: selection => latest.current.onSelectionChange?.(selection) });
    instance.current = mounted; prevRef.current = props; void mounted.ready.catch(report); try { latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor); } catch (error) { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); throw error; }
    return () => { alive = false; instance.current = undefined; disposeWorkbench(mounted, undefined); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => {
    const { className: _className, ...options } = props, update = changedProps(prevRef.current, options); prevRef.current = props;
    try { if (Object.keys(update).length) instance.current?.update(update); } catch (error) { latest.current.onError?.(error); }
  }, [props.session, props.title, props.mode, props.busy, props.activeTab, props.hostActions, props.fonts, props.missingFonts]);
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
