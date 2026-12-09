import { createElement, useEffect, useRef } from "react";
import type { ReactElement } from "react";
import { mountWordV3Workbench } from "../workbench-v3/word-workbench.js";
import { mountWorkbookV3Workbench } from "../workbench-v3/workbook-workbench.js";
import { mountPresentationV3Workbench } from "../workbench-v3/presentation-workbench.js";
import type { WorkbenchInstance, WorkbenchUpdate } from "../workbench-v3/contracts.js";
import type { WordWorkbenchProps, WorkbookWorkbenchProps, PresentationWorkbenchProps } from "./contracts.js";

function dynamicProps(props: WorkbenchUpdate): WorkbenchUpdate {
  return {
    ...(props.title === undefined ? {} : { title: props.title }),
    ...(props.mode === undefined ? {} : { mode: props.mode }),
    ...(props.busy === undefined ? {} : { busy: props.busy }),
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
    const { onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWordV3Workbench(container.current, { ...options, disposeSession: false, onError: error => latest.current.onError?.(error), onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request) });
    instance.current = mounted; void mounted.ready.catch(error => latest.current.onError?.(error));
    latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor);
    return () => { instance.current = undefined; disposeWorkbench(mounted, error => latest.current.onError?.(error)); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { instance.current?.update(dynamicProps(props)); });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function WorkbookWorkbench(props: WorkbookWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountWorkbookV3Workbench> | undefined>(undefined), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { session, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountWorkbookV3Workbench(container.current, session, { ...options, disposeSession: false,
      onError: error => latest.current.onError?.(error), onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request),
      onSelectionChange: selection => latest.current.onSelectionChange?.(selection), onFrame: info => latest.current.onFrame?.(info),
      onSheetChange: sheet => latest.current.onSheetChange?.(sheet), onDiagnostic: issue => latest.current.onDiagnostic?.(issue), onFontDiagnostics: fonts => latest.current.onFontDiagnostics?.(fonts),
    });
    instance.current = mounted; void mounted.ready.catch(error => latest.current.onError?.(error)); latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor);
    return () => { instance.current = undefined; disposeWorkbench(mounted, error => latest.current.onError?.(error)); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { instance.current?.update(dynamicProps(props)); instance.current?.setAgentRuns(props.agentRunIds ?? []); });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
export function PresentationWorkbench(props: PresentationWorkbenchProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), instance = useRef<ReturnType<typeof mountPresentationV3Workbench> | undefined>(undefined), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { session, onWorkbenchChange: _changed, onEditorChange: _editorChanged, ...options } = props;
    const mounted = mountPresentationV3Workbench(container.current, session, { ...options, onError: error => latest.current.onError?.(error), onModeChange: mode => latest.current.onModeChange?.(mode), onRequest: request => latest.current.onRequest?.(request), onSelectionChange: selection => latest.current.onSelectionChange?.(selection) });
    instance.current = mounted; void mounted.ready.catch(error => latest.current.onError?.(error)); latest.current.onWorkbenchChange?.(mounted); latest.current.onEditorChange?.(mounted.editor);
    return () => { instance.current = undefined; disposeWorkbench(mounted, error => latest.current.onError?.(error)); latest.current.onWorkbenchChange?.(undefined); latest.current.onEditorChange?.(undefined); };
  }, [props.session]);
  useEffect(() => { instance.current?.update(dynamicProps(props)); });
  return createElement("div", { ref: container, className: props.className, style: { height: "100%", minHeight: 0 } });
}
