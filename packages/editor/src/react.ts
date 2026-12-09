import { createElement, useEffect, useRef } from "react";
import type { ReactElement } from "react";
import { mountWordV3Editor } from "./word-v3/index.js";
import { mountWorkbookV3Editor } from "./workbook-v3/index.js";
import { mountPresentationV3Editor } from "./presentation-v3/index.js";
import type { WordEditorProps, WorkbookEditorProps, PresentationEditorProps } from "./react-v3/contracts.js";
export type { WordEditorProps, WorkbookEditorProps, PresentationEditorProps } from "./react-v3/contracts.js";

/** React owns the container; the editor owns listeners, rendering and cleanup. */
export function WordEditor(props: WordEditorProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { className: _className, onEditorChange: _onEditorChange, ...options } = props;
    const editor = mountWordV3Editor(container.current, { ...options, onError: error => latest.current.onError?.(error) });
    const dispose = (): void => { void editor.dispose().catch(error => latest.current.onError?.(error)); };
    void editor.ready.catch(error => latest.current.onError?.(error));
    try { latest.current.onEditorChange?.(editor); } catch (error) { dispose(); throw error; }
    return () => { dispose(); latest.current.onEditorChange?.(undefined); };
  }, [props.session, props.mode, props.canvas, props.disposeSession]);
  return createElement("div", { ref: container, className: props.className });
}

export function WorkbookEditor(props: WorkbookEditorProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { session, className: _className, onEditorChange: _onEditorChange, ...options } = props;
    const editor = mountWorkbookV3Editor(container.current, session, { ...options,
      onError: error => latest.current.onError?.(error), onFrame: info => latest.current.onFrame?.(info),
      onDiagnostic: issue => latest.current.onDiagnostic?.(issue), onSelectionChange: selection => latest.current.onSelectionChange?.(selection),
      onFontDiagnostics: fonts => latest.current.onFontDiagnostics?.(fonts),
    });
    const dispose = (): void => { void editor.dispose().catch(error => latest.current.onError?.(error)); };
    void editor.ready.catch(error => latest.current.onError?.(error));
    try { latest.current.onEditorChange?.(editor); } catch (error) { dispose(); throw error; }
    return () => { dispose(); latest.current.onEditorChange?.(undefined); };
  }, [props.session, props.mode, props.sheetId, props.hostLocale, props.inertia, props.visualRules, props.disposeSession, props.maxClipboardCells]);
  return createElement("div", { ref: container, className: props.className });
}

export function PresentationEditor(props: PresentationEditorProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { session, className: _className, onEditorChange: _onEditorChange, ...options } = props;
    const editor = mountPresentationV3Editor(container.current, session, { ...options,
      onError: error => latest.current.onError?.(error), onSelectionChange: selection => latest.current.onSelectionChange?.(selection),
    });
    void editor.ready.catch(error => latest.current.onError?.(error));
    try { latest.current.onEditorChange?.(editor); } catch (error) { editor.dispose(); throw error; }
    return () => { editor.dispose(); latest.current.onEditorChange?.(undefined); };
  }, [props.session, props.mode, props.stage, props.thumbnails]);
  return createElement("div", { ref: container, className: props.className });
}

export { WordWorkbench, WorkbookWorkbench, PresentationWorkbench } from "./react-v3/workbenches.js";
export type { WordWorkbenchProps, WorkbookWorkbenchProps, PresentationWorkbenchProps } from "./react-v3/contracts.js";
