import { createElement, useEffect, useRef } from "react";
import type { ReactElement } from "react";
import { mountWordEditor } from "./editors/word/index.js";
import { mountWorkbookEditor } from "./editors/workbook/index.js";
import { mountPresentationEditor } from "./editors/presentation/index.js";
import type { WordEditorProps, WorkbookEditorProps, PresentationEditorProps } from "./react-workbench/contracts.js";
export type { WordEditorProps, WorkbookEditorProps, PresentationEditorProps } from "./react-workbench/contracts.js";

/** React owns the container; the editor owns listeners, rendering and cleanup. */
export function WordEditor(props: WordEditorProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { className: _className, onEditorChange: _onEditorChange, ...options } = props;
    const editor = mountWordEditor(container.current, { ...options, onError: error => latest.current.onError?.(error) });
    const dispose = (): void => { void editor.dispose().catch(error => latest.current.onError?.(error)); };
    void editor.ready.catch(error => latest.current.onError?.(error));
    try { latest.current.onEditorChange?.(editor); } catch (error) { dispose(); throw error; }
    return () => { dispose(); latest.current.onEditorChange?.(undefined); };
  }, [props.session, props.mode, props.canvas, props.chrome?.newAnnotationButton, props.disposeSession]);
  return createElement("div", { ref: container, className: props.className });
}

export function WorkbookEditor(props: WorkbookEditorProps): ReactElement {
  const container = useRef<HTMLDivElement>(null), latest = useRef(props); latest.current = props;
  useEffect(() => {
    if (!container.current) return;
    const { session, className: _className, onEditorChange: _onEditorChange, ...options } = props;
    const editor = mountWorkbookEditor(container.current, session, { ...options,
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
    const editor = mountPresentationEditor(container.current, session, { ...options,
      onError: error => latest.current.onError?.(error), onSelectionChange: selection => latest.current.onSelectionChange?.(selection),
    });
    void editor.ready.catch(error => latest.current.onError?.(error));
    try { latest.current.onEditorChange?.(editor); } catch (error) { editor.dispose(); throw error; }
    return () => { editor.dispose(); latest.current.onEditorChange?.(undefined); };
  }, [props.session, props.mode, props.stage, props.thumbnails]);
  return createElement("div", { ref: container, className: props.className });
}

export {
  WordWorkbench,
  WorkbookWorkbench,
  PresentationWorkbench,
  createWorkbenchId,
  createWorkbenchCommandQueue,
  createWorkbenchCommandRegistry,
  officeSizeLabel,
  parseOfficeFontSize,
  officeNumberLabel,
  wordSizeNames,
  officeSizePresets,
  officeNumberPresets,
  CJK_FONTS,
  defaultThemeColors,
  standardColors,
  wordHighlightColors,
  printWordV3Session,
  captureWorkbenchScroll,
  ensureWorkbenchStyle,
  useWorkbenchStyle,
  OfficeChrome,
  useWorkbenchCommands,
  RibbonTool,
  RibbonGroup,
  RibbonSplitButton,
  RibbonRow,
  RibbonStack,
  RibbonDivider,
  WorkbenchCommandContext,
  OfficeMenu,
  themeVariation,
  OfficeColorMenu,
  OfficeComboBox,
  OfficeDialog,
  OfficeFieldList,
  OfficeDockedPane,
  OfficeIcon,
  workbenchCommandIcon,
  CollaborationDrawer,
} from "./react-workbench/index.js";
export type {
  WorkbenchKind,
  WorkbenchMode,
  WorkbenchCommandState,
  WorkbenchCommandTarget,
  WorkbenchHostAction,
  CollaborationBranch,
  WorkbenchCollaboration,
  WorkbenchHostActions,
  WorkbenchTabSpec,
  WorkbenchContextualTabSpec,
  WorkbenchContextMenuItem,
  WorkbenchContextMenuExtension,
  WorkbenchUpdate,
  WorkbenchOptions,
  WorkbenchInstance,
  WordV3WorkbenchInstance,
  WorkbookV3WorkbenchInstance,
  PresentationV3WorkbenchInstance,
  WordWorkbenchProps,
  WorkbookWorkbenchProps,
  PresentationWorkbenchProps,
  WorkbenchQueueToken,
  WorkbenchCommandQueue,
  WorkbenchCommandSpec,
  WorkbenchCommandGates,
  WorkbenchCommandRegistry,
  OfficeNumberFormatState,
  WordV3SessionPrintOptions,
  OfficeChromeProps,
  RibbonToolProps,
  RibbonGroupLauncher,
  RibbonGroupProps,
  RibbonSplitButtonProps,
  RibbonLayoutProps,
  OfficeMenuProps,
  WorkbenchValues,
  OfficeColorMenuProps,
  OfficeComboBoxProps,
  OfficeDialogTab,
  OfficeDialogFooterButton,
  OfficeDialogProps,
  OfficeFieldListProps,
  OfficeDockedPaneProps,
  OfficeIconName,
  OfficeIconProps,
  CollaborationDrawerProps,
} from "./react-workbench/index.js";
