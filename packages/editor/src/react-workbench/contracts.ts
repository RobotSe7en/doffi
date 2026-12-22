import type { ReactNode } from "react";
import type { WordWebFont } from "@doffi/render";
export type WorkbenchKind = "document" | "workbook" | "presentation";
export type WorkbenchMode = "readonly" | "edit";
export interface WorkbenchCommandState {
  readonly id: string;
  readonly label: string;
  readonly enabled: boolean;
  readonly active?: boolean | "mixed";
  readonly reason?: string;
}
export interface WorkbenchCommandTarget {
  commands(): readonly WorkbenchCommandState[];
  executeCommand(id: string): Promise<void>;
  subscribeCommands(
    listener: (commands: readonly WorkbenchCommandState[]) => void,
  ): () => void;
}
export type WorkbenchHostAction = () => void | Promise<unknown>;
export interface CollaborationBranch {
  readonly branchId: `sug:${string}`;
  readonly label: string;
  readonly scope: string;
  readonly affectedPages?: readonly (number | string)[];
  readonly canReview: boolean;
  readonly hunks: readonly { readonly hunkId: string; readonly label: string; readonly disabledReason?: string }[];
}
export interface WorkbenchCollaboration {
  /** The host supplies a bounded review window and rechecks authorization on submit. */
  readonly branches: readonly CollaborationBranch[];
  readonly runs?: readonly { readonly agentRunId: string; readonly label: string; readonly canRevert: boolean }[];
  readonly onReview?: (branchId: `sug:${string}`, accept: boolean, hunkIds: readonly string[]) => Promise<void>;
  readonly onRevertAgentRun?: (agentRunId: string) => Promise<void>;
}
export interface WorkbenchHostActions {
  /** Host policy for shared slide, layout and theme definition edits. */
  readonly canEditPresentationDefinitions?: boolean;
  readonly onRequestPresentationProposal?: (request: {
    readonly scope: "slide" | "presentation";
    readonly chunkId: string;
    readonly nodeIds: readonly string[];
    readonly instruction: string;
  }) => Promise<void>;
  readonly collaboration?: WorkbenchCollaboration;
  /** Capture a local target. The host decides whether to create a proposal. */
  readonly onRequestWordProposal?: (target: {readonly chunkId: string; readonly nodeId: string; readonly offset: number}) => Promise<void>;
  readonly onNew?: WorkbenchHostAction;
  readonly onOpen?: WorkbenchHostAction;
  readonly onOpenFile?: (file: File) => void | Promise<unknown>;
  readonly onExportNative?: WorkbenchHostAction;
  readonly onExportPdf?: WorkbenchHostAction;
  readonly onExportPng?: WorkbenchHostAction;
  readonly onPrint?: WorkbenchHostAction;
  readonly onBack?: WorkbenchHostAction;
  readonly autosave?: {
    readonly enabled: boolean;
    readonly disabled?: boolean;
    onChange(enabled: boolean): void;
  };
  readonly headerExtras?: ReactNode;
}
export interface WorkbenchTabSpec {
  readonly id: string;
  readonly label: string;
  readonly keyTip?: string;
  readonly editOnly?: boolean;
  readonly visible?: boolean;
  render(): ReactNode;
}
export interface WorkbenchContextualTabSpec extends WorkbenchTabSpec {
  readonly contextual: true;
  /** Evaluated on editor state updates without rebuilding the panel. */
  readonly isVisible?: () => boolean;
}
export interface WorkbenchContextMenuItem {
  readonly id?: string;
  readonly label?: string;
  readonly separator?: boolean;
  readonly enabled?: boolean;
  readonly reason?: string;
  readonly active?: boolean | "mixed";
  readonly run?: () => void | Promise<unknown>;
}
export type WorkbenchContextMenuExtension = (context: {
  readonly kind: WorkbenchKind;
  readonly target: Element | null;
  readonly mode: WorkbenchMode;
  readonly commands: readonly WorkbenchCommandState[];
}) => readonly WorkbenchContextMenuItem[];
export interface WorkbenchUpdate {
  readonly fonts?: readonly WordWebFont[];
  readonly missingFonts?: readonly string[];
  readonly title?: string;
  readonly mode?: WorkbenchMode;
  readonly busy?: boolean;
  readonly activeTab?: string;
  readonly hostActions?: WorkbenchHostActions;
  readonly className?: string;
}
export interface WorkbenchOptions extends WorkbenchUpdate {
  readonly contextualTabExtensions?: readonly WorkbenchContextualTabSpec[];
  readonly contextMenuExtensions?: readonly WorkbenchContextMenuExtension[];
  readonly onModeChange?: (mode: WorkbenchMode) => void;
  readonly onError?: (error: unknown) => void;
}
export interface WorkbenchInstance<TEditor> extends WorkbenchCommandTarget {
  readonly element: HTMLElement | null;
  readonly editor: TEditor;
  readonly ready: Promise<void>;
  setMode(mode: WorkbenchMode): void | Promise<void>;
  setTab(id: string): void;
  dispose(): void | Promise<void>;
}
let nextInstance = 0;
export function createWorkbenchId(): string {
  return "doffi-wb-" + ++nextInstance;
}

import type {
  PresentationKernelSession,
  WorkbookKernelSession,
} from "@doffi/core";
import type { WordEditorController, WordV3EditorOptions } from "../editors/word/index.js";
import type {
  WorkbookEditorController,
  WorkbookV3EditorOptions,
} from "../editors/workbook/index.js";
import type {
  PresentationEditorController,
  PresentationV3EditorOptions,
} from "../editors/presentation/index.js";
export interface WordV3WorkbenchInstance extends WorkbenchInstance<WordEditorController> {}
export interface WorkbookV3WorkbenchInstance extends WorkbenchInstance<WorkbookEditorController> {
  settled(): Promise<void>;
  flush(): Promise<void>;
  setAgentRuns(ids: readonly string[]): void;
}
export interface PresentationV3WorkbenchInstance extends WorkbenchInstance<PresentationEditorController> {
  settled(): Promise<void>;
  flush(): Promise<void>;
}
export type WordEditorProps = WordV3EditorOptions & {
  readonly className?: string;
  readonly onEditorChange?: (editor: WordEditorController | undefined) => void;
};
export type WorkbookEditorProps = WorkbookV3EditorOptions & {
  readonly session: WorkbookKernelSession;
  readonly className?: string;
  readonly onEditorChange?: (editor: WorkbookEditorController | undefined) => void;
};
export type PresentationEditorProps = PresentationV3EditorOptions & {
  readonly session: PresentationKernelSession;
  readonly className?: string;
  readonly onEditorChange?: (editor: PresentationEditorController | undefined) => void;
};
export type WordWorkbenchProps = Omit<WordV3EditorOptions, "disposeSession"> &
  WorkbenchOptions & {
    /** The host imports authorized DOCX bytes into an isolated current Kernel
     * and returns its ordered body text. No Office codec is bundled in editor. */
    readonly onReadComparisonDocument?: (file: File, signal: AbortSignal) => Promise<string>;
    readonly onWorkbenchChange?: (
      workbench: WordV3WorkbenchInstance | undefined,
    ) => void;
    readonly onEditorChange?: (editor: WordEditorController | undefined) => void;
  };
export type WorkbookWorkbenchProps = Omit<
  WorkbookV3EditorOptions,
  "chrome" | "disposeSession"
> &
  WorkbenchOptions & {
    readonly session: WorkbookKernelSession;
    readonly commentAuthor?: string;
    readonly styleLabels?: readonly string[];
    readonly agentRunIds?: readonly string[];
    readonly onWorkbenchChange?: (
      workbench: WorkbookV3WorkbenchInstance | undefined,
    ) => void;
    readonly onEditorChange?: (editor: WorkbookEditorController | undefined) => void;
  };
export type PresentationWorkbenchProps = Omit<
  PresentationV3EditorOptions,
  "mode" | "thumbnails" | "chrome"
> &
  WorkbenchOptions & {
    readonly session: PresentationKernelSession;
    readonly onWorkbenchChange?: (
      workbench: PresentationV3WorkbenchInstance | undefined,
    ) => void;
    readonly onEditorChange?: (
      editor: PresentationEditorController | undefined,
    ) => void;
  };
