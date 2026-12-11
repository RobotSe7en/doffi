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
  subscribeCommands(listener: (commands: readonly WorkbenchCommandState[]) => void): () => void;
}
export type WorkbenchHostAction = () => void | Promise<unknown>;
export interface WorkbenchHostActions {
  readonly onNew?: WorkbenchHostAction;
  readonly onOpen?: WorkbenchHostAction;
  readonly onOpenFile?: (file: File) => void | Promise<unknown>;
  readonly onExportNative?: WorkbenchHostAction;
  readonly onExportPdf?: WorkbenchHostAction;
  readonly onExportPng?: WorkbenchHostAction;
  readonly onPrint?: WorkbenchHostAction;
  readonly onBack?: WorkbenchHostAction;
  readonly autosave?: { readonly enabled: boolean; readonly disabled?: boolean; onChange(enabled: boolean): void };
  readonly headerExtras?: HTMLElement | (() => HTMLElement);
}
export interface WorkbenchTabSpec {
  readonly id: string;
  readonly label: string;
  readonly keyTip?: string;
  readonly editOnly?: boolean;
  readonly visible?: boolean;
  render(panel: HTMLElement): void;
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
export type WorkbenchContextMenuExtension = (context: { readonly kind: WorkbenchKind; readonly target: Element | null; readonly mode: WorkbenchMode; readonly commands: readonly WorkbenchCommandState[] }) => readonly WorkbenchContextMenuItem[];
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
  readonly element: HTMLElement;
  readonly editor: TEditor;
  readonly ready: Promise<void>;
  setMode(mode: WorkbenchMode): void | Promise<void>;
  setTab(id: string): void;
  update(options: WorkbenchUpdate): void;
  dispose(): void | Promise<void>;
}
let nextInstance = 0;
export function createWorkbenchId(): string { return "doffi-wb-" + ++nextInstance; }
