import { workbookCommentThreads, type WorkbookV3CommentThread, type WorkbookSheetDescriptor, type WorkbookSharedData } from "@doffi/core";
import { autoSum } from "./WorkbookFormulaDialog.js";
import { parseRange } from "./workbook-ranges.js";
import {
  workbookV3SheetMetadata,
  DocumentError,
  workbookFillSeedCount,
  workbookSeriesUnit,
} from "@doffi/core";
import type {
  WorkbookKernelSession,
  WorkbookPasteOptions,
  WorkbookV3FillOptions,
  KernelValue,
} from "@doffi/core";
import { loadWordWebFonts } from "@doffi/render";
import type { FontResolution } from "@doffi/render";
import { mountWorkbookEditor } from "../../editors/workbook/editor.js";
import type { WorkbookEditorController } from "../../editors/workbook/editor.js";
import type {
  WorkbookV3EditorState,
  WorkbookV3ActiveCellSnapshot,
  WorkbookV3FindMatch,
} from "../../editors/workbook/index.js";
import type { WorkbookV3SelectionFormat } from "../../editors/workbook/format-state.js";
import { createWorkbenchCommandRegistry } from "../command-registry.js";
import type {
  WorkbenchCommandRegistry,
  WorkbenchCommandSpec,
  WorkbenchQueueToken,
} from "../command-registry.js";
import type {
  WorkbookWorkbenchProps,
  WorkbookV3WorkbenchInstance,
  WorkbenchMode,
  WorkbenchContextMenuItem,
} from "../contracts.js";
import { officeSizePresets, officeNumberPresets } from "../font-presets.js";
import { workbookNumberCategories } from "./WorkbookFormatDialog.js";
export interface WorkbookRunOptions {
  readonly commitInput?: boolean;
}
export interface WorkbookFormatSnapshot {
  readonly state: WorkbookV3SelectionFormat;
  readonly ranges: ReturnType<WorkbookEditorController["selectionRanges"]>;
  readonly revision: number;
  readonly tab: string;
}
export interface WorkbookAxisSnapshot {
  readonly axis: "row" | "column";
  readonly value: string;
  readonly sheetId: string;
  readonly selection: WorkbookV3EditorState["selection"];
}
export const workbookSelectionKey = (state: WorkbookV3EditorState): string =>
  state.activeSheetId +
  ":" +
  state.address +
  ":" +
  state.selection.to.row +
  ":" +
  state.selection.to.column;
export class WorkbookController implements WorkbookV3WorkbenchInstance {
  readonly editor: WorkbookEditorController;
  readonly ready: Promise<void>;
  readonly registry: WorkbenchCommandRegistry;
  state: WorkbookV3EditorState;
  mode: WorkbenchMode;
  targetMode: WorkbenchMode;
  initialized = false;
  disposed = false;
  private refreshing = false;
  private modeGeneration = 0;
  private preparedHostDepth = 0;
  private cleanup: (() => void)[] = [];
  activeTab = "home";
  activeStyle = 0;
  chosenStyle: number | undefined;
  rowHeight = "20";
  columnWidth = "72";
  filterValue = "";
  sheetName = "";
  agentRuns: readonly string[] = [];
  fillFormat: WorkbookV3FillOptions["format"];
  error: string | null = null;
  missingFonts: Set<string> = new Set<string>();
  fontMessages: readonly string[] = [];
  previewMessages: Set<string> = new Set<string>();
  formatDialog: WorkbookFormatSnapshot | null = null;
  styleDialog: { readonly name?: string } | null = null;
  sheetDialog = false;
  commentPanel: {id?:string;creating?:"classic"|"modern"}|null=null;
  private commentCache?:{source:WorkbookSheetDescriptor["commentThreads"];axes:WorkbookSharedData["axisEdits"];sheetId:string;list:readonly WorkbookV3CommentThread[]};
  comments(): readonly WorkbookV3CommentThread[] {
    const data=this.session.getStyles().workbook, sheetId=this.state.activeSheetId;
    const sheet=data.sheets.find(item=>item.sheetId===sheetId), old=this.commentCache;
    if (old && old.sheetId===sheetId && old.axes===data.axisEdits && old.source===sheet?.commentThreads) return old.list;
    const list=sheet?workbookCommentThreads(sheet,data.axisEdits):[];
    this.commentCache={source:sheet?.commentThreads,axes:data.axisEdits,sheetId,list};
    return list;
  }
  commentAt(row:number=this.state.selection.to.row,column:number=this.state.selection.to.column): WorkbookV3CommentThread|undefined {
    return this.comments().find(t=>t.range && row>=t.range.from.row && row<=t.range.to.row && column>=t.range.from.column && column<=t.range.to.column);
  }
  private async stepComment(direction:number): Promise<void> {
    const list=this.comments(), id=this.commentPanel?.id ?? this.commentAt()?.id, current=list.findIndex(t=>t.id===id);
    const target=list[(current<0 ? direction>0 ? 0:list.length-1 : current+direction+list.length)%list.length];
    if (!target) return;
    this.commentPanel={id:target.id};
    if (target.range) {
      this.editor.select(target.range);
      await this.editor.surface.scrollToCell(target.range.from.row,target.range.from.column);
    }
  }
  printDialog = false;
  zoomDialog = false;
  seriesDialog = false;
  linkDialog: { nodeId?: string } | undefined;
  selectedObject: string | undefined;
  drawingDialog: string | undefined;
  transferDialog: "paste" | "clear" | undefined;
  tableDialog = false;
  rulesDialog: "conditional" | "validation" | undefined;
  formulaDialog: "insert" | "names" | "define" | "use" | undefined;
  dataDialog: "sort" | "filter" | undefined;
  worksheetFilter: import("@doffi/core").WorkbookAutoFilter | null = null;
  axisDialog: WorkbookAxisSnapshot | null = null;
  renameDialog: { readonly sheetId: string; readonly name: string } | null =
    null;
  menu: string | null = null;
  formulaComposing = false;
  formulaFocused = false;
  addressFocused = false;
  formulaText = "";
  addressText = "";
  draft:
    | {
        readonly value: string;
        readonly sheetId: string;
        readonly selection: WorkbookV3EditorState["selection"];
      }
    | undefined;
  cell: WorkbookV3ActiveCellSnapshot | undefined;
  findOpen = false;
  query = "";
  caseSensitive = false;
  wholeCell = false;
  searchIn: "values" | "formulas" = "values";
  searchScope: "sheet" | "workbook" = "sheet";
  replacement = "";
  replaced: number | undefined;
  private replacing = false;
  private searchWork: Promise<void> | undefined;
  matches: readonly WorkbookV3FindMatch[] = [];
  matchIndex = -1;
  searching = false;
  private searchGeneration = 0;
  private searchController: AbortController | undefined;
  private sourceRevision = 0;
  private readGeneration = 0;
  private readKey = "";
  private activeRead: Promise<void> = Promise.resolve();
  private stateKey = "";
  private lastSheetLabel = "";
  private buffer: string | undefined;
  constructor(
    readonly host: HTMLElement,
    readonly session: WorkbookKernelSession,
    readonly config: () => WorkbookWorkbenchProps,
    readonly root: () => HTMLElement | null,
    readonly notify: () => void,
    readonly setTabView: (id: string) => void,
  ) {
    const options = config();
    this.mode = options.mode ?? "edit";
    this.targetMode = this.mode;
    this.agentRuns = options.agentRunIds ?? [];
    const first =
      session
        .getStyles()
        .workbook.sheets.find((sheet) => sheet.sheetId === options.sheetId) ??
      session.getStyles().workbook.sheets[0]!;
    this.state = {
      mode: this.mode,
      canUndo: session.canUndo,
      canRedo: session.canRedo,
      activeSheetId: first.sheetId,
      sheets: session.getStyles().workbook.sheets,
      selection: { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } },
      address: "A1",
      summary: { totalCells: 1, truncated: false },
      editing: false,
      composing: false,
    };
    this.sheetName = first.name;
    this.editor = mountWorkbookEditor(host, session, {
      ...options,
      mode: this.mode,
      chrome: { footer: false, review: false },
      disposeSession: false,
      onOpenHyperlink: (link, sheetId) => this.config().onOpenHyperlink?.(link, sheetId) ?? false,
      onDrawingSelection: nodeId => {
        if (this.disposed) return;
        this.selectedObject = nodeId;
        this.config().onDrawingSelection?.(nodeId);
        this.notify();
      },
      onDrawingProperties: nodeId => {
        if (this.disposed) return;
        this.config().onDrawingProperties?.(nodeId);
        void this.registry.executeCommand("drawing-properties").catch(this.report);
      },
      onRequest: (request) => {
        if (this.disposed) return;
        this.config().onRequest?.(request);
        if (request === "find") this.showFind();
        else
          void this.registry
            .executeCommand(
              request === "hyperlinks" ? "hyperlinks" : request === "format-cells" ? "format-cells" : "print",
            )
            .catch(this.report);
      },
      onSheetChange: (id) => {
        if (this.disposed) return;
        this.sheetChanged();
        this.config().onSheetChange?.(id);
      },
      onDiagnostic: (issue) => {
        if (this.disposed) return;
        this.diagnostic(issue);
        this.config().onDiagnostic?.(issue);
      },
      onFontDiagnostics: (fonts) => {
        if (this.disposed) return;
        this.fontDiagnostics(fonts);
        this.config().onFontDiagnostics?.(fonts);
      },
      onFrame: (info) => this.config().onFrame?.(info),
      onSelectionChange: (selection) =>
        this.config().onSelectionChange?.(selection),
      onError: this.report,
    });
    this.fillFormat = this.editor.defaultFillFormat;
    const specs = this.commandSpecs();
    this.registry = createWorkbenchCommandRegistry(specs, () => ({
      mode: this.mode,
      composing: this.composing,
      selection: true,
      busy: !this.initialized || !!this.config().busy,
    }));
    this.cleanup.push(
      this.registry.subscribeCommands(() => this.refresh()),
      this.editor.subscribe((state) => {
        const previous = this.state;
        if (
          previous.editing &&
          !state.editing &&
          !this.draft &&
          !this.composing
        ) {
          this.readKey = "";
          if (
            this.cell &&
            this.cell.sheetId === state.activeSheetId &&
            this.cell.row === state.selection.to.row &&
            this.cell.column === state.selection.to.column
          )
            this.formulaText =
              this.cell.formula ?? String(this.cell.value ?? "");
        }
        this.state = state;
        if (this.initialized) this.refresh();
      }),
      session.onChange(() => {
        if (this.disposed) return;
        this.sourceRevision++;
        this.previewMessages.clear();
        if (this.replacing) { this.matches = []; this.matchIndex = -1; }
        else this.clearMatches();
        this.readActive();
        this.refresh();
      }),
    );
    const inputTarget = (target: EventTarget | null): boolean =>
      !!(target as HTMLElement | null)?.closest?.(
        "input,textarea,select,button,[contenteditable=true]",
      );
    const paste = (event: ClipboardEvent): void => {
      if (
        this.disposed ||
        !this.registry.queue.pending ||
        this.mode !== "edit" ||
        this.editor.floatingEditor ||
        inputTarget(event.target)
      )
        return;
      const text = event.clipboardData?.getData("text/plain");
      if (text === undefined) return;
      event.preventDefault();
      event.stopPropagation();
      const html = event.clipboardData?.getData("text/html");
      void this.run(() => this.editor.paste(text, {}, html)).catch(this.report);
    };
    const copied = (event: ClipboardEvent): void => {
      if (event.defaultPrevented && event.clipboardData) {
        this.buffer = event.clipboardData.getData("text/plain");
        this.refresh();
      }
    };
    host.addEventListener("compositionstart", this.refresh);
    host.addEventListener("compositionend", this.refresh);
    host.addEventListener("paste", paste, true);
    host.addEventListener("copy", copied);
    host.addEventListener("cut", copied);
    this.cleanup.push(() => {
      host.removeEventListener("compositionstart", this.refresh);
      host.removeEventListener("compositionend", this.refresh);
      host.removeEventListener("paste", paste, true);
      host.removeEventListener("copy", copied);
      host.removeEventListener("cut", copied);
    });
    this.ready = this.editor.ready.then(async () => {
      if (this.disposed) return;
      await this.editor.clipboardReady();
      if (this.disposed) return;
      this.initialized = true;
      this.refresh();
      await this.projection();
    });
  }
  get element(): HTMLElement | null {
    return this.root();
  }
  get composing(): boolean {
    return this.formulaComposing || !!this.editor?.floatingEditor?.isComposing;
  }
  report = (error: unknown): void => {
    if (this.disposed) return;
    this.error = error instanceof Error ? error.message : String(error);
    this.notify();
    this.config().onError?.(error);
  };
  refresh = (): void => {
    if (this.disposed || this.refreshing) return;
    this.refreshing = true;
    try {
      if (this.initialized) {
        this.state = this.editor.getState();
        this.mode = this.state.mode;
      }
      const key = workbookSelectionKey(this.state);
      if (this.stateKey !== key) {
        this.stateKey = key;
        this.chosenStyle = undefined;
        this.editor?.previewFormat(undefined);
      }
      const sheet = this.state.sheets.find(
        (s) => s.sheetId === this.state.activeSheetId,
      );
      const sheetLabel = this.state.activeSheetId + ":" + sheet?.name;
      if (this.lastSheetLabel !== sheetLabel) {
        this.lastSheetLabel = sheetLabel;
        this.sheetName = sheet?.name ?? "";
      }
      if (!this.addressFocused) this.addressText = this.state.address;
      if (
        this.state.editing &&
        this.state.formulaInput !== undefined &&
        !this.formulaComposing
      ) {
        this.formulaText = this.state.formulaInput;
        if (this.draft)
          this.draft = { ...this.draft, value: this.state.formulaInput };
      }
      this.registry?.refresh();
      this.readActive();
      this.notify();
    } finally {
      this.refreshing = false;
    }
  };
  private projection(): Promise<void> {
    return new Promise((resolve) =>
      this.host.ownerDocument.defaultView!.setTimeout(resolve, 0),
    );
  }
  commands(): ReturnType<WorkbenchCommandRegistry["commands"]> {
    return this.registry.commands();
  }
  subscribeCommands(
    listener: Parameters<WorkbenchCommandRegistry["subscribeCommands"]>[0],
  ): () => void {
    return this.registry.subscribeCommands(listener);
  }
  async executeCommand(id: string): Promise<void> {
    await this.registry.executeCommand(id);
    await this.projection();
  }
  setTab(id: string): void {
    this.activeTab = id;
    this.setTabView(id);
    this.notify();
  }
  async applyMode(next: WorkbenchMode, notify: boolean): Promise<void> {
    if (next !== "readonly" && next !== "edit")
      throw new DocumentError("InvalidOperation", "未知工作台模式。");
    if (this.disposed)
      throw new DocumentError("InvalidOperation", "工作台已卸载。");
    if (next === this.targetMode) return;
    if (this.composing)
      throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    this.targetMode = next;
    const generation = ++this.modeGeneration;
    try {
      await this.run(() => {
        if (generation !== this.modeGeneration) return;
        this.editor.setMode(next);
        this.mode = next;
        if (notify) this.config().onModeChange?.(next);
      });
    } catch (error) {
      if (generation === this.modeGeneration) this.targetMode = this.mode;
      throw error;
    }
  }
  async setMode(next: WorkbenchMode): Promise<void> {
    await this.applyMode(next, true);
    await this.projection();
  }
  async flush(): Promise<void> {
    await this.ready;
    if (this.preparedHostDepth) await this.prepare();
    else await this.run(async () => {});
  }
  async settled(): Promise<void> {
    await this.ready;
    for (;;) {
      if (!this.preparedHostDepth) await this.registry.queue.settled();
      await this.editor.settled();
      await this.editor.clipboardReady();
      await this.searchWork;
      const reading = this.activeRead;
      await reading;
      await this.projection();
      if (
        reading === this.activeRead &&
        (this.preparedHostDepth || !this.registry.queue.pending)
      )
        return;
    }
  }
  setAgentRuns(ids: readonly string[]): void {
    if (this.disposed) return;
    this.agentRuns = Array.from(new Set(ids.filter(Boolean)));
    this.notify();
  }
  async dispose(): Promise<void> {
    if (this.disposed) return;
    this.disposed = true;
    this.registry.dispose();
    this.cleanup.splice(0).forEach((off) => off());
    this.readGeneration++;
    this.stopSearch();
    this.buffer = undefined;
    this.editor.previewFormat(undefined);
    await this.editor.dispose();
  }
  async prepare(
    token?: WorkbenchQueueToken,
    options?: WorkbookRunOptions,
  ): Promise<void> {
    token?.assertCurrent();
    if (this.disposed || this.composing)
      throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    await this.editor.settled();
    token?.assertCurrent();
    if (this.disposed || this.composing)
      throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    if (options?.commitInput !== false) await this.commitDraft();
    await this.editor.settled();
    await this.editor.clipboardReady();
    token?.assertCurrent();
    if (this.disposed || this.composing)
      throw new DocumentError("InvalidOperation", "工作台上下文已失效。");
  }
  async perform<T>(
    action: () => Promise<T> | T,
    token?: WorkbenchQueueToken,
    options?: WorkbookRunOptions,
  ): Promise<T> {
    await this.prepare(token, options);
    if (this.disposed)
      throw new DocumentError("InvalidOperation", "工作台已卸载。");
    const result = await action();
    await this.editor.settled();
    await this.editor.clipboardReady();
    token?.assertCurrent();
    this.refresh();
    return result;
  }
  run = <T>(
    action: () => Promise<T> | T,
    options?: WorkbookRunOptions,
  ): Promise<T> => {
    if (this.disposed || this.composing)
      return Promise.reject(
        new DocumentError("InvalidOperation", "请先完成当前输入。"),
      );
    return this.registry.queue
      .run((token) => this.perform(action, token, options))
      .finally(this.refresh);
  };
  async loadFonts(properties: Readonly<Record<string, string>>): Promise<void> {
    const requested = Object.entries(properties)
      .filter(
        ([key]) =>
          key === "font-family" ||
          (key.startsWith("--office-font-") &&
            ["ascii", "h-ansi", "east-asia", "complex-script"].some(
              (role) => key === "--office-font-" + role,
            )),
      )
      .map(([, value]) =>
        value
          .split(",")[0]!
          .trim()
          .replace(/^['"]|['"]$/g, ""),
      );
    if (requested.length)
      await loadWordWebFonts(
        this.host.ownerDocument,
        this.config().fonts ?? [],
        new Set(requested.map((name) => name.toLowerCase())),
      );
    if (this.disposed)
      throw new DocumentError("InvalidOperation", "工作台已卸载。");
  }
  async apply(
    properties: Readonly<Record<string, string>>,
    numberFormatCode?: string,
  ): Promise<void> {
    await this.loadFonts(properties);
    await this.editor.formatSelection(
      properties,
      numberFormatCode === undefined ? {} : { numberFormatCode },
    );
  }
  openFormat = (tab = "数字"): void => {
    this.formatDialog = {
      state: this.state.format ?? { properties: {}, mixed: [] },
      ranges: this.editor.selectionRanges(),
      revision: this.session.previewRevision,
      tab,
    };
    this.notify();
  };
  openStyles = (name?: string): void => {
    this.styleDialog = name ? { name } : {};
    this.notify();
  };
  items(ids: readonly string[]): readonly WorkbenchContextMenuItem[] {
    return ids.map((id) => ({
      ...this.commands().find((command) => command.id === id)!,
      run: () => this.executeCommand(id),
    }));
  }
  async paste(options: WorkbookPasteOptions = {}): Promise<void> {
    const clipboard = this.host.ownerDocument.defaultView?.navigator.clipboard;
    let text: string | undefined, html: string | undefined;
    if (clipboard?.read) {
      try {
        const items = await clipboard.read();
        const item = items.find(entry => entry.types.includes("text/plain") || entry.types.includes("text/html"));
        if (item?.types.includes("text/plain")) text = await (await item.getType("text/plain")).text();
        if (item?.types.includes("text/html")) html = await (await item.getType("text/html")).text();
      } catch { /* The browser may only allow plain-text reads. */ }
    }
    if (text === undefined && !html) {
      try { text = await clipboard?.readText(); } catch { /* Bounded local fallback on LAN. */ }
    }
    if (this.disposed) throw new DocumentError("InvalidOperation", "工作台已卸载。");
    if (!html && (text === undefined || text === "" && this.buffer !== undefined)) text = this.buffer;
    if (text === undefined && !html) throw new DocumentError("UnsupportedFeature", "浏览器不允许读取系统剪贴板，请使用 Ctrl/⌘+V。");
    const limit = 64 * 1024 * 1024;
    if (text && (text.length > limit || text.length * 3 > limit && new TextEncoder().encode(text).byteLength > limit))
      throw new DocumentError("ResourceLimitExceeded", "剪贴板内容超过 64 MiB。");
    await this.editor.paste(text ?? "", options, html);
  }
  private commandSpecs(): WorkbenchCommandSpec[] {
    const editor = this.editor,
      session = this.session,
      document = this.host.ownerDocument,
      state = (): WorkbookV3EditorState => this.state,
      format = (): WorkbookV3SelectionFormat | undefined => this.state.format,
      structural = (): boolean => !state().editing,
      structureReason = (): string =>
        state().editing ? "请先完成或取消单元格编辑" : "当前选区不可用",
      specs: WorkbenchCommandSpec[] = [];
    const add = (
        id: string,
        label: string,
        action: () => unknown | Promise<unknown>,
        editing = true,
        enabled?: () => boolean,
        reason?: () => string,
      ): void => {
        specs.push({
          id,
          label,
          editing,
          ...(enabled ? { enabled } : {}),
          ...(reason ? { reason } : {}),
          run: () => this.perform(action),
        });
      },
      whole = (
        id: string,
        label: string,
        action: () => unknown | Promise<unknown>,
        enabled: () => boolean = () => true,
      ): void =>
        add(
          id,
          label,
          action,
          true,
          () => structural() && enabled(),
          structureReason,
        );
    const hostAction = (
      key:
        | "onNew"
        | "onOpen"
        | "onExportNative"
        | "onExportPdf"
        | "onExportPng"
        | "onPrint",
    ) => this.config().hostActions?.[key];
    for (const [id, label, key] of [
      ["new", "新建工作簿", "onNew"],
      ["export-native", "导出 XLSX", "onExportNative"],
      ["export-pdf", "导出 PDF", "onExportPdf"],
      ["export-png", "导出 PNG", "onExportPng"],
    ] as const)
      add(
        id,
        label,
        async () => {
          this.preparedHostDepth++;
          try {
            await hostAction(key)?.();
          } finally {
            this.preparedHostDepth--;
          }
        },
        false,
        () => !!hostAction(key),
        () => "宿主未配置此文件操作",
      );
    specs.push({
      id: "open",
      label: "打开 XLSX",
      immediate: true,
      enabled: () =>
        !!this.config().hostActions?.onOpen ||
        !!this.config().hostActions?.onOpenFile,
      reason: () => "宿主未配置此文件操作",
      run: () => {
        if (this.config().hostActions?.onOpen)
          return this.config().hostActions?.onOpen?.();
        this.root()
          ?.querySelector<HTMLInputElement>("[data-workbook-open-file]")
          ?.click();
      },
    });
    specs.push({
      id: "print",
      label: "打印预览",
      immediate: true,
      enabled: () => !!hostAction("onPrint"),
      reason: () => "宿主未配置打印操作",
      run: () => hostAction("onPrint")?.(),
    });
    add(
      "undo",
      "撤销",
      () => editor.undo(),
      true,
      () => state().canUndo,
    );
    add(
      "redo",
      "重做",
      () => editor.redo(),
      true,
      () => state().canRedo,
    );
    const writeClipboard = async (text: string): Promise<void> => {
      if (this.disposed) return;
      const view = document.defaultView;
      if (view?.navigator.clipboard?.write && view.ClipboardItem && editor.clipboardHTML) {
        try {
          await view.navigator.clipboard.write([new view.ClipboardItem({
            "text/plain": new view.Blob([text], { type: "text/plain" }),
            "text/html": new view.Blob([editor.clipboardHTML], { type: "text/html" }),
          })]);
          return;
        } catch { /* Restricted browsers may only permit plain text. */ }
      }
      try {
        if (document.defaultView?.navigator.clipboard?.writeText) {
          await document.defaultView.navigator.clipboard.writeText(text);
          return;
        }
      } catch {
        /* bounded session clipboard on LAN */
      }
      if (this.disposed) return;
      const field = document.createElement("textarea"),
        focused = (
          this.root()?.getRootNode() as Document | ShadowRoot | undefined
        )?.activeElement as HTMLElement | null;
      field.value = text;
      field.style.cssText = "position:fixed;left:-10000px;top:0";
      document.body.append(field);
      try {
        field.select();
        document.execCommand("copy");
      } finally {
        field.remove();
        focused?.focus({ preventScroll: true });
      }
    };
    add(
      "copy",
      "复制",
      async () => {
        this.buffer = await editor.copySelection();
        await writeClipboard(this.buffer);
      },
      false,
    );
    add("cut", "剪切", async () => {
      this.buffer = await editor.cutSelection();
      await writeClipboard(this.buffer);
    });
    const canPaste = () => this.buffer !== undefined || !!document.defaultView?.navigator.clipboard?.readText;
    add("paste", "粘贴", () => this.paste(), true, canPaste, () => "请先复制单元格，或使用 Ctrl/⌘+V 粘贴外部内容");
    add("paste-values", "粘贴值", () => this.paste({ mode: "values" }), true, canPaste);
    add("paste-formats", "粘贴格式", () => this.paste({ mode: "formats" }), true, canPaste);
    add("paste-special", "选择性粘贴…", () => { this.transferDialog = "paste"; this.notify(); }, true, canPaste);
    whole("clear-special", "清除选项…", () => { this.transferDialog = "clear"; this.notify(); });
    whole("clear-comments", "清除批注和备注", () => editor.clearSelection({ comments: true }));
    whole(
      "apply-style",
      "应用样式",
      () => editor.applyStyleToSelection(this.chosenStyle ?? this.activeStyle),
      () =>
        session.getStyles().workbook.styles.length > 0 &&
        state().summary.totalCells <= 1024,
    );
    whole(
      "merge",
      "合并单元格",
      () => editor.mergeSelection(),
      () => state().summary.totalCells > 1,
    );
    whole("unmerge", "取消合并", () => editor.unmergeSelection());
    whole("insert-row", "插入行", () => editor.insertRows());
    whole("delete-row", "删除行", () => editor.deleteRows());
    whole("insert-column", "插入列", () => editor.insertColumns());
    whole("delete-column", "删除列", () => editor.deleteColumns());
    const axisValue = (value: string, axis: "row" | "column"): number => {
      const size = Number(value);
      if (
        !value.trim() ||
        !Number.isFinite(size) ||
        size < 0 ||
        size > (axis === "row" ? 409 / 0.75 : 1785)
      )
        throw new DocumentError(
          "InvalidOperation",
          "请输入有效的" + (axis === "row" ? "行高" : "列宽") + "。",
        );
      return size;
    };
    whole("row-height", "设置行高", () =>
      editor.setSelectedAxisSize("row", axisValue(this.rowHeight, "row")),
    );
    whole("column-width", "设置列宽", () =>
      editor.setSelectedAxisSize(
        "column",
        axisValue(this.columnWidth, "column"),
      ),
    );
    whole("row-height-dialog", "设置行高…", () =>
      this.openAxis("row", this.rowHeight),
    );
    whole("column-width-dialog", "设置列宽…", () =>
      this.openAxis("column", this.columnWidth),
    );
    whole(
      "sort-ascending",
      "升序排序",
      () => editor.sortSelection(false),
      () => state().selection.from.row !== state().selection.to.row,
    );
    whole(
      "sort-descending",
      "降序排序",
      () => editor.sortSelection(true),
      () => state().selection.from.row !== state().selection.to.row,
    );
    whole("drawing-properties", "设置对象格式", () => { this.drawingDialog = this.selectedObject; this.notify(); }, () => !!this.selectedObject);
    for (const [layer, label] of [["front", "置于顶层"], ["back", "置于底层"], ["forward", "上移一层"], ["backward", "下移一层"]] as const)
      whole("drawing-" + layer, label, () => this.session.editDrawing(this.state.activeSheetId, { nodeId: this.selectedObject!, layer }), () => !!this.selectedObject);
    add("hyperlinks", "链接", () => { this.linkDialog = this.selectedObject ? { nodeId: this.selectedObject } : {}; this.notify(); }, false);
    add("open-hyperlink", "打开链接", () => editor.followHyperlink(this.selectedObject), false, () => !!this.config().onOpenHyperlink);
    whole("tables", "表格", () => { this.tableDialog = true; this.notify(); });
    whole("rules", "数据验证", () => { this.rulesDialog = "validation"; this.notify(); });
    whole("validation", "管理数据验证", () => { this.rulesDialog = "validation"; this.notify(); });
    whole("conditional", "条件格式", () => { this.rulesDialog = "conditional"; this.notify(); });
    whole("insert-function", "插入函数", () => { this.formulaDialog = "insert"; this.notify(); });
    whole("auto-sum", "自动求和", () => autoSum(this));
    whole("names", "名称管理器", () => { this.formulaDialog = "names"; this.notify(); });
    whole("define-name", "定义名称", () => { this.formulaDialog = "define"; this.notify(); });
    whole("use-name", "在公式中使用", () => { this.formulaDialog = "use"; this.notify(); });
    whole("recalculate", "立即计算", () => session.recalculate());
    whole("recalculate-sheet", "计算工作表", () => session.recalculate(state().activeSheetId));
    whole("sort-settings", "自定义排序…", () => { this.dataDialog = "sort"; this.notify(); });
    whole("filter-settings", "条件筛选…", async () => {
      const sheet = state().sheets.find(item => item.sheetId === state().activeSheetId)!;
      const record = await session.readFilterState(sheet.sheetId);
      this.worksheetFilter = record ? record.state.autoFilter : workbookV3SheetMetadata(sheet).autoFilter ?? null;
      this.dataDialog = "filter";
      this.notify();
    });
    whole("reapply-filter", "重新应用筛选", () => session.reapplyFilter(state().activeSheetId));
    whole("filter", "按活动列筛选", () =>
      this.filterValue === ""
        ? editor.filterByActiveColumn()
        : editor.filterByActiveColumn(this.filterValue),
    );
    whole("clear-filter", "清除筛选", () => editor.clearActiveFilter());
    whole("freeze", "冻结窗格", () => editor.setFreezeAtActiveCell());
    whole("unfreeze", "取消冻结", () => editor.clearFreeze());
    whole("add-sheet", "新增工作表", () => editor.addSheet());
    whole(
      "rename-sheet",
      "重命名工作表",
      () => editor.renameSheet(this.sheetName),
      () =>
        !!this.sheetName.trim() &&
        this.sheetName !==
          state().sheets.find((s) => s.sheetId === state().activeSheetId)?.name,
    );
    whole("rename-sheet-dialog", "重命名工作表…", () => {
      this.renameDialog = {
        sheetId: state().activeSheetId,
        name:
          state().sheets.find((s) => s.sheetId === state().activeSheetId)
            ?.name ?? "",
      };
      this.notify();
    });
    whole(
      "delete-sheet",
      "删除工作表",
      () => editor.deleteSheet(),
      () => state().sheets.length > 1,
    );
    add("zoom", "缩放", () => { this.zoomDialog = true; this.notify(); }, false);
    whole("print-settings","页面设置",()=>{this.printDialog=true;this.notify();});
    add("preview","普通",async()=>{
      this.commentPanel=null;
      this.findOpen=false;
      this.editor.previewFormat(undefined);
      const {row,column}=this.state.selection.to;
      await this.editor.surface.scrollToCell(row,column);
      this.focusGrid();
    },false);
    add("zoom100", "100%", () => { editor.surface.setZoom(1); this.notify(); }, false);
    add("comments","显示批注",()=>{
      const current=this.commentAt() ?? this.comments()[0];
      this.commentPanel=this.commentPanel ? null : current ? {id:current.id}:{};
    },false);
    add("newComment","新建批注",()=>{this.commentPanel={creating:"modern"};});
    add("newNote","新建备注",()=>{this.commentPanel={creating:"classic"};});
    add("prevComment","上一条批注",()=>this.stepComment(-1),false,()=>!!this.comments().length);
    add("nextComment","下一条批注",()=>this.stepComment(1),false,()=>!!this.comments().length);
    add("deleteComment","删除批注",async()=>{
      const t=this.commentAt();
      if (t) await this.session.editComment(this.state.activeSheetId,{kind:"delete",id:t.id,version:t.version});
    },true,()=>!!this.commentAt());
    add("find", "查找", () => this.showFind(), false);
    {
      const editable = (): boolean =>
          !state().editing && state().summary.totalCells <= 1024,
        reason = (): string =>
          state().editing
            ? "请先完成或取消单元格编辑。"
            : `选区共 ${state().summary.totalCells} 格，格式操作最多同步处理 1024 格，请缩小选区。`;
      const add = (
        id: string,
        label: string,
        action: () => Promise<unknown> | unknown,
        active?: () => boolean | "mixed" | undefined,
        enabled: () => boolean = editable,
      ): void => {
        specs.push({
          id,
          label,
          editing: true,
          enabled,
          reason,
          ...(active ? { active } : {}),
          run: () => this.perform(action),
        });
      };
      const active = (
          key: "bold" | "italic" | "strike" | "wrap",
        ): boolean | "mixed" =>
          format()?.mixed.includes(key) ? "mixed" : !!format()?.[key],
        apply = (
          properties: Readonly<Record<string, string>>,
          code?: string,
        ): Promise<void> => this.apply(properties, code),
        toggle = (
          key: "bold" | "italic" | "strike" | "wrap",
          property: string,
          on: string,
          off: string,
        ): Promise<void> => apply({ [property]: format()?.[key] ? off : on }),
        openFormat = this.openFormat,
        openStyles = this.openStyles;
      for (const [id, label, key, property, on, off] of [
        ["bold", "加粗", "bold", "font-weight", "bold", "normal"],
        ["italic", "斜体", "italic", "font-style", "italic", "normal"],
        ["strike", "删除线", "strike", "--office-font-strike", "true", "false"],
        [
          "wrap-text",
          "自动换行",
          "wrap",
          "--office-cell-wrap",
          "true",
          "false",
        ],
      ] as const)
        add(
          id,
          label,
          () => toggle(key, property, on, off),
          () => active(key),
        );
      add(
        "underline",
        "下划线",
        () =>
          apply({
            "--office-font-underline":
              format()?.underline && format()?.underline !== "none"
                ? "none"
                : "single",
          }),
        () =>
          format()?.mixed.includes("underline")
            ? "mixed"
            : !!format()?.underline && format()?.underline !== "none",
      );
      for (const [kind, label] of [
        ["single", "单下划线"],
        ["double", "双下划线"],
        ["singleAccounting", "会计单下划线"],
        ["doubleAccounting", "会计双下划线"],
        ["none", "无下划线"],
      ])
        add("underline-" + kind, label!, () =>
          apply({ "--office-font-underline": kind! }),
        );
      for (const [id, label, direction] of [
        ["font-grow", "增大字号", 1],
        ["font-shrink", "减小字号", -1],
      ] as const)
        add(id, label, () => {
          const current = format()?.fontSize ?? 11,
            presets = officeSizePresets.workbook,
            next =
              current > 72
                ? direction > 0
                  ? Math.min(409, Math.floor(current / 10) * 10 + 10)
                  : Math.max(72, Math.ceil(current / 10) * 10 - 10)
                : direction > 0
                  ? (presets.find((size) => size > current) ??
                    Math.min(409, current + 0.5))
                  : ([...presets].reverse().find((size) => size < current) ??
                    Math.max(1, current - 0.5));
          return apply({ "font-size": next + "pt" });
        });
      add("font-family", "字体", () => openFormat("字体"));
      add("font-size", "字号", () => openFormat("字体"));
      add("font-color", "字体颜色", () => openFormat("字体"));
      add("fill-color", "填充颜色", () => openFormat("填充"));
      for (const tab of ["数字", "对齐", "字体", "边框", "填充"])
        add("format-" + tab, "设置单元格格式 · " + tab, () => openFormat(tab));
      add("format-cells", "设置单元格格式…", () => openFormat());
      add(
        "sheet-manager",
        "工作表管理…",
        () =>
          (() => {
            this.sheetDialog = true;
            this.notify();
          })(),
        undefined,
        () => !state().editing,
      );
      for (const [value, label] of [
        ["top", "顶端对齐"],
        ["center", "垂直居中"],
        ["bottom", "底端对齐"],
      ])
        add(
          "vertical-" + value,
          label!,
          () => apply({ "--office-cell-vertical": value! }),
          () =>
            format()?.mixed.includes("vertical")
              ? "mixed"
              : format()?.vertical === value,
        );
      for (const [value, label] of [
        ["left", "左对齐"],
        ["center", "居中对齐"],
        ["right", "右对齐"],
      ])
        add(
          "align-" + value,
          label!,
          () => apply({ "--office-cell-horizontal": value! }),
          () =>
            format()?.mixed.includes("horizontal")
              ? "mixed"
              : format()?.horizontal === value,
        );
      add("indent-less", "减少缩进", () =>
        apply({
          "--office-cell-indent": String(
            Math.max(0, (format()?.indent ?? 0) - 1),
          ),
        }),
      );
      add("indent-more", "增加缩进", () =>
        apply({
          "--office-cell-indent": String(
            Math.min(250, (format()?.indent ?? 0) + 1),
          ),
        }),
      );
      for (const [id, label, value] of [
        ["rotate-up", "向上旋转文字", "90"],
        ["rotate-down", "向下旋转文字", "180"],
        ["rotate-counterclockwise", "逆时针倾斜文字", "45"],
        ["rotate-clockwise", "顺时针倾斜文字", "135"],
        ["text-vertical", "竖排文字", "255"],
        ["text-horizontal", "横排文字", "0"],
      ])
        add(id!, label!, () =>
          apply({ "--office-cell-text-rotation": value! }),
        );
      add(
        "merge-clear",
        "合并并清除覆盖内容",
        () => editor.mergeSelection({ coveredContent: "clear" }),
        undefined,
        () => editable() && state().summary.totalCells > 1,
      );
      add(
        "merge-center",
        "合并后居中",
        () => editor.mergeSelection({ center: true }),
        undefined,
        () => editable() && state().summary.totalCells > 1,
      );
      for (const [side, label] of [
        ["bottom", "下框线"],
        ["top", "上框线"],
        ["left", "左框线"],
        ["right", "右框线"],
        ["none", "无框线"],
        ["all", "所有框线"],
        ["outside", "外侧框线"],
        ["thick", "粗外侧框线"],
        ["diagonal", "斜框线"],
      ] as const)
        add("border-" + side, label, () =>
          editor.formatSelection(
            {},
            { borderPreset: side === "thick" ? "thickOutside" : side },
          ),
        );
      const numberCodes = [
        "General",
        "0.00",
        "¥#,##0.00",
        workbookNumberCategories[3]![1],
        "yyyy/m/d",
        'yyyy"年"m"月"d"日"',
        "h:mm:ss",
        "0.00%",
        "# ?/?",
        "0.00E+00",
        "@",
      ];
      officeNumberPresets.forEach(([label, id], index) =>
        add(id, label, () => apply({}, numberCodes[index])),
      );
      add("number-comma", "千位分隔样式", () => apply({}, "#,##0.00"));
      add("decimal-increase", "增加小数位数", () => editor.adjustDecimals(1));
      add("decimal-decrease", "减少小数位数", () => editor.adjustDecimals(-1));
      add("named-style-new", "新建命名单元格样式…", () => openStyles());
      add(
        "named-style-menu",
        "命名单元格样式",
        () => openStyles(),
        undefined,
        () => !state().editing,
      );
      for (const axis of ["row", "column"] as const)
        for (const hidden of [true, false])
          add(
            (hidden ? "hide-" : "unhide-") + axis,
            (hidden ? "隐藏" : "取消隐藏") + (axis === "row" ? "行" : "列"),
            () => editor.setSelectedAxisHidden(axis, hidden),
            undefined,
            () =>
              !state().editing &&
              Math.abs(
                state().selection.to[axis] - state().selection.from[axis],
              ) < 250000,
          );
      for (const axis of ["row", "column"] as const)
        for (const source of ["before", "after", "none"] as const)
          add(
            "insert-" + axis + "-" + source,
            "插入" +
              (axis === "row" ? "行" : "列") +
              " · " +
              {
                before: "采用前方格式",
                after: "采用后方格式",
                none: "清除格式",
              }[source],
            () =>
              axis === "row"
                ? editor.insertRows(undefined, undefined, {
                    formatSource: source,
                  })
                : editor.insertColumns(undefined, undefined, {
                    formatSource: source,
                  }),
            undefined,
            () => !state().editing,
          );
      const fill = async (
        direction: "down" | "right" | "up" | "left",
        mode: "copy" | "series" = "copy",
      ): Promise<void> => {
        const target = editor.selectionRanges()[0]!,
          axis = direction === "down" || direction === "up" ? "row" : "column",
          reverse = direction === "up" || direction === "left",
          metadata = session
            .getStyles()
            .workbook.sheets.find((sheet) => sheet.sheetId === target.sheetId)!
            .metadata as unknown as {
            merges?: readonly import("@doffi/core").WorkbookRange[];
          },
          merges = metadata?.merges ?? [];
        let seed = { from: { ...target.from }, to: { ...target.to } };
        if (mode === "series") {
          if (target.to[axis] <= target.from[axis])
            throw new DocumentError(
              "InvalidOperation",
              "数列填充至少需要两个逻辑位置。",
            );
          seed.to[axis] =
            target.from[axis] +
            workbookSeriesUnit(target, merges, axis) * 2 -
            1;
        } else if (reverse) {
          const mirrored = { from: { ...target.from }, to: { ...target.to } };
          const reflected = {
              from: { ...target.from, [axis]: -target.to[axis] },
              to: { ...target.to, [axis]: -target.from[axis] },
            },
            reflectedMerges = merges.map((merge) => ({
              from: { ...merge.from, [axis]: -merge.to[axis] },
              to: { ...merge.to, [axis]: -merge.from[axis] },
            }));
          mirrored.from[axis] =
            target.to[axis] -
            workbookFillSeedCount(reflected, reflectedMerges, axis) +
            1;
          seed = mirrored;
        } else
          seed.to[axis] =
            target.from[axis] + workbookFillSeedCount(target, merges, axis) - 1;
        await editor.fill(seed, target, {
          mode,
          axis,
          format: this.fillFormat,
        });
      };
      for (const [direction, label] of [
        ["down", "向下填充"],
        ["right", "向右填充"],
        ["up", "向上填充"],
        ["left", "向左填充"],
      ] as const)
        add(
          "fill-" + direction,
          label,
          () => fill(direction),
          undefined,
          () =>
            !state().editing &&
            state().summary.totalCells > 1 &&
            state().summary.totalCells <= 250000,
        );
      add(
        "fill-series",
        "数列填充…",
        () => {
          this.seriesDialog = true;
          this.notify();
        },
        undefined,
        () =>
          !state().editing &&
          state().summary.totalCells > 1 &&
          state().summary.totalCells <= 250000,
      );
      add(
        "fill-menu",
        "填充",
        () => {
          this.menu = "填充";
          this.notify();
        },
        undefined,
        () => !state().editing,
      );
      for (const [mode, label] of [
        ["all", "全部清除"],
        ["contents", "清除内容"],
        ["formats", "清除格式"],
      ] as const)
        add(
          "clear-" + mode,
          label,
          () => editor.clearSelection(mode),
          undefined,
          () => !state().editing && state().summary.totalCells <= 250000,
        );
    }
    return specs;
  }
  setFormula(value: string): void {
    this.formulaText = value;
    this.draft = {
      value,
      sheetId: this.state.activeSheetId,
      selection: this.editor.selection,
    };
    if (!this.composing) this.editor.floatingEditor?.setValue(value);
    this.refresh();
  }
  async commitDraft(): Promise<void> {
    if (this.composing)
      throw new DocumentError("InvalidOperation", "请先完成当前输入。");
    const saved = this.draft;
    if (!saved) {
      await this.editor.floatingEditor?.commit();
      return;
    }
    if (saved.sheetId !== this.editor.getState().activeSheetId)
      throw new DocumentError("RevisionConflict", "公式草稿所在工作表已切换。");
    this.draft = undefined;
    const previous = this.editor.selection;
    if (
      !this.editor.floatingEditor &&
      (previous.to.row !== saved.selection.to.row ||
        previous.to.column !== saved.selection.to.column)
    )
      this.editor.select(saved.selection);
    const current = this.editor.selection;
    try {
      await this.editor.commitFormulaInput(saved.value);
    } catch (error) {
      if (!this.draft) this.draft = saved;
      throw error;
    } finally {
      if (
        !this.disposed &&
        this.editor.selection === current &&
        previous !== current
      )
        this.editor.select(previous);
    }
    this.formulaFocused = false;
  }
  commitFormula(): void {
    if (this.composing) return;
    const key = workbookSelectionKey(this.editor.getState());
    void this.run(
      async () => {
        await this.commitDraft();
        if (key === workbookSelectionKey(this.editor.getState()))
          this.focusGrid();
      },
      { commitInput: false },
    ).catch(this.report);
  }
  cancelDraft(): void {
    if (this.composing) return;
    this.draft = undefined;
    this.editor.cancelEdit();
    this.formulaText = this.cell?.formula ?? String(this.cell?.value ?? "");
    this.formulaFocused = false;
    this.focusGrid();
    this.refresh();
  }
  focusGrid(): void {
    if (!this.disposed)
      this.editor.surface.element.focus({ preventScroll: true });
  }
  navigate(address: string): void {
    void this.run(async () => {
      const { from, to } = parseRange(address);
      this.editor.select({ from, to });
      await this.editor.surface.scrollToCell(to.row, to.column);
      await this.editor.clipboardReady();
      this.addressFocused = false;
      this.addressText = this.editor.getState().address;
      this.focusGrid();
    }).catch(this.report);
  }
  private readActive(): void {
    if (!this.initialized || this.disposed) return;
    const key = workbookSelectionKey(this.state) + ":" + this.sourceRevision;
    if (key === this.readKey) return;
    this.readKey = key;
    const generation = ++this.readGeneration;
    this.activeRead = this.editor
      .readActiveCell()
      .then((cell) => {
        if (
          this.disposed ||
          generation !== this.readGeneration ||
          cell.sheetId !== this.state.activeSheetId ||
          cell.row !== this.state.selection.to.row ||
          cell.column !== this.state.selection.to.column
        )
          return;
        this.cell = cell;
        this.activeStyle = cell.styleId ?? 0;
        if (
          !this.formulaFocused &&
          !this.composing &&
          !this.editor.floatingEditor &&
          !this.draft
        )
          this.formulaText = cell.formula ?? String(cell.value ?? "");
        this.notify();
      })
      .catch((error) => {
        if (!this.disposed && generation === this.readGeneration)
          this.report(error);
      });
  }
  private sheetChanged(): void {
    this.previewMessages.clear();
    this.fontMessages = [];
    this.readGeneration++;
    this.readKey = "";
    this.draft = undefined;
    this.cell = undefined;
    this.formulaText = "";
    this.sheetName = "";
    if (this.searchScope !== "workbook") this.clearMatches();
    this.notify();
  }
  diagnostic(issue: { readonly reason: string }): void {
    const labels: Readonly<Record<string, string>> = {
      "reference-error": "部分图表引用已失效。",
      "unresolved-reference": "部分图表引用暂时无法解析。",
      "non-scalar-label": "部分图表标签没有可显示的单一值。",
      "stale-cell": "部分图表数据尚未重新计算。",
      "unavailable-cell": "部分图表数据无法计算。",
      "imported-cell": "部分图表数据只有来源文件的历史结果。",
      "error-point": "部分图表数据包含错误值。",
      "negative-pie-magnitude": "饼图按负数的绝对值绘制，标签保留原始符号。",
      "drawing-text-overflow": "部分对象文字超出其边界。",
      "approximate-shadow": "部分对象阴影采用近似效果。",
      "chart-label-overflow": "部分图表标签超出其边界。",
      "chart-title-overflow": "部分图表标题超出其边界。",
    };
    this.previewMessages.add(
      labels[issue.reason] ?? "对象预览提示：" + issue.reason,
    );
    this.notify();
  }
  fontDiagnostics(fonts: readonly FontResolution[]): void {
    const substitutions = Array.from(
        new Set(
          fonts
            .filter((font) => font.substituted)
            .map((font) => `${font.requestedFamily} → ${font.selectedFamily}`),
        ),
      ),
      missing = Array.from(
        new Set(fonts.flatMap((font) => font.missingCharacters)),
      ),
      messages: string[] = [];
    for (const font of fonts)
      if (font.substituted) this.missingFonts.add(font.requestedFamily);
    if (substitutions.length)
      messages.push(
        `对象预览使用了替代字体：${substitutions.slice(0, 5).join("；")}${substitutions.length > 5 ? `（共 ${substitutions.length} 项）` : ""}`,
      );
    if (missing.length)
      messages.push(
        `部分文字缺少字形：${missing.slice(0, 16).join("")}${missing.length > 16 ? `（共 ${missing.length} 个字符）` : ""}`,
      );
    if (fonts.some((font) => !font.glyphAuditComplete))
      messages.push("当前环境未完成全部字形检查。");
    this.fontMessages = messages;
    this.notify();
  }
  showFind(): void {
    this.findOpen = true;
    this.notify();
    this.host.ownerDocument.defaultView!.setTimeout(
      () =>
        this.root()
          ?.querySelector<HTMLInputElement>('[aria-label="工作表查找"]')
          ?.focus(),
      0,
    );
  }
  stopSearch(): void {
    this.searchGeneration++;
    this.replacing = false;
    this.searchController?.abort();
    this.searchController = undefined;
    this.searching = false;
  }
  clearMatches(): void {
    this.stopSearch();
    this.matches = [];
    this.replaced = undefined;
    this.matchIndex = -1;
  }
  private searchOptions(signal: AbortSignal) {
    return {
      caseSensitive: this.caseSensitive, wholeCell: this.wholeCell,
      in: this.searchIn, scope: this.searchScope, signal,
    };
  }
  search(): void {
    if (!this.query || this.disposed) return;
    this.clearMatches();
    this.replaced = undefined;
    const generation = ++this.searchGeneration;
    const controller = new AbortController();
    this.searchController = controller;
    this.searching = true;
    this.notify();
    // Only commit the active input on the UI queue. The scan itself can
    // yield to scrolling, new input, a new search, and cancellation.
    this.searchWork = this.run(() => {}).then(async () => {
      if (generation !== this.searchGeneration) return;
      const options = { ...this.searchOptions(controller.signal), maxMatches: 2000 };
      for await (const page of this.editor.findPages(this.query, options)) {
        if (generation !== this.searchGeneration || this.disposed) return;
        this.matches = this.matches.concat(page);
        if (this.matchIndex < 0) this.matchIndex = 0;
        this.notify();
      }
      if (generation === this.searchGeneration && this.matches.length) this.goMatch(0);
    }).catch(error => {
      if (!controller.signal.aborted && !this.disposed) this.report(error);
    }).finally(() => {
      if (generation === this.searchGeneration) {
        this.searchController = undefined;
        this.searching = false;
        this.notify();
      }
    });
  }
  replace(all: boolean): void {
    if (this.disposed || !this.query || this.searching || this.mode !== "edit") return;
    const single = all ? undefined : this.matches[this.matchIndex];
    if (!all && !single) return;
    const controller = new AbortController();
    const generation = ++this.searchGeneration;
    this.searchController = controller;
    this.searching = true;
    this.replaced = undefined;
    this.notify();
    this.searchWork = this.run(() => {}).then(async () => {
      if (generation !== this.searchGeneration || this.disposed) return;
      this.replacing = true;
      this.replaced = await this.editor.replaceMatches(this.query, this.replacement, this.searchOptions(controller.signal), single);
      this.notify();
    }).catch(error => {
      if (!controller.signal.aborted && !this.disposed) this.report(error);
    }).finally(() => {
      if (generation === this.searchGeneration) {
        this.stopSearch();
        this.notify();
      }
    });
  }
  goMatch(index: number): void {
    const match = this.matches[index];
    if (!match) return;
    this.matchIndex = index;
    this.notify();
    void this.run(async () => {
      if (match.sheetId !== this.editor.getState().activeSheetId)
        await this.editor.setSheet(match.sheetId);
      const point = { row: match.row, column: match.column };
      this.editor.select({ from: point, to: point });
      await this.editor.surface.scrollToCell(point.row, point.column);
    }).catch(this.report);
  }
  openAxis(axis: "row" | "column", value: string): void {
    this.axisDialog = {
      axis,
      value,
      sheetId: this.state.activeSheetId,
      selection: this.editor.selection,
    };
    this.notify();
  }
}
export function workbookStyleLabel(
  style: KernelValue,
  id: number,
  labels: readonly string[] | undefined,
): string {
  const token =
    style && typeof style === "object" && !Array.isArray(style)
      ? (style as Readonly<Record<string, KernelValue>>)
      : undefined;
  return (
    labels?.[id] ??
    (typeof token?.name === "string"
      ? token.name
      : id === 0
        ? "默认样式"
        : "样式 " + id)
  );
}
