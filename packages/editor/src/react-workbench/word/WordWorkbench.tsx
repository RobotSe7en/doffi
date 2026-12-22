import { wordNodeChunk } from "@doffi/core";
import { desktopWordStatistics } from "../../editors/word/statistics.js";
import { WordChartDialog } from "./WordChartDialog.js";
import { WordEquationDialog } from "./WordEquationDialog.js";
import { DrawingAlignMenu, DrawingRotateMenu, InsertTextBoxDialog, ConnectorDialog, wordDrawingActions } from "./WordDrawingActions.js";
import { installTableEraser } from "./WordAdvancedTable.js";
import { WordWatermarkDialog } from "./WordWatermarkDialog.js";
import { PageNumberDialog, StoryControls, type StoryVariant } from "./WordStoryControls.js";
import { drawingTab } from "./WordDrawingPanel.js";
import { OfficeIcon } from "../icons.js";
import { WordTableDesign, WordTableLayout } from "./WordTableTabs.js";
import { OfficeRibbonCatalog } from "../OfficeRibbonCatalog.js";
import { OfficeRibbonMenu } from "../OfficeRibbonMenu.js";
import { completeRibbonTabs } from "../ribbon-tabs.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { WordChunkView } from "@doffi/core";
import { tokenizeWordFieldArgs } from "@doffi/render";
import { WordV3DrawingInteraction } from "../../editors/word/drawing-interaction.js";
import { mountWordEditor } from "../../editors/word/editor.js";
import type { WordEditorController } from "../../editors/word/editor.js";
import { wordV3TableCells, wordV3TableContext } from "../../editors/word/state.js";
import type { WordV3EditorState } from "../../editors/word/state.js";
import { createWorkbenchCommandRegistry } from "../command-registry.js";
import type {
  WorkbenchCommandRegistry,
  WorkbenchCommandSpec,
} from "../command-registry.js";
import type {
  WordWorkbenchProps,
  WordV3WorkbenchInstance,
  WorkbenchCommandState,
  WorkbenchHostActions,
  WorkbenchMode,
  WorkbenchTabSpec,
  WorkbenchContextualTabSpec,
} from "../contracts.js";
import { createWorkbenchId } from "../contracts.js";
import { OfficeChrome } from "../OfficeChrome.js";
import { ensureWorkbenchStyle, useWorkbenchStyle } from "../style-inject.js";
import { printWordV3Session } from "../word-print.js";
import { officeSizePresets } from "../font-presets.js";
import {
  RibbonGroup,
  RibbonTool,
  RibbonRow,
  RibbonStack,
} from "../RibbonPrimitives.js";
import { WordParityDialogs, WordParityViews, wordParitySpecs, wordParitySection, wordParityCatalogControl } from "./WordParity.js";
import { WordHomeTab } from "./WordHomeTab.js";
import { WordPanels, firstWordWorkbenchParagraph } from "./WordPanels.js";
import { WordContextMenu } from "./WordContextMenu.js";
import { WordParagraphDialogs } from "./WordParagraphDialogs.js";
import { WordFontDialog } from "./WordFontDialog.js";
import { WordStylesPane } from "./WordStylesPane.js";
import { WordListPane } from "./WordListPane.js";
import { wordWorkbenchStyles } from "./word-styles.js";
export type {
  WordWorkbenchProps,
  WordV3WorkbenchInstance,
} from "../contracts.js";
export class WordWorkbenchRuntime implements WordV3WorkbenchInstance {
  readonly editor: WordEditorController;
  readonly ready: Promise<void>;
  readonly drawing: WordV3DrawingInteraction;
  readonly registry: WorkbenchCommandRegistry;
  state: WordV3EditorState;
  loaded = false;
  disposed = false;
  syncing = false;
  epoch = 0;
  commentsVisible = true;
  reviewVisible = false;
  outlineVisible = false;
  navigationTab:"标题"|"页面"="标题";
  findVisible = false;
  statisticsVisible = false;
  replacing = false;
  gridlines = false;
  layoutMode: "pages" | "draft" | "continuous" = "pages";
  focusMode = false;
  outlineArrange = false;
  immersiveVisible = false;
  splitVisible = false;
  drawTableActive = false;
  tableEraserActive = false;
  controlId:string|undefined;
  equationId:string|undefined;
  selectionPaneVisible = false;
  selectedDrawingIds: readonly string[] = [];
  pasteDrawings?: () => Promise<readonly string[]>;
  zoomFit: "single" | "multiple" | "width" | null = null;
  activeStorySectionId: string|undefined;
  activeStoryVariant: StoryVariant="default";
  activeStoryKind: "header" | "footer" | null = null;
  private bodyRange: typeof this.editor.selection.range;
  dialog: string | null = null;
  tabsDialog = false;
  pane: "styles" | "lists" | null = null;
  paneKey = 0;
  pendingPicker: string | undefined;
  openRequests: Record<string, number> = {};
  activeTab = "home";
  directoryId = "";
  directories: readonly { id: string; label: string }[] = [];
  readonly imageInput: HTMLInputElement;
  readonly fileInput: HTMLInputElement;
  private offs: (() => void)[] = [];
  private directoryViews: readonly WordChunkView[] = [];
  private directoryStyles: unknown;
  constructor(
    readonly hostElement: HTMLElement,
    readonly root: () => HTMLElement | null,
    readonly getOptions: () => WordWorkbenchProps,
    readonly emit: () => void,
    readonly goto: () => void,
    imageInput: HTMLInputElement,
    fileInput: HTMLInputElement,
  ) {
    const options = this.getOptions();
    this.activeTab = options.activeTab ?? "home";
    this.imageInput = imageInput;
    this.fileInput = fileInput;
    this.editor = mountWordEditor(hostElement, {
      ...options,
      canvas: {
        ...options.canvas,
        ...(options.fonts ? { fonts: options.fonts } : {}),
      },
      mode: options.mode ?? "readonly",
      chrome: { newAnnotationButton: false },
      disposeSession: false,
      onError: (e) => this.report(e),
      onRequest: (request) => {
        this.getOptions().onRequest?.(request);
        if (this.disposed) return;
        if (request === "find" || request === "replace")
          this.showFind(request === "replace");
        else if (request === "goto") this.goto();
        else
          void this.executeCommand(
            request === "font"
              ? "font-dialog"
              : request === "paste-special"
                ? "paste-special"
                : request === "print"
                  ? this.host().onPrint
                    ? "print"
                    : "print-system"
                  : "link",
          ).catch((e) => this.report(e));
      },
    });
    this.editor.collaboration.canReview = () => this.editor.editable && !this.editor.input.composing && !this.config.busy && !this.host().collaboration;
    this.drawing = new WordV3DrawingInteraction(this.editor, ids => { this.selectedDrawingIds = ids;
      const tab = drawingTab(this);
      if (tab) this.activeTab = tab;
      else if (["drawing-format","picture-format","chart-design"].includes(this.activeTab)) this.activeTab = "home";
      this.refresh(); });
    this.editor.canvas.stage.style.outline = "none";
    ensureWorkbenchStyle(
      this.editor.canvas.stage,
      "doffi-workbench-word",
      wordWorkbenchStyles,
    );
    this.state = this.editor.getState();
    this.editor.review.element.style.display = "none";
    this.registry = createWorkbenchCommandRegistry(this.specs(), () => ({
      mode: this.editor.editable ? this.editor.mode : "readonly",
      composing: this.state.composing,
      selection: !!this.state.selection,
      busy: !this.loaded || !!this.getOptions().busy,
    }));
    const image = (): void => {
        const file = this.imageInput.files?.[0];
        this.imageInput.value = "";
        if (file)
          void this.run(() => this.editor.commands.insertImageFile(file)).catch(
            (e) => this.report(e),
          );
      },
      file = (): void => {
        const selected = this.fileInput.files?.[0];
        this.fileInput.value = "";
        if (selected && this.host().onOpenFile)
          void this.run(
            async () => {
              await this.host().onOpenFile!(selected);
            },
            false,
            false,
          ).catch((e) => this.report(e));
      };
    this.imageInput.addEventListener("change", image);
    this.fileInput.addEventListener("change", file);
    const pointer = (): void => {
        this.epoch++;
      },
      key = (event: KeyboardEvent): void => {
        if (
          [
            "ArrowLeft",
            "ArrowRight",
            "ArrowUp",
            "ArrowDown",
            "Home",
            "End",
            "PageUp",
            "PageDown",
          ].includes(event.key) ||
          ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "a")
        )
          this.epoch++;
      };
    const workbench = this.root()!;
    const escape = (event: KeyboardEvent): void => {
      if (event.key !== "Escape" || event.defaultPrevented || event.isComposing || this.dialog ||
          event.composedPath().some(node => node instanceof Element && node.matches('[role="dialog"],[role="menu"],[role="listbox"]'))) return;
      if (this.tableEraserActive) this.tableEraserActive = false;
      else if (this.drawTableActive) this.drawTableActive = false;
      else if (this.activeStoryKind) { this.closeStory(); return; }
      else if (this.focusMode) this.focusMode = false;
      else return;
      this.refresh();
    };
    this.offs.push(installTableEraser(this));
    workbench.addEventListener("keydown", escape, true);
    const story = (event: MouseEvent): void => {
      const control=(event.target as Element).closest<HTMLElement>("[data-word-content-control]");
      const policy=this.editor.session.getStyles().word.metadata.word?.protection;
      if(control?.dataset.nodeId && this.editor.mode==="edit" && !this.editor.input.composing &&
        (this.editor.editable||policy?.edit==="forms") && this.editor.session.getControls().some(item=>item.nodeId===control.dataset.nodeId&&item.level==="inline")){
        event.preventDefault();this.controlId=control.dataset.nodeId;this.openDialog("content-control");return;
      }
      const equation=(event.target as Element).closest<HTMLElement>("[data-word-equation]");
      if(equation?.dataset.nodeId && this.editor.editable && !this.editor.input.composing) {
        event.preventDefault();this.equationId=equation.dataset.nodeId;this.openDialog("edit-equation");return;
      }
      const node = (event.target as Element).closest<HTMLElement>(".sdk-page-story");
      const kind = node?.dataset.officeStory;
      if (kind !== "header" && kind !== "footer") return;
      const page = Number(node?.closest<HTMLElement>("[data-word-page-index]")?.dataset.wordPageIndex);
      if (Number.isSafeInteger(page)) {
        const band = this.editor.canvas.layout.page(page), metadata=this.editor.session.getStyles().word.metadata;
        const section=metadata.sections[band.sectionIndex]!;
        this.activeStorySectionId=section.sectionId;
        this.activeStoryVariant=section.differentFirstPage&&band.sectionPageIndex===0?"first":
          metadata.word?.evenAndOddHeaders&&page%2===1?"even":"default";
      }
      this.activeStoryKind = kind; this.activeTab = "header-footer"; this.refresh();
    };
    this.editor.canvas.stage.addEventListener("dblclick", story);
    this.editor.canvas.stage.addEventListener("pointerdown", pointer);
    this.editor.canvas.stage.addEventListener("keydown", key);
    this.offs.push(() => {
      workbench.removeEventListener("keydown", escape, true);
      this.editor.canvas.stage.removeEventListener("dblclick", story);
      this.editor.canvas.stage.removeEventListener("pointerdown", pointer);
      this.editor.canvas.stage.removeEventListener("keydown", key);
      this.imageInput.removeEventListener("change", image);
      this.fileInput.removeEventListener("change", file);
    });
    this.offs.push(
      this.editor.subscribe((state) => {
        this.state = state;
        this.refresh();
      }),
    );
    this.offs.push(this.registry.subscribeCommands(() => this.refresh()));
    this.ready = this.editor.ready.then(() => {
      if (!this.disposed) {
        this.loaded = true;
        if (this.editor.mode === "edit" && !this.editor.selection.range) {
          const node = this.editor.canvas.stage.querySelector<HTMLElement>(
              ".word-v3-body [data-word-source-node]",
            ),
            chunk = node?.closest<HTMLElement>("[data-word-chunk-id]");
          if (node?.dataset.wordSourceNode && chunk?.dataset.wordChunkId) {
            const point = {
              chunkId: chunk.dataset.wordChunkId,
              nodeId: node.dataset.wordSourceNode,
              offset: 0,
            };
            this.editor.selection.set(point, point);
            this.editor.changedSelection();
          }
        }
        this.refresh();
      }
    });
    this.refresh();
  }
  get element(): HTMLElement | null {
    return this.root();
  }
  get config(): WordWorkbenchProps {
    return this.getOptions();
  }
  report(error: unknown): void {
    if (!this.disposed) this.getOptions().onError?.(error);
  }
  host(): WorkbenchHostActions {
    return this.config.hostActions ?? {};
  }
  refresh(): void {
    if (this.disposed || this.syncing) return;
    this.syncing = true;
    try {
      this.registry?.refresh();
      const picker = this.pendingPicker;
      if (picker && this.registry && !this.registry.queue.pending) {
        this.pendingPicker = undefined;
        if (
          this.registry.commands().find((command) => command.id === picker)
            ?.enabled
        ) {
          this.activeTab = "home";
          this.openRequests[picker] = (this.openRequests[picker] ?? 0) + 1;
          if (picker === "line-height") this.dialog = "paragraph";
          else if (picker === "paragraph-style") {
            this.pane = "styles";
            this.paneKey++;
          }
        }
      }
      this.refreshDirectories();
      if (this.editor.commands.formatPainterMode === "off")
        delete this.editor.canvas.stage.dataset.wordFormatPainter;
      else
        this.editor.canvas.stage.dataset.wordFormatPainter =
          this.editor.commands.formatPainterMode;
      this.emit();
    } finally {
      this.syncing = false;
    }
  }
  private refreshDirectories(): void {
    const styles = this.editor.session.getStyles(),
      views = this.editor.session.loadedChunkIds.map(
        (id) => this.editor.session.getChunk(id)!,
      );
    if (
      styles === this.directoryStyles &&
      views.length === this.directoryViews.length &&
      views.every((v, i) => v === this.directoryViews[i])
    )
      return;
    this.directoryStyles = styles;
    this.directoryViews = views;
    const records = views.flatMap((v) => v.records),
      removed = new Set(
        records
          .filter((r) => r.field === "fieldRemovals")
          .flatMap((r) => r.value as readonly string[]),
      ),
      fields = new Map(
        [
          ...(styles.word.metadata.word?.fields ?? []),
          ...records
            .filter((r) => r.field === "fields")
            .map(
              (r) =>
                r.value as unknown as { nodeId: string; instruction: string },
            ),
        ].map((f) => [f.nodeId, f]),
      );
    this.directories = Array.from(fields.values()).flatMap((f) => {
      const args = tokenizeWordFieldArgs(f.instruction),
        kind = args[0]?.toUpperCase();
      return !removed.has(f.nodeId) &&
        ["TOC", "INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "")
        ? [
            {
              id: f.nodeId,
              label:
                kind === "TOC"
                  ? args.includes("\\c")
                    ? "图表目录"
                    : "目录"
                  : kind === "INDEX"
                    ? "索引"
                    : kind === "TOA"
                      ? "引文目录"
                      : "参考文献",
            },
          ]
        : [];
    });
    if (!this.directories.some((f) => f.id === this.directoryId))
      this.directoryId = this.directories[0]?.id ?? "";
  }
  async run(
    work: () => Promise<unknown>,
    editing = true,
    restore = true,
  ): Promise<void> {
    if (
      this.disposed ||
      !this.loaded ||
      this.config.busy ||
      this.state.composing ||
      (editing && !this.editor.editable)
    )
      throw new DocumentError("InvalidOperation", "当前不能执行此操作。");
    const epoch = this.epoch;
    await this.registry.queue.run(async (token) => {
      await this.editor.idle();
      token.assertCurrent();
      if (this.state.composing || (editing && !this.editor.editable))
        throw new DocumentError("InvalidOperation", "命令上下文已改变。");
      await work();
      token.assertCurrent();
      await this.editor.idle();
    });
    if (restore && epoch === this.epoch && !this.disposed) {
      this.editor.canvas.stage.focus({ preventScroll: true });
      this.editor.input.restore();
    }
    this.refresh();
  }
  setZoom(value: number): void {
    this.zoomFit = null;
    void this.run(
      () => this.editor.setZoom(Math.min(4, Math.max(0.25, value))),
      false,
      false,
    ).catch((e) => this.report(e));
  }
  async openStory(kind: "header" | "footer", variant:StoryVariant=this.activeStoryVariant): Promise<void> {
    const e = this.editor, section = wordParitySection(this), shared = e.session.getStyles().word;
    e.tableResize.cancel(); e.pins.release("focus");
    if (!this.activeStoryKind) this.bodyRange = e.selection.range;
    const storyId = (kind === "header" ? section.headers : section.footers)?.[variant];
    if(storyId && variant==="first" && !section.differentFirstPage) await e.session.setWordSection(section.sectionId,{differentFirstPage:true});
    if(storyId && variant==="even" && !shared.metadata.word?.evenAndOddHeaders) await e.session.setWordOptions({evenAndOddHeaders:true});
    let point: {chunkId:string;nodeId:string;offset:number} | undefined;
    if (storyId) {
      const story = shared.metadata.word?.stories.find(value => value.storyId === storyId);
      if (story) for (const descriptor of shared.chunks) {
        if (wordNodeChunk(shared, story.rootNodeId) !== descriptor.chunkId && !descriptor.storyIds.includes(storyId)) continue;
        await e.session.ensureChunksLoaded([descriptor.chunkId]);
        const root = e.session.getChunk(descriptor.chunkId)?.nodes.get(story.rootNodeId);
        const paragraph = root && firstWordWorkbenchParagraph(root);
        if (paragraph) { point = {chunkId:descriptor.chunkId,nodeId:paragraph.nodeId,offset:0}; break; }
      }
    }
    if (!point) { const inserted = await e.session.insertWordStory(section.sectionId,kind,variant,""); point = {...inserted,offset:0}; }
    this.activeStorySectionId=section.sectionId;this.activeStoryVariant=variant;
    await e.refresh(); this.activeStoryKind=kind;this.activeTab="header-footer";e.selection.set(point);e.changedSelection();e.canvas.stage.focus({preventScroll:true});e.input.restore();this.refresh();
  }
  closeStory(): void {
    this.activeStorySectionId=undefined; this.activeStoryVariant="default";
    this.activeStoryKind = null; this.activeTab = "insert";
    if (this.bodyRange) this.editor.selection.set(this.bodyRange.anchor,this.bodyRange.focus);
    else { const shared=this.editor.session.getStyles().word,descriptor=shared.chunks.find(value=>value.sectionIndex!==undefined),view=descriptor&&this.editor.session.getChunk(descriptor.chunkId),node=view&&view.blocks.flatMap(block=>firstWordWorkbenchParagraph(block)??[])[0];if(node&&descriptor)this.editor.selection.set({chunkId:descriptor.chunkId,nodeId:node.nodeId,offset:0}); }
    this.bodyRange=undefined;this.editor.changedSelection();this.editor.input.restore();this.refresh();
  }
  async fitPages(fit: "single" | "multiple" | "width"): Promise<void> {
    const canvas = this.editor.canvas, page = canvas.layout.page(this.state.pageIndex), width = Math.max(240, canvas.element.clientWidth - 48), height = Math.max(200, canvas.element.clientHeight - 36);
    const single = Math.min(width / page.rect.width, height / page.rect.height), value = fit === "width" ? width / page.rect.width : fit === "multiple" ? Math.min(single * .85, (width - 24) / (page.rect.width * 2), height / (page.rect.height * 2 + 24)) : single;
    const zoom = value * canvas.zoom / canvas.displayScale;
    this.zoomFit = fit; await this.editor.setZoom(Math.max(.25, Math.min(2, Math.floor(zoom*100)/100))); this.refresh();
  }
  commands(): readonly WorkbenchCommandState[] {
    return this.registry.commands();
  }
  executeCommand(id: string): Promise<void> {
    return this.registry.executeCommand(id);
  }
  subscribeCommands(
    listener: (commands: readonly WorkbenchCommandState[]) => void,
  ): () => void {
    return this.registry.subscribeCommands(listener);
  }
  setMode(mode: WorkbenchMode): void {
    if (this.disposed || this.registry.queue.pending || this.state.composing)
      throw new DocumentError(
        "InvalidOperation",
        "请等待当前命令或组合输入完成。",
      );
    this.editor.setMode(mode);
    this.statisticsVisible = false;
    this.state = this.editor.getState();
    if (
      mode === "readonly" &&
      ["insert", "references", "table-layout"].includes(this.activeTab)
    )
      this.activeTab = "home";
    this.refresh();
  }
  setTab(id: string): void {
    this.activeTab = id;
    this.refresh();
  }
  showFind(replacing: boolean): void {
    this.statisticsVisible = false;
    this.outlineVisible = false;
    this.findVisible = true;
    this.replacing = replacing;
    this.refresh();
  }
  toggleOutline(): void {
    this.statisticsVisible = false;
    this.findVisible = false;
    this.outlineVisible = !this.outlineVisible;
    this.refresh();
  }
  openDialog(name: string): void {
    if (name === "tabs") this.tabsDialog = true;
    else this.dialog = name;
    this.refresh();
  }
  closeDialog(name: string): void {
    if (name === "tabs") this.tabsDialog = false;
    else this.dialog = null;
    this.editor.livePreview.clear();
    this.refresh();
  }
  openPane(name: "styles" | "lists"): void {
    this.pane = name;
    this.paneKey++;
    this.refresh();
  }
  points(): number {
    const value = this.state.selection?.fontSize;
    return typeof value === "number"
      ? value
      : parseFloat(value ?? "12") * (/px$/.test(String(value)) ? 0.75 : 1) ||
          12;
  }
  nextSize(delta: number): number {
    const size = this.points(),
      presets = officeSizePresets.document;
    if (size > 72)
      return delta > 0
        ? Math.min(1638, Math.floor(size / 10) * 10 + 10)
        : Math.max(72, Math.ceil(size / 10) * 10 - 10);
    return delta > 0
      ? (presets.find((n) => n > size) ??
          Math.min(1638, Math.floor(size / 10) * 10 + 10))
      : ([...presets].reverse().find((n) => n < size) ?? Math.max(1, size - 1));
  }
  dailySpecs(): readonly WorkbenchCommandSpec[] {
    const e = this.editor,
      selection = (): boolean => !!this.state.selection,
      edit = (
        id: string,
        label: string,
        run: () => void | Promise<unknown>,
        active?: () => boolean | "mixed",
      ): WorkbenchCommandSpec => ({
        id,
        label,
        editing: true,
        enabled: selection,
        run,
        ...(active ? { active } : {}),
      });
    return [
      ...[
        ["font-dialog", "字体…", "font"],
        ["paragraph-dialog", "段落…", "paragraph"],
        ["tabs-dialog", "制表位…", "tabs"],
        ["paragraph-borders", "边框和底纹…", "borders"],
        ["paste-special", "选择性粘贴…", "paste"],
        ["style-from-selection", "根据格式创建新样式…", "style"],
      ].map(([id, label, name]) =>
        edit(id!, label!, () => this.openDialog(name!)),
      ),
      edit("styles-pane", "管理样式…", () => this.openPane("styles")),
      edit("list-pane", "定义项目符号和编号…", () => this.openPane("lists")),
      edit("font-grow", "增大字号", () =>
        e.commands.setFontSize(this.nextSize(1)),
      ),
      edit("font-shrink", "减小字号", () =>
        e.commands.setFontSize(this.nextSize(-1)),
      ),
      ...(["super", "sub"] as const).map((value) =>
        edit(
          "vertical-" + value,
          value === "super" ? "上标" : "下标",
          () =>
            e.commands.format({
              verticalAlign:
                this.state.selection?.verticalAlign === value
                  ? "baseline"
                  : value,
            }),
          () =>
            this.state.selection?.mixed.verticalAlign
              ? "mixed"
              : this.state.selection?.verticalAlign === value,
        ),
      ),
      edit(
        "char-border",
        "字符边框",
        () =>
          e.commands.format({
            charBorder:
              this.state.selection?.charBorder &&
              this.state.selection.charBorder !== "none"
                ? "none"
                : "0.5pt solid #000000",
          }),
        () =>
          this.state.selection?.mixed.charBorder
            ? "mixed"
            : !!this.state.selection?.charBorder &&
              this.state.selection.charBorder !== "none",
      ),
      edit(
        "char-shading",
        "字符底纹",
        () =>
          e.commands.format({
            runShading:
              this.state.selection?.runShading &&
              this.state.selection.runShading !== "transparent"
                ? "transparent"
                : "#d9d9d9",
          }),
        () =>
          this.state.selection?.mixed.runShading
            ? "mixed"
            : !!this.state.selection?.runShading &&
              this.state.selection.runShading !== "transparent",
      ),
      {
        id: "format-painter",
        label: "格式刷",
        editing: true,
        enabled: selection,
        active: () => e.commands.formatPainterMode !== "off",
        run: () =>
          e.commands.setFormatPainter(
            e.commands.formatPainterMode === "off" ? "once" : "off",
          ),
      },
      {
        id: "format-marks",
        label: "显示编辑标记 ¶",
        active: () => e.canvas.showFormattingMarks,
        run: () =>
          e.setShowFormattingMarks(!e.canvas.showFormattingMarks),
      },
      edit(
        "align-distributed",
        "分散对齐",
        () => e.commands.setParagraphProperties({ align: "distributed" }),
        () =>
          this.state.selection?.mixed.align
            ? "mixed"
            : this.state.selection?.align === "distributed",
      ),
      ...(["sentence", "lower", "upper", "title", "toggle"] as const).map(
        (mode, i) =>
          edit(
            "case-" + mode,
            [
              "句首字母大写",
              "全部小写",
              "全部大写",
              "每个单词首字母大写",
              "切换大小写",
            ][i]!,
            () => e.commands.changeCase(mode),
          ),
      ),
    ];
  }
  async dispose(): Promise<void> {
    if (this.disposed) return;
    this.disposed = true;
    this.registry.dispose();
    this.offs.splice(0).forEach((off) => off());
    this.editor.livePreview.clear();
    this.drawing.dispose();
    await this.editor.dispose();
  }
  specs(): readonly WorkbenchCommandSpec[] {
    const editor = this.editor,
      selected = (): boolean => !!this.state.selection,
      text = (): boolean =>
        !!this.state.selection && !this.state.selection.collapsed;
    const focus = async (work: () => Promise<unknown>): Promise<void> => {
      const epoch = this.epoch;
      await editor.idle();
      await work();
      await editor.idle();
      if (epoch === this.epoch && !this.disposed) {
        editor.canvas.stage.focus({ preventScroll: true });
        editor.input.restore();
      }
    };
    const edit = (
      id: string,
      label: string,
      work: () => Promise<unknown>,
      enabled: () => boolean = selected,
      active?: () => boolean | "mixed" | undefined,
    ): WorkbenchCommandSpec => ({
      id,
      label,
      editing: true,
      enabled,
      run: () => focus(work),
      ...(active ? { active } : {}),
    });
    const picker = (id: string, label: string): WorkbenchCommandSpec => ({
      id,
      label,
      editing: true,
      enabled: selected,
      run: () => {
        this.pendingPicker = id;
      },
    });
    const file = (
      id: string,
      label: string,
      key:
        | "onNew"
        | "onOpen"
        | "onExportNative"
        | "onExportPdf"
        | "onExportPng",
    ): WorkbenchCommandSpec => ({
      id,
      label,
      enabled: () =>
        key === "onOpen"
          ? !!(this.host().onOpen || this.host().onOpenFile)
          : !!this.host()[key],
      reason: () => "宿主未配置此文件操作",
      immediate: key === "onOpen" || key === "onNew",
      run: async () => {
        if (key === "onOpen" && !this.host().onOpen && this.host().onOpenFile) {
          this.fileInput.click();
          return;
        }
        if (key === "onOpen") {
          await this.host().onOpen?.();
          return;
        }
        await editor.idle();
        await this.host()[key]?.();
      },
    });
    const commands: WorkbenchCommandSpec[] = [
      file("new", "新建", "onNew"),
      file("open", "打开 DOCX", "onOpen"),
      file("export-native", "导出 DOCX", "onExportNative"),
      file("export-pdf", "导出 PDF", "onExportPdf"),
      file("export-png", "导出 PNG", "onExportPng"),
      {
        id: "print",
        label: "打印预览",
        immediate: true,
        run: () => {
          const print = this.host().onPrint;
          return print
            ? print()
            : printWordV3Session(editor.session, {
                mode: "preview",
                prepare: () => editor.idle(),
                document: this.hostElement.ownerDocument,
                title: this.config.title ?? "打印预览",
                fonts: this.config.fonts ?? this.config.canvas?.fonts ?? [],
              });
        },
      },
      {
        id: "print-system",
        label: "系统打印",
        immediate: true,
        run: () => {
          return printWordV3Session(editor.session, {
            mode: "system",
            prepare: () => editor.idle(),
            document: this.hostElement.ownerDocument,
            fonts: this.config.fonts ?? this.config.canvas?.fonts ?? [],
          });
        },
      },
      edit(
        "undo",
        "撤销",
        () => editor.commands.undo(),
        () => this.state.canUndo,
      ),
      edit(
        "redo",
        "重做",
        () => editor.commands.redo(),
        () => this.state.canRedo,
      ),
      {
        id: "copy",
        label: "复制",
        enabled: text,
        run: () => editor.copySelection(),
      },
      edit("cut", "剪切", () => editor.cutSelection(), text),
      edit("paste", "保留源格式", () => editor.pasteWithMode("keepSource")),
      edit("paste-merge", "合并格式", () =>
        editor.pasteWithMode("mergeFormat"),
      ),
      edit("paste-plain", "仅保留文本", () =>
        editor.pasteWithMode("plainText"),
      ),
      ...(["bold", "italic", "underline", "strike"] as const).map(
        (mark, index) =>
          edit(
            mark,
            ["加粗", "斜体", "下划线", "删除线"][index]!,
            () => editor.commands.toggleMark(mark),
            selected,
            () =>
              this.state.selection?.mixed[mark]
                ? "mixed"
                : (this.state.selection?.[mark] ?? false),
          ),
      ),
      picker("font-family", "字体"),
      picker("font-size", "字号"),
      picker("text-color", "文字颜色"),
      picker("highlight", "高亮颜色"),
      edit("clear-highlight", "清除高亮", () =>
        editor.commands.setHighlightColor(null),
      ),
      edit("clear-format", "清除格式", () => editor.commands.clearFormatting()),
      ...(["left", "center", "right", "justify"] as const).map((align, index) =>
        edit(
          "align-" + align,
          ["左对齐", "居中", "右对齐", "两端对齐"][index]!,
          () => editor.commands.setParagraphProperties({ align }),
          selected,
          () =>
            this.state.selection?.mixed.align
              ? "mixed"
              : this.state.selection?.align === align,
        ),
      ),
      picker("line-height", "行距"),
      edit(
        "list-bullet",
        "无序列表",
        () => editor.commands.toggleList("bullet"),
        selected,
        () =>
          this.state.availableNumbering.find(
            (item) => item.numberingId === this.state.selection?.numberingId,
          )?.kind === "bullet",
      ),
      edit(
        "list-decimal",
        "有序列表",
        () => editor.commands.toggleList("decimal"),
        selected,
        () =>
          this.state.availableNumbering.find(
            (item) => item.numberingId === this.state.selection?.numberingId,
          )?.kind === "decimal",
      ),
      edit(
        "indent-less",
        "减少列表缩进",
        () => editor.commands.indentList(-1),
        selected,
      ),
      edit(
        "indent-more",
        "增加列表缩进",
        () => editor.commands.indentList(1),
        selected,
      ),
      picker("paragraph-style", "段落样式"),
      { id: "find", label: "查找", run: () => this.showFind(false) },
      {
        id: "replace",
        label: "替换",
        editing: true,
        run: () => this.showFind(true),
      },
      {
        id: "table-dialog",
        label: "插入表格…",
        editing: true,
        enabled: selected,
        run: () => this.openDialog("table"),
      },
      {
        id: "image",
        label: "插入图片",
        editing: true,
        enabled: selected,
        immediate: true,
        run: () => this.imageInput.click(),
      },
      edit("page-break", "插入分页符", () => editor.commands.insertPageBreak()),
      {
        id: "link",
        label: "插入链接",
        editing: true,
        enabled: text,
        run: () => this.openDialog("link"),
      },
      {
        id: "comment",
        label: "新建批注",
        enabled: () => {
          if(this.drawing.tools.region)return editor.canComment;
          if(this.selectedDrawingIds.length)return editor.canComment&&this.selectedDrawingIds.length===1;
          const range = editor.selection.range;
          return (
            editor.canComment && selected() &&
            range?.anchor.chunkId === range?.focus.chunkId &&
            range?.anchor.nodeId === range?.focus.nodeId
          );
        },
        run: () => {
          this.commentsVisible = true;
          editor.annotations.element.style.display = "";
          editor.annotations.openComposer(this.selectedDrawingIds[0]??this.inlineImageId(),this.drawing.tools.region);
          this.refresh();
        },
      },
      {
        id: "comments",
        label: "显示批注",
        active: () => this.commentsVisible,
        run: () => {
          this.commentsVisible = !this.commentsVisible;
          editor.annotations.element.style.display = this.commentsVisible
            ? ""
            : "none";
          this.refresh();
        },
      },
      {
        id: "review",
        label: "修订面板",
        active: () => this.reviewVisible,
        run: async () => {
          this.reviewVisible = !this.reviewVisible;
          editor.review.element.style.display = this.reviewVisible
            ? ""
            : "none";
          if (this.reviewVisible) await editor.review.open();
          this.refresh();
        },
      },
      edit(
        "review-accept",
        "接受全部修订",
        () => editor.review.review("all", "accept"),
        () => editor.review.canReview && this.state.counts.revisions > 0,
      ),
      edit(
        "review-reject",
        "拒绝全部修订",
        () => editor.review.review("all", "reject"),
        () => editor.review.canReview && this.state.counts.revisions > 0,
      ),
      {
        id: "outline",
        label: "文档大纲",
        active: () => this.outlineVisible,
        run: () => this.toggleOutline(),
      },
      {
        id: "directory-scan",
        label: "扫描目录",
        run: async () => {
          await editor.session.loadDirectoryFields();
          await editor.refresh();
        },
      },
      edit(
        "directory-update",
        "更新目录",
        () => editor.commands.refreshDirectory(this.directoryId),
        () => !!this.directoryId,
      ),
      edit(
        "table-row-before",
        "在上方插入行",
        () =>
          this.tableAction(() => editor.commands.insertRowRelative("before")),
        () => !!this.state.inTable,
      ),
      edit(
        "table-row-after",
        "在下方插入行",
        () =>
          this.tableAction(() => editor.commands.insertRowRelative("after")),
        () => !!this.state.inTable,
      ),
      edit(
        "table-row-delete",
        "删除当前行",
        () => this.tableAction(() => editor.commands.deleteCurrentRow()),
        () => !!this.state.inTable,
      ),
      edit(
        "table-column-before",
        "在左侧插入列",
        () =>
          this.tableAction(() =>
            editor.commands.insertColumnRelative("before"),
          ),
        () => !!this.state.inTable,
      ),
      edit(
        "table-column-after",
        "在右侧插入列",
        () =>
          this.tableAction(() => editor.commands.insertColumnRelative("after")),
        () => !!this.state.inTable,
      ),
      edit(
        "table-column-delete",
        "删除当前列",
        () => this.tableAction(() => editor.commands.deleteCurrentColumn()),
        () => !!this.state.inTable,
      ),
      edit(
        "table-merge",
        "合并单元格",
        () => this.tableAction(() => editor.commands.mergeSelectedCells()),
        () => this.canMerge(),
      ),
      edit(
        "table-split",
        "拆分单元格",
        () => this.tableAction(() => editor.commands.splitCurrentCell()),
        () =>
          !!this.state.inTable &&
          (this.state.inTable.rowSpan > 1 || this.state.inTable.colSpan > 1),
      ),
      edit(
        "delete-image",
        "删除图片",
        () => editor.run(() => editor.selection.delete()),
        () => this.inlineImageSelected(),
      ),
      ...this.dailySpecs(),
      ...wordParitySpecs(this),
      ...wordDrawingActions(this),
      {id:"insert-chart",label:"图表",editing:true,enabled:selected,run:()=>this.openDialog("insert-chart")},
      {id:"insert-equation",label:"公式",editing:true,enabled:selected,run:()=>{this.equationId=undefined;this.openDialog("insert-equation");}},
      {id:"word-watermark",label:"水印",editing:true,run:()=>this.openDialog("word-watermark")},
      {id:"word-page-number",label:"页码",editing:true,run:()=>this.openDialog("word-page-number")},
      {id:"edit-header",label:"页眉",editing:true,run:()=>this.openStory("header")},
      {id:"edit-footer",label:"页脚",editing:true,run:()=>this.openStory("footer")},
      {id:"close-story",label:"关闭页眉和页脚",run:()=>this.closeStory()},
    ];
    return commands;
  }
  inlineImageSelected(): boolean { return !!this.inlineImageId(); }
  inlineImageId(): string | undefined {
    const range = this.editor.selection.range;
    if (
      !range ||
      range.anchor.chunkId !== range.focus.chunkId ||
      range.anchor.nodeId !== range.focus.nodeId ||
      Math.abs(range.anchor.offset - range.focus.offset) !== 1
    )
      return undefined;
    const node = this.editor.session
      .getChunk(range.focus.chunkId)
      ?.nodes.get(range.focus.nodeId);
    return node?.runs?.find(
      (run) =>
        run.embed?.kind === "img" &&
        run.from === Math.min(range.anchor.offset, range.focus.offset),
    )?.embed?.source.attributes["data-node-id"];
  }
  canMerge(): boolean {
    const range = this.editor.selection.range,
      a = wordV3TableContext(this.editor.session, range?.anchor),
      b = this.state.inTable;
    if (
      !a ||
      !b ||
      a.chunkId !== b.chunkId ||
      a.tableId !== b.tableId ||
      a.cellNodeId === b.cellNodeId
    )
      return false;
    const table = this.editor.session.getChunk(a.chunkId)?.nodes.get(a.tableId);
    if (!table) return false;
    const r = Math.min(a.row, b.row),
      c = Math.min(a.col, b.col),
      endR = Math.max(a.row + a.rowSpan, b.row + b.rowSpan),
      endC = Math.max(a.col + a.colSpan, b.col + b.colSpan),
      cells = wordV3TableCells(table).cells.filter(
        (cell) =>
          cell.row < endR &&
          cell.row + cell.rowSpan > r &&
          cell.col < endC &&
          cell.col + cell.colSpan > c,
      );
    return (
      cells.length > 1 &&
      cells.every(
        (cell) =>
          cell.row >= r &&
          cell.col >= c &&
          cell.row + cell.rowSpan <= endR &&
          cell.col + cell.colSpan <= endC,
      ) &&
      cells.reduce((sum, cell) => sum + cell.rowSpan * cell.colSpan, 0) ===
        (endR - r) * (endC - c)
    );
  }
  async tableAction(work: () => Promise<unknown>): Promise<void> {
    const before = this.state.inTable,
      epoch = this.epoch;
    await work();
    if (!before || this.disposed || epoch !== this.epoch) return;
    const current = this.editor.getState();
    if (
      current.selection &&
      this.editor.session.getChunk(before.chunkId)?.nodes.has(before.cellNodeId)
    )
      return;
    const table = this.editor.session
      .getChunk(before.chunkId)
      ?.nodes.get(before.tableId);
    if (!table) return;
    const grid = wordV3TableCells(table),
      nearest =
        grid.cells.find(
          (cell) =>
            cell.row === Math.min(before.row, grid.rows.length - 1) &&
            cell.col <= before.col &&
            cell.col + cell.colSpan > before.col,
        ) ?? grid.cells[grid.cells.length - 1],
      paragraph = nearest
        ? firstWordWorkbenchParagraph(nearest.node)
        : undefined;
    if (paragraph) {
      this.editor.selection.set({
        chunkId: before.chunkId,
        nodeId: paragraph.nodeId,
        offset: 0,
      });
      this.editor.changedSelection();
    }
  }
  async insertTable(rows: number, columns: number): Promise<void> {
    const epoch = this.epoch,
      id = await this.editor.commands.insertTableAtSelection(rows, columns);
    if (this.disposed || epoch !== this.epoch) return;
    const chunkId = this.editor.session.loadedChunkIds.find((chunk) =>
        this.editor.session.getChunk(chunk)?.nodes.has(id),
      ),
      table = chunkId
        ? this.editor.session.getChunk(chunkId)?.nodes.get(id)
        : undefined,
      target = table ? firstWordWorkbenchParagraph(table) : undefined;
    if (chunkId && target) {
      await this.editor.canvas.jumpToNode(id, chunkId);
      await this.editor.refresh();
      if (this.disposed || epoch !== this.epoch) return;
      this.editor.selection.set({ chunkId, nodeId: target.nodeId, offset: 0 });
      this.editor.changedSelection();
      this.editor.input.restore();
    }
  }
}
export function WordWorkbench(props: WordWorkbenchProps): ReactElement {
  const root = useRef<HTMLElement | null>(null),
    host = useRef<HTMLDivElement | null>(null),
    image = useRef<HTMLInputElement | null>(null),
    file = useRef<HTMLInputElement | null>(null),
    goto = useRef<HTMLInputElement | null>(null),
    latest = useRef(props),
    [mountedRuntime, setRuntime] = useState<WordWorkbenchRuntime | null>(null),
    [, render] = useState(0),
    [instanceId] = useState(createWorkbenchId);
  latest.current = props;
  const runtime =
    mountedRuntime &&
    !mountedRuntime.disposed &&
    mountedRuntime.editor.session === props.session
      ? mountedRuntime
      : null;
  useWorkbenchStyle(root, "doffi-workbench-word", wordWorkbenchStyles);
  useEffect(() => {
    if (!host.current || !image.current || !file.current) return;
    let active = true;
    const value = new WordWorkbenchRuntime(
      host.current,
      () => root.current,
      () => latest.current,
      () => {
        if (active) render((n) => n + 1);
      },
      () => {
        goto.current?.focus();
        goto.current?.select();
      },
      image.current,
      file.current,
    );
    setRuntime(value);
    void value.ready.catch((error) => {
      if (active && !value.disposed) latest.current.onError?.(error);
    });
    try {
      latest.current.onEditorChange?.(value.editor);
      latest.current.onWorkbenchChange?.(value);
    } catch (error) {
      active = false;
      void value.dispose();
      throw error;
    }
    return () => {
      active = false;
      void value.dispose().catch((error) => latest.current.onError?.(error));
      latest.current.onWorkbenchChange?.(undefined);
      latest.current.onEditorChange?.(undefined);
    };
  }, [props.session]);
  const e = runtime?.editor,
    state = runtime?.state,
    disabled =
      !!runtime?.disposed ||
      !runtime?.loaded ||
      !!props.busy ||
      !!state?.composing ||
      !!runtime?.registry.queue.pending;
  const previousMode = useRef<{
      runtime: WordWorkbenchRuntime | null;
      mode: WorkbenchMode | undefined;
    } | null>(null),
    pendingMode = useRef<WorkbenchMode | undefined>(undefined);
  useEffect(() => {
    const previous = previousMode.current;
    previousMode.current = { runtime, mode: props.mode };
    if (previous?.runtime !== runtime || previous.mode !== props.mode)
      pendingMode.current = props.mode;
    if (
      !runtime ||
      runtime.disposed ||
      state?.composing ||
      runtime.registry.queue.pending
    )
      return;
    const next = pendingMode.current;
    pendingMode.current = undefined;
    if (next !== undefined && runtime.editor.mode !== next) {
      try {
        runtime.setMode(next);
      } catch (error) {
        runtime.report(error);
      }
    }
  }, [props.mode, runtime, state?.composing, runtime?.registry.queue.pending]);
  useEffect(() => {
    if (runtime && !runtime.disposed && props.activeTab !== undefined)
      runtime.setTab(props.activeTab);
  }, [props.activeTab, runtime]);
  useEffect(() => {
    runtime?.refresh();
  }, [
    props.title,
    props.busy,
    props.hostActions,
    props.fonts,
    props.missingFonts,
    props.className,
    runtime,
  ]);
  const tool = (id: string, label?: string): ReactElement => (
    <RibbonTool
      key={id}
      commandId={id}
      {...(label ? { label } : {})}
      {...(runtime
        ? {
            target: runtime,
            onError: (error: unknown) => runtime.report(error),
          }
        : {})}
    />
  );
  const regular: WorkbenchTabSpec[] = [
    {
      id: "file",
      label: "文件",
      keyTip: "F",
      render: () => (
        <RibbonGroup title="文件与输出">
          <RibbonStack>
            <RibbonRow className="ribbon-labeled-row">
              {["new", "open", "export-native", "export-pdf"].map((id) =>
                tool(id),
              )}
            </RibbonRow>
            <RibbonRow className="ribbon-labeled-row">
              {["export-png", "print-system"].map((id) => tool(id))}
              {tool("print", "打开打印预览")}
            </RibbonRow>
          </RibbonStack>
        </RibbonGroup>
      ),
    },
    {
      id: "home",
      label: "开始",
      keyTip: "H",
      render: () => (runtime ? <WordHomeTab runtime={runtime} /> : null),
    },
    {
      id: "insert",
      label: "插入",
      keyTip: "N",
      editOnly: true,
      render: () =>
        runtime ? <WordPanels runtime={runtime} surface="insert" /> : null,
    },
    ...([ ["design","设计","G"], ["layout","布局","P"] ] as const).map(([id,label,keyTip])=>({id,label,keyTip,editOnly:true,render:()=> <OfficeRibbonCatalog kind="document" tab={label} {...(runtime?{target:runtime}:{})} onError={error=>runtime?.report(error)} renderCommand={(command,name,icon,large)=>runtime?wordParityCatalogControl(runtime,command,name,icon,large):undefined}/> })),
    {
      id: "references",
      label: "引用",
      keyTip: "S",
      editOnly: true,
      render: () => (
        <OfficeRibbonCatalog
          kind="document"
          tab="引用"
          {...(runtime ? { target: runtime } : {})}
          onError={(error) => runtime?.report(error)}
          renderCommand={(id) =>
            id === "w:toc" ? (
              <OfficeRibbonMenu
                label="目录"
                icon="list"
                large
                disabled={disabled}
              >
                <select
                  aria-label="文档目录"
                  disabled={disabled || !runtime?.directories.length}
                  value={runtime?.directoryId ?? ""}
                  onChange={(event) => {
                    if (runtime) {
                      runtime.directoryId = event.currentTarget.value;
                      runtime.refresh();
                    }
                  }}
                >
                  {runtime?.directories.length ? (
                    runtime.directories.map((field, i) => (
                      <option key={field.id} value={field.id}>
                        {field.label + " " + (i + 1)}
                      </option>
                    ))
                  ) : (
                    <option value="">未发现目录</option>
                  )}
                </select>
                {["insert-toc","directory-scan","directory-update","remove-toc"].map((id) => tool(id))}
              </OfficeRibbonMenu>
            ) : runtime ? wordParityCatalogControl(runtime,id,"","list",true) : undefined
          }
        />
      ),
    },
    {
      id: "review",
      label: "审阅",
      keyTip: "R",
      render: () => (
        <OfficeRibbonCatalog
          kind="document"
          tab="审阅"
          {...(runtime ? { target: runtime } : {})}
          onError={(error) => runtime?.report(error)}
          renderCommand={(id,label,icon) => {
            const accept = id === "wordAcceptMenu", reject = id === "wordRejectMenu";
            if(!accept&&!reject&&id!=="wordReviewDisplayMenu")return;
            const action = accept ? "review-accept" : "review-reject";
            return <OfficeRibbonMenu label={label} icon={icon} large disabled={disabled}>
              {(accept||reject?[action+"-current",action]:
                ["review-display-simple","review-display-all","review-display-none","review-display-original","review"]).map(command=>tool(command))}
            </OfficeRibbonMenu>;
          }}
        />
      ),
    },
    {
      id: "view",
      label: "视图",
      keyTip: "W",
      render: () => (
        <OfficeRibbonCatalog
          kind="document"
          tab="视图"
          {...(runtime ? { target: runtime } : {})}
          onError={(error) => runtime?.report(error)}
          renderCommand={(id, label, icon) =>
            id === "zoom" ? (
              <OfficeRibbonMenu
                label={label}
                icon={icon}
                large
                disabled={disabled}
              >
                <label>
                  缩放百分比
                  <input
                    type="number"
                    aria-label="文档缩放百分比"
                    min={25}
                    max={400}
                    value={Math.round((state?.zoom ?? 1) * 100)}
                    onChange={(event) =>
                      runtime?.setZoom(Number(event.currentTarget.value) / 100)
                    }
                  />
                </label>
              </OfficeRibbonMenu>
            ) : undefined
          }
        />
      ),
    },
  ];
  const table: WorkbenchContextualTabSpec = {
    id: "table-layout",
    label: "表格布局",
    keyTip: "JL",
    contextual: true,
    isVisible: () => !!state?.inTable && e?.mode === "edit",
    render: () => <WordTableLayout runtime={runtime} />,
  };
  const compatibility = e?.session.getStyles().word.metadata.word?.compatibilityMode;
  const legacy = compatibility !== undefined && compatibility < 15;
  const pageIndex = state?.pageIndex ?? 0;
  const pageCount = state?.pageCount ?? 0;
  const paged = runtime?.layoutMode === "pages";
  const canJump = !disabled && paged && pageCount > 1;
  const [pageDraft, setPageDraft] = useState<string>();
  useEffect(() => setPageDraft(undefined), [runtime, paged]);
  const invokeStatus = (id: string): void => {
    void runtime?.executeCommand(id).catch(error => runtime.report(error));
  };
  const status = (
    <>
      <span className="wb-word-status-part wb-status-summary">
        <form
          aria-label="转到页面"
          hidden={!paged}
          onBlur={event => {
            if (!event.currentTarget.contains(event.relatedTarget)) setPageDraft(undefined);
          }}
          onSubmit={event => {
            event.preventDefault();
            const page = Number(goto.current?.value);
            if (!runtime || !canJump) return;
            if (Number.isInteger(page) && page >= 1 && page <= pageCount) {
              setPageDraft(undefined);
              void runtime.run(() => runtime.editor.canvas.jumpToPage(page - 1), false)
                .catch(error => runtime.report(error));
            } else {
              runtime.report(new DocumentError("InvalidOperation", "页码超出文档范围。"));
            }
          }}
        >
          <label>
            第
            <input
              ref={goto}
              type="number"
              aria-label="目标页码"
              min={1}
              max={Math.max(pageCount, 1)}
              disabled={!canJump}
              value={pageDraft ?? String(pageIndex + 1)}
              style={{ width: (String(pageCount).length + 1) + "ch" }}
              onInput={event => setPageDraft(event.currentTarget.value)}
              onFocus={event => {
                setPageDraft(event.currentTarget.value);
                event.currentTarget.select();
              }}
              onKeyDown={event => {
                if (event.key === "Escape") event.currentTarget.blur();
              }}
            />
            页，
          </label>
          <button
            type="button"
            aria-label="打开页面导航"
            title="页面导航"
            disabled={!canJump}
            aria-pressed={!!runtime?.outlineVisible && runtime.navigationTab === "页面"}
            onClick={() => {
              if (!runtime) return;
              if (runtime.outlineVisible && runtime.navigationTab === "页面") runtime.toggleOutline();
              else {
                runtime.navigationTab = "页面";
                if (runtime.outlineVisible) runtime.refresh();
                else runtime.toggleOutline();
              }
            }}
          >共 {pageCount} 页</button>
          <button
            type="submit"
            aria-label="跳转至输入页码"
            disabled={!canJump}
            onMouseDown={event => event.preventDefault()}
          >转到</button>
        </form>
        {!paged && <span>{runtime?.layoutMode === "continuous" ? "连续视图" : "草稿视图"}</span>}
        {runtime && <WordCountStatus runtime={runtime} disabled={disabled} />}
        {legacy && <span className="wb-word-compatibility">兼容性模式</span>}
        <span className="wb-word-language">简体中文(中国大陆)</span>
        <span className="wb-visually-hidden">
          {`${runtime?.layoutMode === "continuous" ? "连续视图" : runtime?.layoutMode === "draft" ? "草稿" : `第 ${pageIndex + 1} / ${pageCount} 页`} · ${e?.mode === "edit" ? "编辑" : "查看"} · 修订 ${state?.counts.revisions ?? 0} · 批注 ${state?.counts.annotations ?? 0}`}
          {state?.inTable
            ? ` · 表格 · 第 ${state.inTable.row + 1} 行，第 ${state.inTable.col + 1} 列`
            : ""}
        </span>
      </span>
      <span className="wb-word-status-part wb-status-controls">
        {([
          ["focus-mode", "专注模式", "focusView", runtime?.focusMode],
          ["view-pages", "页面视图", "file", paged],
          ["view-continuous", "连续视图", "globe", runtime?.layoutMode === "continuous"],
          ["outline-arrange", "大纲视图", "outlineView", runtime?.outlineArrange],
          ["view-draft", "草稿视图", "draftView", runtime?.layoutMode === "draft"],
        ] as const).map(([id, label, icon, active]) => (
          <button
            key={id}
            type="button"
            title={label}
            aria-label={label}
            aria-pressed={!!active}
            disabled={disabled}
            onClick={() => invokeStatus(id)}
          >
            <OfficeIcon name={icon} size={16} />
            {id === "focus-mode" && <span>专注</span>}
          </button>
        ))}
        <button
          type="button"
          aria-label="缩小"
          disabled={disabled || (state?.zoom ?? 1) <= 0.25}
          onClick={() => runtime?.setZoom((state?.zoom ?? 1) - 0.25)}
        >
          −
        </button>
        <input
          type="range"
          aria-label="Word 缩放"
          min={25}
          max={400}
          step={1}
          value={Math.round((state?.zoom ?? 1) * 100)}
          disabled={disabled}
          onChange={(event) =>
            runtime?.setZoom(Number(event.currentTarget.value) / 100)
          }
        />
        <button
          type="button"
          aria-label="放大"
          disabled={disabled || (state?.zoom ?? 1) >= 4}
          onClick={() => runtime?.setZoom((state?.zoom ?? 1) + 0.25)}
        >
          ＋
        </button>
        <span className="wb-zoom-number">
          {Math.round((state?.zoom ?? 1) * 100)}%
        </span>
      </span>
    </>
  );
  return (
    <OfficeChrome
      {...props}
      rootRef={root}
      instanceId={instanceId}
      kind="document"
      {...(legacy ? { titleSuffix: "– 兼容性模式" } : {})}
      mode={e?.mode ?? props.mode ?? "readonly"}
      busy={disabled}
      composing={state?.composing ?? false}
      {...(runtime ? { target: runtime } : {})}
      activeTab={runtime?.activeTab ?? props.activeTab ?? "home"}
      onTabChange={(id) => runtime?.setTab(id)}
      onModeChange={(mode) => {
        if (runtime) {
          try {
            runtime.setMode(mode);
            latest.current.onModeChange?.(mode);
          } catch (error) {
            runtime.report(error);
          }
        }
      }}
      tabs={completeRibbonTabs(
        "document",
        [
          ...regular,
          {
            id: "table-design",
            label: "表格设计",
            contextual: true,
            isVisible: () => !!state?.inTable && e?.mode === "edit",
            render: () => <WordTableDesign runtime={runtime} />,
          },
          table,
          ...([["drawing-format","形状格式","布局和属性"],["picture-format","图片格式","裁剪与属性"],["chart-design","图表设计","编辑图表"]] as const)
            .map(([id,label,action])=>({
              id, label, contextual:true,
              isVisible:()=>!!runtime && drawingTab(runtime)===id,
              render:()=> <>
                <RibbonGroup title={label}>
                  {tool("drawing-properties",action)}
                  {id==="drawing-format" && tool("edit-drawing-text")}
                  {id==="picture-format" && tool("drawing-crop")}
                  {id==="drawing-format" && tool("edit-connector")}
                  {tool("comment")}
                </RibbonGroup>
                <RibbonGroup title="排列">{tool("selection-pane")}{tool("drawing-forward")}{tool("drawing-backward")}</RibbonGroup>
                {runtime&&<RibbonGroup title="对象位置">
                  <DrawingRotateMenu runtime={runtime} icon="refresh" label="旋转" large/>
                  <DrawingAlignMenu runtime={runtime} icon="left" label="对齐" large/>
                  {tool("drawing-front")}{tool("drawing-back")}{tool("drawing-region")}
                </RibbonGroup>}
                <RibbonGroup title="组合">{tool("group-drawings")}{tool("ungroup-drawing")}</RibbonGroup>
              </>,
            })),
          { id:"header-footer", label:"页眉和页脚", contextual:true, isVisible:()=>!!runtime?.activeStoryKind,render:()=> <RibbonGroup title="页眉和页脚">{tool("edit-header")}{tool("edit-footer")}{runtime && <StoryControls runtime={runtime}/>}{tool("close-story")}</RibbonGroup> },
          ...(props.contextualTabExtensions ?? []),
        ],
        runtime,
        (error) => runtime?.report(error),
        runtime?.activeTab,
      )}
      status={status}
    >
      <div className="wb-word-body">
        {runtime && <WordPanels runtime={runtime} surface="panels" />}
        <div className="wb-word-view-stack">
          <div ref={host} className="wb-editor-host" data-doffi-word-editor-host="" />
          {runtime && <WordParityViews runtime={runtime} />}
        </div>
        {runtime && runtime.pane === "styles" && (
          <WordStylesPane key={runtime.paneKey} runtime={runtime} />
        )}
        {runtime && runtime.pane === "lists" && (
          <WordListPane key={runtime.paneKey} runtime={runtime} />
        )}
      </div>
      <input
        ref={image}
        type="file"
        accept=".png,.jpg,.jpeg,.gif,.webp,.svg"
        hidden
        aria-label="Word 插入图片"
      />
      <input
        ref={file}
        type="file"
        accept=".docx"
        hidden
        aria-label="Word 打开 DOCX"
      />
      {runtime && (
        <>
          <WordContextMenu runtime={runtime} />
          <WordParagraphDialogs runtime={runtime} />
          <WordParityDialogs runtime={runtime} />
          {runtime.dialog==="insert-chart"&&<WordChartDialog runtime={runtime}/>}
          {(runtime.dialog==="insert-equation"||runtime.dialog==="edit-equation")&&<WordEquationDialog runtime={runtime}/>}
          {runtime.dialog==="insert-text-box"&&<InsertTextBoxDialog runtime={runtime}/>}
          {(runtime.dialog==="insert-connector"||runtime.dialog==="edit-connector")&&<ConnectorDialog runtime={runtime}/>}
          {runtime.dialog==="word-watermark" && <WordWatermarkDialog runtime={runtime}/>}
          {runtime.dialog==="word-page-number" && <PageNumberDialog runtime={runtime}/>}
          {runtime.dialog === "font" && <WordFontDialog runtime={runtime} />}
        </>
      )}
    </OfficeChrome>
  );
}

/** Never load cold content from the status bar. The explicit statistics
 * command can request it. Defer counting loaded views until edits settle. */
function WordCountStatus({ runtime, disabled }: {
  readonly runtime: WordWorkbenchRuntime;
  readonly disabled: boolean;
}): ReactElement {
  const [result, setResult] = useState<{ owner: WordWorkbenchRuntime; words: number }>();
  useEffect(() => {
    if (!runtime.loaded) return;
    const timer = setTimeout(() => {
      if (runtime.disposed) return;
      try {
        const stats = desktopWordStatistics(runtime.editor.session);
        setResult(stats && { owner: runtime, words: stats.words });
      } catch (error) {
        setResult(undefined);
        runtime.report(error);
      }
    }, 180);
    return () => clearTimeout(timer);
  }, [runtime, runtime.loaded, runtime.state.counts, runtime.state.pageCount]);
  return (
    <button
      type="button"
      className="wb-word-count"
      aria-label="查看字数统计"
      title="字数统计"
      aria-pressed={runtime.statisticsVisible}
      disabled={disabled}
      onClick={() => void runtime.executeCommand("word-count").catch(error => runtime.report(error))}
    >
      {result?.owner === runtime ? result.words + " 个字" : "字数统计"}
    </button>
  );
}
