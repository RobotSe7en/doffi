import {
  createOpaqueId,
  DocumentError,
  getWordTextDefaults,
  WordStyleSchema,
} from "@doffi/core";
import type {
  DocumentEditingSession,
  DocumentOperation,
  WordMetadata,
} from "@doffi/core";
import type { PreviewSource } from "@doffi/render";
import { executeClipboard } from "../clipboard-command.js";
import type { WordPasteMode } from "../clipboard-command.js";
import { createOfficeDialog } from "../office-dialog.js";
import {
  buildWordOutlineLevelOperations,
  commitWordOperations,
  getDocumentRootId,
} from "../word-dialog-kit.js";
import {
  WORD_COLOR_SCHEMES,
  WORD_FONT_SCHEMES,
  WORD_STYLE_SETS,
  WORD_THEMES,
} from "../word-theme-presets.js";
import type { WordMultiSelection } from "../word-multi-selection.js";
import type { WordRevisionDisplay } from "../word-review-controls.js";
import type { createWordParityControls } from "../word-parity-controls.js";
import type { createWordAcademicControls } from "../word-academic-controls.js";
import type { createWordTemplateControls } from "../word-template-controls.js";
import type { createWordDrawTableController } from "../word-draw-table.js";
import type { createWordDrawingControls } from "../word-drawing-controls.js";
import type { createWordReferenceControls } from "../word-reference-controls.js";
import type { createWordLinkControls } from "../word-link-controls.js";
import type { createWordChartControls } from "../word-chart-controls.js";
import type { createWordControlControls } from "../word-control-controls.js";
import type { createWordMathControls } from "../word-math-controls.js";
import type { createWordToolsControls } from "../word-tools-controls.js";
import type { createWordReviewControls } from "../word-review-controls.js";
import type { createWordListControls } from "../word-list-controls.js";
import type { createWordFontControls } from "../word-font-controls.js";
import type { createWordStyleControls } from "../word-style-controls.js";
import type { createWordPageControls } from "../word-page-controls.js";
import type { createWordWatermarkControls } from "../word-watermark-controls.js";
import type { createWordTableControls } from "../word-table-controls.js";
import type { DocumentTextCommand } from "./word-command-types.js";
import type { WordPanelAction } from "./word-find-panel.js";
import { bookmark, offsetAt, restoreBookmark } from "./dom.js";
import type { SelectionBookmark } from "./dom.js";
import type { SourceProjection } from "./projection.js";

const READ_ONLY_WORD_ACTIONS = new Set<string>([
  "find",
  "goTo",
  "outline",
  "wordCount",
  "protection",
  "setReviewDisplay",
  "prevRevision",
  "nextRevision",
  "review",
  "showMarks",
  "mainStory",
  "nextFootnote",
  "showNotes",
  "docProperties",
  "livePreview",
]);

const FONT_ROLES = ["ascii", "hAnsi", "eastAsia", "cs"] as const;

export interface WordCommandRouterHost {
  readonly document: Document;
  readonly shadow: ShadowRoot;
  readonly stage: HTMLElement;
  readonly session: DocumentEditingSession;
  readonly multiSelection: WordMultiSelection;
  readonly typingStyles: Map<string, string>;
  readonly parityControls: ReturnType<typeof createWordParityControls>;
  readonly academicControls: ReturnType<typeof createWordAcademicControls>;
  readonly templateControls: ReturnType<typeof createWordTemplateControls>;
  readonly drawTable: ReturnType<typeof createWordDrawTableController>;
  readonly drawingControls: ReturnType<typeof createWordDrawingControls>;
  readonly referenceControls: ReturnType<typeof createWordReferenceControls>;
  readonly linkControls: ReturnType<typeof createWordLinkControls>;
  readonly chartControls: ReturnType<typeof createWordChartControls>;
  readonly controlControls: ReturnType<typeof createWordControlControls>;
  readonly mathControls: ReturnType<typeof createWordMathControls>;
  readonly toolsControls: ReturnType<typeof createWordToolsControls>;
  readonly reviewControls: ReturnType<typeof createWordReviewControls>;
  readonly listControls: ReturnType<typeof createWordListControls>;
  readonly fontControls: ReturnType<typeof createWordFontControls>;
  readonly styleControls: ReturnType<typeof createWordStyleControls>;
  readonly pageControls: ReturnType<typeof createWordPageControls>;
  readonly watermarkControls: ReturnType<typeof createWordWatermarkControls>;
  readonly tableControls: ReturnType<typeof createWordTableControls>;
  readonly onUpdateFields?: () => void;
  getRoot(): HTMLElement | undefined;
  getFrame(): Document | undefined;
  isDisposed(): boolean;
  isComposing(): boolean;
  getProjection(): SourceProjection;
  getActiveStoryId(): string | undefined;
  getSavedSelection(): SelectionBookmark | undefined;
  setSavedSelection(selection: SelectionBookmark | undefined): void;
  setTypingAnchor(anchor: string | undefined): void;
  setPendingPasteMode(mode: WordPasteMode | undefined): void;
  setRevisionDisplay(mode: WordRevisionDisplay): void;
  setShowMarks(visible: boolean): void;
  ensureBodyEditable(): void;
  currentSection(): string;
  currentSource(): PreviewSource;
  selectedRange(): Range | undefined;
  selectedParagraphs(focus?: boolean): HTMLElement[];
  editStory(storyId?: string): void;
  openWordPanel(action: WordPanelAction): void;
  applyLivePreview(
    properties: Readonly<Record<string, string>> | null,
    scope?: "run" | "paragraph" | "theme",
    themeColors?: Readonly<Record<string, string | undefined>>,
  ): void;
  clearLivePreviewIfActive(): void;
  formatAppearance(properties: ReadonlyMap<string, string>): void;
  mutate(range: Range, action: () => void): void;
  insert(range: Range, node: Node): void;
  refresh(selection?: SelectionBookmark): void;
  notifyFormat(): void;
  onError(reason: unknown): void;
}

export interface WordCommandRouter {
  executeWordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void;
  changeListLevel(direction: -1 | 1): void;
  isListSelection(): boolean;
  formatPainterMode(): "off" | "once" | "sticky";
  bindFormatPainter(root: HTMLElement, signal: AbortSignal): void;
  cancelFormatPainter(): boolean;
  dispose(): void;
}

export function createWordCommandRouter(host: WordCommandRouterHost): WordCommandRouter {
  const { document, shadow, stage, session, multiSelection, typingStyles } = host;
  let activeRevisionIndex = -1;
  let activeNoteIndex = -1;
  let tabStopDialog: ReturnType<typeof createOfficeDialog> | undefined;
  let tabStopController: AbortController | undefined;
  let activeFormatPainter: {
    sticky: boolean;
    properties: Record<string, string>;
    paragraphProperties: Record<string, string>;
  } | undefined;

  function updateFormatPainterCursor(): void {
    const root = host.getRoot();
    if (root) host.getProjection().setViewAttribute(root, "data-doffi-format-painter", activeFormatPainter ? "true" : null);
  }
  function cancelFormatPainter(): boolean {
    if (!activeFormatPainter) return false;
    activeFormatPainter = undefined;
    updateFormatPainterCursor();
    host.notifyFormat();
    return true;
  }
  function bindFormatPainter(root: HTMLElement, signal: AbortSignal): void {
    updateFormatPainterCursor();
    signal.addEventListener("abort", () => root.removeAttribute("data-doffi-format-painter"), { once: true });
    root.addEventListener("pointerup", () => {
      const painter = activeFormatPainter;
      if (!painter) return;
      queueMicrotask(() => {
        if (signal.aborted || host.isDisposed() || host.isComposing() || activeFormatPainter !== painter) return;
        const range = host.selectedRange();
        if (!range) return;
        if (range.collapsed) {
          const paragraph = host.selectedParagraphs()[0];
          if (!paragraph) return;
          range.selectNodeContents(paragraph);
          const selection = root.ownerDocument.getSelection()!;
          selection.removeAllRanges();
          selection.addRange(range);
        }
        try {
          executeWordCommand({ type: "word", action: "paintFormat", properties: painter.properties, paragraphProperties: painter.paragraphProperties });
          if (!painter.sticky) cancelFormatPainter();
          else host.notifyFormat();
        } catch (reason) {
          host.onError(reason);
        }
      });
    }, { signal });
  }

  function paragraphNumbering(paragraph: HTMLElement): { numberingId: string; level: number } | undefined {
    if (paragraph.dataset.wordNumberingOff === "true") return;
    if (paragraph.dataset.wordNumbering)
      return { numberingId: paragraph.dataset.wordNumbering, level: Number(paragraph.dataset.wordLevel ?? 0) };
    const word = session.snapshot().metadata.word;
    if (!word) return undefined;
    // Numbering associations are stored on levels as pStyle in this model.
    for (let id = paragraph.dataset.wordStyle; id;) {
      for (const definition of word.numbering) {
        const level = definition.levels.find(item => item.pStyle === id);
        if (level) return { numberingId: definition.numberingId, level: Number(paragraph.dataset.wordLevel ?? level.level) };
      }
      id = word.styles.find(style => style.styleId === id)?.basedOn;
    }
    return undefined;
  }

  const closeTabStopsDialog = (): void => {
    tabStopController?.abort();
    tabStopController = undefined;
    tabStopDialog?.close();
    tabStopDialog?.dialog.remove();
    tabStopDialog = undefined;
  };

  const openTabStopsDialog = (): void => {
    closeTabStopsDialog();
    const para = host.selectedParagraphs()[0];
    if (!para?.dataset.nodeId) throw new DocumentError("InvalidOperation", "请先选择正文段落。");
    const paraId = para.dataset.nodeId;
    const existing = session
      .snapshot()
      .metadata.word?.tabs.find((t) => t.paragraphNodeId === paraId);
    const stops: {
      position: number;
      alignment: "left" | "center" | "right" | "decimal" | "clear";
      leader: "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot";
    }[] = existing ? existing.stops.map((s) => ({ ...s })) : [];
    let defaultInterval = existing?.defaultInterval ?? 36;
    tabStopController = new AbortController();
    const signal = tabStopController.signal;
    const ui = createOfficeDialog(document, "制表位");
    ui.dialog.style.width = "460px";
    ui.content.style.minHeight = "0";
    tabStopDialog = ui;
    shadow.insertBefore(ui.dialog, stage);
    ui.dialog.addEventListener(
      "cancel",
      (e) => {
        e.preventDefault();
        closeTabStopsDialog();
      },
      { signal },
    );
    const stack = document.createElement("div");
    stack.className = "dialog-stack";
    ui.content.append(stack);

    const defLabel = document.createElement("label");
    defLabel.textContent = "默认制表位（磅）";
    const defInput = document.createElement("input");
    defInput.type = "number";
    defInput.min = "6";
    defInput.max = "400";
    defInput.value = String(defaultInterval);
    defInput.setAttribute("aria-label", "默认制表位（磅）");
    defLabel.append(defInput);

    const posLabel = document.createElement("label");
    posLabel.textContent = "制表位位置（磅）";
    const posInput = document.createElement("input");
    posInput.type = "number";
    posInput.min = "0";
    posInput.max = "1000";
    posInput.value = "144";
    posInput.setAttribute("aria-label", "制表位位置（磅）");
    posLabel.append(posInput);

    const alignLabel = document.createElement("label");
    alignLabel.textContent = "对齐方式";
    const alignSel = document.createElement("select");
    alignSel.setAttribute("aria-label", "制表位对齐方式");
    for (const [v, t] of [
      ["left", "左对齐"],
      ["center", "居中"],
      ["right", "右对齐"],
      ["decimal", "小数点对齐"],
    ] as const) {
      const o = document.createElement("option");
      o.value = v;
      o.textContent = t;
      alignSel.append(o);
    }
    alignLabel.append(alignSel);

    const leaderLabel = document.createElement("label");
    leaderLabel.textContent = "前导符";
    const leaderSel = document.createElement("select");
    leaderSel.setAttribute("aria-label", "制表位前导符");
    for (const [v, t] of [
      ["none", "无"],
      ["dot", "…… (点)"],
      ["hyphen", "---- (短线)"],
      ["underscore", "____ (下划线)"],
    ] as const) {
      const o = document.createElement("option");
      o.value = v;
      o.textContent = t;
      leaderSel.append(o);
    }
    leaderLabel.append(leaderSel);

    const listEl = document.createElement("div");
    listEl.style.cssText =
      "border:1px solid #d5dce6;border-radius:4px;padding:6px;min-height:60px;max-height:120px;overflow:auto;display:flex;flex-direction:column;gap:4px";
    const renderStops = () => {
      listEl.replaceChildren();
      if (!stops.length) {
        listEl.textContent = "（暂无自定义制表位）";
        return;
      }
      stops.sort((a, b) => a.position - b.position);
      stops.forEach((s, idx) => {
        const row = document.createElement("div");
        row.style.cssText =
          "display:flex;align-items:center;justify-content:space-between;font-size:12px";
        row.textContent = `${s.position} pt — ${s.alignment} (${s.leader})`;
        const rm = document.createElement("button");
        rm.type = "button";
        rm.textContent = "清除";
        rm.style.cssText = "font-size:11px;padding:2px 6px";
        rm.addEventListener(
          "click",
          () => {
            stops.splice(idx, 1);
            renderStops();
          },
          { signal },
        );
        row.append(rm);
        listEl.append(row);
      });
    };
    renderStops();

    const addStopBtn = document.createElement("button");
    addStopBtn.type = "button";
    addStopBtn.textContent = "设置制表位";
    addStopBtn.addEventListener(
      "click",
      () => {
        const pos = Number(posInput.value);
        if (!Number.isFinite(pos) || pos < 0) return;
        const existingIdx = stops.findIndex((s) => Math.abs(s.position - pos) < 0.01);
        const next = {
          position: pos,
          alignment: alignSel.value as (typeof stops)[number]["alignment"],
          leader: leaderSel.value as (typeof stops)[number]["leader"],
        };
        if (existingIdx >= 0) stops[existingIdx] = next;
        else stops.push(next);
        renderStops();
      },
      { signal },
    );

    const clearAllBtn = document.createElement("button");
    clearAllBtn.type = "button";
    clearAllBtn.textContent = "全部清除";
    clearAllBtn.addEventListener(
      "click",
      () => {
        stops.length = 0;
        renderStops();
      },
      { signal },
    );

    const btnRow = document.createElement("div");
    btnRow.style.cssText = "display:flex;gap:8px";
    btnRow.append(addStopBtn, clearAllBtn);

    const grid = document.createElement("div");
    grid.className = "dialog-options";
    grid.append(defLabel, posLabel, alignLabel, leaderLabel);
    stack.append(grid, btnRow, listEl);

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.textContent = "取消";
    cancel.addEventListener("click", closeTabStopsDialog, { signal });
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "primary";
    ok.textContent = "确定";
    ok.addEventListener(
      "click",
      () => {
        try {
          defaultInterval = Math.max(6, Number(defInput.value) || 36);
          commitWordOperations(session, [
            {
              op: "setWordTabs",
              nodeId: paraId,
              defaultInterval,
              stops,
            },
          ]);
          closeTabStopsDialog();
        } catch (err) {
          ui.error(err);
          host.onError(err);
        }
      },
      { signal },
    );
    ui.footer.append(cancel, ok);
    ui.show();
  };

  function openAuxiliaryHeaderFooter(kind: "header" | "footer"): void {
    const snap = session.snapshot();
    if (snap.metadata.presentation) return;
    const secId = host.currentSection();
    const idx = Math.max(0, snap.metadata.sections.findIndex((s) => s.rootNodeId === secId));
    const key = kind === "header" ? "headers" : "footers";
    let storyId: string | undefined;
    for (let i = idx; i >= 0 && !storyId; i--) storyId = snap.metadata.sections[i]?.[key]?.default;
    if (!storyId) {
      commitWordOperations(session, [
        {
          op: "insertWordStory",
          nodeId: snap.metadata.sections[idx]!.rootNodeId,
          kind,
          variant: "default",
          html: "<p></p>",
        },
      ]);
      const nextMeta = session.snapshot().metadata;
      if (!nextMeta.presentation) storyId = nextMeta.sections[idx]?.[key]?.default;
    }
    if (storyId) host.editStory(storyId);
  }

  function executeWordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void {
    const root = host.getRoot();
    const frame = host.getFrame();
    if (!root || host.isComposing()) return;
    if (command.action !== "livePreview") host.clearLivePreviewIfActive();
    if (!READ_ONLY_WORD_ACTIONS.has(command.action)) host.ensureBodyEditable();
    const projection = host.getProjection();
    const docRootId = () => getDocumentRootId(session);
    const commitWord = (ops: readonly DocumentOperation[]) => commitWordOperations(session, ops);

    if (command.action === "formatPainter") {
      activeFormatPainter = command.mode === "off" ? undefined : {
        sticky: command.mode === "sticky",
        properties: { ...command.properties },
        paragraphProperties: { ...command.paragraphProperties },
      };
      updateFormatPainterCursor();
      host.notifyFormat();
      return;
    }

    if (command.action === "pageBorders") {
      host.parityControls.openPageBorders();
      return;
    }
    if (command.action === "toc") {
      host.parityControls.openTocDialog();
      return;
    }
    if (command.action === "insertTof") {
      const paragraph = host.selectedParagraphs()[0];
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        {
          op: "insertWordField",
          nodeId: paragraph.dataset.nodeId!,
          instruction: ' TOC \\h \\z \\c "图" ',
          cachedText: "插图目录",
        },
      ]);
      queueMicrotask(() => {
        try {
          host.onUpdateFields?.();
        } catch {
          /* async layout */
        }
      });
      return;
    }
    if (command.action === "ruby") {
      host.parityControls.openRubyDialog();
      return;
    }
    if (command.action === "enclosedChar") {
      host.parityControls.openEnclosedCharDialog();
      return;
    }
    if (command.action === "symbols") {
      host.parityControls.openSymbolsDialog();
      return;
    }
    if (command.action === "tableFormula") {
      host.parityControls.openTableFormulaDialog();
      return;
    }
    if (command.action === "dropCap") {
      host.parityControls.openDropCapDialog();
      return;
    }
    if (command.action === "chineseLayout") {
      host.parityControls.openChineseLayoutDialog(command.mode);
      return;
    }
    if (command.action === "docProperties") {
      host.parityControls.openDocPropertiesDialog();
      return;
    }
    if (command.action === "protection") {
      host.parityControls.openProtectionDialog();
      return;
    }
    if (command.action === "outlineView") {
      host.parityControls.openOutlineView();
      return;
    }
    if (command.action === "livePreview") {
      host.applyLivePreview(command.properties, command.scope ?? "run", command.themeColors);
      return;
    }
    if (command.action === "citations") {
      host.academicControls.openCitationsManager();
      return;
    }
    if (command.action === "insertCitation") {
      host.academicControls.openInsertCitationDialog();
      return;
    }
    if (command.action === "bibliography") {
      host.academicControls.openBibliographyDialog();
      return;
    }
    if (command.action === "setBibliographyStyle") {
      host.academicControls.setBibliographyStyle(command.style);
      return;
    }
    if (command.action === "markIndexEntry") {
      host.academicControls.openMarkIndexEntryDialog();
      return;
    }
    if (command.action === "insertIndex") {
      host.academicControls.openInsertIndexDialog();
      return;
    }
    if (command.action === "markToaCitation") {
      host.academicControls.openMarkToaCitationDialog();
      return;
    }
    if (command.action === "insertToa") {
      host.academicControls.openInsertToaDialog();
      return;
    }
    if (command.action === "insertField") {
      host.academicControls.openInsertFieldDialog();
      return;
    }
    if (command.action === "coverPage") {
      host.templateControls.openCoverPageDialog();
      return;
    }
    if (command.action === "removeCoverPage") {
      host.templateControls.removeCoverPage();
      return;
    }
    if (command.action === "quickParts") {
      host.templateControls.openQuickPartsDialog();
      return;
    }
    if (command.action === "templateSettings") {
      host.templateControls.openTemplateDialog();
      return;
    }
    if (command.action === "saveDefaultTemplate") {
      host.templateControls.saveCurrentAsDefaultTemplate();
      return;
    }
    if (command.action === "wordArt") {
      host.templateControls.openWordArtDialog();
      return;
    }
    if (command.action === "setTableTool") {
      host.drawTable.setMode(command.mode);
      return;
    }
    if (command.action === "tabSettings") {
      openTabStopsDialog();
      return;
    }
    if (command.action === "clearMultiSelection") {
      multiSelection.clear();
      host.notifyFormat();
      return;
    }
    if (command.action === "pasteSpecial") {
      host.parityControls.openPasteSpecialDialog(async (mode) => {
        const currentRoot = host.getRoot();
        if (!currentRoot || host.isDisposed() || host.isComposing()) return;
        if (mode === "image") {
          const view = currentRoot.ownerDocument.defaultView!;
          if (!view.navigator.clipboard?.read)
            throw new DocumentError("UnsupportedFeature", "浏览器不允许读取系统剪贴板图片。");
          const items = await view.navigator.clipboard.read();
          for (const item of items) {
            const imgType = item.types.find((t) => /^image\/(?:png|jpeg|webp)$/.test(t));
            if (imgType) {
              const blob = await item.getType(imgType);
              const ext = imgType.split("/")[1] ?? "png";
              const file = new File([blob], `pasted.${ext}`, { type: imgType });
              await host.drawingControls.insertImage(file);
              return;
            }
          }
          throw new DocumentError("InvalidOperation", "系统剪贴板中没有可用的 PNG/JPEG/WebP 图片。");
        }
        host.setPendingPasteMode(mode);
        await executeClipboard(
          currentRoot,
          () => {
            const activeRoot = host.getRoot();
            activeRoot?.focus();
            if (activeRoot)
              restoreBookmark(activeRoot, host.getSavedSelection(), host.getProjection().ignored);
          },
          "paste",
          () => !host.isDisposed() && !host.isComposing(),
          mode,
        );
      });
      return;
    }
    if (command.action === "insertTableGrid") {
      const paragraph =
        host.selectedParagraphs()[0] ??
        frame?.querySelector<HTMLElement>(
          '[data-office-story="main"] [data-node-id]:is(p,h1,h2,h3,h4,h5,h6), [data-node-id]:is(p,h1,h2,h3,h4,h5,h6)',
        );
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        {
          op: "insertWordTable",
          nodeId: paragraph.dataset.nodeId!,
          position: "after",
          rows: Math.max(1, Math.min(20, Math.round(command.rows))),
          columns: Math.max(1, Math.min(12, Math.round(command.columns))),
        },
      ]);
      return;
    }
    if (command.action === "quickShape") {
      host.drawingControls.insertQuickShape(command.preset);
      return;
    }
    if (command.action === "setPageMargins") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = host.currentSection();
      const target =
        snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              margins: {
                top: command.top,
                right: command.right,
                bottom: command.bottom,
                left: command.left,
              },
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageOrientation") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = host.currentSection();
      const target =
        snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      const shortSide = Math.min(base.width, base.height);
      const longSide = Math.max(base.width, base.height);
      const nextWidth = command.orientation === "landscape" ? longSide : shortSide;
      const nextHeight = command.orientation === "landscape" ? shortSide : longSide;
      if (Math.abs(nextWidth - base.width) < 0.1 && Math.abs(nextHeight - base.height) < 0.1)
        return;
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              width: nextWidth,
              height: nextHeight,
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageSize") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = host.currentSection();
      const target =
        snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      const isLandscape = base.width > base.height;
      const shortSide = Math.min(command.width, command.height);
      const longSide = Math.max(command.width, command.height);
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              width: isLandscape ? longSide : shortSide,
              height: isLandscape ? shortSide : longSide,
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageColumns") {
      commitWord([
        {
          op: "setWordSection",
          nodeId: host.currentSection(),
          changes: {
            columns: { count: Math.max(1, Math.min(6, Math.round(command.count))), gap: 21.25 },
          },
        },
      ]);
      return;
    }
    if (command.action === "insertSectionBreak") {
      const paragraph =
        host.selectedParagraphs()[0] ??
        frame?.querySelector<HTMLElement>(
          '[data-office-story="main"] [data-node-id]:is(p,h1,h2,h3,h4,h5,h6), [data-node-id]:is(p,h1,h2,h3,h4,h5,h6)',
        );
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        { op: "splitWordSection", nodeId: paragraph.dataset.nodeId!, breakType: command.breakType },
      ]);
      return;
    }
    if (command.action === "insertPageNumberAt") {
      if (command.location === "inline") {
        const paragraph = host.selectedParagraphs()[0];
        if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
        commitWord([
          {
            op: "insertWordField",
            nodeId: paragraph.dataset.nodeId!,
            instruction: " PAGE ",
            cachedText: "1",
          },
        ]);
        return;
      }
      openAuxiliaryHeaderFooter(command.location);
      const snap = session.snapshot();
      const activeStoryId = host.getActiveStoryId();
      const targetStory = snap.metadata.word?.stories.find((s) => s.storyId === activeStoryId);
      const firstPara = targetStory
        ? session
            .getNode(targetStory.rootNodeId)
            ?.childNodeIds.find((id) => /^p$|^h[1-6]$/.test(session.getNode(id)?.tagName ?? ""))
        : undefined;
      if (firstPara) {
        commitWord([
          { op: "setWordParagraph", nodeId: firstPara, properties: { "text-align": "center" } },
          { op: "insertWordField", nodeId: firstPara, instruction: " PAGE ", cachedText: "1" },
        ]);
      }
      return;
    }
    if (command.action === "setDrawingWrap") {
      host.drawingControls.setSelectedWrap({
        mode: command.mode,
        ...(command.wrap ? { wrap: command.wrap } : {}),
        ...(command.behindText !== undefined ? { behindText: command.behindText } : {}),
      });
      return;
    }
    if (command.action === "transformDrawing") {
      host.drawingControls.transformSelected(command.mode);
      return;
    }
    if (command.action === "setTableCellAlign") {
      host.toolsControls.setTableCellAlign(command.horizontal, command.vertical);
      return;
    }
    if (command.action === "setTableCellDirection") {
      host.toolsControls.setTableCellDirection(command.direction);
      return;
    }
    if (command.action === "applyTableQuickStyle") {
      host.toolsControls.applyTableQuickStyle(command.preset);
      return;
    }
    if (command.action === "setTableStyleFlag") {
      host.toolsControls.setTableStyleFlag(command.flag, command.enabled);
      return;
    }
    if (command.action === "tableDiagonalBorder") {
      host.toolsControls.setTableCellDiagonalBorder(command.mode);
      return;
    }
    if (command.action === "editHeader" || command.action === "editFooter") {
      openAuxiliaryHeaderFooter(command.action === "editHeader" ? "header" : "footer");
      return;
    }
    if (command.action === "headerFooterOptions") {
      const ops: DocumentOperation[] = [];
      if (command.differentFirstPage !== undefined) {
        ops.push({
          op: "setWordSection",
          nodeId: host.currentSection(),
          changes: { differentFirstPage: command.differentFirstPage },
        });
      }
      if (command.evenAndOddHeaders !== undefined) {
        ops.push({
          op: "setWordOptions",
          nodeId: docRootId(),
          evenAndOddHeaders: command.evenAndOddHeaders,
        });
      }
      if (ops.length) commitWord(ops);
      return;
    }
    if (command.action === "setTheme") {
      const preset = WORD_THEMES.find((t) => t.id === command.themeId);
      if (!preset) return;
      commitWord([{ op: "setWordOptions", nodeId: docRootId(), theme: preset.theme }]);
      return;
    }
    if (command.action === "setColorScheme") {
      const preset = WORD_COLOR_SCHEMES.find((c) => c.id === command.schemeId);
      if (!preset) return;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: docRootId(),
          theme: {
            ...(session.snapshot().metadata.word?.theme ?? {}),
            colorSchemeName: preset.label,
            colors: preset.colors,
          },
        },
      ]);
      return;
    }
    if (command.action === "setFontScheme") {
      const preset = WORD_FONT_SCHEMES.find((f) => f.id === command.schemeId);
      if (!preset) return;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: docRootId(),
          theme: {
            ...(session.snapshot().metadata.word?.theme ?? {}),
            fontSchemeName: preset.label,
            majorLatin: preset.majorLatin,
            minorLatin: preset.minorLatin,
            majorEastAsia: preset.majorEastAsia,
            minorEastAsia: preset.minorEastAsia,
          },
        },
      ]);
      return;
    }
    if (command.action === "setStyleSet") {
      const preset = WORD_STYLE_SETS.find((s) => s.id === command.styleSetId);
      if (!preset) return;
      const snap = session.snapshot();
      const rootId = docRootId();
      const stylesList = snap.metadata.word?.styles ?? [];
      const ops: DocumentOperation[] = [];
      const normal = stylesList.find(
        (s) => s.kind === "paragraph" && (s.default || s.styleId === "Normal"),
      );
      ops.push({
        op: "setWordStyle",
        nodeId: rootId,
        style: normal
          ? WordStyleSchema.parse(normal)
          : { styleId: "Normal", kind: "paragraph", cssClass: "word-style-normal", default: true },
        paragraphProperties: { "line-height": preset.lineHeight, "margin-bottom": preset.spaceAfter },
        runProperties: {
          "font-family": JSON.stringify(preset.bodyFont),
          "--word-font-eastAsia": JSON.stringify(preset.bodyFont),
        },
      });
      for (const [id, size, level] of [
        ["Heading1", "18pt", 0],
        ["Heading2", "15pt", 1],
        ["Heading3", "13pt", 2],
        ["Title", "24pt", undefined],
      ] as const) {
        const existing = stylesList.find((s) => s.styleId === id);
        ops.push({
          op: "setWordStyle",
          nodeId: rootId,
          style: existing
            ? WordStyleSchema.parse(existing)
            : {
                styleId: id,
                kind: "paragraph",
                cssClass: "word-style-" + id.toLowerCase(),
                ...(level !== undefined ? { outlineLevel: level } : {}),
              },
          paragraphProperties: { "margin-top": "12pt", "margin-bottom": "6pt", "break-after": "avoid" },
          runProperties: {
            "font-family": JSON.stringify(preset.headingFont),
            "--word-font-eastAsia": JSON.stringify(preset.headingFont),
            "font-size": size,
            "font-weight": "700",
            color: preset.headingColor,
            "font-style": preset.headingItalic ? "italic" : "normal",
            "text-transform": preset.headingUppercase ? "uppercase" : "none",
          },
        });
      }
      commitWord(ops);
      return;
    }
    if (command.action === "setPageColor") {
      const hex = command.color ? command.color.replace(/^#/, "") : undefined;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: docRootId(),
          pageBackground: hex && /^[0-9a-f]{6}$/i.test(hex) ? { color: hex.toUpperCase() } : null,
        },
      ]);
      return;
    }
    if (command.action === "setHyphenation") {
      commitWord([
        { op: "setWordOptions", nodeId: docRootId(), automaticHyphenation: command.enabled },
      ]);
      return;
    }
    if (command.action === "setLineNumbers") {
      commitWord([
        {
          op: "setWordSection",
          nodeId: host.currentSection(),
          changes: {
            lineNumbers:
              command.mode === "none"
                ? null
                : { restart: command.mode, start: 1, countBy: 1, distance: 18 },
          },
        },
      ]);
      return;
    }
    if (command.action === "toggleTrackChanges") {
      const word = session.snapshot().metadata.word;
      const next = !(word?.trackChanges ?? false);
      if (!next && word?.protection?.enforcement && word.protection.edit === "trackedChanges") {
        throw new DocumentError("InvalidOperation", "当前文档已启用强制修订保护，无法关闭修订记录。");
      }
      commitWord([
        {
          op: "setWordReview",
          nodeId: docRootId(),
          trackChanges: next,
          author: word?.trackingAuthor || "审阅者",
        },
      ]);
      return;
    }
    if (command.action === "setReviewDisplay") {
      host.setRevisionDisplay(command.mode);
      host.refresh(host.getSavedSelection());
      return;
    }
    if (command.action === "prevRevision" || command.action === "nextRevision") {
      const revisions = session.snapshot().metadata.word?.revisions ?? [];
      if (!revisions.length) return;
      const dir = command.action === "nextRevision" ? 1 : -1;
      activeRevisionIndex =
        activeRevisionIndex < 0
          ? dir > 0
            ? 0
            : revisions.length - 1
          : (activeRevisionIndex + dir + revisions.length) % revisions.length;
      const target = revisions[activeRevisionIndex]!;
      const node = root.querySelector<HTMLElement>(
        '[data-node-id="' + CSS.escape(target.nodeId) + '"]',
      );
      if (node) node.scrollIntoView({ block: "center" });
      return;
    }
    if (command.action === "acceptRevision" || command.action === "rejectRevision") {
      const revisions = session.snapshot().metadata.word?.revisions ?? [];
      if (!revisions.length) return;
      const idx =
        activeRevisionIndex >= 0 && activeRevisionIndex < revisions.length
          ? activeRevisionIndex
          : 0;
      const target = revisions[idx]!;
      commitWord([
        {
          op: "reviewWordRevision",
          nodeId: target.nodeId,
          revisionId: target.revisionId ?? target.nodeId,
          decision: command.action === "acceptRevision" ? "accept" : "reject",
        },
      ]);
      const remaining = session.snapshot().metadata.word?.revisions ?? [];
      if (remaining.length) {
        activeRevisionIndex = idx % remaining.length;
        const nextNode = host
          .getRoot()
          ?.querySelector<HTMLElement>(
            '[data-node-id="' + CSS.escape(remaining[activeRevisionIndex]!.nodeId) + '"]',
          );
        if (nextNode) nextNode.scrollIntoView({ block: "center" });
      } else activeRevisionIndex = -1;
      return;
    }
    if (command.action === "acceptAllRevisions" || command.action === "rejectAllRevisions") {
      commitWord([
        {
          op: "reviewWordRevisions",
          nodeId: docRootId(),
          decision: command.action === "acceptAllRevisions" ? "accept" : "reject",
        },
      ]);
      activeRevisionIndex = -1;
      return;
    }
    if (command.action === "nextFootnote" || command.action === "showNotes") {
      const word = session.snapshot().metadata.word;
      const refs = word?.noteReferences ?? [];
      if (!refs.length) throw new DocumentError("InvalidOperation", "当前文档中没有脚注或尾注。");
      if (command.action === "nextFootnote") {
        activeNoteIndex = (activeNoteIndex + 1) % refs.length;
        const ref = refs[activeNoteIndex]!;
        const node = root.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(ref.nodeId) + '"]',
        );
        if (node) node.scrollIntoView({ block: "center" });
      } else {
        const ref = refs[Math.max(0, activeNoteIndex) % refs.length]!;
        const note = word?.notes?.find((n) => n.noteId === ref.noteId);
        if (note) host.editStory(note.storyId);
      }
      return;
    }
    if (command.action === "setOutlineLevel") {
      const paragraphs = host.selectedParagraphs();
      if (!paragraphs.length) throw new DocumentError("InvalidOperation", "请先选择段落。");
      commitWord(
        buildWordOutlineLevelOperations(
          session,
          paragraphs.map((p) => p.dataset.nodeId!),
          command.level,
        ),
      );
      return;
    }
    if (command.action === "paragraphMark") {
      const paragraphs = host.selectedParagraphs();
      if (!paragraphs.length) throw new DocumentError("InvalidOperation", "请先选择正文段落。");
      host.setSavedSelection(bookmark(root, projection.ignored, { includePath: true }));
      commitWord(
        paragraphs.map((paragraph) => ({
          op: "formatWordParagraphMark",
          nodeId: paragraph.dataset.nodeId!,
          properties: { ...command.properties },
        })),
      );
      return;
    }
    if (command.action === "review") {
      host.reviewControls.open();
      return;
    }
    if (command.action === "listSettings") {
      host.listControls.open();
      return;
    }
    if (command.action === "editDrawingText") {
      host.drawingControls.editSelectedText();
      return;
    }
    if (
      command.action === "insertImage" ||
      command.action === "insertShape" ||
      command.action === "insertTextBox" ||
      command.action === "insertConnector" ||
      command.action === "drawingSettings" ||
      command.action === "selectionPane"
    ) {
      host.drawingControls.open(command.action);
      return;
    }
    if (
      command.action === "insertFootnote" ||
      command.action === "insertEndnote" ||
      command.action === "referenceSettings"
    ) {
      host.referenceControls.open(
        command.action === "insertFootnote"
          ? "footnote"
          : command.action === "insertEndnote"
            ? "endnote"
            : "settings",
      );
      return;
    }
    if (
      command.action === "insertLink" ||
      command.action === "bookmarks" ||
      command.action === "crossReference" ||
      command.action === "caption"
    ) {
      host.linkControls.open(
        command.action === "insertLink"
          ? "link"
          : command.action === "bookmarks"
            ? "bookmark"
            : command.action === "crossReference"
              ? "reference"
              : "caption",
      );
      return;
    }
    if (command.action === "insertChart" || command.action === "chartSettings") {
      host.chartControls.open(command.action === "insertChart");
      return;
    }
    if (command.action === "insertControl" || command.action === "controlSettings") {
      host.controlControls.open(command.action === "insertControl");
      return;
    }
    if (command.action === "insertEquation" || command.action === "equationSettings") {
      host.mathControls.open(command.action === "insertEquation");
      return;
    }
    if (command.action === "bringForward") {
      host.drawingControls.reorderSelected("forward");
      return;
    }
    if (command.action === "sendBackward") {
      host.drawingControls.reorderSelected("backward");
      return;
    }
    if (command.action === "groupDrawings") {
      host.drawingControls.groupOrUngroupSelected();
      return;
    }
    if (command.action === "sort") {
      host.toolsControls.openSort();
      return;
    }
    if (command.action === "textToTable") {
      host.toolsControls.openTextToTable();
      return;
    }
    if (command.action === "tableToText") {
      host.toolsControls.openTableToText();
      return;
    }
    if (command.action === "insertBlankPage") {
      host.toolsControls.insertBlankPage();
      return;
    }
    if (command.action === "insertDateTime") {
      host.toolsControls.openDateTime();
      return;
    }
    if (command.action === "tableAction") {
      host.toolsControls.runTableAction(command.operation);
      return;
    }
    if (command.action === "tableShading") {
      host.toolsControls.setTableCellShading(command.color);
      return;
    }
    if (command.action === "fontSettings") {
      host.fontControls.open();
      return;
    }
    if (command.action === "styleSettings") {
      host.styleControls.open();
      return;
    }
    if (command.action === "pageSettings") {
      host.pageControls.open();
      return;
    }
    if (command.action === "watermark") {
      host.watermarkControls.open();
      return;
    }
    if (command.action === "mainStory") {
      host.editStory();
      return;
    }
    if (command.action === "pageBreak") {
      const range = host.selectedRange();
      if (!range) return;
      host.mutate(range, () => {
        const breaker = frame!.createElement("br");
        breaker.dataset.wordBreak = "page";
        host.insert(range, breaker);
      });
      return;
    }
    if (command.action === "sectionBreak" || command.action === "pageNumber") {
      const paragraph = host.selectedParagraphs()[0];
      if (!paragraph) return;
      commitWord([
        command.action === "sectionBreak"
          ? { op: "splitWordSection", nodeId: paragraph.dataset.nodeId!, breakType: "nextPage" }
          : {
              op: "insertWordField",
              nodeId: paragraph.dataset.nodeId!,
              instruction: " PAGE ",
              cachedText: "1",
            },
      ]);
      return;
    }
    if (command.action === "insertTable" || command.action === "tableSettings") {
      host.tableControls.open(command.action === "insertTable");
      return;
    }
    if (
      command.action === "find" ||
      command.action === "replace" ||
      command.action === "goTo" ||
      command.action === "outline" ||
      command.action === "wordCount"
    ) {
      host.openWordPanel(command.action);
      return;
    }
    if (command.action === "showMarks") {
      host.setShowMarks(command.visible);
      return;
    }
    if (command.action === "changeCase") {
      const range = host.selectedRange();
      if (!range) return;
      host.setSavedSelection(bookmark(root, projection.ignored, { includePath: true }));
      const transform = (text: string): string => {
        if (command.mode === "lower") return text.toLocaleLowerCase();
        if (command.mode === "upper") return text.toLocaleUpperCase();
        if (command.mode === "toggle") {
          let out = "";
          for (const ch of text) {
            const upper = ch.toLocaleUpperCase(),
              lower = ch.toLocaleLowerCase();
            out += ch === upper && upper !== lower ? lower : upper;
          }
          return out;
        }
        if (command.mode === "title") {
          let out = "",
            boundary = true;
          for (const ch of text) {
            if (/[\p{L}\p{N}]/u.test(ch)) {
              out += boundary ? ch.toLocaleUpperCase() : ch.toLocaleLowerCase();
              boundary = false;
            } else {
              out += ch;
              boundary = true;
            }
          }
          return out;
        }
        let out = "",
          sentenceStart = true;
        for (const ch of text) {
          if (/[.!?。！？\n\t]/.test(ch)) {
            out += ch;
            sentenceStart = true;
          } else if (/[\p{L}]/u.test(ch)) {
            out += sentenceStart ? ch.toLocaleUpperCase() : ch.toLocaleLowerCase();
            sentenceStart = false;
          } else {
            out += ch;
          }
        }
        return out;
      };
      if (multiSelection.size > 0) {
        const multiOps = multiSelection.batchCaseOps(transform, session);
        if (multiOps.length) {
          commitWord(multiOps);
          multiSelection.clear();
        }
        return;
      }
      const targetRanges: { nodeId: string; from: number; to: number }[] = [];
      if (range.collapsed) {
        const paragraph = host.selectedParagraphs()[0];
        if (!paragraph?.dataset.nodeId) return;
        const full = session.getNode(paragraph.dataset.nodeId)?.text ?? "";
        const caret = offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored);
        let from = caret,
          to = caret;
        while (from > 0 && /[\p{L}\p{N}_]/u.test(full[from - 1]!)) from--;
        while (to < full.length && /[\p{L}\p{N}_]/u.test(full[to]!)) to++;
        if (from === to) return;
        targetRanges.push({ nodeId: paragraph.dataset.nodeId, from, to });
      } else {
        const anchor = host.currentSource().textAnchor(range, session);
        if (!anchor || !(anchor.kind === "text" || anchor.kind === "text-set")) return;
        for (const item of anchor.kind === "text" ? [anchor] : anchor.ranges)
          if (item.to > item.from)
            targetRanges.push({ nodeId: item.nodeId, from: item.from, to: item.to });
      }
      const ops: DocumentOperation[] = [];
      for (const item of targetRanges) {
        const nodeText = session.getNode(item.nodeId)?.text ?? "";
        const original = nodeText.slice(item.from, item.to);
        const replaced = transform(original);
        if (replaced === original) continue;
        const paragraphEl = root.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(item.nodeId) + '"]',
        );
        const cuts = new Set<number>([item.from, item.to]);
        if (paragraphEl) {
          const walker = frame!.createTreeWalker(paragraphEl, 4);
          let cursor = 0;
          for (let textNode = walker.nextNode(); textNode; textNode = walker.nextNode()) {
            if (projection.ignored(textNode)) continue;
            const len = (textNode as Text).length;
            if (cursor > item.from && cursor < item.to) cuts.add(cursor);
            cursor += len;
            if (cursor > item.from && cursor < item.to) cuts.add(cursor);
          }
        }
        const sorted = [...cuts].sort((a, b) => a - b);
        const mapped = sorted.map((cut) => cut - item.from);
        if (replaced.length === original.length) {
          for (let i = sorted.length - 1; i > 0; i--) {
            const a = sorted[i - 1]!,
              b = sorted[i]!;
            const expectedText = nodeText.slice(a, b);
            const nextText = replaced.slice(mapped[i - 1]!, mapped[i]!);
            if (nextText !== expectedText)
              ops.push({
                op: "replaceText",
                nodeId: item.nodeId,
                from: a,
                to: b,
                expectedText,
                text: nextText,
              });
          }
        } else {
          ops.push({
            op: "replaceText",
            nodeId: item.nodeId,
            from: item.from,
            to: item.to,
            expectedText: original,
            text: replaced,
          });
        }
      }
      if (!ops.length) return;
      commitWord(ops);
      return;
    }
    if (command.action === "clearFormat") {
      if (multiSelection.size > 0) {
        const multiOps = multiSelection.batchResetOps(session);
        if (multiOps.length) {
          commitWord(multiOps);
          multiSelection.clear();
        }
        return;
      }
      const paragraph = host.selectedParagraphs()[0],
        range = host.selectedRange();
      if (!paragraph || !range) return;
      const saved = bookmark(root, projection.ignored, { includePath: true });
      host.setSavedSelection(saved);
      if (range.collapsed) {
        typingStyles.clear();
        for (const [property, value] of Object.entries(
          getWordTextDefaults(session, paragraph.dataset.nodeId!),
        ))
          typingStyles.set(property, value);
        host.setTypingAnchor(JSON.stringify(saved));
        host.notifyFormat();
        return;
      }
      const anchor = host.currentSource().textAnchor(range, session);
      if (!anchor || !(anchor.kind === "text" || anchor.kind === "text-set")) return;
      const ranges = anchor.kind === "text" ? [anchor] : anchor.ranges;
      commitWord(
        ranges.map((r) => ({
          op: "resetWordText",
          nodeId: r.nodeId,
          from: r.from,
          to: r.to,
          expectedText: r.quote,
          resetParagraph: r.from === 0 && r.to === session.getNode(r.nodeId)!.text.length,
        })),
      );
      return;
    }

    const paragraphs = host.selectedParagraphs();
    if (!paragraphs.length) return;
    host.setSavedSelection(bookmark(root, projection.ignored, { includePath: true }));
    const snapshot = session.snapshot();
    const operations: DocumentOperation[] = [];
    const documentRoot = docRootId();
    if (command.action === "defineStyle") {
      const current = snapshot.metadata.word?.styles.find(
        (style) => style.styleId === command.styleId,
      );
      const definition = current
        ? WordStyleSchema.parse(current)
        : {
            styleId: command.styleId,
            kind: "paragraph" as const,
            cssClass: "word-style-" + createOpaqueId().replaceAll("-", ""),
          };
      operations.push({
        op: "setWordStyle",
        nodeId: documentRoot,
        style: definition,
        runProperties: { ...command.properties },
      });
    } else if (command.action === "style") {
      const known = snapshot.metadata.word?.styles.find(
        (style) => style.styleId === command.styleId,
      );
      if (!known) {
        const accent1 = snapshot.metadata.word?.theme?.colors?.accent1
          ? "#" + snapshot.metadata.word.theme.colors.accent1
          : "#2f5496";
        const heading = /^Heading([1-9])$/.exec(command.styleId);
        const cssClass = "word-user-" + command.styleId.toLowerCase();
        const builtinPresets: Readonly<
          Record<
            string,
            {
              name: string;
              paragraph: Record<string, string>;
              run: Record<string, string>;
              outlineLevel?: number;
            }
          >
        > = {
          NoSpacing: {
            name: "无间隔",
            paragraph: { "margin-top": "0pt", "margin-bottom": "0pt", "line-height": "1" },
            run: {},
          },
          Title: {
            name: "标题",
            paragraph: { "margin-top": "0pt", "margin-bottom": "6pt" },
            run: { "font-size": "28pt", "font-weight": "400", color: "#1f1f1f" },
          },
          Subtitle: {
            name: "副标题",
            paragraph: { "margin-top": "0pt", "margin-bottom": "8pt" },
            run: { "font-size": "12pt", color: "#595959", "letter-spacing": "0.75pt" },
          },
          SubtleEmphasis: {
            name: "不明显强调",
            paragraph: {},
            run: { "font-style": "italic", color: "#595959" },
          },
          Emphasis: {
            name: "强调",
            paragraph: {},
            run: { "font-style": "italic" },
          },
          IntenseEmphasis: {
            name: "明显强调",
            paragraph: {},
            run: { "font-style": "italic", color: accent1 },
          },
          Strong: {
            name: "要点",
            paragraph: {},
            run: { "font-weight": "700" },
          },
          Quote: {
            name: "引用",
            paragraph: { "margin-top": "10pt", "margin-bottom": "8pt", "text-align": "center" },
            run: { "font-style": "italic", color: "#404040" },
          },
          IntenseQuote: {
            name: "明显引用",
            paragraph: {
              "margin-top": "12pt",
              "margin-bottom": "12pt",
              "margin-left": "28pt",
              "margin-right": "28pt",
              "text-align": "center",
              "border-top": `0.5pt solid ${accent1}`,
              "border-bottom": `0.5pt solid ${accent1}`,
            },
            run: { "font-style": "italic", color: accent1 },
          },
          BookTitle: {
            name: "书籍标题",
            paragraph: {},
            run: { "font-weight": "700", "font-style": "italic", "font-variant": "small-caps" },
          },
        };
        const preset = builtinPresets[command.styleId];
        operations.push({
          op: "setWordStyle",
          nodeId: documentRoot,
          style: {
            styleId: command.styleId,
            ...(preset ? { name: preset.name } : heading ? { name: "标题 " + heading[1] } : {}),
            kind: "paragraph",
            cssClass,
            ...(heading ? { outlineLevel: Number(heading[1]) - 1 } : {}),
          },
          paragraphProperties: preset
            ? preset.paragraph
            : {
                "margin-top": heading ? "12pt" : "0pt",
                "margin-bottom": heading ? "6pt" : "0pt",
                ...(heading ? { "break-after": "avoid" } : {}),
              },
          runProperties: preset
            ? preset.run
            : heading
              ? {
                  "font-size": Math.max(11, 20 - Number(heading[1]) * 2) + "pt",
                  "font-weight": "700",
                  color: Number(heading[1]) <= 4 ? accent1 : "#222222",
                }
              : { "font-size": "12pt", "font-weight": "400" },
        });
      }
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          styleId: command.styleId,
          clearDirectFormatting: true,
        });
    } else if (command.action === "paragraph") {
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          ...(Object.keys(command.properties).length ? { properties: { ...command.properties } } : {}),
          ...(command.outlineLevel !== undefined ? { outlineLevel: command.outlineLevel } : {}),
        });
    } else if (command.action === "list") {
      const presetKey = command.preset ?? (command.kind === "bullet" ? "disc" : "decimal");
      const numberingId =
        command.kind === "none"
          ? null
          : command.preset
            ? "word-user-" + command.kind + "-" + presetKey
            : "word-user-" + command.kind;
      if (
        numberingId &&
        !snapshot.metadata.word?.numbering.some((n) => n.numberingId === numberingId)
      ) {
        const bulletSymbols: Record<string, readonly [string, string, string]> = {
          disc: ["•", "◦", "▪"],
          circle: ["◦", "▪", "•"],
          square: ["▪", "•", "◦"],
        };
        const numFormats: Record<string, "decimal" | "lowerLetter" | "upperRoman"> = {
          decimal: "decimal",
          lowerLetter: "lowerLetter",
          upperRoman: "upperRoman",
        };
        const chosenBullets = bulletSymbols[presetKey] ?? bulletSymbols.disc!;
        const chosenNumFmt = numFormats[presetKey] ?? "decimal";
        operations.push({
          op: "setWordNumbering",
          nodeId: documentRoot,
          numberingId,
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            start: 1,
            format: command.kind === "bullet" ? ("bullet" as const) : chosenNumFmt,
            text:
              command.kind === "bullet"
                ? chosenBullets[level % 3]!
                : level === 0
                  ? "%1."
                  : Array.from({ length: level + 1 }, (_, n) => "%" + (n + 1)).join(".") + ".",
            suffix: "tab" as const,
            cssClass: "word-list-" + command.kind + "-" + presetKey + "-" + level,
          })),
        });
      }
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordList",
          nodeId: paragraph.dataset.nodeId!,
          numberingId,
          level: command.level ?? 0,
        });
    } else if (command.action === "indent") {
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          properties: {
            "margin-left":
              Math.max(
                0,
                parseFloat(frame!.defaultView!.getComputedStyle(paragraph).marginLeft) * 0.75 +
                  command.direction * 24,
              ) + "pt",
          },
        });
    } else if (command.action === "paintFormat") {
      const paragraphProperties = command.paragraphProperties;
      const range = host.selectedRange();
      if (multiSelection.size === 0 && Object.keys(command.properties).length &&
        paragraphProperties && Object.keys(paragraphProperties).length && range && !range.collapsed) {
        const anchor = host.currentSource().textAnchor(range, session);
        if (!anchor || (anchor.kind !== "text" && anchor.kind !== "text-set"))
          throw new DocumentError("InvalidOperation", "请选择可格式化的正文。");
        const ranges = anchor.kind === "text" ? [anchor] : anchor.ranges;
        const properties = {
          ...command.properties,
          ...(command.properties["font-family"] ? Object.fromEntries(FONT_ROLES.map(role =>
            ["--word-font-" + role, command.properties["font-family"]!])) : {}),
        };
        commitWord([
          ...ranges.map(item => ({
            op: "formatWordText" as const, nodeId: item.nodeId, from: item.from, to: item.to,
            expectedText: item.quote, properties,
          })),
          ...paragraphs.map(paragraph => ({
            op: "setWordParagraph" as const, nodeId: paragraph.dataset.nodeId!, properties: { ...paragraphProperties },
          })),
        ]);
        return;
      }
      if (Object.keys(command.properties).length) {
        host.formatAppearance(
          new Map(
            Object.entries({
              ...command.properties,
              ...(command.properties["font-family"]
                ? Object.fromEntries(
                    FONT_ROLES.map((role) => [
                      "--word-font-" + role,
                      command.properties["font-family"]!,
                    ]),
                  )
                : {}),
            }),
          ),
        );
      }
      if (command.paragraphProperties && Object.keys(command.paragraphProperties).length) {
        const paraOps: DocumentOperation[] = paragraphs.map((p) => ({
          op: "setWordParagraph",
          nodeId: p.dataset.nodeId!,
          properties: { ...command.paragraphProperties },
        }));
        if (paraOps.length) commitWord(paraOps);
      }
      return;
    } else throw new DocumentError("InvalidOperation", "未知 Word 格式命令。");
    commitWord(operations);
  }

  function changeListLevel(direction: -1 | 1): void {
    const frame = host.getFrame();
    const root = host.getRoot();
    const snapshot = session.snapshot(),
      definitions = new Map<string, WordMetadata["numbering"][number]>(),
      operations: DocumentOperation[] = [];
    for (const paragraph of host.selectedParagraphs()) {
      const numbering = paragraphNumbering(paragraph);
      if (!numbering) continue;
      const { numberingId, level: current } = numbering,
        level = Math.min(8, current + direction);
      if (level === current) continue;
      if (level < 0) {
        operations.push({
          op: "setWordList",
          nodeId: paragraph.dataset.nodeId!,
          numberingId: null,
        });
        continue;
      }
      const source = snapshot.metadata.word!.numbering.find(
        (item) => item.numberingId === numberingId,
      )!;
      let definition = definitions.get(numberingId);
      if (
        !source.levels.some((item) => item.level === level) &&
        !definition?.levels.some((item) => item.level === level)
      ) {
        definition ??= JSON.parse(
          JSON.stringify(source),
        ) as WordMetadata["numbering"][number];
        const base = source.levels.find((item) => item.level === current) ?? source.levels[0]!;
        definition.levels.push({
          ...base,
          level,
          cssClass: "number-level-" + createOpaqueId(),
          text:
            base.format === "bullet"
              ? base.text
              : Array.from({ length: level + 1 }, (_, n) => "%" + (n + 1)).join(".") + ".",
          start: 1,
        });
        definitions.set(numberingId, definition);
      }
      const style = frame!.defaultView!.getComputedStyle(paragraph);
      operations.push(
        { op: "setWordList", nodeId: paragraph.dataset.nodeId!, numberingId, level },
        {
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          properties: {
            "margin-left":
              Math.max(
                0,
                Math.round(parseFloat(style.marginLeft) * 0.75 * 100) / 100 + direction * 24,
              ) + "pt",
            "text-indent": Math.round(parseFloat(style.textIndent) * 0.75 * 100) / 100 + "pt",
          },
        },
      );
    }
    if (!operations.length) return;
    const documentRootId = getDocumentRootId(session);
    host.setSavedSelection(root ? bookmark(root, host.getProjection().ignored, { includePath: true }) : undefined);
    commitWordOperations(session, [
      ...[...definitions.values()].map((definition) => ({
        op: "setWordNumbering" as const,
        nodeId: documentRootId,
        numberingId: definition.numberingId,
        copyFromNumberingId: definition.numberingId,
        levels: definition.levels,
      })),
      ...operations,
    ]);
  }

  return {
    executeWordCommand,
    changeListLevel,
    isListSelection: () => host.selectedParagraphs(false).some(paragraph => Boolean(paragraphNumbering(paragraph) || paragraph.querySelector(".sdk-number-marker"))),
    formatPainterMode: () => activeFormatPainter ? activeFormatPainter.sticky ? "sticky" : "once" : "off",
    bindFormatPainter,
    cancelFormatPainter,
    dispose: closeTabStopsDialog,
  };
}
