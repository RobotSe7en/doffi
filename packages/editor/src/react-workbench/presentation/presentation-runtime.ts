import { DocumentError } from "@doffi/core";
import type { PresentationObject, PresentationTextFormat } from "@doffi/core";
import type { RefObject } from "react";
import { mountPresentationEditor } from "../../editors/presentation/index.js";
import type {
  PresentationEditorController,
  PresentationV3EditorState,
} from "../../editors/presentation/index.js";
import { presentationV3TableCells } from "../../editors/presentation/state.js";
import type { PresentationV3TableCellRef } from "../../editors/presentation/state.js";
import type {
  PresentationWorkbenchProps,
  PresentationV3WorkbenchInstance,
  WorkbenchHostActions,
  WorkbenchMode,
} from "../contracts.js";
import { createWorkbenchCommandRegistry } from "../command-registry.js";
import type {
  WorkbenchCommandRegistry,
  WorkbenchCommandSpec,
} from "../command-registry.js";
import { canSamplePresentationFormat, PresentationFormatPainter } from "./presentation-format-painter.js";
import type { PresentationPanelHandle } from "./PresentationPanels.js";
export interface PresentationWorkbenchSettings {
  preset: Extract<PresentationObject, { kind: "geometry" }>["preset"];
  chartKind: "column" | "line" | "pie";
  quickRows: number;
  quickColumns: number;
  mergeRow: number;
  mergeColumn: number;
}
export interface PresentationRuntime {
  readonly editor: PresentationEditorController;
  readonly instance: PresentationV3WorkbenchInstance;
  readonly registry: WorkbenchCommandRegistry;
  readonly state: PresentationV3EditorState | undefined;
  readonly disposed: boolean;
  readonly settings: PresentationWorkbenchSettings;
  readonly props: PresentationWorkbenchProps;
  run(work: () => void | Promise<unknown>, editing?: boolean): Promise<void>;
  report(error: unknown): void;
  refresh(): void;
  unavailable(): boolean;
  updateProps(props: PresentationWorkbenchProps): void;
  setPanel(panel: PresentationPanelHandle): void;
  setTab(id: string): void;
  key(): string;
  format(format: PresentationTextFormat): Promise<void>;
  openFontDialog(tab?: "字体" | "字符间距"): void;
  openParagraphDialog(): void;
  paintFormat(sticky?: boolean): void;
  projected(version: number): void;
}
export interface PresentationRuntimeFiles {
  readonly image: RefObject<HTMLInputElement | null>;
  readonly replaceImage: RefObject<HTMLInputElement | null>;
  readonly open: RefObject<HTMLInputElement | null>;
}
export function createPresentationRuntime(
  hostElement: HTMLElement,
  root: HTMLElement,
  options: PresentationWorkbenchProps,
  files: PresentationRuntimeFiles,
  notify: (version: number) => void,
  changeTab: (id: string) => void,
  dialog: (kind: "font" | "paragraph", tab?: "字体" | "字符间距") => void,
  errorMessage: (message: string) => void,
  openFind: () => void,
): PresentationRuntime {
  const document = hostElement.ownerDocument,
    session = options.session;
  let version = 0;
  const changed = (): void => notify(++version);
  let editor: PresentationEditorController | undefined,
    panels: PresentationPanelHandle | undefined,
    state: PresentationV3EditorState | undefined,
    disposed = false,
    readyState = false,
    immediatePrinting = false,
    modeGeneration = 0,
    preparedHostDepth = 0,
    syncing = false;
  let config = options,
    mode: WorkbenchMode = options.mode ?? "edit",
    targetMode = mode,
    suppliedMode = options.mode;
  const settings: PresentationWorkbenchSettings = {
    preset: "rect",
    chartKind: "column",
    quickRows: 2,
    quickColumns: 2,
    mergeRow: 1,
    mergeColumn: 2,
  };
  const report = (error: unknown): void => {
    if (disposed) return;
    if (config.onError) config.onError(error);
    else errorMessage(error instanceof Error ? error.message : String(error));
  };
  const composing = (): boolean =>
    !!state?.notesComposing || !!state?.textEditing?.composing;
  const current = (): PresentationEditorController => {
    if (!editor || disposed)
      throw new DocumentError("InvalidOperation", "演示文稿工作台已卸载。");
    return editor;
  };
  const editable = (): boolean => state?.mode === "edit" && !state.presenting;
  const selected = (): boolean => !!state?.selectedObjects.length;
  const activeTable = (): boolean =>
    !!state?.activeTableCell ||
    !!state?.selectedObjects.some((object) => object.type === "table");
  const activeChart = (): boolean =>
    state?.selectedObjects.length === 1 &&
    state.selectedObjects[0]?.type === "chart";
  const tableCells = (): readonly PresentationV3TableCellRef[] => {
    const chunkId = editor?.stage.activeChunkId,
      view = chunkId ? session.getSlide(chunkId) : undefined,
      id =
        state?.activeTableCell?.tableNodeId ??
        state?.selectedObjects.find((object) => object.type === "table")
          ?.nodeId;
    return view && id ? presentationV3TableCells(view, id) : [];
  };
  const cell = (): PresentationV3TableCellRef | undefined =>
    state?.activeTableCell ?? tableCells()[0];
  const command = (
    id: string,
    label: string,
    work: () => void | Promise<unknown>,
    editing = true,
    extra: Omit<WorkbenchCommandSpec, "id" | "label" | "run" | "editing"> = {},
  ): WorkbenchCommandSpec => ({
    id,
    label,
    editing,
    ...extra,
    run: async () => {
      await panels?.flushNotes();
      await current().idle();
      await work();
      await current().idle();
    },
  });
  const host = (
    id: string,
    label: string,
    key: keyof Pick<
      WorkbenchHostActions,
      | "onNew"
      | "onOpen"
      | "onExportNative"
      | "onExportPdf"
      | "onExportPng"
      | "onPrint"
    >,
  ): WorkbenchCommandSpec =>
    command(
      id,
      label,
      async () => {
        preparedHostDepth++;
        try {
          await config.hostActions?.[key]?.();
        } finally {
          preparedHostDepth--;
        }
      },
      false,
      {
        enabled: () =>
          !!config.hostActions?.[key] ||
          (key === "onOpen" && !!config.hostActions?.onOpenFile),
        reason: () => "宿主未配置" + label,
        ...(key === "onPrint" ? { immediate: true } : {}),
      },
    );
  const textTools = {
    openFontDialog: (tab: "字体" | "字符间距" = "字体"): void =>
      dialog("font", tab),
    openParagraphDialog: (): void => dialog("paragraph"),
  };
  const painter = new PresentationFormatPainter();
  const paintFormat = (sticky = false): void => {
    if (painter.active && !sticky) painter.cancel();
    else if (!disposed && editable() && !composing())
      painter.arm(current(), sticky ? "sticky" : "once", job => {
        if (!unavailable()) void run(job).catch(report);
      }, refresh);
    refresh();
  };
  const global = () => session.canEditDefinitions && config.hostActions?.canEditPresentationDefinitions !== false;
  const currentComment = () => state?.comments.find(c=>c.annotationId===current().currentCommentId) ?? state?.comments[0];
  const picture = () => state?.selectedObjects.length === 1 && state.selectedObjects[0]?.type === "image"
    ? state.selectedObjects[0] : undefined;
  const specs: WorkbenchCommandSpec[] = [
    {
      id: "format-painter", label: "格式刷", editing: true,
      enabled: () => painter.active || canSamplePresentationFormat(state),
      active: () => painter.active,
      run: () => paintFormat(),
    },
    command("find", "查找", async () => {
      await current().finishTextEdit();
      if (!disposed) openFind();
    }, false),
    command("comment", "新建批注", () => panels?.toggleComments(true)),
    command("prev-comment", "上一条批注", async () => { panels?.toggleComments(true); await current().stepComment(-1); }, false),
    command("next-comment", "下一条批注", async () => { panels?.toggleComments(true); await current().stepComment(1); }, false),
    command("delete-comment", "删除批注", () => session.removeAnnotation(current().stage.activeChunkId!,currentComment()!.annotationId), true, { enabled: () => !!currentComment() }),
    command("hide-slide", "隐藏幻灯片", () => {
      const chunkId = current().stage.activeChunkId!;
      return session.setSlideOptions(chunkId, { hidden: !session.getSlide(chunkId)?.descriptor.slide.hidden });
    }),
    command("proposal", "请求宿主提案", () => panels?.toggleComments(true), true, { enabled: () => !!config.hostActions?.onRequestPresentationProposal }),
    host("new", "新建演示文稿", "onNew"),
    {
      id: "open",
      label: "打开 PPTX",
      immediate: true,
      enabled: () =>
        !!config.hostActions?.onOpen || !!config.hostActions?.onOpenFile,
      reason: () => "宿主未配置打开 PPTX",
      run: () =>
        config.hostActions?.onOpen
          ? config.hostActions.onOpen()
          : files.open.current?.click(),
    },
    host("export-native", "下载 PPTX", "onExportNative"),
    host("export-pdf", "下载 PDF", "onExportPdf"),
    host("export-png", "下载 PNG", "onExportPng"),
    {
      id: "print",
      label: "打印预览",
      immediate: true,
      enabled: () => !!config.hostActions?.onPrint,
      reason: () => "宿主未配置打印预览",
      run: () => {
        immediatePrinting = true;
        try {
          return Promise.resolve(config.hostActions?.onPrint?.()).finally(
            () => {
              immediatePrinting = false;
            },
          );
        } catch (error) {
          immediatePrinting = false;
          throw error;
        }
      },
    },
    command("undo", "撤销", () => session.undo(), true, {
      enabled: () => !!state?.canUndo,
    }),
    command("redo", "重做", () => session.redo(), true, {
      enabled: () => !!state?.canRedo,
    }),
    command("add-slide", "新建幻灯片", () => current().addSlide()),
    command("duplicate-slide", "复制幻灯片", () => current().duplicateSlide()),
    command("delete-slide", "删除幻灯片", () => current().deleteSlide(), true, {
      enabled: () => (state?.slideCount ?? 0) > 1,
    }),
    command(
      "slide-up",
      "上移幻灯片",
      () =>
        current().reorderSlide(
          state?.slides[(state?.activeSlideIndex ?? 0) - 1]?.chunkId,
        ),
      true,
      { enabled: () => (state?.activeSlideIndex ?? 0) > 0 },
    ),
    command(
      "slide-down",
      "下移幻灯片",
      () =>
        current().reorderSlide(
          state?.slides[(state?.activeSlideIndex ?? 0) + 2]?.chunkId,
        ),
      true,
      {
        enabled: () =>
          (state?.activeSlideIndex ?? 0) + 1 < (state?.slideCount ?? 0),
      },
    ),
    command(
      "select-all",
      "全选对象",
      async () => {
        const e = current();
        await e.finishTextEdit();
        const chunkId = e.stage.activeChunkId,
          view = chunkId ? session.getSlide(chunkId) : undefined;
        e.select(
          view?.objects
            .filter(
              (object) =>
                view.nodes.get(object.nodeId)?.parentId ===
                view.descriptor.rootNodeId,
            )
            .map((object) => object.nodeId) ?? [],
        );
      },
      false,
    ),
    command(
      "copy",
      "复制对象",
      async () => {
        await current().copySelectedObjects();
      },
      false,
      { selection: true },
    ),
    command(
      "cut",
      "剪切对象",
      async () => {
        await current().cutSelectedObjects();
      },
      true,
      { selection: true },
    ),
    command("paste", "粘贴对象", () => current().pasteObjects(), true, {
      enabled: () => !!state?.canPaste,
      reason: () => "请先复制或剪切对象",
    }),
    command(
      "clone",
      "克隆对象",
      () => current().duplicateSelectedObjects(),
      true,
      { selection: true },
    ),
    command("delete", "删除对象", () => current().deleteSelection(), true, {
      selection: true,
    }),
    ...(["bold", "italic", "underline", "strike"] as const).map((field) =>
      command(
        field,
        field === "bold"
          ? "加粗"
          : field === "italic"
            ? "斜体"
            : field === "strike"
              ? "删除线"
              : "下划线",
        () => current().toggleFormat(field),
        true,
        {
          enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
          active: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return format?.mixed?.[field]
              ? "mixed"
              : (format?.[field] ?? false);
          },
        },
      ),
    ),
    command("font-dialog", "字体…", () => textTools?.openFontDialog(), true, {
      enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
    }),
    command(
      "paragraph-dialog",
      "段落和文本布局…",
      () => textTools?.openParagraphDialog(),
      true,
      { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) },
    ),
    ...(
      [
        ["text-sub", "下标", "sub"],
        ["text-super", "上标", "super"],
      ] as const
    ).map(([id, label, value]) =>
      command(
        id,
        label,
        () => {
          const format = state?.textEditing ?? state?.selectionTextFormat;
          return current().formatSelection({
            verticalAlign: format?.verticalAlign === value ? "baseline" : value,
          });
        },
        true,
        {
          enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
          active: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return format?.mixed?.verticalAlign
              ? "mixed"
              : format?.verticalAlign === value;
          },
        },
      ),
    ),
    ...(
      [
        ["single", "solid", "单线"],
        ["double", "double", "双线"],
        ["dotted", "dotted", "点线"],
        ["dashed", "dashed", "虚线"],
        ["none", "none", "无"],
      ] as const
    ).map(([id, value, label]) =>
      command(
        "underline-" + id,
        label,
        () =>
          current().formatSelection({
            underline: value !== "none",
            underlineStyle: value,
          }),
        true,
        {
          enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
          active: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return format?.mixed?.underline || format?.mixed?.underlineStyle
              ? "mixed"
              : value === "none"
                ? !format?.underline
                : !!format?.underline &&
                  (format.underlineStyle ?? "solid") === value;
          },
        },
      ),
    ),
    ...(
      [
        "font-family",
        "font-size",
        "font-color",
        "character-spacing",
        "line-spacing",
        "text-anchor",
      ] as const
    ).map((id) =>
      command(
        id,
        {
          "font-family": "字体",
          "font-size": "字号",
          "font-color": "字体颜色",
          "character-spacing": "字符间距",
          "line-spacing": "行距",
          "text-anchor": "对齐文本",
        }[id],
        () =>
          id === "line-spacing" || id === "text-anchor"
            ? textTools?.openParagraphDialog()
            : textTools?.openFontDialog(
                id === "character-spacing" ? "字符间距" : "字体",
              ),
        true,
        {
          enabled: () =>
            !!(state?.textEditing ?? state?.selectionTextFormat) &&
            (id !== "text-anchor" ||
              state!.selectedObjects.some(
                (object) =>
                  object.type === "text" || object.type === "geometry",
              )),
        },
      ),
    ),
    ...([1, -1] as const).map((delta) =>
      command(
        delta > 0 ? "increase-font-size" : "decrease-font-size",
        delta > 0 ? "增大字号" : "减小字号",
        () => {
          const value =
              (state?.textEditing ?? state?.selectionTextFormat)?.fontSize ??
              18,
            steps = [
              8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44,
              48, 54, 60, 66, 72, 80, 88, 96,
            ];
          const size =
            delta > 0
              ? (steps.find((size) => size > value) ??
                Math.min(3600, Math.floor(value / 10) * 10 + 10))
              : value > 96
                ? Math.max(96, Math.ceil(value / 10) * 10 - 10)
                : (steps
                    .slice()
                    .reverse()
                    .find((size) => size < value) ?? Math.max(1, value - 1));
          return current().formatSelection({ fontSize: Math.min(3600, size) });
        },
        true,
        { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) },
      ),
    ),
    command(
      "clear-text-format",
      "清除所有格式",
      () => current().clearTextFormatting(),
      true,
      { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) },
    ),
    ...(["left", "center", "right", "justify"] as const).map((textAlign) =>
      command(
        "text-align-" + textAlign,
        {
          left: "文本左对齐",
          center: "文本居中",
          right: "文本右对齐",
          justify: "文本两端对齐",
        }[textAlign],
        () => current().setParagraphAndTextLayout({ paragraph: { textAlign } }),
        true,
        {
          enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
          active: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return format?.mixed?.textAlign
              ? "mixed"
              : format?.textAlign === textAlign;
          },
        },
      ),
    ),
    ...(["bullet", "number"] as const).map((listKind) =>
      command(
        listKind === "bullet" ? "text-bullet" : "text-numbering",
        listKind === "bullet" ? "项目符号" : "编号",
        () => {
          const format = state?.textEditing ?? state?.selectionTextFormat;
          return current().setParagraphAndTextLayout({
            listKind:
              !format?.mixed?.listKind && format?.listKind === listKind
                ? "none"
                : listKind,
            listLevel: format?.listLevel ?? 0,
          });
        },
        true,
        {
          enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat),
          active: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return format?.mixed?.listKind
              ? "mixed"
              : format?.listKind === listKind;
          },
        },
      ),
    ),
    ...([1, -1] as const).map((delta) =>
      command(
        delta > 0 ? "text-level-up" : "text-level-down",
        delta > 0 ? "增加列表级别" : "减少列表级别",
        () => {
          const format = state?.textEditing ?? state?.selectionTextFormat;
          return current().setParagraphAndTextLayout({
            listKind:
              format?.listKind === "none"
                ? "bullet"
                : (format?.listKind ?? "bullet"),
            listLevel: Math.max(
              0,
              Math.min(8, (format?.listLevel ?? 0) + delta),
            ),
          });
        },
        true,
        {
          enabled: () => {
            const format = state?.textEditing ?? state?.selectionTextFormat;
            return (
              !!format &&
              (delta > 0
                ? (format.listLevel ?? 0) < 8
                : (format.listLevel ?? 0) > 0)
            );
          },
        },
      ),
    ),
    command("front", "置顶", () => current().bringToFront(), true, {
      selection: true,
    }),
    command("back", "置底", () => current().sendToBack(), true, {
      selection: true,
    }),
    command("forward", "上移一层", () => current().bringForward(), true, {
      selection: true,
    }),
    command("backward", "下移一层", () => current().sendBackward(), true, {
      selection: true,
    }),
    ...(["left", "center", "right", "top", "middle", "bottom"] as const).map(
      (axis) =>
        command(
          "align-" + axis,
          {
            left: "左对齐",
            center: "水平居中",
            right: "右对齐",
            top: "顶端对齐",
            middle: "垂直居中",
            bottom: "底端对齐",
          }[axis],
          () => current().alignSelected(axis),
          true,
          { selection: true },
        ),
    ),
    command(
      "distribute-horizontal",
      "水平分布",
      () => current().distributeSelected("horizontal"),
      true,
      { enabled: () => (state?.selectedObjects.length ?? 0) >= 3 },
    ),
    command(
      "distribute-vertical",
      "垂直分布",
      () => current().distributeSelected("vertical"),
      true,
      { enabled: () => (state?.selectedObjects.length ?? 0) >= 3 },
    ),
    command("group", "组合", () => current().groupSelection(), true, {
      enabled: () => (state?.selectedObjects.length ?? 0) > 1,
    }),
    command("ungroup", "取消组合", () => current().ungroupSelection(), true, {
      enabled: () =>
        !!state?.selectedObjects.some((object) => object.type === "group"),
    }),
    command("insert-text", "插入文本框", () => current().insertTextBox()),
    command("insert-connector", "插入连接线", () => current().insertConnector()),
    command("insert-elbow", "插入肘形连接线", () => current().insertConnector("elbow")),
    command("insert-shape", "插入形状", () =>
      current().insertShape(settings.preset),
    ),
    command("insert-table", "插入表格", () =>
      current().insertTable(settings.quickRows, settings.quickColumns),
    ),
    command("insert-table-dialog", "插入表格…", () =>
      panels?.openTableDialog(),
    ),
    command("insert-chart", "插入图表", () =>
      current().insertChart(settings.chartKind),
    ),
    {
      id: "replace-image",
      label: "更改图片",
      editing: true,
      immediate: true,
      enabled: () => !!picture(),
      run: () => {
        const input = files.replaceImage.current, image = picture(), chunk = current().stage.activeChunkId;
        if (!input || !image || !chunk) return;
        input.dataset.slide = chunk;
        input.dataset.picture = image.nodeId;
        input.click();
      },
    },
    command("crop-image", "裁剪", () => current().toggleCrop(), true, {
      enabled: () => !!picture(),
      active: () => editor?.cropping ?? false,
    }),
    {
      id: "insert-image",
      label: "插入图片",
      editing: true,
      immediate: true,
      run: () => files.image.current?.click(),
    },
    ...(["before", "after"] as const).map((position) =>
      command(
        "table-row-" + position,
        position === "before" ? "上方插入行" : "下方插入行",
        () => current().insertTableRow(position),
        true,
        { enabled: activeTable },
      ),
    ),
    ...(["before", "after"] as const).map((position) =>
      command(
        "table-column-" + position,
        position === "before" ? "左侧插入列" : "右侧插入列",
        () => current().insertTableColumn(position),
        true,
        { enabled: activeTable },
      ),
    ),
    command(
      "table-delete-row",
      "删除行",
      () => current().deleteTableRow(),
      true,
      {
        enabled: () =>
          activeTable() &&
          Math.max(
            0,
            ...tableCells().map((value) => value.row + value.rowSpan),
          ) > 1,
      },
    ),
    command(
      "table-delete-column",
      "删除列",
      () => current().deleteTableColumn(),
      true,
      {
        enabled: () =>
          activeTable() &&
          Math.max(
            0,
            ...tableCells().map((value) => value.column + value.colSpan),
          ) > 1,
      },
    ),
    command(
      "table-merge",
      "合并单元格",
      () =>
        current().mergeTableCells(
          cell()?.row ?? 0,
          cell()?.column ?? 0,
          settings.mergeRow - 1,
          settings.mergeColumn - 1,
        ),
      true,
      {
        enabled: () => {
          const at = cell(),
            cells = tableCells();
          return (
            !!at &&
            settings.mergeRow >= at.row + 1 &&
            settings.mergeColumn >= at.column + 1 &&
            (settings.mergeRow > at.row + 1 ||
              settings.mergeColumn > at.column + 1) &&
            settings.mergeRow <=
              Math.max(...cells.map((value) => value.row + value.rowSpan)) &&
            settings.mergeColumn <=
              Math.max(...cells.map((value) => value.column + value.colSpan))
          );
        },
      },
    ),
    command(
      "table-split",
      "拆分单元格",
      () => current().splitTableCell(),
      true,
      {
        enabled: () => (cell()?.rowSpan ?? 1) > 1 || (cell()?.colSpan ?? 1) > 1,
      },
    ),
    command(
      "chart-data",
      "编辑图表数据…",
      () => panels?.openChartDialog(),
      true,
      { enabled: activeChart },
    ),
    command(
      "chart-data-focus",
      "定位图表数据区",
      () => panels?.focusChartData(),
      false,
      { enabled: activeChart },
    ),
    command(
      "flip-horizontal",
      "水平翻转",
      () =>
        current().setSelectionGeometry({
          flipH: !state?.selectedObjects.every((object) => object.flipH),
        }),
      true,
      {
        selection: true,
        active: () =>
          state?.selectedObjects.every((object) => object.flipH) ?? false,
      },
    ),
    command(
      "flip-vertical",
      "垂直翻转",
      () =>
        current().setSelectionGeometry({
          flipV: !state?.selectedObjects.every((object) => object.flipV),
        }),
      true,
      {
        selection: true,
        active: () =>
          state?.selectedObjects.every((object) => object.flipV) ?? false,
      },
    ),
    command("notes", "备注", () => panels?.toggleNotes(), false, {
      active: () => panels?.notesVisible ?? false,
    }),
    command("inspector", "对象属性", () => panels?.focusInspector(), false, {
      selection: true,
    }),
    command(
      "comments",
      "批注",
      () => {
        panels?.toggleComments();
      },
      false,
      { active: () => panels?.commentsVisible ?? false },
    ),
    {
      id: "present-start",
      label: "开始放映",
      immediate: true,
      enabled: () => !state?.presenting,
      run: () => startSlideShow(false),
    },
    {
      id: "present-current",
      label: "从当前幻灯片开始放映",
      immediate: true,
      enabled: () => !state?.presenting,
      run: () => startSlideShow(true),
    },
    command("slide-size", "幻灯片大小", () => panels?.openSettings("size"), true, { enabled: global }),
    command("slide-background", "设置背景格式", () => panels?.openSettings("background"), true, { enabled: global }),
    command("slide-layout", "幻灯片版式", () => panels?.openSettings("layout")),
    command("definitions", "母版和占位符", () => panels?.openSettings("template"), true, { enabled: global }),
    command("zoom", "缩放", () => panels?.openSettings("zoom"), false),
    command("preview", "普通视图", async () => { await current().finishTextEdit(); current().select([]); current().stage.setZoom(); panels?.toggleComments(false); }, false),
    ...["Office 主题","Helena","拱道","Modulo","社论","红利","障子","沙丘"].map((name, index) =>
      command("presentation-theme:" + name, name, async () => {
        const chunkId = current().stage.activeChunkId!;
        const p = session.getStyles().presentation.metadata.presentation;
        const layout = p.layouts.find(l => l.layoutId === session.getSlide(chunkId)?.descriptor.slide.layoutId);
        const themeId = p.masters.find(m => m.masterId === layout?.masterId)!.themeId;
        const accent1 = ["#4472c4","#17736e","#245a85","#ad3873","#334155","#ae4149","#50513f","#b5783a"][index]!;
        const accent2 = ["#ed7d31","#e3ad42","#c95e34","#824b99","#0f766e","#a67853","#b56756","#4f766b"][index]!;
        await session.editDefinition(chunkId, { kind: "theme", themeId, colors: { accent1, accent2 },
          fonts: { "major-ascii": index % 2 ? "Georgia" : "Aptos Display", "minor-ascii": index % 2 ? "Arial" : "Aptos" } });
      }, true, { enabled: global })),
    command("fit", "幻灯片适应窗口", () => current().stage.setZoom(), false),
  ];

  const registry = createWorkbenchCommandRegistry(specs, () => ({
    mode: state?.mode ?? mode,
    composing: composing(),
    selection: selected(),
    busy:
      !!config.busy || !readyState || immediatePrinting || !!state?.presenting,
  }));
  const unavailable = (): boolean =>
    disposed ||
    !readyState ||
    !!config.busy ||
    !!registry.queue.pending ||
    immediatePrinting ||
    composing();
  const run = (
    work: () => void | Promise<unknown>,
    editing = true,
  ): Promise<void> => {
    if (disposed || composing() || (editing && !editable()))
      return Promise.reject(
        new DocumentError("InvalidOperation", "当前不能执行该命令。"),
      );
    return registry.queue.run(async (token) => {
      await panels?.flushNotes();
      await current().idle();
      token.assertCurrent();
      if (composing() || (editing && !editable()))
        throw new DocumentError("InvalidOperation", "命令上下文已改变。");
      await work();
      await current().idle();
    });
  };
  const key = (): string =>
    [
      state?.slides[state.activeSlideIndex]?.chunkId,
      state?.selectedObjects.map((object) => object.nodeId).join(","),
      state?.activeTableCell?.cellNodeId,
      state?.textEditing?.nodeId,
      state?.textEditing?.from,
      state?.textEditing?.to,
    ].join(":");
  const format = (value: PresentationTextFormat): Promise<void> => {
    const selected = key();
    return run(() => {
      if (selected !== key())
        throw new DocumentError("RevisionConflict", "命令等待期间选区已改变。");
      return current().formatSelection(value);
    });
  };
  const refresh = (next?: PresentationV3EditorState): void => {
    if (disposed || !editor || syncing) return;
    syncing = true;
    try {
      state = next ?? editor.getState();
      mode = state.mode;
      if (painter.active && (!editable() || composing())) painter.cancel();
      const at = cell(),
        nextKey = at?.cellNodeId ?? "";
      if (nextKey !== cellKey) {
        cellKey = nextKey;
        settings.mergeRow = (at?.row ?? 0) + 1;
        settings.mergeColumn = (at?.column ?? 0) + (at?.colSpan ?? 1) + 1;
      }
      registry.refresh();
      changed();
    } finally {
      syncing = false;
    }
  };
  let cellKey = "";
  const execute = (id: string): void => {
    void registry.executeCommand(id).catch(report);
  };
  const requestPrint = (): void => {
    config.onRequest?.("print");
    execute("print");
  };
  editor = mountPresentationEditor(hostElement, session, {
    ...options,
    stage: {
      layout: "document",
      ...options.stage,
      ...(options.fonts ? { fonts: options.fonts } : {}),
    },
    mode,
    thumbnails: false,
    chrome: { toolbar: false, notes: false, collaboration: false },
    onError: report,
    onRequest: requestPrint,
    onSelectionChange: (ids) => config.onSelectionChange?.(ids),
  });
  const off = editor.subscribe((next) => refresh(next)),
    offCommands = registry.subscribeCommands(() => refresh()),
    offResize = editor.stage.onResize(() => refresh());
  const keydown = (event: KeyboardEvent): void => {
    if (
      event.defaultPrevented ||
      disposed ||
      !event.composedPath().includes(root)
    )
      return;
    if (event.key === "Escape" && painter.active && !event.isComposing) {
      event.preventDefault();
      event.stopPropagation();
      painter.cancel();
      refresh();
      return;
    }
    if (
      (event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey &&
      event.key.toLowerCase() === "f" && !state?.presenting && !event.isComposing &&
      !unavailable() && !root.querySelector("dialog[open]")
    ) {
      event.preventDefault();
      event.stopPropagation();
      execute("find");
      return;
    }
    if (
      (event.ctrlKey || event.metaKey) &&
      !event.altKey &&
      !event.shiftKey &&
      event.key.toLowerCase() === "d" &&
      state?.textEditing
    ) {
      event.preventDefault();
      event.stopPropagation();
      if (!composing()) execute("font-dialog");
      return;
    }
    if (
      (event.ctrlKey || event.metaKey) &&
      !event.altKey &&
      !event.shiftKey &&
      event.key.toLowerCase() === "p"
    ) {
      event.preventDefault();
      event.stopPropagation();
      if (!event.isComposing && !composing()) requestPrint();
      return;
    }
    const target = event.composedPath()[0] as HTMLElement;
    if (
      !state?.presenting &&
      ["PageUp", "PageDown", "Home", "End"].includes(event.key) &&
      !target.closest("input,textarea,select,button,[contenteditable=true]")
    ) {
      event.preventDefault();
      event.stopPropagation();
      const at = state?.activeSlideIndex ?? 0,
        count = state?.slideCount ?? 0,
        next =
          event.key === "Home"
            ? 0
            : event.key === "End"
              ? count - 1
              : at + (event.key === "PageUp" ? -1 : 1);
      if (next >= 0 && next < count && next !== at)
        void run(() => current().showSlide(next), false).catch(report);
      return;
    }
    if (
      event.key === "Escape" &&
      (state?.presenting || document.fullscreenElement === editor?.element)
    ) {
      event.preventDefault();
      event.stopPropagation();
      if (editor?.getState().presenting)
        void editor.setPresentationMode(false).catch(report);
      else if (document.fullscreenElement === editor?.element)
        void document.exitFullscreen().catch(() => {});
      return;
    }
    if (event.key !== "F5") return;
    event.preventDefault();
    event.stopPropagation();
    if (composing()) {
      report(new DocumentError("InvalidOperation", "请先完成组合输入。"));
      return;
    }
    execute(event.shiftKey ? "present-current" : "present-start");
  };
  root.addEventListener("keydown", keydown, true);
  async function startSlideShow(fromCurrent: boolean): Promise<void> {
    if (composing() || disposed)
      throw new DocumentError("InvalidOperation", "请先完成组合输入。");
    const e = current(),
      trigger = (root.getRootNode() as Document | ShadowRoot)
        .activeElement as HTMLElement | null;
    const notes = panels?.flushNotes(),
      presenting = e.startSlideShow(fromCurrent, trigger);
    await Promise.all([notes, presenting]);
  }
  async function applyMode(
    next: WorkbenchMode,
    notify: boolean,
  ): Promise<void> {
    if (next !== "readonly" && next !== "edit")
      throw new DocumentError("InvalidOperation", "未知工作台模式。");
    if (disposed) throw new DocumentError("InvalidOperation", "工作台已卸载。");
    if (next === targetMode) return;
    if (composing() || registry.queue.pending || immediatePrinting)
      throw new DocumentError("InvalidOperation", "请先完成当前输入或命令。");
    targetMode = next;
    const generation = ++modeGeneration;
    try {
      await panels?.flushNotes();
      if (disposed || generation !== modeGeneration) return;
      if (composing() || registry.queue.pending || immediatePrinting)
        throw new DocumentError("InvalidOperation", "请先完成当前输入或命令。");
      current().setMode(next);
      mode = next;
      if (notify) config.onModeChange?.(next);
      refresh();
    } catch (error) {
      if (generation === modeGeneration) targetMode = mode;
      throw error;
    }
  }
  let panelReady: () => void = () => {},
    panelFailed: (reason: unknown) => void = () => {};
  const waitPanels = new Promise<void>((resolve, reject) => {
    panelReady = resolve;
    panelFailed = reject;
  });
  const projections: {
    readonly version: number;
    readonly resolve: () => void;
  }[] = [];
  const project = (): Promise<void> => {
    if (disposed) return Promise.resolve();
    return new Promise((resolve) => {
      const target = ++version;
      projections.push({ version: target, resolve });
      notify(target);
    });
  };
  const projected = (at: number): void => {
    for (let i = projections.length - 1; i >= 0; i--)
      if (projections[i]!.version <= at) {
        projections[i]!.resolve();
        projections.splice(i, 1);
      }
  };
  const ready = Promise.all([editor.ready, waitPanels]).then(async () => {
    if (!disposed) {
      readyState = true;
      refresh();
      await project();
    }
  });
  const instance: PresentationV3WorkbenchInstance = {
    element: root,
    editor,
    ready,
    commands: () => registry.commands(),
    executeCommand: async (id) => {
      await registry.executeCommand(id);
      await project();
    },
    subscribeCommands: (listener) => registry.subscribeCommands(listener),
    setMode: async (next) => {
      await applyMode(next, true);
      await project();
    },
    setTab: changeTab,
    async flush(): Promise<void> {
      if (!preparedHostDepth) await registry.queue.settled();
      await panels?.flushNotes();
      await current().finishTextEdit();
      await current().idle();
      await session.flush();
      await project();
    },
    async settled(): Promise<void> {
      if (!preparedHostDepth) await registry.queue.settled();
      await current().idle();
      await project();
    },
    dispose(): void {
      if (disposed) return;
      disposed = true;
      modeGeneration++;
      projected(Infinity);
      panelReady();
      offResize();
      off();
      offCommands();
      registry.dispose();
      root.removeEventListener("keydown", keydown, true);
      painter.cancel();
      panels?.dispose();
      if (document.fullscreenElement === editor?.element)
        void document.exitFullscreen().catch(() => {});
      editor?.dispose();
    },
  };
  refresh();
  return {
    editor,
    instance,
    registry,
    settings,
    get state() {
      return state;
    },
    get disposed() {
      return disposed;
    },
    get props() {
      return config;
    },
    run,
    report,
    refresh,
    unavailable,
    key,
    format,
    paintFormat,
    projected,
    setTab: changeTab,
    openFontDialog: textTools.openFontDialog,
    openParagraphDialog: textTools.openParagraphDialog,
    setPanel(panel): void {
      panels = panel;
      void panel.ready.then(panelReady, panelFailed);
    },
    updateProps(next): void {
      if (disposed) return;
      const previous = config;
      config = next;
      if (previous.fonts !== next.fonts)
        editor?.stage.setFonts(next.fonts ?? []);
      if (suppliedMode !== next.mode) {
        suppliedMode = next.mode;
        if (next.mode !== undefined && next.mode !== targetMode)
          void applyMode(next.mode, false).catch(report);
      }
      refresh();
    },
  };
}
