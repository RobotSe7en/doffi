import { DocumentError, DrawingPresetSchema } from "@doffi/core";
import type { PresentationKernelSession, PresentationObject } from "@doffi/core";
import { mountPresentationV3Editor } from "../presentation-v3/index.js";
import type { PresentationV3Editor, PresentationV3EditorOptions, PresentationV3EditorState } from "../presentation-v3/index.js";
import { presentationV3TableCells } from "../presentation-v3/state.js";
import type { PresentationV3TableCellRef } from "../presentation-v3/state.js";
import type { WorkbenchHostActions, WorkbenchInstance, WorkbenchMode, WorkbenchOptions, WorkbenchTabSpec, WorkbenchContextualTabSpec, WorkbenchUpdate } from "./contracts.js";
import { createWorkbenchCommandRegistry } from "./command-registry.js";
import type { WorkbenchCommandSpec } from "./command-registry.js";
import { createRibbonShell, createWorkbenchButton, createWorkbenchGroup } from "./ribbon-shell.js";
import { workbenchCommandIcon } from "./icons.js";
import type { RibbonShell } from "./ribbon-shell.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { presentationWorkbenchStyles } from "./presentation-styles.js";
import { PresentationV3TextTools } from "./presentation-text-dialogs.js";
import { PresentationV3WorkbenchPanels } from "./presentation-panels.js";

export interface PresentationV3WorkbenchOptions extends Omit<PresentationV3EditorOptions, "mode" | "thumbnails" | "chrome">, WorkbenchOptions {}
export interface PresentationV3WorkbenchInstance extends WorkbenchInstance<PresentationV3Editor> {
  /** Commit external notes and text without destroying the host-owned session.
   * A host onPrint callback must synchronously open its preview window, then
   * await this method before exporting. The print callback preserves activation. */
  flush(): Promise<void>;
  settled(): Promise<void>;
}
const shapeNames: Readonly<Record<string, string>> = { rect: "矩形", roundRect: "圆角矩形", ellipse: "椭圆", triangle: "三角形", diamond: "菱形", parallelogram: "平行四边形", trapezoid: "梯形", pentagon: "五边形", hexagon: "六边形", rightArrow: "右箭头", leftArrow: "左箭头", upArrow: "上箭头", downArrow: "下箭头", leftRightArrow: "双向箭头", chevron: "燕尾箭头", line: "直线", arc: "弧形" };
export function mountPresentationV3Workbench(container: HTMLElement, session: PresentationKernelSession, options: PresentationV3WorkbenchOptions = {}): PresentationV3WorkbenchInstance {
  const document = container.ownerDocument;
  let textTools: PresentationV3TextTools | undefined;
  let editor: PresentationV3Editor | undefined, panels: PresentationV3WorkbenchPanels | undefined, shell: RibbonShell | undefined, state: PresentationV3EditorState | undefined, disposed = false, readyState = false, immediatePrinting = false, modeGeneration = 0, preparedHostDepth = 0, config: PresentationV3WorkbenchOptions = { ...options, mode: options.mode ?? "edit" };
  let mode: WorkbenchMode = config.mode!, targetMode: WorkbenchMode = mode, syncing = false;
  let preset: Extract<PresentationObject, { kind: "geometry" }>["preset"] = "rect", chartKind: "column" | "line" | "pie" = "column", quickRows = 2, quickColumns = 2, mergeRow = 1, mergeColumn = 2;
  const report = (error: unknown): void => { if (disposed) return; if (config.onError) config.onError(error); else { alert.textContent = error instanceof Error ? error.message : String(error); alert.hidden = false; } };
  const alert = document.createElement("div"); alert.className = "wb-error"; alert.setAttribute("role", "alert"); alert.hidden = true;
  const composing = (): boolean => !!state?.notesComposing || !!state?.textEditing?.composing;
  const current = (): PresentationV3Editor => { if (!editor || disposed) throw new DocumentError("InvalidOperation", "演示文稿工作台已卸载。"); return editor; };
  const editable = (): boolean => state?.mode === "edit" && !state.presenting;
  const selected = (): boolean => !!state?.selectedObjects.length;
  const activeTable = (): boolean => !!state?.activeTableCell || !!state?.selectedObjects.some(object => object.type === "table");
  const activeChart = (): boolean => state?.selectedObjects.length === 1 && state.selectedObjects[0]?.type === "chart";
  const activeObject = (): boolean => !!state?.selectedObjects.length && !state.selectedObjects.some(object => object.type === "table" || object.type === "chart");
  const tableCells = (): readonly PresentationV3TableCellRef[] => {
    const chunkId = editor?.stage.activeChunkId, view = chunkId ? session.getSlide(chunkId) : undefined, id = state?.activeTableCell?.tableNodeId ?? state?.selectedObjects.find(object => object.type === "table")?.nodeId;
    return view && id ? presentationV3TableCells(view, id) : [];
  };
  const cell = (): PresentationV3TableCellRef | undefined => state?.activeTableCell ?? tableCells()[0];
  const command = (id: string, label: string, work: () => void | Promise<unknown>, editing = true, extra: Omit<WorkbenchCommandSpec, "id" | "label" | "run" | "editing"> = {}): WorkbenchCommandSpec => ({ id, label, editing, ...extra, run: async () => { await panels?.flushNotes(); await current().idle(); await work(); await current().idle(); } });
  const host = (id: string, label: string, key: keyof Pick<WorkbenchHostActions, "onNew" | "onOpen" | "onExportNative" | "onExportPdf" | "onExportPng" | "onPrint">): WorkbenchCommandSpec => command(id, label, async () => { preparedHostDepth++; try { await config.hostActions?.[key]?.(); } finally { preparedHostDepth--; } }, false, { enabled: () => !!config.hostActions?.[key] || key === "onOpen" && !!config.hostActions?.onOpenFile, reason: () => "宿主未配置" + label, ...(key === "onPrint" ? { immediate: true } : {}) });
  const image = document.createElement("input"); image.type = "file"; image.accept = ".png,.jpg,.jpeg,.webp"; image.setAttribute("aria-label", "插入图片文件"); image.className = "wb-ppt-file"; image.dataset.commandId = "insert-image"; image.addEventListener("change", () => { const file = image.files?.[0]; image.value = ""; if (file) void run(() => current().insertImageFile(file)).catch(report); });
  const openFile = document.createElement("input"); openFile.type = "file"; openFile.accept = ".pptx"; openFile.className = "wb-ppt-file"; openFile.setAttribute("aria-label", "打开 PPTX 文件"); openFile.addEventListener("change", () => { const file = openFile.files?.[0]; openFile.value = ""; if (file && config.hostActions?.onOpenFile) void run(() => config.hostActions!.onOpenFile!(file), false).catch(report); });
  const specs: WorkbenchCommandSpec[] = [
    host("new", "新建演示文稿", "onNew"), { id: "open", label: "打开 PPTX", immediate: true, enabled: () => !!config.hostActions?.onOpen || !!config.hostActions?.onOpenFile, reason: () => "宿主未配置打开 PPTX", run: () => config.hostActions?.onOpen ? config.hostActions.onOpen() : openFile.click() }, host("export-native", "下载 PPTX", "onExportNative"), host("export-pdf", "下载 PDF", "onExportPdf"), host("export-png", "下载 PNG", "onExportPng"), { id: "print", label: "打印预览", immediate: true, enabled: () => !!config.hostActions?.onPrint, reason: () => "宿主未配置打印预览", run: () => {
      immediatePrinting = true;
      try { return Promise.resolve(config.hostActions?.onPrint?.()).finally(() => { immediatePrinting = false; }); } catch (error) { immediatePrinting = false; throw error; }
    } },
    command("undo", "撤销", () => session.undo(), true, { enabled: () => !!state?.canUndo }), command("redo", "重做", () => session.redo(), true, { enabled: () => !!state?.canRedo }),
    command("add-slide", "新建幻灯片", () => current().addSlide()), command("duplicate-slide", "复制幻灯片", () => current().duplicateSlide()), command("delete-slide", "删除幻灯片", () => current().deleteSlide(), true, { enabled: () => (state?.slideCount ?? 0) > 1 }),
    command("slide-up", "上移幻灯片", () => current().reorderSlide(state?.slides[(state?.activeSlideIndex ?? 0) - 1]?.chunkId), true, { enabled: () => (state?.activeSlideIndex ?? 0) > 0 }), command("slide-down", "下移幻灯片", () => current().reorderSlide(state?.slides[(state?.activeSlideIndex ?? 0) + 2]?.chunkId), true, { enabled: () => (state?.activeSlideIndex ?? 0) + 1 < (state?.slideCount ?? 0) }),
    command("select-all", "全选对象", async () => { const e = current(); await e.finishTextEdit(); const chunkId = e.stage.activeChunkId, view = chunkId ? session.getSlide(chunkId) : undefined; e.select(view?.objects.filter(object => view.nodes.get(object.nodeId)?.parentId === view.descriptor.rootNodeId).map(object => object.nodeId) ?? []); }, false),
    command("copy", "复制对象", async () => { await current().copySelectedObjects(); }, false, { selection: true }), command("cut", "剪切对象", async () => { await current().cutSelectedObjects(); }, true, { selection: true }), command("paste", "粘贴对象", () => current().pasteObjects(), true, { enabled: () => !!state?.canPaste, reason: () => "请先复制或剪切对象" }), command("clone", "克隆对象", () => current().duplicateSelectedObjects(), true, { selection: true }), command("delete", "删除对象", () => current().deleteSelection(), true, { selection: true }),
    ...(["bold", "italic", "underline", "strike"] as const).map(field => command(field, field === "bold" ? "加粗" : field === "italic" ? "斜体" : field === "strike" ? "删除线" : "下划线", () => current().toggleFormat(field), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat), active: () => { const format = state?.textEditing ?? state?.selectionTextFormat; return format?.mixed?.[field] ? "mixed" : format?.[field] ?? false; } })),
    command("font-dialog", "字体…", () => textTools?.openFontDialog(), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) }),
    command("paragraph-dialog", "段落和文本布局…", () => textTools?.openParagraphDialog(), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) }),
    ...([["text-sub","下标","sub"],["text-super","上标","super"]] as const).map(([id,label,value])=>command(id,label,()=>{const format=state?.textEditing??state?.selectionTextFormat;return current().formatSelection({verticalAlign:format?.verticalAlign===value?"baseline":value});},true,{enabled:()=>!!(state?.textEditing??state?.selectionTextFormat),active:()=>{const format=state?.textEditing??state?.selectionTextFormat;return format?.mixed?.verticalAlign?"mixed":format?.verticalAlign===value;}})),
    ...([["single","solid","单线"],["double","double","双线"],["dotted","dotted","点线"],["dashed","dashed","虚线"],["none","none","无"]]as const).map(([id,value,label])=>command("underline-"+id,label,()=>current().formatSelection({underline:value!=="none",underlineStyle:value}),true,{enabled:()=>!!(state?.textEditing??state?.selectionTextFormat),active:()=>{const format=state?.textEditing??state?.selectionTextFormat;return format?.mixed?.underline||format?.mixed?.underlineStyle?"mixed":value==="none"?!format?.underline:!!format?.underline&&(format.underlineStyle??"solid")===value;}})),
    ...(["font-family", "font-size", "font-color", "character-spacing", "line-spacing", "text-anchor"] as const).map(id => command(id, ({ "font-family": "字体", "font-size": "字号", "font-color": "字体颜色", "character-spacing": "字符间距", "line-spacing": "行距", "text-anchor": "对齐文本" })[id], () => id === "line-spacing" || id === "text-anchor" ? textTools?.openParagraphDialog() : textTools?.openFontDialog(id === "character-spacing" ? "字符间距" : "字体"), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) && (id !== "text-anchor" || state!.selectedObjects.some(object => object.type === "text" || object.type === "geometry")) })),
    ...([1, -1] as const).map(delta => command(delta > 0 ? "increase-font-size" : "decrease-font-size", delta > 0 ? "增大字号" : "减小字号", () => { const value = (state?.textEditing ?? state?.selectionTextFormat)?.fontSize ?? 18, steps = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96]; const size = delta > 0 ? steps.find(size => size > value) ?? Math.min(3600, Math.floor(value / 10) * 10 + 10) : value > 96 ? Math.max(96, Math.ceil(value / 10) * 10 - 10) : steps.slice().reverse().find(size => size < value) ?? Math.max(1, value - 1); return current().formatSelection({ fontSize: Math.min(3600, size) }); }, true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) })),
    command("clear-text-format", "清除所有格式", () => current().clearTextFormatting(), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat) }),
    ...(["left", "center", "right", "justify"] as const).map(textAlign => command("text-align-" + textAlign, ({ left: "文本左对齐", center: "文本居中", right: "文本右对齐", justify: "文本两端对齐" })[textAlign], () => current().setParagraphAndTextLayout({ paragraph: { textAlign } }), true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat), active: () => { const format = state?.textEditing ?? state?.selectionTextFormat; return format?.mixed?.textAlign ? "mixed" : format?.textAlign === textAlign; } })),
    ...(["bullet", "number"] as const).map(listKind => command(listKind === "bullet" ? "text-bullet" : "text-numbering", listKind === "bullet" ? "项目符号" : "编号", () => { const format = state?.textEditing ?? state?.selectionTextFormat; return current().setParagraphAndTextLayout({ listKind: !format?.mixed?.listKind && format?.listKind === listKind ? "none" : listKind, listLevel: format?.listLevel ?? 0 }); }, true, { enabled: () => !!(state?.textEditing ?? state?.selectionTextFormat), active: () => { const format = state?.textEditing ?? state?.selectionTextFormat; return format?.mixed?.listKind ? "mixed" : format?.listKind === listKind; } })),
    ...([1, -1] as const).map(delta => command(delta > 0 ? "text-level-up" : "text-level-down", delta > 0 ? "增加列表级别" : "减少列表级别", () => { const format = state?.textEditing ?? state?.selectionTextFormat; return current().setParagraphAndTextLayout({ listKind: format?.listKind === "none" ? "bullet" : format?.listKind ?? "bullet", listLevel: Math.max(0, Math.min(8, (format?.listLevel ?? 0) + delta)) }); }, true, { enabled: () => { const format = state?.textEditing ?? state?.selectionTextFormat; return !!format && (delta > 0 ? (format.listLevel ?? 0) < 8 : (format.listLevel ?? 0) > 0); } })),
    command("front", "置顶", () => current().bringToFront(), true, { selection: true }), command("back", "置底", () => current().sendToBack(), true, { selection: true }), command("forward", "上移一层", () => current().bringForward(), true, { selection: true }), command("backward", "下移一层", () => current().sendBackward(), true, { selection: true }),
    ...(["left", "center", "right", "top", "middle", "bottom"] as const).map(axis => command("align-" + axis, ({ left: "左对齐", center: "水平居中", right: "右对齐", top: "顶端对齐", middle: "垂直居中", bottom: "底端对齐" })[axis], () => current().alignSelected(axis), true, { selection: true })),
    command("distribute-horizontal", "水平分布", () => current().distributeSelected("horizontal"), true, { enabled: () => (state?.selectedObjects.length ?? 0) >= 3 }), command("distribute-vertical", "垂直分布", () => current().distributeSelected("vertical"), true, { enabled: () => (state?.selectedObjects.length ?? 0) >= 3 }), command("group", "组合", () => current().groupSelection(), true, { enabled: () => (state?.selectedObjects.length ?? 0) > 1 }), command("ungroup", "取消组合", () => current().ungroupSelection(), true, { enabled: () => !!state?.selectedObjects.some(object => object.type === "group") }),
    command("insert-text", "插入文本框", () => current().insertTextBox()), command("insert-shape", "插入形状", () => current().insertShape(preset)), command("insert-table", "插入表格", () => current().insertTable(quickRows, quickColumns)), command("insert-table-dialog", "插入表格…", () => panels?.openTableDialog()), command("insert-chart", "插入图表", () => current().insertChart(chartKind)),
    { id: "insert-image", label: "插入图片", editing: true, immediate: true, run: () => image.click() },
    ...(["before", "after"] as const).map(position => command("table-row-" + position, position === "before" ? "上方插入行" : "下方插入行", () => current().insertTableRow(position), true, { enabled: activeTable })),
    ...(["before", "after"] as const).map(position => command("table-column-" + position, position === "before" ? "左侧插入列" : "右侧插入列", () => current().insertTableColumn(position), true, { enabled: activeTable })),
    command("table-delete-row", "删除行", () => current().deleteTableRow(), true, { enabled: () => activeTable() && Math.max(0, ...tableCells().map(value => value.row + value.rowSpan)) > 1 }), command("table-delete-column", "删除列", () => current().deleteTableColumn(), true, { enabled: () => activeTable() && Math.max(0, ...tableCells().map(value => value.column + value.colSpan)) > 1 }),
    command("table-merge", "合并单元格", () => current().mergeTableCells(cell()?.row ?? 0, cell()?.column ?? 0, mergeRow - 1, mergeColumn - 1), true, { enabled: () => { const at = cell(), cells = tableCells(); return !!at && mergeRow >= at.row + 1 && mergeColumn >= at.column + 1 && (mergeRow > at.row + 1 || mergeColumn > at.column + 1) && mergeRow <= Math.max(...cells.map(value => value.row + value.rowSpan)) && mergeColumn <= Math.max(...cells.map(value => value.column + value.colSpan)); } }), command("table-split", "拆分单元格", () => current().splitTableCell(), true, { enabled: () => (cell()?.rowSpan ?? 1) > 1 || (cell()?.colSpan ?? 1) > 1 }),
    command("chart-data", "编辑图表数据…", () => panels?.openChartDialog(), true, { enabled: activeChart }), command("chart-data-focus", "定位图表数据区", () => panels?.focusChartData(), false, { enabled: activeChart }),
    command("flip-horizontal", "水平翻转", () => current().setSelectionGeometry({ flipH: !state?.selectedObjects.every(object => object.flipH) }), true, { selection: true, active: () => state?.selectedObjects.every(object => object.flipH) ?? false }), command("flip-vertical", "垂直翻转", () => current().setSelectionGeometry({ flipV: !state?.selectedObjects.every(object => object.flipV) }), true, { selection: true, active: () => state?.selectedObjects.every(object => object.flipV) ?? false }),
    command("inspector", "对象属性", () => panels?.focusInspector(), false, { selection: true }),
    command("comments", "批注", () => { panels?.toggleComments(); }, false, { active: () => panels?.commentsVisible ?? false }),
    { id: "present-start", label: "开始放映", immediate: true, enabled: () => !state?.presenting, run: () => startSlideShow(false) }, { id: "present-current", label: "从当前幻灯片开始放映", immediate: true, enabled: () => !state?.presenting, run: () => startSlideShow(true) },
    command("fit", "幻灯片适应窗口", () => current().stage.resize(), false),
  ];
  const registry = createWorkbenchCommandRegistry(specs, () => ({ mode: state?.mode ?? config.mode ?? "edit", composing: composing(), selection: selected(), busy: !!config.busy || !readyState || immediatePrinting || !!state?.presenting }));
  const unavailable = (): boolean => disposed || !readyState || !!config.busy || !!registry.queue.pending || immediatePrinting || composing();
  const run = (work: () => void | Promise<unknown>, editing = true): Promise<void> => {
    if (disposed || composing() || editing && !editable()) return Promise.reject(new DocumentError("InvalidOperation", "当前不能执行该命令。"));
    return registry.queue.run(async token => { await panels?.flushNotes(); await current().idle(); token.assertCurrent(); if (composing() || editing && !editable()) throw new DocumentError("InvalidOperation", "命令上下文已改变。"); await work(); await current().idle(); });
  };
  const execute = (id: string): void => { void registry.executeCommand(id).catch(report); };
  const add = (parent: HTMLElement, ids: readonly string[]): void => { for (const id of ids) createWorkbenchButton(parent, id, registry, specs.find(spec => spec.id === id)!.label, report, workbenchCommandIcon(id)); };
  const selectControl = (parent: HTMLElement, label: string, values: readonly (readonly [string, string])[], value: string, change: (value: string) => void, commandId: string): HTMLSelectElement => {
    const select = document.createElement("select"); select.setAttribute("aria-label", label); select.dataset.commandId = commandId; for (const [key, text] of values) { const option = document.createElement("option"); option.value = key; option.textContent = text; select.append(option); } select.value = value; select.addEventListener("change", () => change(select.value)); parent.append(select); return select;
  };
  const numberControl = (parent: HTMLElement, label: string, value: number, change: (value: number) => void, commandId: string, max = 100): HTMLInputElement => {
    const field = document.createElement("input"); field.type = "number"; field.min = "1"; field.max = String(max); field.value = String(value); field.setAttribute("aria-label", label); if (commandId) field.dataset.commandId = commandId; else field.disabled = unavailable() || !editable() || !activeTable(); field.addEventListener("input", () => { change(Number(field.value)); refresh(); }); parent.append(field); return field;
  };
  let mergeRowInput: HTMLInputElement | undefined, mergeColumnInput: HTMLInputElement | undefined, cellKey = "";
  const tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[] = [
    { id: "file", label: "文件", render: parent => { for (const [id, label] of [["open", "打开 PPTX"], ["new", "新建演示文稿"], ["export-native", "导出 PPTX"], ["export-pdf", "下载 PDF"], ["export-png", "下载 PNG"], ["print", "打印预览…"]] as const) createWorkbenchButton(parent, id, registry, label, report, workbenchCommandIcon(id)); } },
    { id: "home", label: "开始", render: parent => { add(createWorkbenchGroup(parent, "历史"), ["undo", "redo"]); add(createWorkbenchGroup(parent, "幻灯片"), ["add-slide", "duplicate-slide", "delete-slide", "slide-up", "slide-down"]); add(createWorkbenchGroup(parent, "剪贴板与对象"), ["select-all", "copy", "cut", "paste", "clone", "delete"]); textTools?.render(parent); add(createWorkbenchGroup(parent, "排列"), ["front", "back", "forward", "backward", "align-left", "align-center", "align-right", "align-top", "align-middle", "align-bottom", "distribute-horizontal", "distribute-vertical", "group", "ungroup"]); } },
    { id: "insert", label: "插入", editOnly: true, render: parent => { const text = createWorkbenchGroup(parent, "对象"); add(text, ["insert-text"]); selectControl(text, "形状预设", DrawingPresetSchema.options.map(value => [value, shapeNames[value] ?? value] as const), preset, value => { preset = DrawingPresetSchema.parse(value); }, "insert-shape"); add(text, ["insert-shape", "insert-image"]); const table = createWorkbenchGroup(parent, "表格"); numberControl(table, "表格行数", quickRows, value => { quickRows = value; }, "insert-table"); numberControl(table, "表格列数", quickColumns, value => { quickColumns = value; }, "insert-table"); add(table, ["insert-table", "insert-table-dialog"]); const chart = createWorkbenchGroup(parent, "图表"); selectControl(chart, "图表类型", [["column", "柱形图"], ["line", "折线图"], ["pie", "饼图"]], chartKind, value => { chartKind = value as typeof chartKind; }, "insert-chart"); add(chart, ["insert-chart"]); } },
    { id: "slideshow", label: "幻灯片放映", render: parent => add(parent, ["present-start", "present-current"]) },
    { id: "review", label: "审阅", render: parent => { add(parent, ["comments"]); const count = document.createElement("span"); count.dataset.doffiCommentCount = ""; parent.append(count); } },
    { id: "view", label: "视图", render: parent => add(parent, ["fit", "inspector"]) },
    { id: "table-layout", label: "表格布局", contextual: true, isVisible: () => state?.mode === "edit" && activeTable(), render: parent => { add(parent, ["table-row-before", "table-row-after", "table-delete-row", "table-column-before", "table-column-after", "table-delete-column"]); mergeRowInput = numberControl(parent, "合并到行", mergeRow, value => { mergeRow = value; }, "", 10000); mergeColumnInput = numberControl(parent, "合并到列", mergeColumn, value => { mergeColumn = value; }, "", 10000); add(parent, ["table-merge", "table-split"]); } },
    { id: "chart-design", label: "图表设计", contextual: true, isVisible: () => state?.mode === "edit" && activeChart(), render: parent => add(parent, ["chart-data", "chart-data-focus"]) },
    { id: "object-format", label: "对象格式", contextual: true, isVisible: () => state?.mode === "edit" && activeObject(), render: parent => add(parent, ["front", "back", "forward", "backward", "align-left", "align-center", "align-right", "align-top", "align-middle", "align-bottom", "flip-horizontal", "flip-vertical", "inspector"]) },
    ...(options.contextualTabExtensions ?? []),
  ];
  textTools = new PresentationV3TextTools({ root: () => shell!.element, editor: () => editor!, target: registry, state: () => state, fonts: () => config.fonts ?? [], missingFonts: () => [...new Set([...(config.missingFonts ?? []), ...(editor?.stage.fonts.filter(font => font.substituted || font.missingCharacters.length > 0).map(font => font.requestedFamily) ?? [])])], run, onError: report });
  shell = createRibbonShell(container, { ...config, kind: "presentation", target: registry, tabs, onModeChange: mode => { void setMode(mode).catch(report); }, onError: report, composing });
  ensureWorkbenchStyle(shell.element, "doffi-workbench-presentation", presentationWorkbenchStyles); shell.element.insertBefore(alert, shell.content);
  const center = document.createElement("div"), editorHost = document.createElement("div"); center.className = "wb-ppt-center"; editorHost.className = "wb-editor-host"; editorHost.setAttribute("aria-label", "Presentation v3 文档画布"); center.append(editorHost); shell.content.append(center);
  shell.element.append(image, openFile); shell.trackControls(image);
  editor = mountPresentationV3Editor(editorHost, session, { ...options, stage: { ...options.stage, ...(config.fonts ? { fonts: config.fonts } : {}) }, mode: config.mode ?? "edit", thumbnails: false, chrome: { toolbar: false, notes: false, collaboration: false }, onError: report, onRequest: () => requestPrint() });
  panels = new PresentationV3WorkbenchPanels({ root: shell.element, content: shell.content, center, editor, target: registry, commandLabels: new Map(specs.map(spec => [spec.id, spec.label])), trackControls: element => shell!.trackControls(element), busy: unavailable, run, onError: report });
  const summary = document.createElement("span"), controls = document.createElement("div"), zoom = document.createElement("span"); controls.className = "wb-ppt-status-controls"; zoom.setAttribute("aria-label", "当前幻灯片缩放"); shell.status.append(summary, controls); controls.append(zoom); createWorkbenchButton(controls, "fit", registry, "幻灯片适应窗口", report, "slides"); createWorkbenchButton(controls, "present-current", registry, "从当前页放映", report, "slides");
  const refresh = (next?: PresentationV3EditorState): void => {
    if (disposed || !editor || !shell || syncing) return; syncing = true;
    try {
    state = next ?? editor.getState(); mode = state.mode; config = { ...config, mode };
    const at = cell(), key = at?.cellNodeId ?? ""; if (key !== cellKey) { cellKey = key; mergeRow = (at?.row ?? 0) + 1; mergeColumn = (at?.column ?? 0) + (at?.colSpan ?? 1) + 1; if (mergeRowInput) mergeRowInput.value = String(mergeRow); if (mergeColumnInput) mergeColumnInput.value = String(mergeColumn); }
    registry.refresh(); shell.update({ mode, busy: unavailable() });
    if (mergeRowInput) mergeRowInput.disabled = unavailable() || !editable() || !activeTable(); if (mergeColumnInput) mergeColumnInput.disabled = unavailable() || !editable() || !activeTable();
    panels?.update(state); textTools?.update(); summary.textContent = `第 ${state.activeSlideIndex + 1} / ${state.slideCount} 页 · 已选 ${state.selectedObjects.length} 个对象 · ${state.comments.length} 条批注 · ${state.mode === "edit" ? "编辑模式" : "查看模式"}`; zoom.textContent = `${Math.round(state.zoom * 100)}%`;
    for (const count of shell.element.querySelectorAll<HTMLElement>("[data-doffi-comment-count]")) count.textContent = `${state.comments.length} 条批注`;
    } finally { syncing = false; }
  };
  const off = editor.subscribe(next => refresh(next)), offCommands = registry.subscribeCommands(() => { if (!syncing) refresh(); });
  const offResize = editor.stage.onResize(scale => { zoom.textContent = `${Math.round(scale * 100)}%`; });
  const requestPrint = (): void => { config.onRequest?.("print"); execute("print"); };
  const keydown = (event: KeyboardEvent): void => {
    if (event.defaultPrevented || disposed || !event.composedPath().includes(shell!.element)) return;
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "d" && state?.textEditing) { event.preventDefault(); event.stopPropagation(); if (!composing()) execute("font-dialog"); return; }
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "p") { event.preventDefault(); event.stopPropagation(); if (!event.isComposing && !composing()) requestPrint(); return; }
    const target = event.composedPath()[0] as HTMLElement;
    if (!state?.presenting && ["PageUp", "PageDown", "Home", "End"].includes(event.key) && !target.closest("input,textarea,select,button,[contenteditable=true]")) {
      event.preventDefault(); event.stopPropagation(); const at = state?.activeSlideIndex ?? 0, count = state?.slideCount ?? 0, next = event.key === "Home" ? 0 : event.key === "End" ? count - 1 : at + (event.key === "PageUp" ? -1 : 1);
      if (next >= 0 && next < count && next !== at) void run(() => current().showSlide(next), false).catch(report); return;
    }
    if (event.key === "Escape" && (state?.presenting || document.fullscreenElement === editor?.element)) {
      event.preventDefault(); event.stopPropagation();
      if (editor?.getState().presenting) void editor.setPresentationMode(false).catch(report);
      else if (document.fullscreenElement === editor?.element) void document.exitFullscreen().catch(() => {});
      return;
    }
    if (event.key !== "F5") return;
    event.preventDefault(); event.stopPropagation(); if (composing()) { report(new DocumentError("InvalidOperation", "请先完成组合输入。")); return; }
    execute(event.shiftKey ? "present-current" : "present-start");
  };
  shell.element.addEventListener("keydown", keydown, true);
  async function startSlideShow(fromCurrent: boolean): Promise<void> {
    if (composing() || disposed) throw new DocumentError("InvalidOperation", "请先完成组合输入。");
    const e = current(), trigger = (shell!.element.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement | null;
    // The editor requests fullscreen synchronously; notes are flushed in parallel before navigation.
    const notes = panels?.flushNotes(); const presenting = e.startSlideShow(fromCurrent, trigger); await Promise.all([notes, presenting]);
  }
  async function applyMode(next: WorkbenchMode, notify: boolean): Promise<void> {
    if (next !== "readonly" && next !== "edit") throw new DocumentError("InvalidOperation", "未知工作台模式。");
    if (disposed) throw new DocumentError("InvalidOperation", "工作台已卸载。");
    if (next === targetMode) return;
    if (composing() || registry.queue.pending || immediatePrinting) throw new DocumentError("InvalidOperation", "请先完成当前输入或命令。");
    targetMode = next; const generation = ++modeGeneration;
    try {
      await panels?.flushNotes();
      if (disposed || generation !== modeGeneration) return;
      if (composing() || registry.queue.pending || immediatePrinting) throw new DocumentError("InvalidOperation", "请先完成当前输入或命令。");
      current().setMode(next); mode = next; config = { ...config, mode }; if (notify) config.onModeChange?.(next); refresh();
    } catch (error) { if (generation === modeGeneration) targetMode = mode; throw error; }
  }
  function setMode(next: WorkbenchMode): Promise<void> { return applyMode(next, true); }
  const ready = Promise.all([editor.ready, panels.ready]).then(() => { if (!disposed) { readyState = true; refresh(); } });
  const instance: PresentationV3WorkbenchInstance = {
    element: shell.element, editor, ready, commands: () => registry.commands(), executeCommand: id => registry.executeCommand(id), subscribeCommands: listener => registry.subscribeCommands(listener), setMode, setTab: id => shell?.setTab(id),
    update(next: WorkbenchUpdate): void { if (disposed) return; const { mode: nextMode, ...rest } = next; config = { ...config, ...rest }; if (rest.fonts !== undefined) editor?.stage.setFonts(rest.fonts); shell?.update(rest); if (nextMode !== undefined && nextMode !== targetMode) void applyMode(nextMode, false).catch(report); refresh(); },
    async flush(): Promise<void> { if (!preparedHostDepth) await registry.queue.settled(); await panels?.flushNotes(); await current().finishTextEdit(); await current().idle(); await session.flush(); },
    async settled(): Promise<void> { if (!preparedHostDepth) await registry.queue.settled(); await current().idle(); },
    dispose(): void { if (disposed) return; disposed = true; offResize(); off(); offCommands(); registry.dispose(); shell?.element.removeEventListener("keydown", keydown, true); panels?.dispose(); textTools?.dispose(); if (document.fullscreenElement === editor?.element) void document.exitFullscreen().catch(() => {}); editor?.dispose(); shell?.dispose(); },
  };
  refresh(); return instance;
}
