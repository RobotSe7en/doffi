import { DocumentError } from "@doffi/core";
import type { PresentationParagraphProperties, PresentationTextFormat, PresentationTextBoxProperties } from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import type { PresentationV3Editor, PresentationV3EditorState, PresentationV3TextFormatState } from "../presentation-v3/index.js";
import type { WorkbenchCommandTarget, WorkbenchContextMenuItem } from "./contracts.js";
import { createWorkbenchComboBox } from "./combobox.js";
import type { WorkbenchComboBox } from "./combobox.js";
import { createWorkbenchColorMenu } from "./color-picker.js";
import type { WorkbenchColorMenu } from "./color-picker.js";
import { CJK_FONTS, officeSizePresets, parseOfficeFontSize } from "./font-presets.js";
import { createWorkbenchGroup, createWorkbenchButton, createWorkbenchSplitButton } from "./ribbon-shell.js";
import { createWorkbenchMenu } from "./menu.js";
import type { WorkbenchMenu } from "./menu.js";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
import { attachWorkbenchFieldList } from "./field-list.js";
import { workbenchCommandIcon } from "./icons.js";

export interface PresentationV3TextToolsOptions {
  readonly root: () => HTMLElement;
  readonly editor: () => PresentationV3Editor;
  readonly target: WorkbenchCommandTarget;
  readonly state: () => PresentationV3EditorState | undefined;
  readonly fonts: () => readonly WordWebFont[];
  readonly missingFonts: () => readonly string[];
  readonly run: (work: () => void | Promise<unknown>) => Promise<void>;
  readonly onError: (error: unknown) => void;
}
const noFormat: PresentationV3TextFormatState = { bold: false, italic: false, underline: false };
const fontName = (value: string): string => value.trim().replace(/^"|"$/g, "");
/** Native DOM tools are shared by the plain workbench and its thin React host. */
export class PresentationV3TextTools {
  private readonly controlCleanups: (()=>void)[] = [];
  private readonly menus: WorkbenchMenu[] = [];
  private readonly combos: WorkbenchComboBox[] = [];
  private readonly colors: WorkbenchColorMenu[] = [];
  private readonly dialogs = new Set<WorkbenchDialog>();
  private readonly dialogCleanups = new Map<WorkbenchDialog, () => void>();
  private font: WorkbenchComboBox | undefined;
  private size: WorkbenchComboBox | undefined;
  private color: WorkbenchColorMenu | undefined;
  private disposed = false;
  constructor(private readonly host: PresentationV3TextToolsOptions) {}
  private state(): PresentationV3TextFormatState { const state = this.host.state(); return state?.textEditing ?? state?.selectionTextFormat ?? noFormat; }
  private names(): readonly string[] { const state = this.state(); return [...new Set([...this.themeFonts(), ...this.host.fonts().flatMap(font => [font.family, ...font.aliases]), ...CJK_FONTS, "Arial", "Calibri", "Cambria", "Times New Roman", "Liberation Sans", "Liberation Serif", state.ascii ?? "", state.eastAsia ?? ""].filter(Boolean))]; }
  private themeFonts(): readonly string[] {
    const scene = this.host.state() ? this.host.editor().stage.scene : undefined, css = scene?.resolver.get(scene.source);
    return css ? [...new Set(["major", "minor"].flatMap(kind => ["ascii", "east-asia"].map(role => fontName(css["--office-" + kind + "-" + role] ?? ""))).filter(Boolean))] : [];
  }
  private key(): string { const state = this.host.state(); return [state?.slides[state.activeSlideIndex]?.chunkId, state?.selectedObjects.map(o => o.nodeId).join(","), state?.activeTableCell?.cellNodeId, state?.textEditing?.nodeId, state?.textEditing?.from, state?.textEditing?.to].join(":"); }
  private format(format: PresentationTextFormat): Promise<void> { const key = this.key(); return this.host.run(() => { if (key !== this.key()) throw new DocumentError("RevisionConflict", "命令等待期间选区已改变。"); return this.host.editor().formatSelection(format); }); }
  private button(parent: HTMLElement, id: string, label?: string): HTMLButtonElement { return createWorkbenchButton(parent, id, this.host.target, label, this.host.onError, workbenchCommandIcon(id==="text-sub"?"subscript":id==="text-super"?"superscript":id)); }
  private menu(parent: HTMLElement, id: string, label: string, items: () => readonly WorkbenchContextMenuItem[]): void {
    const trigger = parent.ownerDocument.createElement("button"); trigger.type = "button"; trigger.textContent = label + " ▾"; trigger.setAttribute("aria-label", label); trigger.dataset.commandId = id; parent.append(trigger);
    this.menus.push(createWorkbenchMenu({ container: parent, trigger, label, items, onError: this.host.onError }));
  }
  render(parent: HTMLElement): void {
    const font = createWorkbenchGroup(parent, "字体", { id: "font-dialog", target: this.host.target, label: "字体设置", onError: this.host.onError });
    this.font = createWorkbenchComboBox(font, { label: "字体", options: () => this.names(), fontPreview: true, fonts: this.host.fonts, missingFonts: this.host.missingFonts, themeFonts: () => this.themeFonts(), queryLocalFonts: true, commandId: "font-family", onError: this.host.onError,
      commit: async value => { if (!value) return "请输入字体名称。"; await this.format({ ascii: JSON.stringify(value), eastAsia: JSON.stringify(value), cs: JSON.stringify(value) }); this.host.editor().focusTextSelection(); return undefined; },
      onHover: value => this.host.editor().previewTextFormat(value === null ? null : { ascii: JSON.stringify(value), eastAsia: JSON.stringify(value), cs: JSON.stringify(value) }), more: { label: "字体…", run: () => this.openFontDialog() } }); this.combos.push(this.font);
    this.size = createWorkbenchComboBox(font, { label: "字号", options: officeSizePresets.presentation.map(String), commandId: "font-size", onError: this.host.onError,
      commit: async raw => { const value = parseOfficeFontSize("presentation", raw); if (value === undefined) return "字号须为 1～3600 磅，步长 0.1。"; await this.format({ fontSize: value }); this.host.editor().focusTextSelection(); return undefined; }, onHover: raw => { const value = raw === null ? undefined : parseOfficeFontSize("presentation", raw); this.host.editor().previewTextFormat(value === undefined ? null : { fontSize: value }); }, more:{label:"字体…",run:()=>this.openFontDialog()} }); this.combos.push(this.size);
    for (const id of ["increase-font-size", "decrease-font-size", "bold", "italic"]) this.button(font, id);
    const underline=createWorkbenchSplitButton(font,{id:"underline",...(workbenchCommandIcon("underline")?{icon:workbenchCommandIcon("underline")!}:{}),label:"下划线",target:this.host.target,onError:this.host.onError,items:()=>[...[["single","单线"],["double","双线"],["dotted","点线"],["dashed","虚线"],["none","无"]].map(([id,label])=>({label:label!,...this.host.target.commands().find(command=>command.id==="underline-"+id),run:()=>this.host.target.executeCommand("underline-"+id)})),{label:"其他下划线…",run:()=>this.openFontDialog()}]});underline.toggle.setAttribute("aria-label","下划线线型");underline.menu.element.setAttribute("aria-label","下划线线型");this.controlCleanups.push(()=>underline.dispose());
    for(const id of ["strike","text-sub","text-super","clear-text-format"])this.button(font,id);
    this.menu(font, "character-spacing", "字符间距", () => ([[-3, "很紧"], [-1.5, "紧"], [0, "标准"], [3, "松"], [6, "很松"]] as const).map<WorkbenchContextMenuItem>(([value, label]) => ({ label, active: !this.state().mixed?.letterSpacing && this.state().letterSpacing === value, run: () => this.format({ letterSpacing: value }) })).concat([{ label: "其他间距…", active: false, run: async () => { this.openFontDialog("字符间距"); } }]));
    this.color = createWorkbenchColorMenu(font, { label: "字体颜色", split: true, commandId: "font-color", themeColors: () => this.state().themeColors ?? [], apply: async value => {await this.format({ color: value });this.host.editor().focusTextSelection();}, onHover: value => this.host.editor().previewTextFormat(value === null ? null : { color: value }), onError: this.host.onError }); this.colors.push(this.color);
    const paragraph = createWorkbenchGroup(parent, "段落", { id: "paragraph-dialog", target: this.host.target, label: "段落和文本布局设置", onError: this.host.onError });
    for (const id of ["text-bullet", "text-numbering", "text-level-down", "text-level-up", "text-align-left", "text-align-center", "text-align-right", "text-align-justify"]) this.button(paragraph, id);
    this.menu(paragraph, "line-spacing", "行距", () => [1, 1.5, 2, 2.5, 3].map(value => ({ label: value.toFixed(1), active: !this.state().mixed?.lineHeight && this.state().lineHeight === value, run: () => this.host.run(() => this.host.editor().setParagraphAndTextLayout({ paragraph: { lineHeight: value } })) })).concat([{ label: "行距选项…", active: false, run: async () => { this.openParagraphDialog(); } }]));
    this.menu(paragraph, "text-anchor", "对齐文本", () => ([["t", "顶端"], ["ctr", "居中"], ["b", "底端"]] as const).map(([anchor, label]) => ({ label, active: !this.state().mixed?.textAnchor && this.state().textAnchor === anchor, run: () => this.host.run(() => this.host.editor().setParagraphAndTextLayout({ textBox: { anchor } })) })));
    this.update();
  }
  update(): void {
    if (this.disposed || !this.host.state()) return; const state = this.state(), commands = this.host.target.commands(), enabled = (id: string): boolean => commands.find(command => command.id === id)?.enabled ?? false;
    if (this.font && this.font.input.disabled === enabled("font-family")) this.font.setDisabled(!enabled("font-family")); if (this.size && this.size.input.disabled === enabled("font-size")) this.size.setDisabled(!enabled("font-size")); if (this.color && this.color.button.disabled === enabled("font-color")) this.color.setDisabled(!enabled("font-color"));
    if (!enabled("font-dialog") || !enabled("paragraph-dialog")) this.menus.forEach(menu => menu.close());
    const family = state.mixed?.fontFamily ? "" : state.fontFamily ?? state.ascii ?? "", size = state.mixed?.fontSize ? "" : state.fontSize === undefined ? "" : String(state.fontSize);
    if (this.font && this.font.input.value !== family && this.font.input !== (this.font.input.getRootNode() as Document | ShadowRoot).activeElement) this.font.setValue(family);
    if (this.size && this.size.input.value !== size && this.size.input !== (this.size.input.getRootNode() as Document | ShadowRoot).activeElement) this.size.setValue(size);
    if (this.color && (this.color.button.dataset.currentColor ?? "") !== (state.color ?? "")) { this.color.button.dataset.currentColor = state.color ?? ""; this.color.setValue(state.color ?? "#000000"); }
    if(this.font)this.font.input.placeholder=state.mixed?.fontFamily?"混合":"";if(this.size)this.size.input.placeholder=state.mixed?.fontSize?"混合":"";
    if(this.color){this.color.button.style.borderBottomStyle=state.mixed?.color?"dashed":"solid";this.color.button.setAttribute("aria-valuetext",state.mixed?.color?"混合":state.color??"");}
    for (const dialog of this.dialogs) { if (this.host.state()?.mode !== "edit" || this.host.state()?.textEditing?.composing) dialog.close(); }
  }
  private dialog(title: string, submit: () => Promise<void>): WorkbenchDialog {
    const key = this.key(), editor = this.host.editor(), ui = createWorkbenchDialog(this.host.root().ownerDocument, { title, width: "574px", container: this.host.root(), selectionKey: () => this.key(), restoreFocus: (_submitted, changed) => { editor.previewTextFormat(null); if (!changed && !this.disposed) editor.focusTextSelection(); }, onSubmit: async () => { editor.previewTextFormat(null); if (key !== this.key()) throw new DocumentError("RevisionConflict", "属性窗口打开后选区已改变，请重新打开。" ); await this.host.run(() => { if (key !== this.key()) throw new DocumentError("RevisionConflict", "属性命令等待期间选区已改变，请重新打开。" ); return submit(); }); } });
    this.dialogs.add(ui); ui.dialog.addEventListener("close", () => { this.dialogs.delete(ui); if (!this.dialogs.size) editor.previewTextFormat(null); }); return ui;
  }
  openFontDialog(tab: "字体" | "字符间距" = "字体"): void {
    const state = this.state(), changed: Record<string, unknown> = {}, disposers: (() => void)[] = [];
    const ui = this.dialog("字体", async () => { if (Object.keys(changed).length) await this.host.editor().formatSelection(changed as PresentationTextFormat); });
    const document = ui.dialog.ownerDocument, font = ui.tab("字体"), spacing = ui.tab("字符间距"), grid = document.createElement("div"); grid.className = "dialog-grid"; font.append(grid);
    const spacingPreview=document.createElement("div");spacingPreview.className="dialog-preview";spacingPreview.textContent="字符间距预览 AaBb 中文 123";spacingPreview.setAttribute("aria-label","字符间距预览");spacing.append(spacingPreview);
    const preview = document.createElement("div"); preview.className = "dialog-preview"; preview.textContent = "字体预览 AaBb 中文 123"; font.append(preview);
    const refresh = (): void => { const next = { ...state, ...changed }; preview.style.fontFamily = String(next.ascii || next.eastAsia || next.fontFamily || "sans-serif"); preview.style.fontSize = Math.min(Number(next.fontSize ?? 18),40) + "pt"; preview.style.fontWeight = next.bold ? "bold" : "normal"; preview.style.fontStyle = next.italic ? "italic" : "normal"; preview.style.color = String(next.color || "#000000"); preview.style.textDecorationLine = [next.underlineStyle !== "none" && (next.underline || changed.underlineStyle) ? "underline" : "", next.strike ? "line-through" : ""].filter(Boolean).join(" ") || "none"; preview.style.textDecorationStyle = next.underlineStyle === "none" ? "solid" : next.underlineStyle ?? "solid"; preview.style.verticalAlign = next.verticalAlign ?? "baseline"; preview.style.fontVariant = next.fontVariant ?? "normal"; preview.style.textTransform = next.textTransform ?? "none"; preview.style.letterSpacing = Number(next.letterSpacing ?? 0) + "pt"; spacingPreview.style.cssText=preview.style.cssText;this.host.editor().previewTextFormat(Object.keys(changed).length ? changed as PresentationTextFormat : null); };
    const input = (parent: HTMLElement, label: string, value: string, type = "text", onChange?: (field: HTMLInputElement) => void): HTMLInputElement => { const wrap = document.createElement("label"), field = document.createElement("input"); wrap.append(label, field); field.type = type; field.value = value; field.setAttribute("aria-label", label); parent.append(wrap); const mixed=label==="西文字体"?state.mixed?.ascii||state.mixed?.fontFamily:label==="中文字体"?state.mixed?.eastAsia||state.mixed?.fontFamily:label==="字号（磅）"?state.mixed?.fontSize:label==="字体颜色"?state.mixed?.color:label==="间距（磅）"?state.mixed?.letterSpacing:false;if(mixed){field.placeholder="混合";field.setAttribute("aria-valuetext","混合");field.dataset.mixed="true";}
    field.addEventListener("input", () => { delete field.dataset.mixed;field.removeAttribute("aria-valuetext");onChange?.(field); if (field.checkValidity()) refresh(); }); return field; };
    const latin = input(grid, "西文字体", state.mixed?.ascii ? "" : state.ascii || state.fontFamily || "", "text", field => { if (!field.value.trim()) { delete changed.ascii; delete changed.hAnsi; } else { changed.ascii = JSON.stringify(field.value); changed.hAnsi = JSON.stringify(field.value); } });
    const cjk = input(grid, "中文字体", state.mixed?.eastAsia ? "" : state.eastAsia || state.fontFamily || "", "text", field => { if (!field.value.trim()) delete changed.eastAsia; else changed.eastAsia = JSON.stringify(field.value); });
    for (const field of [latin, cjk]) disposers.push(attachWorkbenchFieldList(field, this.names(), undefined, true).dispose);
    if (this.host.missingFonts().some(name => name === latin.value || name === cjk.value)) { const note = document.createElement("p"); note.textContent = "所选字体缺失，预览使用替代字体，源字体名保持不变。"; font.append(note); }
    const select = (parent: HTMLElement, label: string, values: readonly (readonly [string, string])[], value: string, change: (value: string) => void): HTMLSelectElement => { const wrap = document.createElement("label"), field = document.createElement("select"); wrap.append(label, field); field.setAttribute("aria-label", label); if (!value) { const option = document.createElement("option"); option.value = ""; option.textContent = "混合"; field.append(option); } for (const [key, name] of values) { const option = document.createElement("option"); option.value = key; option.textContent = name; field.append(option); } field.value = value; field.addEventListener("change", () => { if (field.value !== "") change(field.value); refresh(); }); parent.append(wrap); return field; };
    select(grid, "字形", [["normal", "常规"], ["bold", "加粗"], ["italic", "斜体"], ["boldItalic", "加粗斜体"]], state.mixed?.bold || state.mixed?.italic ? "" : state.bold ? state.italic ? "boldItalic" : "bold" : state.italic ? "italic" : "normal", value => { changed.bold = value === "bold" || value === "boldItalic"; changed.italic = value === "italic" || value === "boldItalic"; });
    const size = input(grid, "字号（磅）", state.mixed?.fontSize ? "" : String(state.fontSize ?? 18), "number", field => { if (!field.value.trim()) { delete changed.fontSize; field.setCustomValidity(""); return; } const size = parseOfficeFontSize("presentation", field.value, "dialog"); field.setCustomValidity(size === undefined ? "字号须为 1～4000 磅，步长 0.1。" : ""); if (size !== undefined) changed.fontSize = size; }); size.min = "1"; size.max = "4000"; size.step = ".1"; disposers.push(attachWorkbenchFieldList(size, officeSizePresets.presentation.map(String)).dispose);
    const effects = document.createElement("fieldset"), legend = document.createElement("legend"); legend.textContent = "效果"; effects.append(legend); font.append(effects);
    const rgb=/^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(state.color??""),color=rgb?"#"+rgb.slice(1).map(channel=>Number(channel).toString(16).padStart(2,"0")).join(""):state.color;
    input(grid, "字体颜色", /^#[0-9a-f]{6}$/i.test(color ?? "") ? color! : "#000000", "color", field => { changed.color = field.value; });
    select(grid, "下划线样式", [["none", "(无)"], ["solid", "单线"], ["double", "双线"], ["dotted", "点线"], ["dashed", "虚线"]], state.mixed?.underlineStyle ? "" : state.underlineStyle ?? (state.underline ? "solid" : "none"), value => { changed.underlineStyle = value; changed.underline = value !== "none"; });
    const boxes = new Map<string, HTMLInputElement>();
    const effect = (label: string, key: string, yes: unknown, no: unknown, checked: boolean, mixed: boolean): void => { const wrap = document.createElement("label"), box = document.createElement("input"); box.type = "checkbox"; box.checked = checked; box.indeterminate = mixed; box.setAttribute("aria-label", label); wrap.append(box, label); effects.append(wrap); boxes.set(label, box); box.addEventListener("change", () => { box.indeterminate = false; changed[key] = box.checked ? yes : no; if (box.checked && (label === "上标" || label === "下标")) {const other=boxes.get(label === "上标" ? "下标" : "上标")!;other.checked=false;other.indeterminate=false;} if (box.checked && (label === "小型大写字母" || label === "全部大写字母")) { const other = label === "小型大写字母" ? "全部大写字母" : "小型大写字母"; boxes.get(other)!.checked = false;boxes.get(other)!.indeterminate=false; changed[label === "小型大写字母" ? "textTransform" : "fontVariant"] = label === "小型大写字母" ? "none" : "normal"; } refresh(); }); };
    effect("删除线", "strike", true, false, state.strike ?? false, state.mixed?.strike ?? false); effect("小型大写字母", "fontVariant", "small-caps", "normal", state.fontVariant === "small-caps", state.mixed?.fontVariant ?? false); effect("全部大写字母", "textTransform", "uppercase", "none", state.textTransform === "uppercase", state.mixed?.textTransform ?? false); effect("上标", "verticalAlign", "super", "baseline", state.verticalAlign === "super", state.mixed?.verticalAlign ?? false); effect("下标", "verticalAlign", "sub", "baseline", state.verticalAlign === "sub", state.mixed?.verticalAlign ?? false);
    const interval = input(spacing, "间距（磅）", state.mixed?.letterSpacing ? "" : String(state.letterSpacing ?? 0), "number", field => { if (!field.value.trim()) delete changed.letterSpacing; else changed.letterSpacing = Number(field.value); }); interval.min = "-1000"; interval.max = "1000"; interval.step = ".1";
    const cleanup = (): void => { disposers.splice(0).forEach(dispose => dispose()); this.dialogCleanups.delete(ui); }; this.dialogCleanups.set(ui, cleanup); ui.dialog.addEventListener("close", cleanup, { once: true }); refresh(); ui.selectTab(tab); ui.show();
  }
  openParagraphDialog(): void {
    const state = this.state(), paragraph: Record<string, unknown> = {}, textBox: Record<string, unknown> = {}; let listKind: "none" | "bullet" | "number" | undefined;
    const ui = this.dialog("段落和文本布局", async () => { await this.host.editor().setParagraphAndTextLayout({ ...(Object.keys(paragraph).length ? { paragraph: paragraph as PresentationParagraphProperties } : {}), ...(listKind ? { listKind, listLevel: state.listLevel ?? 0 } : {}), ...(Object.keys(textBox).length ? { textBox: textBox as PresentationTextBoxProperties } : {}) }); });
    const document = ui.dialog.ownerDocument, p = ui.tab("段落"), layout = ui.tab("文本布局"); p.className = layout.className = "dialog-grid";
    const select = (parent: HTMLElement, label: string, values: readonly (readonly [string, string])[], value: string, change: (value: string) => void): void => { const wrap = document.createElement("label"), field = document.createElement("select"); field.setAttribute("aria-label", label); wrap.append(label, field); for (const [key, title] of [...(value === "" ? [["", "混合"]] : []), ...values]) { const option = document.createElement("option"); option.value = key!; option.textContent = title!; field.append(option); } field.value = value; field.addEventListener("change", () => { if (field.value !== "") change(field.value); }); parent.append(wrap); };
    select(p, "水平对齐", [["left", "左对齐"], ["center", "居中"], ["right", "右对齐"], ["justify", "两端对齐"]], state.mixed?.textAlign ? "" : state.textAlign ?? "left", value => { paragraph.textAlign = value; });
    select(p, "列表类型", [["none", "无列表"], ["bullet", "项目符号"], ["number", "编号列表"]], state.mixed?.listKind ? "" : state.listKind ?? "none", value => { listKind = value as typeof listKind; });
    const number = (label: string, value: number | undefined, min: number, max: number, key: string): void => { const wrap = document.createElement("label"), input = document.createElement("input"); input.type = "number"; input.min = String(min); input.max = String(max); input.step = "any"; input.value = value === undefined ? "" : String(value); input.setAttribute("aria-label", label); wrap.append(label, input); p.append(wrap); input.addEventListener("input", () => { if (!input.value.trim()) delete paragraph[key]; else paragraph[key] = Number(input.value); }); };
    number("行距倍数", state.mixed?.lineHeight ? undefined : state.lineHeight ?? 1, .1, 20, "lineHeight"); number("段前间距（磅）", state.mixed?.spaceBefore ? undefined : state.spaceBefore ?? 0, 0, 10000, "marginTop"); number("段后间距（磅）", state.mixed?.spaceAfter ? undefined : state.spaceAfter ?? 0, 0, 10000, "marginBottom");
    select(layout, "文本自适应", [["inherit", "继承布局"], ["none", "固定文本框"], ["normal", "溢出时缩小文字"], ["shape", "随文字扩展文本框"]], state.mixed?.autoFit ? "" : state.autoFit ?? "inherit", value => { textBox.autoFit = value === "inherit" ? null : value; });
    select(layout, "文本换行", [["inherit", "继承换行"], ["true", "自动换行"], ["false", "不换行"]], state.mixed?.wrap ? "" : state.wrap === null || state.wrap === undefined ? "inherit" : String(state.wrap), value => { textBox.wrap = value === "inherit" ? null : value === "true"; });
    select(layout, "垂直对齐", [["inherit", "继承布局"], ["t", "顶端"], ["ctr", "居中"], ["b", "底端"]], state.mixed?.textAnchor ? "" : state.textAnchor ?? "inherit", value => { textBox.anchor = value === "inherit" ? null : value; });
    if (!this.host.state()?.selectedObjects.some(object => object.type === "text" || object.type === "geometry")) ui.setTabDisabled("文本布局", true);
    ui.show();
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.host.editor().previewTextFormat(null); this.dialogs.forEach(dialog => dialog.dispose()); this.dialogs.clear(); for (const cleanup of [...this.dialogCleanups.values()]) cleanup(); this.dialogCleanups.clear(); this.menus.forEach(menu => menu.dispose()); this.combos.forEach(combo => combo.dispose()); this.colors.forEach(color => color.dispose()); this.controlCleanups.splice(0).forEach(cleanup=>cleanup()); }
}
