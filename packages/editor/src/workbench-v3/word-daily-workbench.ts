import { createOfficeIcon, workbenchCommandIcon } from "./icons.js";
import { wordCssMarks, builtinWordStyle, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { loadWordWebFonts } from "@doffi/render";
import type { WordFormat } from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import type { WordV3Editor } from "../word-v3/editor.js";
import { createWorkbenchComboBox } from "./combobox.js";
import type { WorkbenchComboBox } from "./combobox.js";
import { createWorkbenchColorMenu } from "./color-picker.js";
import type { WorkbenchColorMenu } from "./color-picker.js";
import { createWorkbenchGroup, createWorkbenchButton, createWorkbenchSplitButton } from "./ribbon-shell.js";
import { createWorkbenchMenu } from "./menu.js";
import type { WorkbenchMenu } from "./menu.js";
import { officeSizeLabel, officeSizePresets, parseOfficeFontSize, wordSizeNames } from "./font-presets.js";
import type { WorkbenchCommandSpec } from "./command-registry.js";
import type { WorkbenchCommandTarget, WorkbenchContextMenuItem } from "./contracts.js";
import { WordDailyDialogs } from "./word-dialogs.js";
import { WordStylesPane } from "./word-styles-pane.js";
import { WordListPane } from "./word-list-pane.js";
function wordCssToFormat(css: Readonly<Record<string, string | null>>): WordFormat {
    const values = Object.fromEntries(Object.entries(css).filter((entry): entry is [string, string] => typeof entry[1] === "string"));
    return { ...wordCssMarks(values), ...(values["font-weight"] !== undefined ? { bold: /bold|^[6-9]00$/.test(values["font-weight"]) } : {}), ...(values["font-style"] !== undefined ? { italic: values["font-style"] === "italic" } : {}), ...(values["text-decoration-line"] !== undefined ? { underline: values["text-decoration-line"].includes("underline"), strike: values["text-decoration-line"].includes("line-through") } : {}), ...Object.fromEntries(["ascii", "hAnsi", "eastAsia", "cs"].filter(role => values["--word-font-" + role] !== undefined).map(role => [role, values["--word-font-" + role]])) } as WordFormat;
}
export class WordDailyWorkbench {
    private combos: WorkbenchComboBox[] = [];
    private colors: WorkbenchColorMenu[] = [];
    private menus: WorkbenchMenu[] = [];
    private dialogs: WordDailyDialogs | undefined;
    private styles: WordStylesPane | undefined;
    private lists: WordListPane | undefined;
    private gallery: HTMLElement | undefined;
    private galleryCatalog: unknown;
    private stops: (() => void)[] = [];
    constructor(private readonly editor: WordV3Editor, private readonly root: () => HTMLElement, private readonly target: () => WorkbenchCommandTarget, private readonly run: (work: () => Promise<unknown>) => Promise<void>, private readonly error: (e: unknown) => void, private readonly fonts: () => readonly WordWebFont[], private readonly missingFonts: () => readonly string[]) { }
    private get fontNames(): readonly string[] { const state=this.editor.getState().selection;
        const sourceNames=[state?.fontFamily,state?.ascii,state?.hAnsi,state?.eastAsia,state?.cs,...this.editor.canvas.fontResolutions().map(font=>font.requestedFamily)].filter((name):name is string=>typeof name==="string").map(name=>name.replace(/^[\"\']|[\"\']$/g,""));
        return Array.from(new Set([...sourceNames,...this.fonts().map(font => font.family), "宋体", "等线", "微软雅黑", "黑体", "仿宋", "楷体", "Arial", "Calibri", "Aptos", "Times New Roman"])); }
    private get native(): WordDailyDialogs { return this.dialogs ??= new WordDailyDialogs(this.root(), this.editor, this.run, () => this.fontNames, this.fonts); }
    openParameter(id: string): void {
        if (id === "font-family" || id === "font-size") { const combo = this.combos[id === "font-family" ? 0 : 1]; combo?.input.focus({ preventScroll: true }); combo?.open(); }
        else if (id === "text-color" || id === "highlight") this.colors[id === "text-color" ? 0 : 1]?.open();
        else if (id === "line-height") this.native.openParagraph();
        else if (id === "paragraph-style") this.openStyles();
    }
    openFont(): void { this.native.openFont(); }
    openPasteSpecial(): void { this.native.openPasteSpecial(); }
    private openStyles(fromSelection = false): void { this.styles ??= new WordStylesPane(this.root(), this.editor, this.run, this.error); this.styles.open(undefined, fromSelection); }
    private openLists(): void { this.lists ??= new WordListPane(this.root(), this.editor, this.run, this.error); this.lists.open(); }
    specs(): readonly WorkbenchCommandSpec[] {
        const editor = this.editor, selection = () => !!editor.getState().selection, edit = (id: string, label: string, run: () => void | Promise<unknown>, active?: () => boolean | "mixed"): WorkbenchCommandSpec => ({ id, label, editing: true, enabled: selection, run, ...(active ? { active } : {}) });
        return [edit("font-dialog", "字体…", () => this.native.openFont()), edit("paragraph-dialog", "段落…", () => this.native.openParagraph()), edit("tabs-dialog", "制表位…", () => this.native.openTabs()), edit("paragraph-borders", "边框和底纹…", () => this.native.openBorders()), edit("paste-special", "选择性粘贴…", () => this.native.openPasteSpecial()), edit("styles-pane", "管理样式…", () => this.openStyles()), edit("style-from-selection", "根据格式创建新样式…", () => this.native.openStyleFromSelection()), edit("list-pane", "定义项目符号和编号…", () => this.openLists()),
            edit("font-grow", "增大字号", () => editor.commands.setFontSize(this.nextSize(1))), edit("font-shrink", "减小字号", () => editor.commands.setFontSize(this.nextSize(-1))),
            ...(["super", "sub"] as const).map(value => edit("vertical-" + value, value === "super" ? "上标" : "下标", () => editor.commands.format({ verticalAlign: editor.getState().selection?.verticalAlign === value ? "baseline" : value }), () => editor.getState().selection?.mixed.verticalAlign ? "mixed" : editor.getState().selection?.verticalAlign === value)),
            edit("char-border", "字符边框", () => editor.commands.format({ charBorder: editor.getState().selection?.charBorder && editor.getState().selection?.charBorder !== "none" ? "none" : "0.5pt solid #000000" }), () => editor.getState().selection?.mixed.charBorder ? "mixed" : !!editor.getState().selection?.charBorder && editor.getState().selection?.charBorder !== "none"), edit("char-shading", "字符底纹", () => editor.commands.format({ runShading: editor.getState().selection?.runShading && editor.getState().selection?.runShading !== "transparent" ? "transparent" : "#d9d9d9" }), () => editor.getState().selection?.mixed.runShading ? "mixed" : !!editor.getState().selection?.runShading && editor.getState().selection?.runShading !== "transparent"),
            { id: "format-painter", label: "格式刷", editing: true, enabled: selection, active: () => editor.commands.formatPainterMode !== "off", run: () => editor.commands.setFormatPainter(editor.commands.formatPainterMode === "off" ? "once" : "off") },
            { id: "format-marks", label: "显示编辑标记 ¶", active: () => editor.canvas.showFormattingMarks, run: () => editor.canvas.setShowFormattingMarks(!editor.canvas.showFormattingMarks) },
            edit("align-distributed", "分散对齐", () => editor.commands.setParagraphProperties({ align: "distributed" }), () => editor.getState().selection?.mixed.align ? "mixed" : editor.getState().selection?.align === "distributed"),
            ...(["sentence", "lower", "upper", "title", "toggle"] as const).map((mode, index) => ({ ...edit("case-" + mode, ["句首字母大写", "全部小写", "全部大写", "每个单词首字母大写", "切换大小写"][index]!, () => editor.commands.changeCase(mode)), enabled: selection })),
        ];
    }
    private points(): number { const value = this.editor.getState().selection?.fontSize; return typeof value === "number" ? value : parseFloat(value ?? "12") * (/px$/.test(String(value)) ? .75 : 1) || 12; }
    private nextSize(delta: number): number { const size = this.points(), presets = officeSizePresets.document; if(size>72)return delta>0?Math.min(1638,Math.floor(size/10)*10+10):Math.max(72,Math.ceil(size/10)*10-10); return delta > 0 ? presets.find(n => n > size) ?? Math.min(1638, Math.floor(size / 10) * 10 + 10) : [...presets].reverse().find(n => n < size) ?? Math.max(1, size > 72 ? Math.max(72, Math.ceil(size / 10) * 10 - 10) : size - 1); }
    private button(parent: HTMLElement, id: string, label?: string): HTMLButtonElement { return createWorkbenchButton(parent, id, this.target(), label, this.error,workbenchCommandIcon(({"vertical-super":"superscript","vertical-sub":"subscript","format-marks":"show-formatting-marks"} as Record<string,string>)[id]??id)); }
    private menu(parent: HTMLElement, label: string, items: () => readonly WorkbenchContextMenuItem[], command = "font-dialog"): void { const button = parent.ownerDocument.createElement("button"); button.type = "button"; button.textContent = label + " ▾"; button.setAttribute("aria-label", label); button.dataset.commandId = command; parent.append(button); this.menus.push(createWorkbenchMenu({ container: this.root(), trigger: button, label, items, beforeOpen: popup => { if(label!=="更多样式"||!this.gallery)return;const grid=popup.ownerDocument.createElement("div");grid.className="wb-style-grid";for(const original of this.gallery.querySelectorAll<HTMLButtonElement>("button")){const button=original.cloneNode(true)as HTMLButtonElement;button.addEventListener("click",()=>{this.menus.forEach(menu=>menu.close());original.click();});button.addEventListener("pointerenter",()=>original.dispatchEvent(new PointerEvent("pointerenter")));button.addEventListener("pointerleave",()=>this.editor.livePreview.clear());grid.append(button);}popup.prepend(grid); }, onClose:()=>this.editor.livePreview.clear(), onError: this.error })); }
    private split(parent: HTMLElement, id: string, label: string, menuLabel: string, items: () => readonly WorkbenchContextMenuItem[]): void { const split = createWorkbenchSplitButton(parent, { id, target: this.target(), label, items, ...(workbenchCommandIcon(id) ? { icon: workbenchCommandIcon(id)! } : {}), onError: this.error }); split.toggle.setAttribute("aria-label",menuLabel); split.menu.element.setAttribute("aria-label",menuLabel); this.stops.push(() => split.dispose()); }
    private choices<T extends string>(values: readonly T[], labels: readonly string[], work: (v: T) => Promise<unknown>): readonly WorkbenchContextMenuItem[] { return values.map((value, index) => ({ label: labels[index] ?? value, run: () => this.run(() => work(value)) })); }
    renderHome(panel: HTMLElement): void {
        const target = this.target(), editor = this.editor;
        const history = createWorkbenchGroup(panel, "历史");
        this.button(history, "undo");
        this.button(history, "redo");
        const clipboard = createWorkbenchGroup(panel, "剪贴板");
        for (const id of ["cut", "copy"])
            this.button(clipboard, id, id === "paste" ? "粘贴" : undefined);
        this.split(clipboard, "paste", "粘贴", "粘贴选项", () => ["paste", "paste-merge", "paste-plain", "paste-special"].map(id => ({ id, label: target.commands().find(c => c.id === id)?.label ?? id, enabled: target.commands().find(c => c.id === id)?.enabled ?? false, run: () => target.executeCommand(id) })));
        const painter=panel.ownerDocument.createElement("button");painter.type="button";painter.textContent="格式刷";const painterIcon=workbenchCommandIcon("format-painter");if(painterIcon)painter.prepend(createOfficeIcon(painterIcon,15,panel.ownerDocument));painter.dataset.commandId="format-painter";clipboard.append(painter);
        painter.addEventListener("pointerdown",event=>event.preventDefault());painter.addEventListener("mousedown",event=>event.preventDefault());
        painter.addEventListener("click",event=>{if(!target.commands().find(command=>command.id==="format-painter")?.enabled)return;editor.commands.setFormatPainter(event.detail>=2?"sticky":editor.commands.formatPainterMode==="off"?"once":"off");editor.changedSelection();});
        painter.addEventListener("dblclick",()=>{if(target.commands().find(command=>command.id==="format-painter")?.enabled){editor.commands.setFormatPainter("sticky");editor.changedSelection();}});
        const font = createWorkbenchGroup(panel, "字体", { id: "font-dialog", target });
        const family = createWorkbenchComboBox(font, { label: "字体", options: () => this.fontNames, fonts: this.fonts, missingFonts: () => [...this.missingFonts(), ...editor.canvas.fontResolutions().filter(f => f.substituted || f.missingCharacters?.length).map(f => f.requestedFamily)], themeFonts: () => { const theme = editor.session.getStyles().word.metadata.word?.theme; return Array.from(new Set([theme?.majorLatin, theme?.minorLatin, theme?.majorEastAsia, theme?.minorEastAsia].filter((font): font is string => !!font))); }, fontPreview: true, queryLocalFonts: true, commandId: "font-family", commit: value => this.run(async () => { await loadWordWebFonts(font.ownerDocument, this.fonts(), new Set([value.toLowerCase()])); await editor.commands.setFontFamily(value); }), onHover: value => editor.livePreview.format(value ? { ascii: JSON.stringify(value), hAnsi: JSON.stringify(value), eastAsia: JSON.stringify(value), cs: JSON.stringify(value) } : null), more: { label: "字体…", run: () => this.native.openFont() }, onError: this.error });
        const size = createWorkbenchComboBox(font, { label: "字号", options: [...Object.keys(wordSizeNames), ...officeSizePresets.document.map(String)], commandId: "font-size", commit: value => { const points = parseOfficeFontSize("document", value); return points === undefined ? "字号必须为 1～1638 磅，步长 0.5" : this.run(() => editor.commands.setFontSize(points)); }, onHover: value => { const n = value ? parseOfficeFontSize("document", value) : undefined; editor.livePreview.format(n ? { fontSize: n } : null); }, onError: this.error });
        this.combos.push(family, size);
        for (const id of ["font-grow", "font-shrink", "bold", "italic"])
            this.button(font, id);
        this.split(font, "underline", "下划线", "下划线线型", () => [...this.choices(["none", "single", "double", "thick", "dotted", "dash", "dotDash", "dotDotDash", "wave", "words"], ["无", "单线", "双线", "粗线", "点线", "虚线", "点划线", "双点划线", "波浪线", "仅字下划线"], underlineStyle => editor.commands.format({ underline: underlineStyle !== "none", underlineStyle })), { label: "其他下划线…", run: () => this.native.openFont() }]);
        for (const id of ["strike", "vertical-sub", "vertical-super"])
            this.button(font, id);
        this.menu(font, "更改大小写", () => ["sentence", "lower", "upper", "title", "toggle"].map(id => ({ label: target.commands().find(c => c.id === "case-" + id)?.label ?? id, run: () => target.executeCommand("case-" + id) })));
        const color = createWorkbenchColorMenu(font, { label: "文字颜色", commandId: "text-color", themeColors: () => editor.getState().selection?.themeColors ?? [], apply: value => this.run(() => editor.commands.setTextColor(value)), onHover: value => editor.livePreview.format(value ? { color: value } : null), onError: this.error }), highlight = createWorkbenchColorMenu(font, { label: "高亮颜色", highlight: true, commandId: "highlight", apply: value => this.run(() => editor.commands.setHighlightColor(value)), onHover: value => editor.livePreview.format(value ? { background: value } : null), onError: this.error });
        this.colors.push(color, highlight);
        for (const id of ["clear-highlight", "clear-format", "char-border", "char-shading"])
            this.button(font, id);
        const paragraph = createWorkbenchGroup(panel, "段落", { id: "paragraph-dialog", target });
        for (const [kind, presets] of [["项目符号", ["disc", "circle", "square"]], ["编号", ["decimal", "lowerLetter", "upperRoman"]]] as const) {
            this.split(paragraph, kind === "项目符号" ? "list-bullet" : "list-decimal", kind === "项目符号" ? "无序列表" : "有序列表", kind + "选项", () => [...this.choices(presets, kind === "项目符号" ? ["• 实心圆点", "○ 空心圆点", "▪ 实心方块"] : ["1. 2. 3.", "a. b. c.", "I. II. III."], async (preset) => editor.commands.setSelectedList("doffi-" + (preset === "disc" ? "bullet" : preset))), { label: "无", run: () => this.run(() => editor.commands.setSelectedList(null)) }, { label: "定义…", run: () => this.openLists() }]);
        }
        this.menu(paragraph, "多级列表", () => [...Array.from({ length: 9 }, (_, n) => ({ label: String(n + 1) + " 级", run: () => this.run(() => editor.commands.setSelectedList(editor.getState().selection?.numberingId ?? "doffi-decimal", n)) })), { label: "定义…", run: () => this.openLists() }], "list-pane");
        for (const id of ["indent-less", "indent-more", "format-marks", "align-left", "align-center", "align-right", "align-justify", "align-distributed"])
            this.button(paragraph, id);
        this.menu(paragraph, "行距", () => [...this.choices(["1", "1.15", "1.5", "2", "2.5", "3"], ["1.0", "1.15", "1.5", "2.0", "2.5", "3.0"], n => editor.commands.setParagraphProperties({ lineHeight: Number(n), properties: { "--word-line-rule": "auto" } })), { label: "行距选项…", run: () => this.native.openParagraph() }], "paragraph-dialog");
        const shading = createWorkbenchColorMenu(paragraph, { label: "段落底纹", fill: true, commandId: "paragraph-dialog", themeColors: () => editor.getState().selection?.themeColors ?? [], apply: value => this.run(() => editor.commands.setParagraphProperties({ properties: { "background-color": value } })), onHover: value => editor.livePreview.paragraph(value ? { "background-color": value } : null), onError: this.error });
        this.colors.push(shading);
        this.menu(paragraph, "段落边框", () => [
            ...["下框线", "上框线", "左框线", "右框线", "无框线", "所有框线", "外侧框线"].map((label, index) => ({ label, run: () => this.run(() => {
                    const sides = index < 4 ? [["bottom", "top", "left", "right"][index]!] : ["top", "right", "bottom", "left"];
                    const properties = Object.fromEntries(sides.map(side => ["border-" + side, index === 4 ? "0pt none #000000" : "0.5pt solid #000000"]));
                    return editor.commands.setParagraphProperties({ properties });
                }) })), { label: "边框和底纹…", run: () => this.native.openBorders() }
        ], "paragraph-borders");
        const styles = createWorkbenchGroup(panel, "样式", { id: "styles-pane", target });
        this.gallery = document.createElement("div");
        this.gallery.className = "wb-style-gallery";
        styles.append(this.gallery);
        this.menu(styles, "更多样式", () => [{ label: "清除格式", run: () => target.executeCommand("clear-format") }, { label: "根据格式创建新样式…", run: () => this.native.openStyleFromSelection() }, { label: "管理样式…", run: () => this.openStyles() }], "styles-pane");
        this.button(styles, "styles-pane", "样式窗格");
        const editing = createWorkbenchGroup(panel, "编辑");
        this.button(editing, "find");
        this.button(editing, "replace");
        this.refresh();
    }
    refresh(): void { const state = this.editor.getState().selection; if (this.combos[0])
        this.combos[0].setValue(state?.mixed.fontFamily ? "" : (state?.fontFamily ?? "").replace(/^['"]|['"]$/g, "")); if (this.combos[1])
        this.combos[1].setValue(state?.mixed.fontSize ? "" : officeSizeLabel("document", this.points())); const enabled = this.target().commands().find(c => c.id === "font-dialog")?.enabled ?? false; for (const combo of this.combos)
        combo.setDisabled(!enabled); for (const color of this.colors)
        color.setDisabled(!enabled); if (this.colors[0] && state?.color)
        this.colors[0].setValue(state.color); if (this.colors[1] && state?.background)
        this.colors[1].setValue(state.background); this.colors[2]?.setValue(state?.paragraphBackground ?? "transparent"); if(this.combos[0])this.combos[0].input.placeholder=state?.mixed.fontFamily?"混合":"";
        if(this.combos[1])this.combos[1].input.placeholder=state?.mixed.fontSize?"混合":"";
        this.colors.forEach((picker,index)=>{const mixed=index===0?!!state?.mixed.color:index===1?!!state?.mixed.background:!!state?.mixedParagraphProperties?.["background-color"];picker.button.style.borderBottomStyle=mixed?"dashed":"solid";picker.button.setAttribute("aria-valuetext",mixed?"混合":index===0?state?.color??"":index===1?state?.background??"":state?.paragraphBackground??"");});
        const painter = this.root().querySelector<HTMLButtonElement>('[data-command-id="format-painter"]'); const painterLabel = this.editor.commands.formatPainterMode === "sticky" ? "格式刷（已锁定，按 Esc 退出）" : "格式刷";
        if(painter){ painter.setAttribute("aria-label",painterLabel);painter.title=painterLabel; const text=painter.lastChild;if(text?.nodeType===3)text.textContent=painterLabel; }
        if(this.editor.commands.formatPainterMode === "off") delete this.editor.canvas.stage.dataset.wordFormatPainter; else this.editor.canvas.stage.dataset.wordFormatPainter=this.editor.commands.formatPainterMode;
        this.refreshGallery();
        for (const button of this.gallery?.querySelectorAll<HTMLButtonElement>("button[data-word-style]") ?? []) { button.disabled = !enabled; button.setAttribute("aria-pressed", String(button.dataset.wordStyle === state?.styleId)); }
    }
    private refreshGallery(): void { if (!this.gallery)
        return; const styles = this.editor.session.getStyles(); if (this.galleryCatalog === styles)
        return; this.galleryCatalog = styles; this.gallery.replaceChildren(); const known = styles.word.metadata.word!.styles, entries = new Map(["Normal", "NoSpacing", "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6", "Title", "Subtitle", "Quote", "IntenseQuote", "Strong", "Emphasis", "SubtleEmphasis", "IntenseEmphasis", "BookTitle"].map(id => [id, builtinWordStyle(id).name ?? id])); for (const style of known)
        if (style.qFormat === false) entries.delete(style.styleId); else if (style.kind !== "numbering")
            entries.set(style.styleId, style.name ?? style.styleId); const resolver = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS); for (const [id, label] of entries) {
        const b = this.gallery.ownerDocument.createElement("button");
        b.type = "button";
        const sample = b.ownerDocument.createElement("span"), name = b.ownerDocument.createElement("small"); sample.className = "wb-style-sample"; sample.textContent = "AaBbCcDd"; name.textContent = label; b.append(sample, name);
        b.dataset.wordStyle = id;
        const style = known.find(s => s.styleId === id);
        const css = style ? resolver.classStyle(style.cssClass) : builtinWordStyle(id).font ?? {};
        for (const key of ["font-family","font-size","font-weight","font-style","color"]) if(css[key]) sample.style.setProperty(key, css[key]!);
        b.addEventListener("pointerenter", () => { if ((style?.kind ?? builtinWordStyle(id).kind) === "character") this.editor.livePreview.format(wordCssToFormat(css)); else this.editor.livePreview.paragraph(Object.fromEntries(Object.entries(css).filter((entry): entry is [string, string] => typeof entry[1] === "string"))); });
        b.addEventListener("pointerleave", () => this.editor.livePreview.clear());
        b.addEventListener("click", () => { this.editor.livePreview.clear(); void this.run(() => this.editor.commands.applyStyle(id)).catch(this.error); });
        this.gallery.append(b);
    } }
    dispose(): void { for (const combo of this.combos)
        combo.dispose(); for (const color of this.colors)
        color.dispose(); for (const menu of this.menus)
        menu.dispose(); for (const stop of this.stops)
        stop(); this.dialogs?.dispose(); this.styles?.dispose(); this.lists?.dispose(); }
}
