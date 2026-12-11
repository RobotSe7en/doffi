import { wordCssMarks, wordCssProperties, wordMarkCssEntries, wordStage3MarkKeys } from "@doffi/core";
import type { WordFormat, WordTabStops } from "@doffi/core";
import { loadWordWebFonts } from "@doffi/render";
import type { WordWebFont } from "@doffi/render";
import type { WordV3Editor } from "../word-v3/editor.js";
import type { WorkbenchDialog } from "./dialog.js";
import { createWorkbenchDialog } from "./dialog.js";
import { createWorkbenchId } from "./contracts.js";
import { createWordFontControls } from "./word-font-dialog.js";
export function wordDialogField(parent: HTMLElement, label: string, value: string, type = "text", min?: number, max?: number, step = ".5"): HTMLInputElement { const document = parent.ownerDocument, wrap = document.createElement("label"), input = document.createElement("input"); input.type = type; input.value = value; input.setAttribute("aria-label", label); if (min !== undefined)
    input.min = String(min); if (max !== undefined)
    input.max = String(max); if (type === "number")
    input.step = step; wrap.append(label, input); parent.append(wrap); return input; }
export function wordDialogChoice(parent: HTMLElement, label: string, values: readonly (readonly [
    string,
    string
])[], value = ""): HTMLSelectElement { const wrap = parent.ownerDocument.createElement("label"), select = parent.ownerDocument.createElement("select"); select.setAttribute("aria-label", label); for (const [id, name] of values) {
    const option = parent.ownerDocument.createElement("option");
    option.value = id;
    option.textContent = name;
    select.append(option);
} select.value = value; wrap.append(label, select); parent.append(wrap); return select; }
export function wordDialogFlag(parent: HTMLElement, label: string, checked: boolean): HTMLInputElement { const wrap = parent.ownerDocument.createElement("label"), input = parent.ownerDocument.createElement("input"); input.type = "checkbox"; input.checked = checked; input.setAttribute("aria-label", label); wrap.append(input, label); parent.append(wrap); return input; }
export class WordDailyDialogs {
    private dialogs = new Set<WorkbenchDialog>();
    private font: {
        open(): void;
        dispose(): void;
    } | undefined;
    constructor(private readonly container: HTMLElement, private readonly editor: WordV3Editor, private readonly run: (work: () => Promise<unknown>) => Promise<void>, private readonly fonts: () => readonly string[], private readonly webFonts: () => readonly WordWebFont[]) { }
    private dialog(title: string, submit: () => Promise<unknown>, tabs?: () => void): WorkbenchDialog { const editor = this.editor, range = editor.selection.range; const ui = createWorkbenchDialog(this.container.ownerDocument, { title, width: "650px", container: this.container, onSubmit: () => this.run(submit), ...(tabs ? { extraFooterButtons: [{ label: "制表位…", run: tabs }] } : {}), selectionKey: () => JSON.stringify(editor.selection.range), restoreFocus: (_submitted, userChangedSelection) => { if (!userChangedSelection && range) {
            const resume = editor.input.suspendSelection();
            try {
                editor.selection.set(range.anchor, range.focus);
                editor.canvas.stage.focus({ preventScroll: true });
                editor.input.restore();
            }
            finally {
                resume();
            }
        } } }); this.dialogs.add(ui); ui.dialog.addEventListener("close", () => this.dialogs.delete(ui)); return ui; }
    openFont(): void { this.font?.dispose(); const editor = this.editor, range = editor.selection.range; this.font = createWordFontControls(this.container, this.container.firstElementChild as HTMLElement, (paragraphMark = false) => { const state = editor.getState().selection; if (!state)
        throw new Error("请先选择文字。"); if (!paragraphMark)
        return { ...state, characterProperties: { ...state.characterProperties, ...Object.fromEntries(wordMarkCssEntries(state as unknown as Readonly<Record<string, import("@doffi/core").KernelValue>>)) } }; const node = editor.session.getChunk(state.chunkId)?.nodes.get(state.paragraphId), embed = node?.runs?.find(r => r.embed?.kind === "paragraph-mark")?.embed; const css = wordCssProperties(embed?.source.attributes.style ?? ""); return { ...state, ...wordCssMarks(css), characterProperties: css }; }, async (properties, mark) => { const css = Object.fromEntries(properties), format = { ...wordCssMarks(css), ...(css["font-weight"] !== undefined ? { bold: /bold|^[6-9]00$/.test(css["font-weight"]) } : {}), ...(css["font-style"] !== undefined ? { italic: css["font-style"] === "italic" } : {}), ...(css["text-decoration-line"] !== undefined ? { underline: css["text-decoration-line"].includes("underline"), strike: css["text-decoration-line"].includes("line-through") } : {}), ...Object.fromEntries(["ascii", "hAnsi", "eastAsia", "cs"].filter(role => css["--word-font-" + role] !== undefined).map(role => [role, css["--word-font-" + role]])) } as WordFormat; await this.run(async () => { const requested = new Set([format.ascii, format.hAnsi, format.eastAsia, format.cs].filter((value): value is string => typeof value === "string").map(value => value.replace(/^["\']|["\']$/g, "").toLowerCase())); if (requested.size) await loadWordWebFonts(this.container.ownerDocument, this.webFonts(), requested); await (mark ? editor.commands.formatParagraphMark(format) : editor.commands.format(format)); }); }, () => { }, this.fonts(), (_submitted, userChangedSelection) => { if (userChangedSelection) return; const resume = editor.input.suspendSelection(); try {
        if (range) editor.selection.set(range.anchor, range.focus);
        editor.canvas.stage.focus({ preventScroll: true });
        editor.input.restore();
    }
    finally {
        resume();
    } }, () => JSON.stringify(editor.selection.range)); this.font.open(); }
    openStyleFromSelection(): void {
        const state = this.editor.getState().selection;
        if (!state) throw new Error("请先选择文字。");
        let name: HTMLInputElement, kind: HTMLSelectElement;
        const ui = this.dialog("根据格式创建新样式", async () => {
            const styleId = "word-style-" + createWorkbenchId(), font = Object.fromEntries(wordMarkCssEntries(Object.fromEntries(wordStage3MarkKeys.filter(key => state[key] !== undefined).map(key => [key, state[key]])) as Readonly<Record<string, import("@doffi/core").KernelValue>>).filter(([key]) => key !== "font-family")), paragraph = Object.fromEntries(Object.entries(state.paragraphProperties).filter(([key]) => /^(?:margin|text-indent|text-align|line-height|break-|widows|orphans|--word-(?:contextual|paragraph|kinsoku|word-wrap|auto-space|overflow-punctuation|top-line|distributed))/.test(key)));
            await this.editor.session.defineWordStyle({ styleId, name: name.value.trim(), kind: kind.value as "paragraph" | "character", ...(kind.value === "paragraph" && this.editor.session.getStyles().word.metadata.word!.styles.some(style => style.styleId === state.styleId && style.kind === "paragraph") ? { basedOn: state.styleId } : {}), qFormat: true, font, ...(kind.value === "paragraph" ? { paragraph } : {}) });
        });
        name = wordDialogField(ui.content, "样式名称", "新样式"); name.required = true; name.maxLength = 512;
        kind = wordDialogChoice(ui.content, "样式类型", [["paragraph", "段落"], ["character", "字符"]], "paragraph");
        const preview = ui.content.ownerDocument.createElement("div"); preview.className = "dialog-preview"; preview.textContent = "AaBb 中文样式预览"; for (const [key, value] of wordMarkCssEntries(state as unknown as Readonly<Record<string, import("@doffi/core").KernelValue>>)) preview.style.setProperty(key, value); ui.content.append(preview);
        ui.show();
    }
    openParagraph(): void {
        const current = this.editor.getState().selection;
        if (!current)
            throw new Error("请先选择段落。");
        const css = current.paragraphProperties, fields = new Map<string, HTMLInputElement | HTMLSelectElement>(), changed = new Set<string>();
        let outline: HTMLSelectElement;
        const ui = this.dialog("段落", async () => {
            const properties: Record<string, string> = {};
            for (const key of changed) {
                if (key === "outlineLevel")
                    continue;
                const field = fields.get(key);
                if (!field || field.type !== "checkbox" && field.value === "")
                    continue;
                properties[key] = field.type === "checkbox" ? (field as HTMLInputElement).checked ? field.dataset.yes! : field.dataset.no! : field.value;
            }
            for (const key of ["margin-left", "margin-right", "margin-top", "margin-bottom", "text-indent"])
                if (properties[key] !== undefined)
                    properties[key] += "pt";
            if (changed.has("text-indent") && indent.value !== "") {
                const type = special.value;
                properties["text-indent"] = type === "none" ? "0pt" : (type === "hanging" ? -Math.abs(Number(indent.value)) : Math.abs(Number(indent.value))) + "pt";
            }
            if (changed.has("line-height") || changed.has("--word-line-rule")) {
                const preset = ({single:"1",oneHalf:"1.5",double:"2"} as Record<string,string>)[rule.value];
                delete properties["line-height"]; delete properties["--word-line-rule"];
                if (preset || line.value !== "") {
                    properties["--word-line-rule"] = preset ? "auto" : rule.value || "auto";
                    properties["line-height"] = preset ?? line.value + (["", "auto"].includes(rule.value) ? "" : "pt");
                }
            }
            if (properties.widows)
                properties.orphans = properties.widows;
            const align = properties["text-align"];
            delete properties["text-align"];
            await this.editor.commands.setParagraphProperties({ properties, ...(align ? { align: align as "left" | "right" | "center" | "justify" | "distributed" } : {}), ...(changed.has("outlineLevel") && outline.value !== "" ? { outlineLevel: outline.value === "body" ? null : Number(outline.value) } : {}) });
        }, () => this.openTabs());
        const first = ui.tab("缩进和间距"), second = ui.tab("换行和分页"), third = ui.tab("中文版式");
        for (const tab of [first, second, third])
            tab.className = "dialog-grid";
        const bind = <T extends HTMLInputElement | HTMLSelectElement>(key: string, input: T): T => {
            fields.set(key, input); input.addEventListener("change", () => changed.add(key)); input.addEventListener("input", () => changed.add(key));
            const mixed = key === "outlineLevel" ? !!current.mixed.outlineLevel : key === "text-align" ? !!(current.mixed.align || current.mixedParagraphProperties?.[key]) : !!current.mixedParagraphProperties?.[key];
            if (mixed) {
                input.setAttribute("aria-valuetext", "混合"); input.dataset.mixed = "true";
                if (input instanceof input.ownerDocument.defaultView!.HTMLInputElement) { if (input.type === "checkbox") input.indeterminate = true; else { input.value = ""; input.placeholder = "混合"; } }
                else { const option = input.ownerDocument.createElement("option"); option.value = ""; option.textContent = "混合"; input.prepend(option); input.value = ""; }
            }
            return input;
        };
        bind("text-align", wordDialogChoice(first, "对齐方式", [["left", "左对齐"], ["center", "居中"], ["right", "右对齐"], ["justify", "两端对齐"], ["distributed", "分散对齐"]], current.align));
        outline = bind("outlineLevel", wordDialogChoice(first, "大纲级别", [["body", "正文文本"], ...Array.from({ length: 9 }, (_, n) => [String(n), n + 1 + " 级"] as const)], current.outlineLevel === null ? "body" : String(current.outlineLevel)));
        for (const [key, label] of [["margin-left", "左缩进（磅）"], ["margin-right", "右缩进（磅）"], ["margin-top", "段前（磅）"], ["margin-bottom", "段后（磅）"]])
            bind(key!, wordDialogField(first, label!, String(parseFloat(css[key!] ?? "0") || 0), "number", key!.startsWith("margin-") && ["margin-left", "margin-right"].includes(key!) ? -1584 : 0, 1584));
        const special = wordDialogChoice(first, "特殊格式", [["none", "无"], ["firstLine", "首行缩进"], ["hanging", "悬挂缩进"]], parseFloat(css["text-indent"] ?? "0") < 0 ? "hanging" : parseFloat(css["text-indent"] ?? "0") > 0 ? "firstLine" : "none"), indent = bind("text-indent", wordDialogField(first, "缩进值（磅）", String(Math.abs(parseFloat(css["text-indent"] ?? "0") || 0)), "number", 0, 1584));
        special.addEventListener("change", () => changed.add("text-indent"));
        const rule = bind("--word-line-rule", wordDialogChoice(first, "行距类型", [["single", "单倍行距"], ["oneHalf", "1.5 倍行距"], ["double", "2 倍行距"], ["auto", "多倍行距"], ["exact", "固定值"], ["atLeast", "最小值"]], (css["--word-line-rule"] ?? "auto") === "auto" ? ({"1":"single","1.5":"oneHalf","2":"double"} as Record<string,string>)[css["line-height"] ?? ""] ?? "auto" : css["--word-line-rule"]!)), line = bind("line-height", wordDialogField(first, "设置值", String(parseFloat(css["line-height"] ?? "1") || 1), "number", .1, 1584, "any"));
        const updateLineRule = (): void => { const preset = ({single:"1",oneHalf:"1.5",double:"2"} as Record<string,string>)[rule.value]; if (rule.value === "" || preset && Number(line.value) !== Number(preset)) { rule.value = "auto"; changed.add("--word-line-rule"); } };
        line.addEventListener("input", updateLineRule); line.addEventListener("change", updateLineRule);
        const flag = (tab: HTMLElement, key: string, label: string, yes = "1", no = "0"): void => { const input = bind(key, wordDialogFlag(tab, label, (css[key] ?? (["--word-paragraph-snap-to-grid","widows","--word-kinsoku","--word-overflow-punctuation","--word-auto-space-de","--word-auto-space-dn"].includes(key) ? yes : no)) === yes)); input.dataset.yes = yes; input.dataset.no = no; };
        flag(first, "--word-contextual-spacing", "相同样式的段落之间不添加间距");
        flag(first, "--word-paragraph-snap-to-grid", "如果定义了文档网格，则对齐到网格");
        flag(second, "widows", "孤行控制", "2", "1");
        flag(second, "break-after", "与下段同页", "avoid", "auto");
        flag(second, "break-inside", "段中不分页", "avoid", "auto");
        flag(second, "break-before", "段前分页", "page", "auto");
        for (const [key, label, yes, no] of [["--word-kinsoku", "按中文习惯控制首尾字符"], ["--word-word-wrap", "允许西文在单词中间换行", "0", "1"], ["--word-overflow-punctuation", "允许标点溢出边界"], ["--word-top-line-punctuation", "压缩行首标点"], ["--word-auto-space-de", "自动调整中文与西文的间距"], ["--word-auto-space-dn", "自动调整中文与数字的间距"]])
            flag(third, key!, label!, yes ?? "1", no ?? "0");
        rule.addEventListener("change", () => { const preset = ({single:"1",oneHalf:"1.5",double:"2"} as Record<string,string>)[rule.value]; if(preset)line.value=preset; });
        const preview = ui.content.ownerDocument.createElement("div"), sample = ui.content.ownerDocument.createElement("div"); preview.className="paragraph-preview"; preview.setAttribute("aria-label","段落预览"); sample.textContent="中文段落预览 AaBbCcDd\n缩进、间距与对齐效果"; preview.append(sample); ui.content.append(preview);
        const updatePreview = (): void => { sample.style.whiteSpace="pre-wrap"; for(const key of ["text-align","margin-left","margin-right","margin-top","margin-bottom","line-height"]){const field=fields.get(key)!;if(!field.value)continue;sample.style.setProperty(key,field.value+(key.startsWith("margin-")?"pt":key==="line-height" && ["exact","atLeast"].includes(rule.value)?"pt":""));} sample.style.textIndent=(special.value==="none"?0:(special.value==="hanging"?-1:1)*Number(indent.value))+"pt"; };
        for(const event of ["input","change"])ui.content.addEventListener(event,updatePreview);updatePreview();
        ui.show();
    }
    openTabs(): void { const state = this.editor.getState().selection; if (!state)
        return; const draft = new Map(state.tabs.stops.map(stop => [stop.position, stop])); let interval: HTMLInputElement, list: HTMLSelectElement, position: HTMLInputElement, alignment: HTMLSelectElement, leader: HTMLSelectElement; const ui = this.dialog("制表位", async () => this.editor.commands.setParagraphTabStops({ defaultInterval: Number(interval.value), stops: [...draft.values()].sort((a, b) => a.position - b.position) })); interval = wordDialogField(ui.content, "默认制表位（磅）", String(state.tabs.defaultInterval), "number", 6, 400); list = wordDialogChoice(ui.content, "现有制表位", []); position = wordDialogField(ui.content, "制表位位置（磅）", "144", "number", 0, 1000); alignment = wordDialogChoice(ui.content, "对齐方式", [["left", "左对齐"], ["center", "居中"], ["right", "右对齐"], ["decimal", "小数点对齐"]], "left"); leader = wordDialogChoice(ui.content, "前导符", [["none", "无"], ["dot", "点线"], ["hyphen", "虚线"], ["underscore", "下划线"]], "none"); const refresh = (): void => { list.replaceChildren(); if(!draft.size){const empty=ui.content.ownerDocument.createElement("option");empty.value="";empty.textContent="（暂无自定义制表位）";list.append(empty);} for (const stop of [...draft.values()].sort((a, b) => a.position - b.position)) {
        const option = ui.content.ownerDocument.createElement("option");
        option.value = String(stop.position);
        option.textContent = `${stop.position} pt — ${{left:"左对齐",center:"居中",right:"右对齐",decimal:"小数点对齐",clear:"清除"}[stop.alignment]} (${{none:"无",dot:"点线",hyphen:"虚线",underscore:"下划线",heavy:"粗线",middleDot:"中点"}[stop.leader]})`;
        list.append(option);
    } }; list.addEventListener("change", () => { const stop = draft.get(Number(list.value)); if (stop) {
        position.value = String(stop.position);
        alignment.value = stop.alignment;
        leader.value = stop.leader;
    } }); for (const [label, run] of [["设置", () => { if (!position.checkValidity()) {
                position.reportValidity();
                return;
            } draft.set(Number(position.value), { position: Number(position.value), alignment: alignment.value as WordTabStops["stops"][number]["alignment"], leader: leader.value as WordTabStops["stops"][number]["leader"] }); refresh(); }], ["删除", () => { if(list.value !== "") draft.delete(Number(list.value)); refresh(); }], ["全部清除", () => { draft.clear(); refresh(); }]] as const) {
        const button = ui.content.ownerDocument.createElement("button");
        button.type = "button";
        button.textContent = label;
        button.addEventListener("click", run);
        ui.content.append(button);
    } refresh(); ui.show(); }
    openBorders(): void {
        const current = this.editor.getState().selection;
        if (!current) return;
        const node = this.editor.session.getChunk(current.chunkId)?.nodes.get(current.paragraphId);
        const css: Record<string, string> = { ...current.paragraphProperties, ...wordCssProperties(node?.attributes.style ?? "") };
        const normalizeColor = (value: string, fallback: string): string => {
            if (/^#[0-9a-f]{6}$/i.test(value)) return value;
            if (/^#[0-9a-f]{3}$/i.test(value)) return "#" + [...value.slice(1)].map(v => v + v).join("");
            const rgb = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(value);
            return rgb ? "#" + rgb.slice(1).map(v => Math.min(255, Number(v)).toString(16).padStart(2, "0")).join("") : fallback;
        };
        const sideCss = (side: string): string => css["border-" + side] !== undefined ? css["border-" + side]! : `${css[`border-${side}-width`] ?? "0pt"} ${css[`border-${side}-style`] ?? "none"} ${css[`border-${side}-color`] ?? "#000000"}`;
        const bg = css["background-color"], sides = new Map<string, HTMLInputElement>();
        let bordersChanged = false, fillChanged = false;
        const ui = this.dialog("边框和底纹", async () => {
            const properties: Record<string, string> = {};
            if (fillChanged) properties["background-color"] = noFill.checked ? "transparent" : fill.value;
            if (bordersChanged) for (const [side, check] of sides) properties["border-" + side] = check.checked ? `${width.value}pt ${line.value} ${color.value}` : "0pt none #000000";
            if (Object.keys(properties).length) await this.editor.commands.setParagraphProperties({ properties });
        });
        const border = ui.tab("边框"), shading = ui.tab("底纹");
        const initialBorder=["top","bottom","left","right"].map(sideCss).find(value=>!value.includes("none"))??"", initialLine=/\b(solid|double|dotted|dashed)\b/.exec(initialBorder)?.[1]??"solid", initialWidth=/([\d.]+)(pt|px)/.exec(initialBorder), initialColor=normalizeColor(/#(?:[0-9a-f]{6}|[0-9a-f]{3})\b|rgb\([^)]*\)/i.exec(initialBorder)?.[0]??"", "#000000");
        const preset=wordDialogChoice(border,"边框预设",[["custom","自定义"],["box","方框"],["none","无"]],"custom");
        const line = wordDialogChoice(border, "线型", [["solid", "单线"], ["double", "双线"], ["dotted", "点线"], ["dashed", "虚线"]], initialLine), width = wordDialogField(border, "段落边框宽度（磅）", initialWidth?String(Number(initialWidth[1])*(initialWidth[2]==="px"?.75:1)):".5", "number", 0, 24, ".25"), color = wordDialogField(border, "段落边框颜色", initialColor, "color");
        for (const [side, label] of [["top", "上框线"], ["bottom", "下框线"], ["left", "左框线"], ["right", "右框线"]]) {
            const raw = sideCss(side!);
            sides.set(side!, wordDialogFlag(border, label!, Boolean(raw && !/^\s*(?:none|0(?:pt|px)?\s+none)\b/i.test(raw))));
        }
        const syncPreset = (): void => { const checked = [...sides.values()].filter(check => check.checked).length; preset.value = checked === 4 ? "box" : checked === 0 ? "none" : "custom"; };
        syncPreset(); for (const check of sides.values()) check.addEventListener("change", syncPreset);
        const fill = wordDialogField(shading, "段落底纹颜色", normalizeColor(bg ?? "", "#ffffff"), "color"), noFill = wordDialogFlag(shading, "无颜色", !bg || bg === "transparent" || bg === "rgba(0, 0, 0, 0)");
        const borderPreview=ui.content.ownerDocument.createElement("div"), shadingPreview=ui.content.ownerDocument.createElement("div"); borderPreview.className="border-preview";shadingPreview.className="shading-preview";borderPreview.textContent=shadingPreview.textContent="中文段落 AaBbCcDd";borderPreview.setAttribute("aria-label","边框预览");shadingPreview.setAttribute("aria-label","底纹预览");border.append(borderPreview);shading.append(shadingPreview);
        const updatePreview=():void=>{for(const [side,check]of sides)borderPreview.style.setProperty("border-"+side,check.checked?`${width.value}pt ${line.value} ${color.value}`:"none");shadingPreview.style.backgroundColor=noFill.checked?"transparent":fill.value;};
        preset.addEventListener("change",()=>{if(preset.value!=="custom")for(const check of sides.values())check.checked=preset.value==="box";updatePreview();});
        for (const event of ["input", "change"]) {
            border.addEventListener(event,updatePreview);shading.addEventListener(event,updatePreview);
            border.addEventListener(event, () => { bordersChanged = true; });
            shading.addEventListener(event, () => { fillChanged = true; });
        }
        updatePreview(); ui.show();
    }
    openPasteSpecial(): void { let choice: HTMLSelectElement; const ui = this.dialog("选择性粘贴", async () => { const value = choice.value; if (value === "image")
        await this.editor.pasteImage();
    else
        await this.editor.pasteWithMode(value === "html" ? "keepSource" : value === "formatted" ? "mergeFormat" : "plainText"); }); choice = wordDialogChoice(ui.content, "粘贴为", [["html", "HTML（保留源格式）"], ["formatted", "带格式文本（合并格式）"], ["plain", "无格式文本"], ["unicode", "无格式 Unicode 文本"], ["image", "图片（PNG / JPEG / WebP）"]], "html"); choice.size=5; const result=ui.content.ownerDocument.createElement("div");result.className="dialog-preview";const describe=():void=>{result.textContent="结果："+({html:"保留源文字、段落和样式格式。",formatted:"使用目标格式，保留基本文字效果。",plain:"仅粘贴文字。",unicode:"仅粘贴 Unicode 文字。",image:"插入剪贴板中的图片。"} as Record<string,string>)[choice.value];};choice.addEventListener("change",describe);describe();ui.content.append(result); ui.show(); }
    dispose(): void { this.font?.dispose(); for (const dialog of this.dialogs)
        dialog.dispose(); this.dialogs.clear(); }
}
