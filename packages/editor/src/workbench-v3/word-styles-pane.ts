import { SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS, wordStage3MarkKeys, wordMarkCssEntries, builtinWordStyle } from "@doffi/core";
import type { WordStyleInput } from "@doffi/core";
import type { WordV3Editor } from "../word-v3/editor.js";
import { createWorkbenchDockedPane } from "./dock-pane.js";
import type { WorkbenchDockedPane } from "./dock-pane.js";
import { createWorkbenchId } from "./contracts.js";
import { wordDialogField, wordDialogChoice, wordDialogFlag } from "./word-dialogs.js";
const regions = ["wholeTable", "firstRow", "lastRow", "firstCol", "lastCol", "band1Vert", "band2Vert", "band1Horz", "band2Horz", "neCell", "nwCell", "seCell", "swCell"] as const;
export class WordStylesPane {
    private pane: WorkbenchDockedPane | undefined;
    constructor(private readonly container: HTMLElement, private readonly editor: WordV3Editor, private readonly run: (work: () => Promise<unknown>) => Promise<void>, private readonly error: (e: unknown) => void) { }
    open(initial?: string, fromSelection = false): void {
        this.pane?.dispose();
        const editor = this.editor, document = this.container.ownerDocument, styles = editor.session.getStyles(), known = styles.word.metadata.word!.styles, source = initial !== undefined ? known.find(s => s.styleId === initial) : known.find(s => s.styleId === editor.getState().selection?.styleId), resolver = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS), css = source ? resolver.classStyle(source.cssClass) : {};
        const pane = this.pane = createWorkbenchDockedPane(document, { title: "样式", ariaLabel: "样式管理", container: this.container, width: "360px", restoreFocus: () => { editor.canvas.stage.focus({ preventScroll: true }); editor.input.restore(); } }), body = pane.body;
        body.classList.add("dialog-grid");
        const catalog = wordDialogChoice(body, "文档样式", [["", "新建样式"], ...known.filter(s => s.kind !== "numbering").map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.styleId ?? "");
        catalog.addEventListener("change", () => this.open(catalog.value));
        const name = wordDialogField(body, "名称", fromSelection ? "新样式" : source?.name ?? source?.styleId ?? "新样式"), aliases = wordDialogField(body, "别名", source?.aliases ?? ""), kind = wordDialogChoice(body, "样式类型", [["paragraph", "段落"], ["character", "字符"], ["table", "表格"]], source?.kind ?? "paragraph"), same = known.filter(s => s.kind === kind.value && s.styleId !== source?.styleId), base = wordDialogChoice(body, "基于样式", [["", "无"], ...same.map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.basedOn ?? ""), next = wordDialogChoice(body, "后续段落样式", [["", "无"], ...known.filter(s => s.kind === "paragraph").map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.nextStyleId ?? ""), linked = wordDialogChoice(body, "链接样式", [["", "无"], ...known.map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.linkedStyleId ?? ""), outline = wordDialogChoice(body, "大纲级别", [["", "正文文本"], ...Array.from({ length: 9 }, (_, n) => [String(n), n + 1 + " 级"] as const)], source?.outlineLevel === undefined ? "" : String(source.outlineLevel)), qformat = wordDialogFlag(body, "在快速样式库中显示", source?.qFormat !== false), priority = wordDialogField(body, "显示优先级", String(source?.uiPriority ?? 99), "number", 0, 65535, "1"), defaultStyle = wordDialogFlag(body, "默认样式", fromSelection ? false : source?.default ?? false);
        kind.addEventListener("change", () => {
            const selected = base.value;
            base.replaceChildren();
            for (const [id, title] of [["", "无"], ...known.filter(style => style.kind === kind.value && style.styleId !== source?.styleId).map(style => [style.styleId, style.name ?? style.styleId])]) {
                const option = document.createElement("option"); option.value = id!; option.textContent = title!; base.append(option);
            }
            base.value = Array.from(base.options).some(option => option.value === selected) ? selected : "";
        });
        const inputs = new Map<string, HTMLInputElement | HTMLSelectElement>();
        const field = (group: HTMLElement, key: string, label: string, type = "text"): void => { const input = wordDialogField(group, label, key==="font-size"?String(parseFloat(css[key]??"12")*(/px$/.test(css[key]??"")?.75:1)):css[key] ?? "", key==="font-size"?"number":type);if(key==="font-size"){input.min="1";input.max="1638";input.step=".5";} inputs.set(key, input); };
        const font = document.createElement("fieldset");
        font.innerHTML = "<legend>字体</legend>";
        body.append(font);
        field(font, "font-family", "字体");
        field(font, "font-size", "字号（磅）");
        field(font, "color", "文字颜色");
        const bold = wordDialogFlag(font, "加粗", /bold|^[6-9]00$/.test(css["font-weight"] ?? "")), italic = wordDialogFlag(font, "斜体", css["font-style"] === "italic"), resetFont = wordDialogFlag(font, "恢复字体继承", false);
        const paragraph = document.createElement("fieldset");
        paragraph.innerHTML = "<legend>段落</legend>";
        body.append(paragraph);
        const align = wordDialogChoice(paragraph, "对齐方式", [["", "继承"], ["left", "左对齐"], ["center", "居中"], ["right", "右对齐"], ["justify", "两端对齐"]], css["text-align"] ?? "");
        for (const [key, label] of [["margin-left", "左缩进"], ["margin-right", "右缩进"], ["margin-top", "段前间距"], ["margin-bottom", "段后间距"], ["line-height", "行距"]])
            field(paragraph, key!, label!);
        const resetParagraph = wordDialogFlag(paragraph, "恢复段落继承", false);
        const table = document.createElement("fieldset");
        table.innerHTML = "<legend>表格与条件区域</legend>";
        body.append(table);
        field(table, "border", "边框");
        field(table, "background-color", "底纹");
        field(table, "padding", "单元格边距");
        const resetTable = wordDialogFlag(table, "恢复表格继承", false), region = wordDialogChoice(table, "条件表格区域", [["", "整个样式"], ...regions.map(r => [r, r] as const)], ""), conditionClear = wordDialogFlag(table, "删除并重置选定区域", false), conditionFill = wordDialogField(table, "区域底纹", ""), conditionBorder = wordDialogField(table, "区域边框", ""), conditionBold = wordDialogFlag(table, "区域文字加粗", false);
        region.addEventListener("change", () => { const condition = source?.conditions?.find(c => c.region === region.value), values = condition ? resolver.classStyle(condition.cssClass) : {}; conditionFill.value = values["background-color"] ?? ""; conditionBorder.value = values.border ?? ""; conditionBold.checked = values["font-weight"] === "bold"; });
        const changed = new Set<string>();
        for (const [key, input] of inputs)
            input.addEventListener("change", () => changed.add(key));
        const buttons = document.createElement("div");
        buttons.style.gridColumn = "1/-1";
        body.append(buttons);
        const button = (label: string, work: () => Promise<unknown>): void => { const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.addEventListener("click", () => { void this.run(work).catch(this.error); }); buttons.append(b); };
        button("新建", async () => { this.open("", false); });
        button("保存样式", async () => {
            const id = fromSelection || !source ? "word-style-" + createWorkbenchId() : source.styleId, fontProperties: Record<string, string | null> = {}, paragraphProperties: Record<string, string | null> = {}, tableProperties: Record<string, string | null> = {};
            for (const [key, input] of inputs)
                if (changed.has(key)) {
                    const target = font.contains(input) ? fontProperties : paragraph.contains(input) ? paragraphProperties : tableProperties;
                    target[key] = input.value ? key==="font-size"?input.value+"pt":input.value : null;
                }
            if (bold.checked !== /bold|^[6-9]00$/.test(css["font-weight"] ?? ""))
                fontProperties["font-weight"] = bold.checked ? "bold" : "normal";
            if (italic.checked !== (css["font-style"] === "italic"))
                fontProperties["font-style"] = italic.checked ? "italic" : "normal";
            if (align.value)
                paragraphProperties["text-align"] = align.value;
            if (fromSelection) {
                const state = editor.getState().selection;
                if (state) {
                    Object.assign(fontProperties, Object.fromEntries(wordMarkCssEntries(Object.fromEntries(wordStage3MarkKeys.filter(key => state[key] !== undefined).map(key => [key, state[key]])) as Readonly<Record<string, import("@doffi/core").KernelValue>>).filter(([key]) => key !== "font-family")));
                    Object.assign(paragraphProperties, Object.fromEntries(Object.entries(state.paragraphProperties).filter(([key]) => /^(?:margin|text-indent|line-height|break-|widows|orphans|--word-(?:contextual|paragraph|kinsoku|word-wrap|auto-space|overflow-punctuation|top-line|distributed))/.test(key))));
                }
            }
            const input: WordStyleInput = { styleId: id, name: name.value, aliases: aliases.value, kind: kind.value as WordStyleInput["kind"], basedOn: base.value || null, nextStyleId: next.value || null, linkedStyleId: linked.value || null, outlineLevel: outline.value === "" ? null : Number(outline.value), qFormat: qformat.checked, uiPriority: Number(priority.value), default: defaultStyle.checked, font: fontProperties, paragraph: paragraphProperties, table: tableProperties, resetFont: resetFont.checked, resetParagraph: resetParagraph.checked, resetTable: resetTable.checked, ...(region.value ? { conditions: [{ region: region.value as typeof regions[number], clear: conditionClear.checked, properties: { "background-color": conditionFill.value || null, border: conditionBorder.value || null, "font-weight": conditionBold.checked ? "bold" : "normal" } }] } : {}) };
            await editor.session.defineWordStyle(input);
            this.open(id);
        });
        button("应用", async () => { if (source)
            await editor.commands.applyStyle(source.styleId); });
        const replacement = wordDialogChoice(body, "删除后的替代样式", known.filter(s => s.kind === source?.kind && s.styleId !== source?.styleId).map(s => [s.styleId, s.name ?? s.styleId] as const));
        button("删除并替换全文引用", async () => { if (source) {
            await editor.session.deleteWordStyle(source.styleId, replacement.value); this.open(replacement.value); } });
        const builtins = document.createElement("div");
        builtins.style.gridColumn = "1/-1";
        body.append(builtins);
        for (const id of ["Normal", "NoSpacing", "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6", "Title", "Subtitle", "Quote", "IntenseQuote", "Strong", "Emphasis"]) {
            const b = document.createElement("button");
            b.type = "button";
            b.textContent = builtinWordStyle(id).name ?? id;
            b.addEventListener("click", () => { void this.run(() => editor.commands.applyStyle(id)).catch(this.error); });
            builtins.append(b);
        }
    }
    dispose(): void { this.pane?.dispose(); }
}
