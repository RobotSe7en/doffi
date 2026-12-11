import { SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS, wordStage3MarkKeys, wordMarkCssEntries, builtinWordStyle, wordCssProperties } from "@doffi/core";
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
        const visual=document.createElement("div");visual.className="wb-style-list";visual.setAttribute("role","listbox");visual.setAttribute("aria-label","文档样式列表");visual.style.gridColumn="1/-1";body.insertBefore(visual,catalog.parentElement);
        for(const style of known.filter(s=>s.kind!=="numbering")){const row=document.createElement("button"), label=document.createElement("span"),badge=document.createElement("span");row.type="button";row.setAttribute("role","option");row.setAttribute("aria-selected",String(source?.styleId===style.styleId));label.textContent=style.name??style.styleId;badge.className="wb-style-badge";badge.textContent=style.kind==="paragraph"?"¶":style.kind==="character"?"a":"⊞";const css=resolver.classStyle(style.runCssClass??style.cssClass);for(const key of ["font-family","font-weight","font-style","color"])if(css[key])label.style.setProperty(key,css[key]!);row.append(label,badge);row.addEventListener("click",()=>{catalog.value=style.styleId;this.open(style.styleId);});visual.append(row);}
        catalog.addEventListener("change", () => this.open(catalog.value));
        const name = wordDialogField(body, "名称", fromSelection ? "新样式" : source?.name ?? source?.styleId ?? "新样式"), aliases = wordDialogField(body, "别名", source?.aliases ?? ""), kind = wordDialogChoice(body, "样式类型", [["paragraph", "段落"], ["character", "字符"], ["table", "表格"]], source?.kind ?? "paragraph"), same = known.filter(s => s.kind === kind.value && s.styleId !== source?.styleId), base = wordDialogChoice(body, "基于样式", [["", "无"], ...same.map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.basedOn ?? ""), next = wordDialogChoice(body, "后续段落样式", [["", "无"], ...known.filter(s => s.kind === "paragraph").map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.nextStyleId ?? ""), linked = wordDialogChoice(body, "链接样式", [["", "无"], ...known.map(s => [s.styleId, s.name ?? s.styleId] as const)], source?.linkedStyleId ?? ""), outline = wordDialogChoice(body, "大纲级别", [["", "正文文本"], ...Array.from({ length: 9 }, (_, n) => [String(n), n + 1 + " 级"] as const)], source?.outlineLevel === undefined ? "" : String(source.outlineLevel)), qformat = wordDialogFlag(body, "在快速样式库中显示", source?.qFormat !== false), priority = wordDialogField(body, "显示优先级", String(source?.uiPriority ?? 99), "number", 0, 65535, "1"), defaultStyle = wordDialogFlag(body, "默认样式", fromSelection ? false : source?.default ?? false);
        kind.disabled=!!source&&!fromSelection;
        const flags=Object.fromEntries((["hidden","semiHidden","unhideWhenUsed","locked"] as const).map((key,i)=>[key,wordDialogFlag(body,["隐藏样式","半隐藏样式","使用时取消隐藏","锁定样式"][i]!,source?.[key]??false)])) as Record<"hidden"|"semiHidden"|"unhideWhenUsed"|"locked",HTMLInputElement>;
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
        for(const [key,label]of [["--word-language-val","西文语言"],["--word-language-eastAsia","东亚语言"],["--word-language-bidi","复杂文字语言"]])field(font,key!,label!);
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
        const resetTable = wordDialogFlag(table, "恢复表格继承", false), region = wordDialogChoice(table, "条件表格区域", [["", "整个样式"], ...regions.map((r,i) => [r, ["整个表格","首行","末行","首列","末列","奇数列条带","偶数列条带","奇数行条带","偶数行条带","右上角单元格","左上角单元格","右下角单元格","左下角单元格"][i]!] as const)], ""), conditionClear = wordDialogFlag(table, "删除并重置选定区域", false), conditionFill = wordDialogField(table, "区域底纹", ""), conditionBorder = wordDialogField(table, "区域边框", ""), conditionBold = wordDialogFlag(table, "区域文字加粗", false);
        const tableFields: {role:"table"|"cell"|"row";key:string;input:HTMLInputElement|HTMLSelectElement}[]=[];
        const borderValue = (props: Readonly<Record<string, string | null>>): string => {
            if (Object.prototype.hasOwnProperty.call(props, "border")) return props.border ?? "";
            for (const side of ["top", "bottom", "left", "right"]) if (props[`border-${side}-style`] && props[`border-${side}-style`] !== "none") return `${props[`border-${side}-width`] ?? "0pt"} ${props[`border-${side}-style`]} ${props[`border-${side}-color`] ?? "#000000"}`;
            return "";
        };
        const extraField=(role:"table"|"cell"|"row",key:string,label:string):void=>{const props=source?.components?.[role]?resolver.specifiedClass(source.components[role]!):{},input=wordDialogField(table,label,props[key]??(key==="padding"?props["padding-top"]:key==="border"?borderValue(props):"")??"");tableFields.push({role,key,input});};
        extraField("cell","background-color","单元格底纹");extraField("cell","border","单元格边框");extraField("cell","padding","单元格边距（磅）");extraField("table","border","外边框");
        for(const [key,label,values]of [["break-inside","跨页断行",[["","继承"],["auto","允许"],["avoid","禁止"]]],["--word-row-repeat-header","重复表头",[["","继承"],["1","是"],["0","否"]]]] as const){const props=source?.components?.row?resolver.specifiedClass(source.components.row):{};tableFields.push({role:"row",key,input:wordDialogChoice(table,label,values,props[key]??"")});}
        const rowBand=wordDialogField(table,"行条带大小",String(source?.rowBandSize??1),"number",0,65535,"1"),columnBand=wordDialogField(table,"列条带大小",String(source?.columnBandSize??1),"number",0,65535,"1");
        const componentInputs=new Map<"paragraph"|"font"|"table"|"cell"|"row",HTMLInputElement>();for(const [role,label]of [["paragraph","段落"],["font","字体"],["table","表格"],["cell","单元格"],["row","行"]]as const)componentInputs.set(role,wordDialogField(table,"区域"+label+"格式",""));
        const conditionDrafts = new Map<string, NonNullable<WordStyleInput["conditions"]>[number]>();
        let activeRegion = "", regionDirty = false;
        const regionTouched = new Set<"fill" | "border" | "bold">();
        const saveCondition = (): void => {
            if (!activeRegion || !regionDirty) return;
            if (conditionClear.checked) { conditionDrafts.set(activeRegion, { region: activeRegion as typeof regions[number], clear: true }); return; }
            const prior = conditionDrafts.get(activeRegion), components = Object.fromEntries([...componentInputs].map(([role, input]) => [role, {
                ...Object.fromEntries(Object.entries(prior?.[role] ?? {}).filter(([, value]) => value === null)), ...wordCssProperties(input.value),
            }])) as Record<"paragraph" | "font" | "table" | "cell" | "row", Record<string, string | null>>;
            if (regionTouched.has("fill")) components.cell["background-color"] = conditionFill.value || null;
            if (regionTouched.has("border")) { if (!conditionBorder.value) for (const key of Object.keys(components.cell)) if (key.startsWith("border-")) delete components.cell[key]; components.cell.border = conditionBorder.value || null; }
            if (regionTouched.has("bold")) components.font["font-weight"] = conditionBold.checked ? "bold" : "normal";
            conditionDrafts.set(activeRegion, { region: activeRegion as typeof regions[number], ...components });
        };
        const clearRegionInputs = (): void => { conditionFill.value = conditionBorder.value = ""; conditionBold.checked = false; for (const input of componentInputs.values()) input.value = ""; };
        for (const event of ["input", "change"]) {
            for (const [key, input] of [["fill", conditionFill], ["border", conditionBorder], ["bold", conditionBold]] as const) input.addEventListener(event, () => { regionDirty = true; regionTouched.add(key); });
            for (const [role, input] of componentInputs) input.addEventListener(event, () => { regionDirty = true; if (role === "cell") { regionTouched.delete("fill"); regionTouched.delete("border"); } if (role === "font") regionTouched.delete("bold"); });
            conditionClear.addEventListener(event, () => { regionDirty = true; if (conditionClear.checked) clearRegionInputs(); });
        }
        region.addEventListener("change", () => {
            saveCondition(); activeRegion = region.value; regionDirty = false; regionTouched.clear();
            const draft = conditionDrafts.get(activeRegion), condition = source?.conditions?.find(c => c.region === activeRegion);
            conditionClear.checked = !!draft?.clear;
            if (draft?.clear) { clearRegionInputs(); return; }
            const cell = condition ? resolver.specifiedClass(condition.components?.cell ?? condition.cssClass) : {}, font = condition ? resolver.specifiedClass(condition.components?.r ?? condition.cssClass) : {};
            const value = (props: Readonly<Record<string, string | null>> | undefined, key: string, fallback: string): string => props && Object.prototype.hasOwnProperty.call(props, key) ? props[key] ?? "" : fallback;
            conditionFill.value = value(draft?.cell, "background-color", cell["background-color"] ?? "");
            conditionBorder.value = value(draft?.cell, "border", borderValue(draft?.cell ?? cell));
            conditionBold.checked = value(draft?.font, "font-weight", font["font-weight"] ?? "") === "bold";
            for (const [role, input] of componentInputs) {
                const name = condition?.components?.[role === "paragraph" ? "p" : role === "font" ? "r" : role], props = draft?.[role] ?? (name ? resolver.specifiedClass(name) : {});
                input.value = Object.entries(props).filter(([, v]) => typeof v === "string").map(([k, v]) => k + ":" + v).join(";");
            }
        });
        const deleteCondition = document.createElement("button"); deleteCondition.type = "button"; deleteCondition.textContent = "删除当前条件格式";
        deleteCondition.addEventListener("click", () => { if (region.value) { conditionClear.checked = true; regionDirty = true; clearRegionInputs(); saveCondition(); } }); table.append(deleteCondition);
        const refreshKind=():void=>{table.hidden=kind.value!=="table";paragraph.hidden=kind.value==="character";linked.parentElement!.hidden=kind.value==="table";next.parentElement!.hidden=outline.parentElement!.hidden=kind.value!=="paragraph";const selected=linked.value;linked.replaceChildren();for(const [id,title]of [["","无"],...known.filter(s=>s.styleId!==source?.styleId&&s.kind===(kind.value==="paragraph"?"character":kind.value==="character"?"paragraph":"__none")).map(s=>[s.styleId,s.name??s.styleId])]){const option=document.createElement("option");option.value=id!;option.textContent=title!;linked.append(option);}linked.value=selected;};kind.addEventListener("change",refreshKind);refreshKind();
        for(const {input}of tableFields)input.addEventListener("change",()=>{input.dataset.changed="true";});
        const changed = new Set<string>();
        for (const [key, input] of inputs)
            input.addEventListener("change", () => changed.add(key));
        const buttons = document.createElement("div");
        buttons.style.gridColumn = "1/-1";
        body.append(buttons);
        const button = (label: string, work: () => Promise<unknown>): HTMLButtonElement => { const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.addEventListener("click", () => { void this.run(work).catch(this.error); }); buttons.append(b); return b; };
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
            saveCondition(); const roles={table:tableProperties,cell:{} as Record<string,string|null>,row:{} as Record<string,string|null>};for(const {role,key,input}of tableFields)if(input.dataset.changed)roles[role][key]=input.value?key==="padding"&&!/[A-Za-z%]/.test(input.value)?input.value+"pt":input.value:null;
            const input: WordStyleInput = { styleId: id, name: name.value, aliases: aliases.value, kind: kind.value as WordStyleInput["kind"], basedOn: base.value || null, linkedStyleId: linked.value || null, qFormat: qformat.checked, uiPriority: Number(priority.value), default: defaultStyle.checked, ...Object.fromEntries(Object.entries(flags).map(([key,input])=>[key,input.checked])),...(kind.value==="table"?{rowBandSize:Number(rowBand.value),columnBandSize:Number(columnBand.value),cell:roles.cell,row:roles.row}:{}), font: fontProperties, ...(kind.value!=="character"?{paragraph:paragraphProperties,outlineLevel:outline.value===""?null:Number(outline.value),nextStyleId:next.value||null,resetParagraph:resetParagraph.checked}:{}), table: tableProperties, resetFont: resetFont.checked, resetTable: resetTable.checked, ...(conditionDrafts.size ? {conditions:[...conditionDrafts.values()]} : {}) };
            await editor.session.defineWordStyle(input);
            this.open(id);
        });
        button("应用", async () => { if (source)
            await editor.commands.applyStyle(source.styleId); });
        const replacement = wordDialogChoice(body, "删除后的替代样式", known.filter(s => s.kind === source?.kind && s.styleId !== source?.styleId).map(s => [s.styleId, s.name ?? s.styleId] as const));
        const deleteButton=button("删除并替换全文引用", async () => { if (source) {
            await editor.session.deleteWordStyle(source.styleId, replacement.value); this.open(replacement.value); } }); deleteButton.disabled=!source||!!source.default||["Normal","DefaultParagraphFont","TableNormal"].includes(source.styleId)||!replacement.options.length||fromSelection;
        const builtins = document.createElement("div");
        builtins.style.gridColumn = "1/-1";
        body.append(builtins);
        for (const id of ["Normal", "NoSpacing", "Heading1", "Heading2", "Heading3", "Heading4", "Heading5", "Heading6", "Title", "Subtitle", "Quote", "IntenseQuote", "Strong", "Emphasis", "SubtleEmphasis", "IntenseEmphasis", "BookTitle"]) {
            const b = document.createElement("button");
            b.type = "button";
            b.textContent = builtinWordStyle(id).name ?? id;
            b.addEventListener("click", () => { void this.run(() => editor.commands.applyStyle(id)).catch(this.error); });
            builtins.append(b);
        }
    }
    dispose(): void { this.pane?.dispose(); }
}
