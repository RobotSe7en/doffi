import { SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import type { WordNumberingInput, WordNumberLevel } from "@doffi/core";
import type { WordV3Editor } from "../word-v3/editor.js";
import { createWorkbenchDockedPane } from "./dock-pane.js";
import type { WorkbenchDockedPane } from "./dock-pane.js";
import { createWorkbenchId } from "./contracts.js";
import { wordDialogChoice, wordDialogField, wordDialogFlag } from "./word-dialogs.js";
export class WordListPane {
    private pane: WorkbenchDockedPane | undefined;
    constructor(private readonly container: HTMLElement, private readonly editor: WordV3Editor, private readonly run: (work: () => Promise<unknown>) => Promise<void>, private readonly error: (e: unknown) => void) { }
    open(): void {
        this.pane?.dispose();
        const editor = this.editor, document = this.container.ownerDocument, definitions = editor.session.getStyles().word.metadata.word!.numbering, selected = definitions.find(d => d.numberingId === editor.getState().selection?.numberingId), pane = this.pane = createWorkbenchDockedPane(document, { title: "项目符号和编号", ariaLabel: "列表设置", container: this.container, width: "350px", restoreFocus:()=>{editor.canvas.stage.focus({preventScroll:true});editor.input.restore();} }), body = pane.body;
        body.classList.add("dialog-grid");
        const resolver = new SourceStyleResolver([editor.session.getStyles().themeCss], DEFAULT_DOCUMENT_READ_LIMITS);
        const readLevel = (value: WordNumberLevel): NonNullable<WordNumberingInput["levels"]>[number] => { const css = resolver.classStyle(value.cssClass); return { ...value, indent: parseFloat(css["margin-left"] ?? "") || 0, hanging: -(parseFloat(css["text-indent"] ?? "") || 0), font: (css["font-family"] ?? "").replace(/^["']|["']$/g, ""), pictureBullet: !!value.pictureBulletAssetPath } as NonNullable<WordNumberingInput["levels"]>[number]; };
        const existing = wordDialogChoice(body, "已有列表", [["", "新建列表"], ...definitions.map(d => [d.numberingId, d.numberingId] as const)], selected?.numberingId ?? ""), draft: Array<NonNullable<WordNumberingInput["levels"]>[number]> = Array.from({ length: 9 }, (_, level) => ({ level, start: selected?.levels.find(l => l.level === level)?.start ?? 1, format: selected?.levels.find(l => l.level === level)?.format ?? "decimal", text: selected?.levels.find(l => l.level === level)?.text ?? `%${level + 1}.`, suffix: selected?.levels.find(l => l.level === level)?.suffix ?? "tab", indent: (level + 1) * 18, hanging: 18 }));
        for (const value of selected?.levels ?? []) draft[value.level] = readLevel(value);
        const level = wordDialogChoice(body, "级别", Array.from({ length: 9 }, (_, n) => [String(n), String(n + 1)] as const), String(Math.max(0, Math.min(8, editor.getState().selection?.listLevel ?? 0)))), start = wordDialogField(body, "起始编号", "1", "number", 0, 2147483647, "1"), format = wordDialogChoice(body, "编号格式", [["decimal", "1, 2, 3"], ["lowerLetter", "a, b, c"], ["upperLetter", "A, B, C"], ["lowerRoman", "i, ii, iii"], ["upperRoman", "I, II, III"], ["bullet", "项目符号"], ["none", "无"]], "decimal"), text = wordDialogField(body, "编号文字", "%1."), suffix = wordDialogChoice(body, "编号之后", [["tab", "制表符"], ["space", "空格"], ["nothing", "无"]], "tab"), font = wordDialogField(body, "编号字体", ""), indent = wordDialogField(body, "文本缩进（磅）", "18", "number", 0, 1000), hanging = wordDialogField(body, "悬挂缩进（磅）", "18", "number", 0, 1000), pstyle = wordDialogChoice(body, "关联段落样式", [["", "无"], ...editor.session.getStyles().word.metadata.word!.styles.filter(s => s.kind === "paragraph").map(s => [s.styleId, s.name ?? s.styleId] as const)], ""), legal = wordDialogFlag(body, "法定编号", false);
        let active = Number(level.value); const images = new Map<number,{bytes:Uint8Array;mimeType?:string}>();
        const includeFollowing=wordDialogFlag(body,"包含后续同组列表",true), imageStatus=document.createElement("p");imageStatus.setAttribute("role","status");body.append(imageStatus);
        const save = (): void => { draft[active] = { ...draft[active]!, level: active, start: Number(start.value), format: format.value as WordNumberLevel["format"], text: text.value, suffix: suffix.value as WordNumberLevel["suffix"], font: font.value, indent: Number(indent.value), hanging: Number(hanging.value), ...(pstyle.value ? { pStyle: pstyle.value } : {}), isLgl: legal.checked }; if(!pstyle.value)delete (draft[active] as {pStyle?:string}).pStyle; };
        const load = (): void => { const value = draft[active]!; start.value = String(value.start); format.value = value.format; text.value = value.text; suffix.value = value.suffix; font.value = value.font ?? ""; indent.value = String(value.indent ?? 18); hanging.value = String(value.hanging ?? 18); pstyle.value = value.pStyle ?? ""; legal.checked = !!value.isLgl; imageStatus.textContent=value.pictureBulletAssetPath||value.pictureBullet?"当前级别：图片项目符号":"当前级别：未使用图片"; };
        level.addEventListener("change", () => { save(); active = Number(level.value); load(); });
        existing.addEventListener("change", () => { const definition = definitions.find(d => d.numberingId === existing.value); images.clear(); for(let i=0;i<9;i++)draft[i]={level:i,start:1,format:"decimal",text:`%${i+1}.`,suffix:"tab",indent:(i+1)*18,hanging:18}; if (definition) {
            for (const value of definition.levels)
                draft[value.level] = readLevel(value);
            active = 0;
            level.value = "0";
        } active=0;level.value="0";load(); });
        const button = (label: string, work: () => Promise<unknown>): void => { const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.addEventListener("click", () => { void this.run(work).catch(this.error); }); body.append(b); };
        button("应用已有列表", () => editor.commands.setSelectedList(existing.value || null, active, { includeFollowingGroup: includeFollowing.checked }));
        button("继续前一列表", () => editor.commands.setSelectedList(existing.value || selected?.numberingId || "doffi-decimal", active, { continuePrevious: true, includeFollowingGroup: includeFollowing.checked }));
        const apply = async (restart: boolean): Promise<void> => { save(); const id = restart || !existing.value ? "word-list-" + createWorkbenchId() : existing.value; await editor.session.defineWordNumbering({ numberingId: id, levels: draft }, images, await editor.commands.paragraphTargets(), active, {includeFollowingGroup:includeFollowing.checked}); };
        button("保存并应用", () => apply(false));
        button("应用并重新编号", () => apply(true));
        const pictures = document.createElement("fieldset");
        pictures.innerHTML = "<legend>图片项目符号</legend>";
        pictures.style.gridColumn = "1/-1";
        body.append(pictures);
        const builtin = async (id: number): Promise<void> => { const at=active; const canvas = document.createElement("canvas"); canvas.width = canvas.height = 32; const ctx = canvas.getContext("2d")!; ctx.fillStyle = ["#185abd", "#107c41", "#e6a800", "#c55a11"][id]!; ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 4; ctx.beginPath(); if (id === 0) {
            ctx.moveTo(16, 2);
            ctx.lineTo(30, 16);
            ctx.lineTo(16, 30);
            ctx.lineTo(2, 16);
            ctx.closePath();
            ctx.fill();
        }
        else if (id === 1) {
            ctx.moveTo(5, 17);
            ctx.lineTo(13, 25);
            ctx.lineTo(27, 7);
            ctx.stroke();
        }
        else if (id === 2) {
            for (let n = 0; n < 10; n++) {
                const radius = n % 2 ? 6 : 14, angle = Math.PI * n / 5 - Math.PI / 2, x = 16 + Math.cos(angle) * radius, y = 16 + Math.sin(angle) * radius;
                n ? ctx.lineTo(x, y) : ctx.moveTo(x, y);
            }
            ctx.closePath();
            ctx.fill();
        }
        else {
            ctx.moveTo(4, 10);
            ctx.lineTo(17, 10);
            ctx.lineTo(17, 4);
            ctx.lineTo(29, 16);
            ctx.lineTo(17, 28);
            ctx.lineTo(17, 22);
            ctx.lineTo(4, 22);
            ctx.closePath();
            ctx.fill();
        } const blob = await new Promise<Blob>((resolve, reject) => canvas.toBlob(b => b ? resolve(b) : reject(new Error("无法生成图片项目符号。")), "image/png")); images.set(at,{ bytes: new Uint8Array(await blob.arrayBuffer()), mimeType: "image/png" }); draft[at] = { ...draft[at]!,format:"bullet",text:"•",pictureBullet: true }; if(active===at)load(); };
        for (const [id, label] of ["蓝色菱形", "绿色对勾", "金色星标", "橙红箭头"].entries()) {
            const b = document.createElement("button");
            b.type = "button";
            b.textContent = label;
            b.addEventListener("click", () => { void builtin(id).catch(this.error); });
            pictures.append(b);
        }
        const clearImage=():void=>{images.delete(active);const value=draft[active]!;for(const key of ["pictureBullet","pictureBulletAssetPath","pictureBulletWidthPt","pictureBulletHeightPt"] as const)delete (value as Record<string,unknown>)[key];imageStatus.textContent="当前级别：未使用图片";};
        for(const label of ["不使用图片","清除图片项目符号"]){const b=document.createElement("button");b.type="button";b.textContent=label;b.addEventListener("click",clearImage);pictures.append(b);}
        format.addEventListener("change",()=>{text.value=format.value==="bullet"?"•":format.value==="none"?"":`%${active+1}.`;if(format.value!=="bullet")clearImage();});
        const file = wordDialogField(pictures, "上传 PNG 项目符号", "", "file");
        file.accept = "image/png,image/jpeg,image/webp";
        file.addEventListener("change", () => { const selected = file.files?.[0]; if(selected&&selected.size>16*1024*1024){this.error(new Error("图片项目符号超过16MiB。"));return;} if (selected){const at=active;void selected.arrayBuffer().then(bytes => { images.set(at,{ bytes: new Uint8Array(bytes), mimeType: selected.type }); draft[at] = { ...draft[at]!, format:"bullet",text:"•",pictureBullet: true }; if(active===at)load(); }, this.error);} });
        load();
    }
    dispose(): void { this.pane?.dispose(); }
}
