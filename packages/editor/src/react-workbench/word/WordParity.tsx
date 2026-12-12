import { SYMBOL_GROUPS } from "./word-field-options.js";
import {referenceBindings, wordReferenceSpecs, WordReferenceDialog} from "./WordReferenceDialogs.js";
import { WordControlDialog, canFill } from "./WordControlDialog.js";
import {DrawingAlignMenu,DrawingRotateMenu} from "./WordDrawingActions.js";
import { WordBreaksMenu, PageSettingsDialog } from "./WordPageSetup.js";
import { DrawingPropertiesDialog, SelectionPane, changeDrawingOrder } from "./WordDrawingPanel.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import { saveWordV3DefaultTemplate, resetWordV3DefaultTemplate } from "../../word-v3/default-template.js";
import { TablePropertiesDialog, TableFormulaDialog, wordTableSpecs } from "./WordAdvancedTable.js";
import { DocumentError, wordCssMarks } from "@doffi/core";
import type { WordFormat, WordNodeView } from "@doffi/core";
import { mountVirtualizedWordCanvas, formatWordDatePicture } from "@doffi/render";
import type { WorkbenchCommandSpec } from "../command-registry.js";
import { OfficeDialog } from "../OfficeDialog.js";
import { OfficeColorMenu } from "../OfficeColorMenu.js";
import { WordMenuButton } from "./WordHomeTab.js";
import type { OfficeIconName } from "../icons.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import { WORD_THEMES, WORD_COLOR_SCHEMES, WORD_FONT_SCHEMES, WORD_STYLE_SETS, WORDART_PRESETS } from "./word-theme-presets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

export { wordParityPoint, wordParitySection } from "./word-parity-targets.js";
import { wordParityPoint, wordParitySection } from "./word-parity-targets.js";
import { WordQuickPartsDialog } from "./WordQuickParts.js";
import { WordAcademicFieldDialog, WordCitationsDialog, WordDirectoryDialog } from "./WordAcademicDialogs.js";
import { WordCompareDialog } from "./WordCompareDialog.js";
async function insertText(r: WordWorkbenchRuntime, text: string): Promise<void> {
  const point = wordParityPoint(r);
  await r.editor.session.insertText(point, point.offset, text);
  r.editor.selection.set({ ...point, offset: point.offset + text.length });
}
async function insertField(r: WordWorkbenchRuntime, instruction: string, result = ""): Promise<void> {
  const point = wordParityPoint(r);
  await r.editor.session.insertField(point, point.offset, instruction, result);
}
export const wordParityCommandIds: Readonly<Record<string, string>> = {
  ...referenceBindings,
  wordControlMenu:"content-control",
  wordThemeMenu: "theme", wordColorSchemeMenu: "theme-colors", wordFontSchemeMenu: "theme-fonts", wordParaSpacingMenu: "paragraph-spacing",
  "w:groupDrawings":"group-drawings", "w:bringForward":"drawing-forward", "w:sendBackward":"drawing-backward",
  wordWrapMenu:"drawing-properties", wordRotateMenu:"drawing-rotate",wordAlignMenu:"drawing-align",
  "w:selectionPane":"selection-pane", "wordShapeMenu":"shape-gallery", "w:drawingSettings":"drawing-properties",
  "w:editHeader":"edit-header", "w:editFooter":"edit-footer",
  "w:pageBorders": "page-borders", wordPageColorMenu: "page-color", "w:pageSettings": "page-settings",
  wordBreaksMenu: "word-breaks", wordMarginsMenu: "page-margins", wordOrientationMenu: "page-orientation", wordPageSizeMenu: "page-size", wordColumnsMenu: "page-columns",
  wordLineNumbersMenu: "line-numbers", wordHyphenationMenu: "hyphenation", "w:symbols": "symbols", "w:ruby": "ruby", "w:dropCap": "drop-cap",
  "w:wordArt": "word-art", "w:insertField": "insert-field", "w:insertDateTime": "insert-date-time", "w:docProperties": "document-properties",
  "w:citations": "citations", "w:insertCitation": "insert-citation", "w:bibliography": "insert-bibliography", wordBibStyleMenu: "bibliography-style",
  "w:markIndexEntry": "mark-index", "w:insertIndex": "insert-index", "w:markToaCitation": "mark-toa", "w:insertToa": "insert-toa",
  "w:templateSettings": "template-settings", "w:saveDefaultTemplate": "save-default-template", "w:coverPage": "cover-page", "w:quickParts": "quick-parts",
  prevComment:"previous-comment",nextComment:"next-comment",resolveComment:"resolve-comment",deleteComment:"delete-comment",
  "w:wordCount":"word-count",
  "w:insertBlankPage":"blank-page",
  "w:prevRevision":"previous-revision", "w:nextRevision":"next-revision",
  "w:toggleTrackChanges": "track-changes", "w:protection": "protection", "w:compare": "compare-documents", compareDocx: "compare-documents",
  gridlines: "gridlines", focusMode: "focus-mode", immersiveReader: "immersive-reader", splitWindow: "split-window", "w:outlineView": "outline-arrange",
  zoom100: "zoom100", "zoom:singlePage": "zoom-single", "zoom:multiplePages": "zoom-multiple", "zoom:pageWidth": "zoom-width", "view:pages": "view-pages", "view:continuous": "view-continuous", "view:draft": "view-draft",
};
export function wordParitySpecs(r: WordWorkbenchRuntime): readonly WorkbenchCommandSpec[] {
  const e = r.editor, selected = (): boolean => !!r.state.selection;
  const dialog = (id: string, label: string, slot = id, requiresSelection = true): WorkbenchCommandSpec => ({ id, label, editing: true, enabled: requiresSelection ? selected : () => true, run: () => r.openDialog(id==="insert-citation"&&!e.session.getStyles().word.metadata.word?.bibliography?.sources.length?"citations":slot) });
  const view = (id: string, label: string, key: "gridlines" | "focusMode" | "outlineArrange" | "splitVisible"): WorkbenchCommandSpec => ({ id, label, active: () => r[key], run: () => { r[key] = !r[key]; if (key === "focusMode" && r.focusMode) e.canvas.stage.focus({preventScroll:true}); r.refresh(); } });
  return [
    ...wordReferenceSpecs(r),
    { id: "content-control", label: "内容控件", enabled:()=>canFill(r)&&(!e.editable||selected()),run:()=>{r.controlId=undefined;r.openDialog("content-control");} },
    { id: "word-count", label: "字数统计", active: () => r.statisticsVisible, run: () => {
      r.statisticsVisible = !r.statisticsVisible; r.findVisible = false; r.outlineVisible = false; r.refresh();
    } },
    ...(["pages","draft","continuous"] as const).map(mode=>({id:"view-"+mode,label:mode==="pages"?"页面视图":mode==="continuous"?"连续视图":"草稿",active:()=>r.layoutMode===mode,run:async()=>{await e.setLayoutMode(mode);r.layoutMode=mode;r.zoomFit=null;r.refresh();}})),
    ...([-1,1] as const).map((direction,index)=>({id:index?"next-comment":"previous-comment",label:index?"下一条批注":"上一条批注",enabled:()=>r.state.counts.annotations>0,run:async()=>{r.commentsVisible=true;e.annotations.element.style.display="";await e.annotations.navigate(direction);r.refresh();}})),
    ...(["resolve","delete"] as const).map((action,index)=>({id:action+"-comment",label:index?"删除":"解决",enabled:()=>e.canComment&&r.state.counts.annotations>0,run:()=>e.run(async()=>{const id=e.annotations.selectedAnnotationId??e.session.getAnnotations()[0]?.annotationId;if(!id)throw new DocumentError("InvalidOperation","请选择批注。");if(action==="resolve")await e.session.resolveAnnotation(id);else await e.session.removeAnnotation(id);})})),
    {id:"paragraph-sort",label:"排序",editing:true,enabled:selected,run:()=>r.openDialog("paragraph-sort")},
    {id:"compare-documents",label:"比较",editing:true,run:()=>r.openDialog("compare-documents")},
    {id:"selection-pane",label:"选择窗格",active:()=>r.selectionPaneVisible,run:async()=>{await e.session.prepareDrawingDirectory();r.selectionPaneVisible=!r.selectionPaneVisible;r.refresh();}},
    {id:"shape-gallery",label:"形状",editing:true,enabled:selected,run:()=>r.openDialog("shape-gallery")},
    { id:"duplicate-drawings", label:"复制对象", editing:true, enabled:()=>r.selectedDrawingIds.length>0,
      run:async()=>{ const paste = await e.session.copyDrawings(r.drawing.selectedRoots()); r.drawing.select(await paste()); } },
    ...(["copy", "cut"] as const).map(action=>({
      id:action+"-drawings", label:action==="cut"?"剪切":"复制", editing:action==="cut",
      enabled:()=>r.selectedDrawingIds.length>0, run:async()=>{
        const ids = r.drawing.selectedRoots();
        r.pasteDrawings = await e.session.copyDrawings(ids);
        if (action==="cut") { await e.session.removeDrawings(ids); r.drawing.select([]); }
        r.refresh();
      },
    })),
    { id:"paste-drawings", label:"粘贴对象", editing:true, enabled:()=>!!r.pasteDrawings,
      run:async()=>{if(r.pasteDrawings) r.drawing.select(await r.pasteDrawings());} },
    { id:"delete-drawings", label:"删除对象", editing:true, enabled:()=>r.selectedDrawingIds.length>0,
      run:async()=>{await e.session.removeDrawings(r.drawing.selectedRoots());r.drawing.select([]);} },
    { id:"edit-drawing-text", label:"编辑文字", editing:true,
      enabled:()=>r.selectedDrawingIds.length===1&&e.session.getDrawings().some(d=>d.nodeId===r.selectedDrawingIds[0]&&(d.kind==="shape"||d.kind==="textBox")),
      run:()=>r.drawing.editText(r.selectedDrawingIds[0]!) },
    { id:"group-drawings",label:"组合",editing:true,enabled:()=>r.selectedDrawingIds.length>=2&&r.drawing.selectedRoots().length>=2,
      run:()=>r.drawing.changeGrouping("group") },
    { id:"ungroup-drawing",label:"取消组合",editing:true,
      enabled:()=>r.selectedDrawingIds.length===1 && e.session.getDrawings().some(d=>d.nodeId===r.selectedDrawingIds[0]&&d.kind==="group"),
      run:()=>r.drawing.changeGrouping("ungroup") },
    { id:"drawing-forward",label:"前移一层",editing:true,enabled:()=>r.selectedDrawingIds.length===1,run:()=>changeDrawingOrder(r,-1) },
    { id:"drawing-backward",label:"后移一层",editing:true,enabled:()=>r.selectedDrawingIds.length===1,run:()=>changeDrawingOrder(r,1) },
    {id:"drawing-properties",label:"对象布局",editing:true,enabled:()=>r.selectedDrawingIds.length>0,run:()=>r.openDialog("drawing-properties")},
    {id:"text-to-table",label:"将文字转换成表格…",editing:true,enabled:selected,run:()=>r.openDialog("text-to-table")},
    {id:"table-to-text-dialog",label:"转换为文本",editing:true,enabled:()=>!!r.state.inTable,run:()=>r.openDialog("table-to-text")},
    ...wordTableSpecs(r),
    ...WORD_STYLE_SETS.map(preset => ({id:"word-style-set:"+preset.id,label:preset.label,editing:true,run:()=>e.run(()=>e.session.applyStyleSet({styles:[{styleId:"Normal",kind:"paragraph",name:"正文",default:true,font:{"font-family":preset.bodyFont},paragraph:{"line-height":preset.lineHeight,"margin-bottom":preset.spaceAfter}},...[1,2,3,4,5,6].map(level=>({styleId:"Heading"+level,kind:"paragraph" as const,name:"标题 "+level,outlineLevel:level-1,font:{"font-family":preset.headingFont,color:preset.headingColor,...(preset.headingItalic?{"font-style":"italic"}:{}),...(preset.headingUppercase?{"text-transform":"uppercase"}:{})},paragraph:{"margin-bottom":preset.spaceAfter}}))]}))})),
    ...[["text-effects", "文本效果"], ["enclosed", "带圈字符"], ["east-asian", "中文版式"], ["theme", "主题"], ["theme-colors", "主题颜色"], ["theme-fonts", "主题字体"], ["paragraph-spacing", "段落间距"], ["page-borders", "页面边框"], ["page-color", "页面颜色"], ["page-settings", "页面设置"], ["symbols", "高级符号"], ["ruby", "拼音指南"], ["drop-cap", "首字下沉"], ["word-art", "艺术字"], ["insert-field", "插入域"], ["document-properties", "文档属性"], ["citations", "引文"], ["insert-citation", "插入引文"], ["bibliography-style", "书目样式"], ["mark-index", "标记条目"], ["mark-toa", "标记引文"], ["template-settings", "文档模板"], ["cover-page", "封面"], ["quick-parts", "文档部件"]].map(([id,label]) => dialog(id!,label!)),
    {id:"word-breaks",label:"分隔符",editing:true,enabled:selected,run:()=>e.commands.insertPageBreak()},
    ...[["page-margins", "页边距"], ["page-orientation", "方向"], ["page-size", "纸张大小"], ["page-columns", "分栏"], ["line-numbers", "行号"]].map(([id,label]) => dialog(id!,label!,"page-settings")),
    { id: "hyphenation", label: "自动断字", editing: true, active: () => !!e.session.getStyles().word.metadata.word?.automaticHyphenation, run: () => e.run(() => e.session.setWordOptions({ automaticHyphenation: !e.session.getStyles().word.metadata.word?.automaticHyphenation })) },
    {id:"insert-date-time",label:"日期和时间",editing:true,enabled:selected,run:()=>r.openDialog("date-time")},
    {id:"blank-page",label:"空白页",editing:true,enabled:selected,run:()=>e.run(()=>{const point=wordParityPoint(r);return e.session.insertBlankPage(point,point.offset);})},
    dialog("insert-bibliography", "插入书目"), dialog("insert-index", "插入索引"), dialog("insert-toa", "插入引文目录"),
    ...(["simple","all","none","original"] as const).map((mode,index)=>({
      id:"review-display-"+mode,label:["简单标记","所有标记","无标记","原始状态"][index]!,
      active:()=>e.canvas.revisionDisplay===mode,run:async()=>{await e.setRevisionDisplay(mode);r.refresh();}
    })),
    ...([-1,1] as const).map(step=>({id:step===-1?"previous-revision":"next-revision",label:step===-1?"上一条修订":"下一条修订",
      enabled:()=>r.state.counts.revisions>0,run:()=>e.review.navigate(step)})),
    ...(["accept","reject"] as const).map(action=>({id:"review-"+action+"-current",label:action==="accept"?"接受此修订":"拒绝此修订",editing:true,
      enabled:()=>e.review.canReview&&r.state.counts.revisions>0,run:()=>e.review.current(action)})),
    { id: "track-changes", label: "修订", editing: true,
      enabled: () => { const p=e.session.getStyles().word.metadata.word?.protection;return !p?.enforcement||p.edit!=="trackedChanges"; },
      active: () => { const w=e.session.getStyles().word.metadata.word;return !!w?.trackChanges||!!w?.protection?.enforcement&&w.protection.edit==="trackedChanges"; }, run: () => e.run(() => e.session.setWordOptions({ trackChanges: !e.session.getStyles().word.metadata.word?.trackChanges })) },
    { id: "protection", label: "保护", enabled: () => r.state.mode === "edit", active: () => !!e.session.getStyles().word.metadata.word?.protection?.enforcement, run: () => r.openDialog("protection") },
    { id: "save-default-template", label: "设为默认值", run: () => saveDefaultTemplate(r) },
    view("gridlines", "网格线", "gridlines"), view("focus-mode", "专注", "focusMode"), {id:"outline-arrange",label:"大纲",active:()=>r.outlineArrange,run:async()=>{if(!r.outlineArrange)await e.session.ensureChunksLoaded(e.session.getStyles().word.chunks.filter(chunk=>chunk.sectionIndex!==undefined).map(chunk=>chunk.chunkId));r.outlineArrange=!r.outlineArrange;r.refresh();}}, view("split-window", "拆分", "splitVisible"),
    { id: "immersive-reader", label: "沉浸式阅读器", run: async () => { await e.session.ensureChunksLoaded(e.session.getStyles().word.chunks.filter(chunk => chunk.sectionIndex !== undefined).map(chunk => chunk.chunkId)); r.immersiveVisible = true; r.refresh(); } },
    { id:"zoom100", label:"100%", run:()=>r.setZoom(1) },
    ...(["single", "multiple", "width"] as const).map((fit, index) => ({ id: "zoom-" + fit, label: ["单页", "多页", "页宽"][index]!, active: () => r.zoomFit === fit, run: () => r.fitPages(fit) })),
  ];
}
export function saveDefaultTemplate(r: WordWorkbenchRuntime): void {
  const styles = r.editor.session.getStyles();
  // A local preference contains layout/theme only, never document text or resources.
  const view = r.hostElement.ownerDocument.defaultView;
  if (!view) throw new DocumentError("InvalidOperation", "无法访问本地默认模板存储。");
  saveWordV3DefaultTemplate(view.localStorage, { ...(styles.word.metadata.word?.theme ? {theme:styles.word.metadata.word.theme} : {}), pageSetup: wordParitySection(r).pageSetup ?? styles.word.metadata.pageSetup });
}
export function WordParityDialogs({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  switch (r.dialog) {
    case "content-control": return <WordControlDialog runtime={r}/>;
    case "theme": case "theme-colors": case "theme-fonts": return <ThemeDialog key={r.dialog} runtime={r} kind={r.dialog} />;
    case "paragraph-spacing": return <ParagraphSpacingDialog runtime={r} />;
    case "page-borders": return <PageBordersDialog runtime={r} />;
    case "page-color": return <PageColorDialog runtime={r} />;
    case "page-settings": return <PageSettingsDialog runtime={r} />;
    case "symbols": return <SymbolDialog runtime={r} />;
    case "text-effects": return <TextEffectsDialog runtime={r} />;
    case "enclosed": case "east-asian": return <EastAsianDialog key={r.dialog} runtime={r} kind={r.dialog} />;
    case "ruby": case "drop-cap": case "word-art": return <TypographyDialog key={r.dialog} runtime={r} kind={r.dialog} />;
    case "insert-bibliography": case "insert-index": case "insert-toa": return <WordDirectoryDialog key={r.dialog} runtime={r} kind={r.dialog} />;
    case "insert-field": case "insert-citation": case "mark-index": case "mark-toa": return <WordAcademicFieldDialog key={r.dialog} runtime={r} kind={r.dialog} />;
    case "citations": case "bibliography-style": return <WordCitationsDialog runtime={r} />;
    case "date-time": return <DateTimeDialog runtime={r} />;
    case "paragraph-sort": return <ParagraphSortDialog runtime={r} />;
    case "compare-documents": return <WordCompareDialog runtime={r} />;
    case "shape-gallery": return <ShapeGalleryDialog runtime={r} />;
    case "drawing-properties": return <DrawingPropertiesDialog runtime={r} />;
    case "text-to-table": case "table-to-text": return <TableConversionDialog key={r.dialog} runtime={r} toTable={r.dialog === "text-to-table"} />;
    case "table-formula": return <TableFormulaDialog runtime={r} />;
    case "table-properties": return <TablePropertiesDialog runtime={r} />;
    case "table-sort": return <TableSortDialog runtime={r} />;
    case "cover-page": return <CoverPageDialog runtime={r} />;
    case "quick-parts": return <WordQuickPartsDialog runtime={r} />;
    case "template-settings": return <TemplateDialog runtime={r} />;
    case "document-properties": return <PropertiesDialog runtime={r} />;
    case "protection": return <ProtectionDialog runtime={r} />;
    default: return <WordReferenceDialog key={r.dialog} runtime={r}/>;
  }
}
function PageBordersDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const section = wordParitySection(r), border = section.pageBorders?.top;
  const [setting, setSetting] = useState(border && border.style !== "none" && border.style !== "nil" ? "box" : "none"), [style, setStyle] = useState(border?.style ?? "single"), [width, setWidth] = useState(String(border?.width ?? 1)), [color, setColor] = useState("#" + (border?.color === "auto" ? "000000" : border?.color ?? "000000")), [offsetFrom, setOffset] = useState(section.pageBorders?.offsetFrom ?? "page");
  return <WordDialogFrame runtime={r} slot="page-borders" title="页面边框" onSubmit={() => { const side = { style: setting === "none" ? "none" as const : style, width: Number(width), color: color.slice(1), space: 18 }; return r.editor.session.setWordSection(section.sectionId, { pageBorders: { offsetFrom, display: "allPages", zOrder: "front", top: side, right: side, bottom: side, left: side } }); }}>
    <WordField label="页面边框设置" value={setting} onChange={setSetting}>{wordOptions([["none","无"],["box","方框"]])}</WordField>
    <WordField label="页面边框样式" value={style} onChange={value => setStyle(value as typeof style)}>{wordOptions(["single","double","dotted","dashed","wave","stars","hearts","apples","trees","checkered","classicalWave","diamondsGray","doubleDiamonds","flowersBlockPrint","basicBlackSquares","basicBlackDots","mapleLeaf","christmasTree","palmsColor","confetti"].map(value => [value,value]))}</WordField>
    <WordField label="页面边框宽度 (pt)" type="number" min={0} max={31} value={width} onChange={setWidth} /><WordField label="页面边框颜色" type="color" value={color} onChange={setColor} />
    <WordField label="边框度量基准" value={offsetFrom} onChange={value => setOffset(value as typeof offsetFrom)}>{wordOptions([["page","页面"],["text","文字"]])}</WordField>
  </WordDialogFrame>;
}
function PageColorDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const [color,setColor] = useState("#" + (r.editor.session.getStyles().word.metadata.word?.pageBackground?.color ?? "ffffff")), [none,setNone] = useState(false);
  return <WordDialogFrame runtime={r} slot="page-color" title="页面颜色" onSubmit={() => r.editor.session.setWordOptions({ pageBackground: none ? null : { color: color.slice(1) } })}><WordField label="页面颜色" type="color" value={color} onChange={setColor}/><WordFlag label="无颜色" checked={none} onChange={setNone}/></WordDialogFrame>;
}
function SymbolDialog({ runtime:r }: {readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const [group,setGroup]=useState(SYMBOL_GROUPS[0]![0]);
  const symbols=SYMBOL_GROUPS.find(item=>item[0]===group)![1];
  const [value,setValue] = useState("★");
  return <WordDialogFrame runtime={r} slot="symbols" title="符号" submitLabel="插入" onSubmit={()=>insertText(r,value)}>
    <WordField label="符号子集" value={group} onChange={name=>{
      setGroup(name);setValue(SYMBOL_GROUPS.find(item=>item[0]===name)![1][0]!);
    }}>{wordOptions(SYMBOL_GROUPS.map(([name])=>[name,name]))}</WordField>
    <div role="group" aria-label="符号库" style={{display:"grid",gridTemplateColumns:"repeat(10,1fr)"}}>
      {symbols.map(symbol=><button key={symbol} type="button" aria-label={"符号 "+symbol}
        aria-pressed={value===symbol} onClick={()=>setValue(symbol)}
        onDoubleClick={event=>event.currentTarget.form?.requestSubmit()}>{symbol}</button>)}
    </div>
    <p>{value&&"U+"+value.codePointAt(0)!.toString(16).toUpperCase().padStart(4,"0")}</p>
    <WordField label="符号字符" value={value} onChange={setValue} required/>
  </WordDialogFrame>;
}
function TypographyDialog({ runtime:r,kind }: {readonly runtime:WordWorkbenchRuntime;readonly kind:"ruby"|"drop-cap"|"word-art"}):ReactElement {
  const point=r.editor.selection.ordered()?.[0];
  const selected=point?r.editor.session.getChunk(point.chunkId)?.nodes.get(point.nodeId):undefined;
  const previous=selected?.runs?.find(run=>run.from<=point!.offset&&run.to>point!.offset)?.path.find(element=>element.attributes["data-word-ruby"]);
  const current=r.editor.selection.ordered();
  const prior=previous&&selected?.runs?.filter(run=>run.path.some(element=>element.attributes["data-node-id"]===previous.attributes["data-node-id"]));
  const collapsed=current&&current[0].nodeId===current[1].nodeId&&current[0].offset===current[1].offset;
  const from=collapsed&&prior?.length?prior[0]!.from:point?.offset??0;
  const to=collapsed&&prior?.length?prior.at(-1)!.to:current?.[1].offset??0;
  const [remove,setRemove]=useState(false);
  const [align,setAlign]=useState(previous?.attributes["data-word-ruby-align"]??"distributeSpace");
  const [size,setSize]=useState(previous?.attributes["data-word-ruby-size"]??"6");
  const [raise,setRaise]=useState(previous?.attributes["data-word-ruby-raise"]??"11");
  const [text,setText] = useState(kind==="word-art"?"艺术字":previous?.attributes["data-word-ruby-text"]??"");
  const [lines,setLines] = useState(String(selected?.properties["css:--word-drop-cap-lines"]??3));
  const [space,setSpace] = useState(String(parseFloat(String(selected?.properties["css:--word-drop-cap-space"]??"6pt"))));
  const [effect,setEffect] = useState(kind==="word-art"?WORDART_PRESETS[0]!.id:String(selected?.properties["css:--word-drop-cap"]??"drop"));
  const title = kind==="ruby"?"拼音指南":kind==="drop-cap"?"首字下沉":"插入艺术字 (WordArt)";
  return <WordDialogFrame runtime={r} slot={kind} title={title} onSubmit={async()=>{
    const e=r.editor,point=wordParityPoint(r),range=e.selection.ordered();
    if(kind==="ruby") { if(!range||range[0].chunkId!==range[1].chunkId||range[0].nodeId!==range[1].nodeId||from===to)throw new DocumentError("InvalidOperation","请选择同一段落中的拼音基文。");
      if(remove)await e.session.removeRuby(range[0],from,to);
      else await e.session.insertRuby(range[0],from,to,text,{
        align:align as "center"|"distributeLetter"|"distributeSpace"|"left"|"right"|"rightVertical",
        fontSize:Number(size),raise:Number(raise),
        ...(previous?.attributes["data-word-ruby-lang"]?{languageId:previous.attributes["data-word-ruby-lang"]}:{})
      }); }
    else if(kind==="drop-cap")await e.session.formatNode(point,{"--word-drop-cap":effect,"--word-drop-cap-lines":lines,"--word-drop-cap-space":space+"pt"});
    else {const format:WordFormat=wordCssMarks(WORDART_PRESETS.find(preset=>preset.id===effect)!.properties) as WordFormat;const end=await e.session.pasteContent({anchor:point,focus:point},{version:1,blocks:[{kind:"paragraph",runs:[{text,marks:format}]}]});e.selection.set(point,end);}
  }}>
    {kind==="ruby"&&<>
      <WordField label="基准文字" value={selected?.text?.slice(from,to)??""} onChange={()=>{}} disabled/>
      <WordField label="拼音对齐方式" value={align} onChange={setAlign} disabled={remove}>
        {wordOptions([["distributeSpace","分散对齐（1-2-1）"],["center","居中"],["distributeLetter","分散对齐（0-1-0）"],["left","左对齐"],["right","右对齐"],["rightVertical","右侧纵排"]])}
      </WordField>
      <WordField label="拼音字号" type="number" min={4} max={36} step="0.5" value={size} onChange={setSize} disabled={remove}/>
      <WordField label="拼音偏移量" type="number" min={0} max={72} value={raise} onChange={setRaise} disabled={remove}/>
      {previous&&<WordFlag label="移除拼音" checked={remove} onChange={setRemove}/>}
      <ruby>{selected?.text?.slice(from,to)}<rt style={{fontSize:Number(size)+"pt"}}>{remove?"":text}</rt></ruby>
    </>}
    {kind!=="drop-cap"&&<WordField label={kind==="ruby"?"拼音文字":"艺术字文本"} value={text} onChange={setText} required={!remove} disabled={remove}/>}
    {kind==="drop-cap"?<><WordField label="首字下沉行数" type="number" min={2} max={10} value={lines} onChange={setLines}/><WordField label="距正文 (pt)" type="number" min={0} value={space} onChange={setSpace}/><WordField label="首字下沉设置" value={effect} onChange={setEffect}>{wordOptions([["drop","下沉"],["margin","悬挂于边距"],["none","无"]])}</WordField></>:kind==="word-art"?<WordField label="艺术字样式" value={effect} onChange={setEffect}>{wordOptions(WORDART_PRESETS.map(preset=>[preset.id,preset.label]))}</WordField>:null}
  </WordDialogFrame>;
}
function TemplateDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const existing=r.editor.session.getStyles().word.metadata.word?.template;
  const [name,setName]=useState(existing?.name??""),[target,setTarget]=useState(existing?.target??""),[linkStyles,setLinkStyles]=useState(existing?.linkStyles??false),[status,setStatus]=useState(""),[error,setError]=useState("");
  const preference=(reset:boolean):void=>{try{if(reset){const view=r.hostElement.ownerDocument.defaultView;if(!view)throw new DocumentError("InvalidOperation","无法访问本地默认模板存储。");resetWordV3DefaultTemplate(view.localStorage);}else saveDefaultTemplate(r);setError("");setStatus(reset?"已恢复标准默认模板 (Normal.dotm)。":"默认模板已保存，新建 Word 文档时将自动应用。");}catch(failure){setStatus("");setError(failure instanceof Error?failure.message:String(failure));}};
  return <WordDialogFrame runtime={r} slot="template-settings" title="文档模板和加载项" onSubmit={()=>r.editor.session.setWordOptions({template:name||target?{...(name?{name}:{}),...(target?{target}:{}),linkStyles}:null})}><WordField label="模板名称" value={name} onChange={setName}/><WordField label="模板地址" value={target} onChange={setTarget}/><WordFlag label="自动更新文档样式" checked={linkStyles} onChange={setLinkStyles}/><button type="button" onClick={()=>preference(false)}>将当前主题与页面设为默认模板</button><button type="button" onClick={()=>preference(true)}>恢复出厂默认模板</button>{status&&<p role="status">{status}</p>}{error&&<p role="alert">{error}</p>}</WordDialogFrame>;
}
function PropertiesDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const metadata=r.editor.session.getStyles().word.metadata,existing=metadata.word?.properties??{},[title,setTitle]=useState(metadata.title??""),[values,setValues]=useState({creator:existing.creator??"",subject:existing.subject??"",keywords:existing.keywords??"",description:existing.description??"",category:existing.category??""});
  return <WordDialogFrame runtime={r} slot="document-properties" title="文档属性" onSubmit={()=>r.editor.session.setWordOptions({...(title!==(metadata.title??"")?{title}:{}),properties:values})}><WordField label="标题" value={title} onChange={setTitle}/>{(Object.keys(values) as (keyof typeof values)[]).map((key,index)=><WordField key={key} label={["作者","主题","关键词","说明","类别"][index]!} value={values[key]} onChange={value=>setValues({...values,[key]:value})}/>)}</WordDialogFrame>;
}
function ProtectionDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const original=r.editor.session.getStyles().word.metadata.word?.protection,[edit,setEdit]=useState(original?.edit??"none"),[enforcement,setEnforcement]=useState(original?.enforcement??false);
  return <OfficeDialog open title="限制编辑 / 文档保护" onClose={()=>r.closeDialog("protection")} onSubmit={()=>{if(r.editor.mode!=="edit")throw new DocumentError("InvalidOperation","宿主查看模式不能修改文档保护。");return r.run(()=>{if(r.editor.mode!=="edit")throw new DocumentError("InvalidOperation","宿主查看模式不能修改文档保护。");return r.editor.session.setWordOptions({protection:{edit,enforcement:edit!=="none"&&enforcement}});},false,false);}}><WordField label="编辑限制" value={edit} onChange={value=>setEdit(value as typeof edit)}>{wordOptions([["none","无保护"],["readOnly","只读"],["trackedChanges","仅修订"],["comments","仅批注"],["forms","仅填表"]])}</WordField><WordFlag label="启动强制保护" checked={enforcement} onChange={setEnforcement}/></OfficeDialog>;
}
export function WordParityViews({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const host=useRef<HTMLDivElement|null>(null), e=r.editor;
  useEffect(()=>{e.canvas.element.style.setProperty("--doffi-word-thread-offset",r.commentsVisible&&r.state.counts.annotations>0?"240px":"0px");return()=>{e.canvas.element.style.removeProperty("--doffi-word-thread-offset");};},[e,r,r.commentsVisible,r.state.counts.annotations]);
  useEffect(()=>{const element=r.element;if(!element)return;element.toggleAttribute("data-word-focus",r.focusMode);return()=>element.removeAttribute("data-word-focus");},[r,r.focusMode]);
  useEffect(()=>{if(!r.gridlines)return;const stage=e.canvas.stage,style=stage.ownerDocument.createElement("style");style.textContent='.word-v3-page[data-sdk-gridlines="true"] .word-v3-body{background-image:repeating-linear-gradient(to bottom,transparent 0,transparent calc(var(--word-view-grid-pitch) - 1px),#7799bb44 calc(var(--word-view-grid-pitch) - 1px),#7799bb44 var(--word-view-grid-pitch))}';stage.getRootNode().appendChild(style);const paint=():void=>{for(const page of stage.querySelectorAll<HTMLElement>("[data-word-page-index]")){const index=Number(page.dataset.wordPageIndex);if(!Number.isSafeInteger(index)||index<0||index>=e.canvas.layout.pageCount())continue;page.dataset.sdkGridlines="true";const band=e.canvas.layout.page(index),section=e.session.getStyles().word.metadata.sections[band.sectionIndex];page.style.setProperty("--word-view-grid-pitch",String((section?.grid?.linePitch??18)*4/3)+"px");}};paint();const observer=new MutationObserver(paint);observer.observe(stage,{childList:true});return()=>{observer.disconnect();style.remove();for(const page of stage.querySelectorAll<HTMLElement>("[data-sdk-gridlines]")){delete page.dataset.sdkGridlines;page.style.removeProperty("--word-view-grid-pitch");}};},[r,e,r.gridlines]);
  useEffect(()=>{
    if(!r.drawTableActive)return;
    const stage=e.canvas.stage,document=stage.ownerDocument;
    let start:{x:number;y:number}|undefined,box:HTMLDivElement|undefined;
    const remove=():void=>{box?.remove();box=undefined;start=undefined;};
    const move=(event:PointerEvent):void=>{if(!start||!box)return;box.style.left=Math.min(start.x,event.clientX)+"px";box.style.top=Math.min(start.y,event.clientY)+"px";box.style.width=Math.abs(start.x-event.clientX)+"px";box.style.height=Math.abs(start.y-event.clientY)+"px";};
    const end=(event:PointerEvent):void=>{if(!start)return;const width=Math.abs(event.clientX-start.x),height=Math.abs(event.clientY-start.y);remove();if(width<8||height<8)return;const columns=Math.min(32,Math.max(1,Math.round(width/(72*e.canvas.zoom)))),rows=Math.min(64,Math.max(1,Math.round(height/(24*e.canvas.zoom))));r.drawTableActive=false;void r.run(()=>e.commands.insertTableAtSelection(rows,columns)).catch(error=>r.report(error));r.refresh();};
    const begin=(event:PointerEvent):void=>{if(event.button!==0||!e.editable)return;event.preventDefault();event.stopImmediatePropagation();remove();start={x:event.clientX,y:event.clientY};box=document.createElement("div");box.dataset.wordDrawTableGesture="";box.style.cssText="position:fixed;pointer-events:none;border:1px dashed #2f5496;background:#4472c422;z-index:2147483646";document.body.append(box);move(event);};
    stage.addEventListener("pointerdown",begin,true);document.addEventListener("pointermove",move);document.addEventListener("pointerup",end);document.addEventListener("pointercancel",remove);
    return()=>{stage.removeEventListener("pointerdown",begin,true);document.removeEventListener("pointermove",move);document.removeEventListener("pointerup",end);document.removeEventListener("pointercancel",remove);remove();};
  },[r,e,r.drawTableActive]);
  useEffect(()=>{if(!r.splitVisible||!host.current)return;const canvas=mountVirtualizedWordCanvas(host.current,e.session,{...r.config.canvas,...(r.config.fonts?{fonts:r.config.fonts}:{}),background:false}),off=e.session.subscribe(ids=>{void canvas.invalidateChunks(ids).catch(error=>r.report(error));});void canvas.ready.catch(error=>r.report(error));return()=>{off();canvas.dispose();};},[r,e,r.splitVisible]);
  const texts = ():string=>e.session.getStyles().word.chunks.filter(chunk=>chunk.sectionIndex!==undefined).flatMap(chunk=>{const view=e.session.getChunk(chunk.chunkId);return view?[...view.nodes.values()].filter(node=>node.text!==undefined).map(node=>node.text):[];}).join("\n\n");
  return <>
    {r.focusMode&&<button type="button" className="wb-word-focus-exit" onClick={()=>{r.focusMode=false;r.refresh();}}>退出专注模式 (Esc)</button>}
    {r.commentsVisible&&r.editor.session.getAnnotations().length>0&&<CommentNavigationPane runtime={r}/>}
    {r.selectionPaneVisible&&<SelectionPane runtime={r}/>}
    {r.outlineArrange&&<OutlineArranger runtime={r}/>}
    {r.splitVisible&&<section className="wb-word-split" role="region" aria-label="拆分窗口"><header><span>拆分窗口</span><button type="button" onClick={()=>{r.splitVisible=false;r.refresh();}}>取消拆分</button></header><div ref={host} style={{height:"calc(100% - 28px)"}}/></section>}
    {r.immersiveVisible&&<OfficeDialog open title="沉浸式阅读器" width="min(850px,95vw)" onClose={()=>{r.immersiveVisible=false;r.refresh();}}><article className="wb-word-immersive">{texts().split("\n\n").map((text,index)=><p key={index}>{text}</p>)}</article><button type="button" onClick={()=>{r.immersiveVisible=false;r.refresh();}}>关闭沉浸式阅读器</button></OfficeDialog>}
  </>;
}

function ThemeDialog({runtime:r,kind}:{readonly runtime:WordWorkbenchRuntime;readonly kind:"theme"|"theme-colors"|"theme-fonts"}):ReactElement {
 const presets=kind==="theme"?WORD_THEMES:kind==="theme-colors"?WORD_COLOR_SCHEMES:WORD_FONT_SCHEMES,[id,setId]=useState(presets[0]!.id);
 return <WordDialogFrame runtime={r} slot={kind} title={kind==="theme"?"文档主题":kind==="theme-colors"?"主题颜色":"主题字体"} onSubmit={()=>{const theme=r.editor.session.getStyles().word.metadata.word?.theme??{};if(kind==="theme")return r.editor.session.setWordOptions({theme:WORD_THEMES.find(p=>p.id===id)!.theme});if(kind==="theme-colors"){const preset=WORD_COLOR_SCHEMES.find(p=>p.id===id)!;return r.editor.session.setWordOptions({theme:{...theme,colorSchemeName:preset.id,colors:preset.colors}});}const preset=WORD_FONT_SCHEMES.find(p=>p.id===id)!;return r.editor.session.setWordOptions({theme:{...theme,fontSchemeName:preset.id,majorLatin:preset.majorLatin,minorLatin:preset.minorLatin,majorEastAsia:preset.majorEastAsia,minorEastAsia:preset.minorEastAsia}});}}><WordField label="预设方案" value={id} onChange={setId}>{presets.map(preset=><option key={preset.id} value={preset.id}>{preset.label}</option>)}</WordField></WordDialogFrame>;
}
function ParagraphSpacingDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [id,setId]=useState("文档");return <WordDialogFrame runtime={r} slot="paragraph-spacing" title="段落间距" onSubmit={async()=>{const preset=WORD_STYLE_SETS.find(p=>p.id===id)!;await r.editor.commands.setParagraphProperties({properties:{"line-height":preset.lineHeight,"margin-bottom":preset.spaceAfter}});}}><WordField label="段落间距预设" value={id} onChange={setId}>{WORD_STYLE_SETS.map(preset=><option key={preset.id} value={preset.id}>{preset.label+(preset.id==="手稿"?"（宽松）":"")}</option>)}</WordField></WordDialogFrame>;
}

function CoverPageDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const metadata=r.editor.session.getStyles().word.metadata;
 const [title,setTitle]=useState(metadata.title||"年度项目报告"),[subtitle,setSubtitle]=useState("第一阶段成果与规划"),[author,setAuthor]=useState(metadata.word?.properties?.creator||"文档作者"),[date,setDate]=useState(new Date().toLocaleDateString("zh-CN")),[style,setStyle]=useState<NonNullable<Parameters<typeof r.editor.session.insertCoverPage>[0]["style"]>>("austin");
 return <WordDialogFrame runtime={r} slot="cover-page" title="内置封面页库" submitLabel="插入封面" onSubmit={()=>r.editor.session.insertCoverPage({title,subtitle,author,date,style})} extraFooterButtons={[{label:"删除当前封面",run:async()=>{await r.run(()=>r.editor.session.removeCoverPage());r.closeDialog("cover-page");}}]}><WordField label="封面样式" value={style} onChange={value=>setStyle(value as typeof style)}>{wordOptions([["austin","奥斯汀"],["banded","带状"],["facet","运动型"],["grid","网格"],["integral","积分"],["slice","切片"]])}</WordField><WordField label="封面文档标题" value={title} onChange={setTitle} required/><WordField label="封面副标题" value={subtitle} onChange={setSubtitle}/><WordField label="封面作者" value={author} onChange={setAuthor}/><WordField label="封面日期" value={date} onChange={setDate}/></WordDialogFrame>;
}

function TableSortDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [column,setColumn]=useState("1"),[descending,setDescending]=useState(false),[numeric,setNumeric]=useState(false),[header,setHeader]=useState(true),cell=r.state.inTable!;
 return <WordDialogFrame runtime={r} slot="table-sort" title="排序" onSubmit={()=>r.editor.session.sortTable({chunkId:cell.chunkId,nodeId:cell.tableId},Number(column)-1,{descending,numeric,header})}><WordField label="排序列" type="number" min={1} value={column} onChange={setColumn}/><WordFlag label="降序" checked={descending} onChange={setDescending}/><WordFlag label="按数字排序" checked={numeric} onChange={setNumeric}/><WordFlag label="包含标题行" checked={header} onChange={setHeader}/></WordDialogFrame>;
}

const shapePresets=["rect","roundRect","ellipse","triangle","diamond","parallelogram","trapezoid","pentagon","hexagon","rightArrow","leftArrow","upArrow","downArrow","leftRightArrow","chevron","line"] as const;
function ShapeGalleryDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [preset,setPreset]=useState<(typeof shapePresets)[number]>("rect"),[text,setText]=useState("");return <WordDialogFrame runtime={r} slot="shape-gallery" title="插入形状" onSubmit={async()=>{const point=wordParityPoint(r),id=await r.editor.session.insertWordDrawing(point,point.offset,{geometry:{x:36,y:24,width:120,height:72,rotation:0,flipH:false,flipV:false},layout:{mode:"floating",horizontal:"column",vertical:"paragraph",wrap:"square",zOrder:r.editor.session.getDrawings().length+1},object:{kind:"shape",preset,text},properties:{"background-color":"#d9e2f3","border":"1pt solid #2f5496"}});r.drawing.select([id]);}}><div className="wb-word-shape-gallery" role="group" aria-label="形状库">{shapePresets.map(shape=><button key={shape} type="button" aria-pressed={shape===preset} onClick={()=>setPreset(shape)}>{shape}</button>)}</div><WordField label="形状文字" value={text} onChange={setText}/></WordDialogFrame>;
}
function TableConversionDialog({runtime:r,toTable}:{readonly runtime:WordWorkbenchRuntime;readonly toTable:boolean}):ReactElement {
 const [separator,setSeparator]=useState(",");return <WordDialogFrame runtime={r} slot={toTable?"text-to-table":"table-to-text"} title={toTable?"将文字转换成表格":"表格转换成文本"} onSubmit={async()=>{if(toTable)await r.editor.session.textToTable(await r.editor.commands.paragraphTargets(),separator==="tab"?"\t":separator);else{const cell=r.state.inTable;if(!cell)throw new DocumentError("InvalidOperation","请选择表格。");await r.editor.session.tableToText({chunkId:cell.chunkId,nodeId:cell.tableId},separator==="tab"?"\t":separator);}}}><WordField label="分隔符" value={separator} onChange={setSeparator}>{wordOptions([[",","逗号"],["tab","制表符"],[";","分号"]])}</WordField></WordDialogFrame>;
}

function ParagraphSortDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [numeric,setNumeric]=useState(true),[descending,setDescending]=useState(false),[separator,setSeparator]=useState(","),[column,setColumn]=useState("2");
 return <WordDialogFrame runtime={r} slot="paragraph-sort" title="排序" onSubmit={async()=>{let targets=await r.editor.commands.paragraphTargets();if(targets.length===1){const first=targets[0]!,point=typeof first==="string"?undefined:first;if(point){const view=r.editor.session.getChunk(point.chunkId)!,find=(nodes:typeof view.blocks):typeof view.blocks|undefined=>{for(const node of nodes){if(node.children.some(child=>child.nodeId===point.nodeId))return node.children;const found=find(node.children);if(found)return found;}return undefined;};targets=(find(view.blocks)??view.blocks).filter(node=>node.text!==undefined&&!node.text.includes("\ufffc")).map(node=>({chunkId:point.chunkId,nodeId:node.nodeId}));}}await r.editor.session.sortParagraphs(targets,{numeric,descending,separator,column:Number(column)-1});}}><WordField label="字段分隔符" value={separator} onChange={setSeparator}/><WordField label="排序字段" type="number" min={1} value={column} onChange={setColumn}/><WordFlag label="按数字排序" checked={numeric} onChange={setNumeric}/><WordFlag label="降序" checked={descending} onChange={setDescending}/></WordDialogFrame>;
}
export function wordParityCatalogControl(r:WordWorkbenchRuntime,id:string,label:string,icon:OfficeIconName,large:boolean):ReactElement|undefined {
 const section=wordParitySection(r),setup=section.pageSetup??r.editor.session.getStyles().word.metadata.pageSetup;
 const update=(changes:Parameters<typeof r.editor.session.setWordSection>[1]):Promise<void>=>r.run(()=>r.editor.session.setWordSection(section.sectionId,changes));
 if(id==="wordRotateMenu")return <DrawingRotateMenu runtime={r} icon={icon} label={label} large={large}/>;
 if(id==="wordAlignMenu")return <DrawingAlignMenu runtime={r} icon={icon} label={label} large={large}/>;
 if(id==="wordBreaksMenu")return <WordBreaksMenu runtime={r} icon={icon} label={label} large={large}/>;
 if(id==="wordPageColorMenu")return <span className="wb-word-page-color-menu"><OfficeColorMenu label={label} commandId="page-color" fill value={"#"+(r.editor.session.getStyles().word.metadata.word?.pageBackground?.color??"ffffff")} disabled={!r.editor.editable} themeColors={r.state.selection?.themeColors??[]} apply={color=>r.run(()=>r.editor.session.setWordOptions({pageBackground:color==="none"||color==="auto"?null:{color:color.replace(/^#/,"")}}))} onError={error=>r.report(error)}/></span>;
 if(id==="wordMarginsMenu")return <WordMenuButton label={label} icon={icon} large={large} runtime={r} commandId="page-margins" items={()=>[["普通",72],["窄",36],["适中",54],["宽",108]].map(([name,margin])=>({label:String(name),run:()=>update({pageSetup:{...setup,margins:{top:Number(margin),right:Number(margin),bottom:Number(margin),left:Number(margin)}}})}))}/>;
 if(id==="wordOrientationMenu")return <WordMenuButton label={label} icon={icon} large={large} runtime={r} commandId="page-orientation" items={()=>["纵向","横向"].map((name,index)=>({label:name,run:()=>update({pageSetup:{...setup,width:index?Math.max(setup.width,setup.height):Math.min(setup.width,setup.height),height:index?Math.min(setup.width,setup.height):Math.max(setup.width,setup.height)}})}))}/>;
 if(id==="wordColumnsMenu")return <WordMenuButton label={label} icon={icon} large={large} runtime={r} commandId="page-columns" items={()=>[["一栏",1],["两栏",2],["三栏",3]].map(([name,count])=>({label:String(name),run:()=>update({columns:{count:Number(count),gap:24}})}))}/>;
 if(id==="wordParaSpacingMenu")return <WordMenuButton label={label} icon={icon} large={large} runtime={r} commandId="paragraph-spacing" items={()=>[["无段落间距","0pt","1"],["紧凑","4pt","1.05"],["适中","8pt","1.15"],["宽松","12pt","1.5"]].map(([name,margin,line])=>({label:name!,run:()=>r.run(()=>r.editor.commands.setParagraphProperties({properties:{"margin-bottom":margin!,"line-height":line!}}))}))}/>;
 if(id==="wordIndentSpacing")return <WordLayoutSpacing runtime={r}/>;
 return undefined;
}
function WordLayoutSpacing({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const selection=r.state.selection,[draft,setDraft]=useState<Record<string,string>>({}),keys=["margin-left","margin-right","margin-top","margin-bottom"];
 useEffect(()=>setDraft({}),[selection?.paragraphId,selection?.paragraphProperties]);
 return <div className="wb-ribbon-spacing">{[["左缩进","右缩进"],["段前","段后"]].map((labels,row)=><div className="ribbon-stack" key={row}>{labels.map((label,col)=>{const key=keys[row*2+col]!,raw=selection?.paragraphProperties[key]??"0pt",points=parseFloat(raw)*(/px$/.test(raw)?.75:1);return <label key={label}>{label}<input type="number" aria-label={label} value={draft[key]??String(Number.isFinite(points)?points:0)} disabled={!r.editor.editable} onChange={event=>setDraft({...draft,[key]:event.currentTarget.value})} onBlur={()=>{const value=draft[key];if(value!==undefined&&Number.isFinite(Number(value)))void r.run(()=>r.editor.commands.setParagraphProperties({properties:{[key]:Number(value)+"pt"}})).catch(error=>r.report(error));}}/><span>磅</span></label>;})}</div>)}</div>;
}

function TextEffectsDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const selection=r.state.selection,[outline,setOutline]=useState(selection?.textOutline??false),[shadow,setShadow]=useState(selection?.textShadow??false),[reflection,setReflection]=useState(selection?.textReflection??false),[glow,setGlow]=useState(selection?.textGlow??""),[gradient,setGradient]=useState(selection?.textFillGradient??""),[bevel,setBevel]=useState(selection?.textBevel??""),[scene,setScene]=useState(selection?.text3d??"");
 return <WordDialogFrame runtime={r} slot="text-effects" title="文本效果" onSubmit={()=>r.editor.commands.format({textOutline:outline,textShadow:shadow,textReflection:reflection,textGlow:glow||null,textFillGradient:gradient||null,textBevel:bevel||null,text3d:scene||null})}><WordFlag label="轮廓" checked={outline} onChange={setOutline}/><WordFlag label="阴影" checked={shadow} onChange={setShadow}/><WordFlag label="倒影" checked={reflection} onChange={setReflection}/><WordField label="发光" value={glow} onChange={setGlow}/><WordField label="渐变填充" value={gradient} onChange={setGradient}/><WordField label="棱台" value={bevel} onChange={setBevel}/><WordField label="三维场景" value={scene} onChange={setScene}/></WordDialogFrame>;
}
function EastAsianDialog({runtime:r,kind}:{readonly runtime:WordWorkbenchRuntime;readonly kind:"enclosed"|"east-asian"}):ReactElement {
 const [shape,setShape]=useState<"circle"|"square"|"triangle"|"diamond">("circle"),[combine,setCombine]=useState("none"),[vertical,setVertical]=useState(false),[fitText,setFitText]=useState("");
 return <WordDialogFrame runtime={r} slot={kind} title={kind==="enclosed"?"带圈字符":"中文版式"} onSubmit={async()=>{if(kind==="enclosed"){const range=r.editor.selection.ordered();if(!range||range[0].nodeId!==range[1].nodeId||range[0].chunkId!==range[1].chunkId||range[0].offset===range[1].offset)throw new DocumentError("InvalidOperation","请选择同一段落中的字符。");await r.editor.session.insertEnclosed(range[0],range[0].offset,range[1].offset,shape);}else await r.editor.commands.format({eastAsianCombine:combine==="none"?null:combine,eastAsianVertical:vertical,fitText:fitText?Number(fitText):null});}}>{kind==="enclosed"?<WordField label="圈号" value={shape} onChange={value=>setShape(value as typeof shape)}>{wordOptions([["circle","圆形"],["square","方形"],["triangle","三角"],["diamond","菱形"]])}</WordField>:<><WordField label="双行合一" value={combine} onChange={setCombine}>{wordOptions([["none","无"],["round","圆括号"],["square","方括号"],["angle","尖括号"]])}</WordField><WordFlag label="纵横混排旋转" checked={vertical} onChange={setVertical}/><WordField label="调整宽度 (pt)" type="number" min={0} value={fitText} onChange={setFitText}/></>}</WordDialogFrame>;
}

function OutlineArranger({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [collapsed,setCollapsed]=useState<ReadonlySet<string>>(()=>new Set()),[limit,setLimit]=useState(200),entries:{chunkId:string;node:WordNodeView;level:number|null}[]=[];
 for(const chunk of r.editor.session.getStyles().word.chunks.filter(chunk=>chunk.sectionIndex!==undefined)){
  const visit=(node:WordNodeView):void=>{if(node.attributes["data-office-story"]&&node.attributes["data-office-story"]!=="main")return;if(node.text!==undefined){const explicit=node.attributes["data-word-outline-level"],level=explicit===undefined?/^h[1-6]$/.test(node.tagName)?Number(node.tagName[1]):null:Number(explicit)+1;entries.push({chunkId:chunk.chunkId,node,level});}else if(node.kind!=="table")node.children.forEach(visit);};r.editor.session.getChunk(chunk.chunkId)?.blocks.forEach(visit);
 }
 let hiddenBelow:number|undefined;
 const visible=entries.filter(entry=>{if(hiddenBelow!==undefined){if(entry.level!==null&&entry.level<=hiddenBelow)hiddenBelow=undefined;else return false;}if(entry.level!==null&&collapsed.has(entry.node.nodeId))hiddenBelow=entry.level;return true;});
 const run=(work:()=>Promise<unknown>):void=>{void r.run(work).catch(error=>r.report(error));};
 return <aside className="wb-word-outline" role="region" aria-label="大纲编排视图"><div className="wb-word-panel-heading"><h2>大纲视图</h2><button type="button" onClick={()=>{r.outlineArrange=false;r.refresh();}}>关闭大纲视图</button></div>{visible.slice(0,limit).map(entry=>{const {chunkId,node,level}=entry,at=entries.indexOf(entry),next=entries[at+1],children=level!==null&&next&&(next.level===null||next.level>level),target={chunkId,nodeId:node.nodeId};return <div key={chunkId+":"+node.nodeId} data-outline-node={node.nodeId} style={{paddingLeft:(level===null?18:(level-1)*12)}}><button type="button" aria-label={collapsed.has(node.nodeId)?"展开章节":"折叠章节"} disabled={!children} onClick={()=>setCollapsed(old=>{const next=new Set(old);if(next.has(node.nodeId))next.delete(node.nodeId);else next.add(node.nodeId);return next;})}>{children?collapsed.has(node.nodeId)?"▸":"▾":"•"}</button><button type="button" onClick={()=>void r.editor.canvas.jumpToNode(node.nodeId,chunkId)}>{(level===null?"[正文] ":"[H"+level+"] ")+(node.text?.slice(0,60)||"（空段落）")}</button><button type="button" aria-label="升级" disabled={!r.editor.editable||level===1} onClick={()=>run(()=>r.editor.session.setParagraphProperties(target,{outlineLevel:level===null?0:Math.max(0,level-2)}))}>←</button><button type="button" aria-label="降级" disabled={!r.editor.editable||level===9} onClick={()=>run(()=>r.editor.session.setParagraphProperties(target,{outlineLevel:level===null?0:Math.min(8,level)}))}>→</button><button type="button" aria-label="降为正文" disabled={!r.editor.editable||level===null} onClick={()=>run(()=>r.editor.session.setParagraphProperties(target,{outlineLevel:null}))}>正文</button><button type="button" aria-label="上移" disabled={!r.editor.editable||at===0} onClick={()=>run(()=>r.editor.session.moveOutlineHeading(target,"up"))}>↑</button><button type="button" aria-label="下移" disabled={!r.editor.editable||at===entries.length-1} onClick={()=>run(()=>r.editor.session.moveOutlineHeading(target,"down"))}>↓</button></div>;})}{visible.length>limit&&<button type="button" onClick={()=>setLimit(limit+200)}>更多条目</button>}</aside>;
}

function DateTimeDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const [pattern,setPattern]=useState("yyyy-MM-dd"),[automatic,setAutomatic]=useState(true);return <WordDialogFrame runtime={r} slot="date-time" title="日期和时间" onSubmit={()=>automatic?insertField(r,' DATE \\@ "'+pattern+'" '):insertText(r,formatWordDatePicture(new Date(),'DATE \\@ "'+pattern+'"',false))}><WordField label="可用日期格式" value={pattern} onChange={setPattern}>{wordOptions([["yyyy-MM-dd","2026-11-27"],["yyyy年M月d日","2026年11月27日"],["HH:mm:ss","14:30:00"]])}</WordField><WordFlag label="自动更新" checked={automatic} onChange={setAutomatic}/></WordDialogFrame>;
}
function CommentNavigationPane({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
 const {annotations:threads,session}=r.editor;
 const [editing,setEditing]=useState<string>(),[body,setBody]=useState("");
 const roots=session.getAnnotations().filter(annotation=>!annotation.replyTo&&annotation.status!=="closed");
 const selected=roots.find(item=>item.annotationId===threads.selectedAnnotationId);
 const center=selected?roots.indexOf(selected):0,first=Math.max(0,Math.min(center-12,roots.length-24));
 const run=(operation:Promise<unknown>):void=>{void operation.then(()=>{setEditing(undefined);setBody("");r.refresh();}).catch(error=>r.report(error));};
 return <aside className="wb-word-comments-pane" role="region" aria-label="文档批注">
    <header>{roots.length} 条批注<button type="button" onClick={()=>{r.commentsVisible=false;threads.element.style.display="none";r.refresh();}}>关闭批注</button></header>
    {roots.slice(first,first+24).map(annotation=>{
      const id=annotation.annotationId,active=id===selected?.annotationId;
      const messages=active?threads.threadMessages(id):[];
      return <section key={id}><button type="button" aria-pressed={active}
        onClick={()=>run(threads.open(id))}>{annotation.body||messages[0]?.body||"查看批注"}{annotation.status==="resolved"?"（已处理）":annotation.status==="needs_reanchor"?"（需要重新定位）":""}</button>
        {active&&<>
        {messages.map(item=><div key={item.id}>
          {item.reply&&<p>{"回复："+item.body}</p>}
          {item.editable&&r.editor.canComment&&<button type="button" onClick={()=>{setEditing(item.id);setBody(item.body);}}>{item.reply?"编辑回复":"编辑批注"}</button>}
        </div>)}
        {r.editor.canComment&&<>
         {annotation.status==="needs_reanchor"&&<button type="button" onClick={()=>run(threads.reanchor(id,r.selectedDrawingIds[0]??r.inlineImageId(),r.drawing.tools.region))}>重新定位到所选内容</button>}
         <textarea aria-label={editing?"编辑批注内容":"回复批注"} value={body} onChange={event=>setBody(event.currentTarget.value)}/>
         <button type="button" disabled={!body.trim()} onClick={()=>run(editing?threads.editBody(editing,body):threads.reply(id,body))}>{editing?"保存批注":"发送回复"}</button>
         {editing&&<button type="button" onClick={()=>{setEditing(undefined);setBody("");}}>取消编辑</button>}
        </>}
        </>}
      </section>;
    })}
  </aside>;
}
