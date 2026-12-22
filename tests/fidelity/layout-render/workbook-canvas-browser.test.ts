import { readFile } from "node:fs/promises";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { describe, expect, it } from "vitest";
declare global {
  interface Window { openWorkbook(): Promise<any>; __workbookUIEditor: any; workbookSession: any; doffiWorkbook: any; workbookDigest(reset: boolean): Promise<number>; __workbookErrors: string[] }
}
import { createWorkbookUIBrowser } from "../../performance/stress/workbook-ui-benchmark.mjs";

// Synthetic rule XML overlays the existing first-party native values fixture.
const nativeVisualWorksheet = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr><sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\" defaultColWidth=\"12\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>0</v></c><c r=\"B1\"><v>0</v></c><c r=\"C1\"><v>-10</v></c><c r=\"D1\"><v>0</v></c></row><row r=\"2\"><c r=\"A2\"><v>5</v></c><c r=\"B2\"><v>5</v></c><c r=\"C2\"><v>-5</v></c><c r=\"D2\"><v>5</v></c></row><row r=\"3\"><c r=\"A3\"><v>10</v></c><c r=\"B3\"><v>10</v></c><c r=\"C3\"><v>5</v></c><c r=\"D3\"><v>10</v></c></row><row r=\"4\"><c r=\"A4\"><v>20</v></c><c r=\"B4\"><v>20</v></c><c r=\"C4\"><v>20</v></c><c r=\"D4\"><v>20</v></c></row></sheetData><hyperlinks><hyperlink ref=\"A2\" r:id=\"link\" display=\"\u6587\u6863\u94fe\u63a5\" tooltip=\"\u5916\u90e8\u94fe\u63a5\uff0c\u4e0d\u81ea\u52a8\u8bbf\u95ee\"/></hyperlinks><pageMargins left=\"0.5\" right=\"0.5\" top=\"0.5\" bottom=\"0.5\" header=\"0.2\" footer=\"0.2\"/><pageSetup paperSize=\"9\" orientation=\"portrait\" fitToWidth=\"1\" fitToHeight=\"1\"/><conditionalFormatting sqref=\"A1:A4\"><cfRule type=\"dataBar\" priority=\"1\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"FF3366CC\"/></dataBar></cfRule></conditionalFormatting><conditionalFormatting sqref=\"B1:B4\"><cfRule type=\"iconSet\" priority=\"2\"><iconSet iconSet=\"3Arrows\" percent=\"1\"><cfvo type=\"num\" val=\"0\"/><cfvo type=\"num\" val=\"3\"/><cfvo type=\"num\" val=\"7\"/></iconSet></cfRule></conditionalFormatting><extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\"><x14:conditionalFormattings xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:conditionalFormatting><x14:cfRule type=\"dataBar\" priority=\"3\" id=\"{11223344-1122-3344-5566-778899AABBCC}\"><x14:dataBar minLength=\"0\" maxLength=\"100\" border=\"1\" gradient=\"0\" negativeBarBorderColorSameAsPositive=\"0\"><x14:cfvo type=\"autoMin\"/><x14:cfvo type=\"autoMax\"/><x14:fillColor rgb=\"FF00AA00\"/><x14:borderColor rgb=\"FF006600\"/><x14:negativeFillColor rgb=\"FFAA0000\"/><x14:negativeBorderColor rgb=\"FF660000\"/><x14:axisColor rgb=\"FF111111\"/></x14:dataBar></x14:cfRule><xm:sqref>C1:C4</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting><x14:cfRule type=\"iconSet\" priority=\"4\" id=\"{21223344-1122-3344-5566-778899AABBCC}\"><x14:iconSet iconSet=\"3Stars\" custom=\"1\"><x14:cfvo type=\"percent\"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>50</xm:f></x14:cfvo><x14:cfvo type=\"percent\"><xm:f>90</xm:f></x14:cfvo><x14:cfIcon iconSet=\"3Triangles\" iconId=\"0\"/><x14:cfIcon iconSet=\"3Stars\" iconId=\"1\"/><x14:cfIcon iconSet=\"NoIcons\" iconId=\"0\"/></x14:iconSet></x14:cfRule><xm:sqref>D1:D4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>";

// Every test launches actual Chromium; no jsdom canvas/IME substitutes.
describe("Workbook Canvas browser", () => {
  it("resolves new Canvas fonts without DOM probes and skips unchanged layout RPCs", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate(async () => {
        await window.openWorkbook();
        const s=window.workbookSession,surface=window.__workbookUIEditor.surface,v=window.doffiWorkbook;
        const painter=new v.WorkbookCanvasCellPainter(document,s.getStyles().workbook,s.getStyles().themeCss),canvas=document.createElement("canvas"),ctx=canvas.getContext("2d")!;
        const append=document.body.append,rect=Element.prototype.getBoundingClientRect;
        let inserts=0,layouts=0,minimum=0,face="";
        document.body.append=function(...nodes){inserts++;return append.apply(this,nodes);};
        Element.prototype.getBoundingClientRect=function(){layouts++;return rect.call(this);};
        try {
          minimum=painter.layoutMetrics("").minimumRowHeightPx;face=painter.textStyle(painter.style(0)).ascii;
          for(const size of [11,13,17])painter.text(ctx,{x:0,y:0,width:180,height:40},{type:1,flags:0,styleId:0,value:123},{...painter.style(0),"font-family":'"Uninstalled Probe Font"',"--office-font-ascii":'"Uninstalled Probe Font"',"font-size":size+"pt"});
        } finally {document.body.append=append;Element.prototype.getBoundingClientRect=rect;}
        const reference=document.createElement("span");reference.style.cssText="position:absolute;visibility:hidden;font:"+face;reference.textContent="M";document.body.append(reference);const referenceMinimum=Math.ceil(reference.getBoundingClientRect().height+2);reference.remove();painter.dispose();
        let metricsCalls=0,axisCalls=0;
        surface.session=new Proxy(s,{get(target,key){const value=target[key];if(typeof value!=="function")return value;return (...args: any[])=>{if(key==="setLayoutMetrics")metricsCalls++;if(key==="querySheetAxisMetrics")axisCalls++;return value.apply(target,args);};}});
        await s.formatRanges([{sheetId:"s1",from:{row:0,column:0},to:{row:0,column:0}}],{"background-color":"#ccddff"});await surface.settled();
        const afterFormat=axisCalls;document.fonts.dispatchEvent(new Event("loadingdone"));await surface.settled();
        const afterFonts=axisCalls;surface.session=s;await window.__workbookUIEditor.dispose();await s.dispose();
        return {inserts,layouts,metricsCalls,afterFormat,afterFonts,minimum,referenceMinimum};
      });
      expect(result).toMatchObject({inserts:0,layouts:0,metricsCalls:0,afterFormat:1,afterFonts:1});expect(result.minimum).toBe(result.referenceMinimum);expect(harness.errors).toEqual([]);
    } finally {await harness.close();}
  });
  it("shares family resolution across sizes and measures only the chosen column font", async () => {
    const harness=await createWorkbookUIBrowser({rows:100,columns:20,formulas:20});
    try {
      const result=await harness.page.evaluate(async()=>{
        await window.openWorkbook();const s=window.workbookSession,v=window.doffiWorkbook,shared=s.getStyles().workbook;
        const painter=new v.WorkbookCanvasCellPainter(document,shared,"");
        const watch=painter.fontProbes.watch.bind(painter.fontProbes);let resolutions=0;
        painter.fontProbes.watch=(fonts:any)=>{resolutions++;return watch(fonts);};
        const canvas=document.createElement("canvas"),ctx=canvas.getContext("2d")!,fonts:string[]=[],fill=ctx.fillText;
        ctx.fillText=function(...args:Parameters<typeof fill>){fonts.push(this.font);return fill.apply(this,args);};
        painter.resolveFont("Uninstalled Size Probe");
        for(const size of [11,13,17])painter.text(ctx,{x:0,y:0,width:180,height:40},{type:1,flags:0,styleId:0,value:123},{"font-family":'"Uninstalled Size Probe"',"--office-font-ascii":'"Uninstalled Size Probe"',"--office-font-east-asia":'"Uninstalled Size Probe"',"font-size":size+"px"});
        const acrossSizes=resolutions;painter.clearTextCache();painter.resolveFont("Uninstalled Size Probe");const afterClear=resolutions;painter.dispose();
        const measure=(native:boolean)=>{
          const data={...shared,nativeMetadata:native?{columnWidthFontCssClass:"width-font",themeCssClass:"xlsx-theme"}:{}};
          const p=new v.WorkbookCanvasCellPainter(document,data,'.sheet{font-family:serif;font-size:30px}.width-font{font-family:monospace;font-size:18px}');
          p.fontProbes.watch(document.fonts);
          const probe=p.fontProbes.canvas(()=>document.createElement("canvas").getContext("2d")),read=probe.measureText;let digits=0;
          probe.measureText=function(value:string){if(/^[0-9]$/.test(value))digits++;return read.call(this,value);};
          const metrics=p.layoutMetrics("sheet"),reference=document.createElement("canvas").getContext("2d")!;reference.font=native?"18px monospace":"30px serif";
          const expected=Math.max(...[..."0123456789"].map(value=>reference.measureText(value).width));p.dispose();return {digits,width:metrics.maximumDigitWidthPx,expected,height:metrics.minimumRowHeightPx};
        };
        const native=measure(true),fallback=measure(false);await window.__workbookUIEditor.dispose();await s.dispose();
        return {acrossSizes,afterClear,fontSizes:fonts.map(font=>parseFloat(font)),native,fallback};
      });
      expect(result.acrossSizes).toBe(1);expect(result.afterClear).toBe(2);expect(result.fontSizes).toEqual([11,13,17]);
      for(const metrics of [result.native,result.fallback]){expect(metrics.digits).toBe(10);expect(metrics.width).toBeCloseTo(metrics.expected,5);}
      expect(result.native.height).toBe(result.fallback.height);expect(harness.errors).toEqual([]);
    } finally {await harness.close();}
  });
  it("paints two canvases, frozen panes and merged geometry with constant DOM; reaches the final row", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate(async () => {
        await window.openWorkbook(); const editor = window.__workbookUIEditor, surface = editor.surface, before = editor.element.querySelectorAll("*").length, frozen = surface.cellRect(0, 0), merge = surface.cellRect(2, 1), mergeHit = surface.hitTest(merge.x + merge.width - 2, merge.y + merge.height - 2);
        const pixel = [...surface.gridCanvas.getContext("2d")!.getImageData(10, 10, 1, 1).data];
        surface.scroller.scrollBy(120, 400); await surface.settled(); const after = surface.cellRect(0, 0); await surface.scrollToCell(1048575, 16383, "start"); await surface.settled(); const last = surface.cellRect(1048575, 16383), hit = surface.hitTest(last.x + last.width / 2, last.y + last.height / 2); surface.scroller.scrollTo(0, 0); await surface.settled(); const returned = surface.cellRect(1, 1), nodes = editor.element.querySelectorAll("*").length, digest = await window.workbookDigest(false), canvases = [surface.gridCanvas, surface.interactionCanvas];
        await editor.dispose(); await window.workbookSession.dispose(); return { returned, before, nodes, frozen, after, mergeHit, hit, pixel, digest, cells: document.querySelectorAll("td,tr").length, empty: document.getElementById("host")!.childElementCount, zero: canvases.every(canvas => canvas.width === 0 && canvas.height === 0), errors: window.__workbookErrors };
      });
      expect(result.returned).toBeDefined(); expect(result.before).toBeLessThan(100); expect(result.nodes).toBeLessThan(100); expect(result.frozen).toEqual(result.after); expect(result.mergeHit).toMatchObject({ row: 2, column: 1 }); expect(result.hit).toMatchObject({ row: 1048575, column: 16383 }); expect(result.pixel[3]).toBe(255); expect(result.digest).toBe(0); expect(result.cells).toBe(0); expect(result.empty).toBe(0); expect(result.zero).toBe(true); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("paints gradient/pattern/diagonal/text and visual rules on a standard 2D fallback at high DPR", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, dpr: 2 });
    try {
      const result = await harness.page.evaluate(async () => {
        await window.openWorkbook(); const surface = window.__workbookUIEditor.surface, painter = new window.doffiWorkbook.WorkbookCanvasCellPainter(document, window.workbookSession.getStyles().workbook, window.workbookSession.getStyles().themeCss), canvas = document.createElement("canvas"); canvas.width = 240; canvas.height = 80; const ctx = canvas.getContext("2d")!;
        ctx.fillStyle = "white"; ctx.fillRect(0, 0, 240, 80); painter.visual(ctx, { x: 0, y: 0, width: 100, height: 20 }, 50, { kind: "dataBar", ruleId: "bar", sheetId: "s1", ranges: [], priority: 1, minimum: 0, maximum: 100, color: "#008800" });
        painter.visual(ctx, { x: 100, y: 0, width: 100, height: 20 }, 100, { kind: "iconSet", ruleId: "icons", sheetId: "s1", ranges: [], priority: 1, thresholds: [30, 60], icons: ["down", "right", "circle"], colors: ["#f00", "#ff0", "#00f"] });
        const samples = [ctx.getImageData(10, 10, 1, 1).data, ctx.getImageData(80, 10, 1, 1).data, ctx.getImageData(110, 10, 1, 1).data].map(x => [...x]), dpr = surface.gridCanvas.width / surface.element.clientWidth, pattern = painter.style(2)["--office-cell-fill-kind"], diagonal = painter.style(1)["--office-cell-border-diagonal-up"];
        painter.dispose(); await window.__workbookUIEditor.dispose(); await window.workbookSession.dispose(); return { samples, dpr, pattern, diagonal };
      });
      expect(result.samples[0]).toEqual([0, 136, 0, 255]); expect(result.samples[1]).toEqual([255, 255, 255, 255]); expect(result.samples[2]).toEqual([0, 0, 255, 255]); expect(result.dpr).toBe(2); expect(result.pattern).toBe("lightGrid"); expect(result.diagonal).toBe("true");
    } finally { await harness.close(); }
  });
  it("projects sparse native rich runs without cell DOM and drops stale rich styles after text changes", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,ctx=e.surface.gridCanvas.getContext('2d'),calls=[],fill=ctx.fillText;
        ctx.fillText=function(text,x,y){calls.push({text,font:this.font,color:this.fillStyle,alignment:this.textAlign});return fill.call(this,text,x,y)};
        e.surface.invalidate();await e.surface.settled();const rich=calls.filter(call=>call.text==='粗'||call.text==='普'),numeric=calls.find(call=>call.text==='20');calls.length=0;
        await s.setCell('s1',1,7,{value:'changed'});e.surface.invalidate();await e.surface.settled();const stale=calls.some(call=>call.text==='粗'),changed=calls.some(call=>call.text==='changed');ctx.fillText=fill;
        const cells=document.querySelectorAll('td,tr').length;await e.dispose();await s.dispose();return {rich,numeric,stale,changed,cells};
      })()`);
      expect(result.rich).toEqual(expect.arrayContaining([expect.objectContaining({ text: "粗", color: "#ff0000", font: expect.stringMatching(/(?:bold|700)/) }), expect.objectContaining({ text: "普", color: "#0000ff" })])); expect(result.numeric.alignment).toBe("right"); expect(result.stale).toBe(false); expect(result.changed).toBe(true); expect(result.cells).toBe(0);
    } finally { await harness.close(); }
  });

  it("reuses cached text without resetting its role font and recovers after external Canvas/font changes", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
        await window.openWorkbook();const v=window.doffiWorkbook,s=window.workbookSession,p=new v.WorkbookCanvasCellPainter(document,s.getStyles().workbook,s.getStyles().themeCss),canvas=document.createElement('canvas');canvas.width=200;canvas.height=40;
        const ctx=canvas.getContext('2d'),font=Object.getOwnPropertyDescriptor(CanvasRenderingContext2D.prototype,'font'),measure=ctx.measureText;let writes=0,measures=0,reads=0;
        Object.defineProperty(ctx,'font',{configurable:true,get(){reads++;return font.get.call(this)},set(value){writes++;font.set.call(this,value)}});ctx.measureText=function(text){measures++;return measure.call(this,text)};
        const box={x:0,y:0,width:100,height:30},cell={type:1,flags:0,styleId:0,value:123},style=p.style(0);p.text(ctx,box,cell,style);const face=ctx.font;writes=measures=0;
        for(let i=0;i<10;i++)p.text(ctx,box,cell,style);const cached={writes,measures,face:ctx.font};reads=0;p.paintTextBatch(ctx,()=>{for(let i=0;i<10;i++)p.text(ctx,box,cell,style)});const batchReads=reads;
        ctx.font='bold 18px serif';writes=0;p.text(ctx,box,cell,style);const recovered={writes,face:ctx.font};
        p.clearTextCache();measures=0;p.text(ctx,box,cell,style);const measuredAgain=measures>0;
        let lines=0;const draw=ctx.fillText;ctx.fillText=function(...args){lines++;return draw.apply(this,args)};const narrow={...box,width:40},text={...cell,value:'ABCD EFGH IJKL'};
        p.text(ctx,narrow,text,style);const singleLine=lines;lines=0;p.text(ctx,narrow,text,{...style,'white-space':'normal'});const cssWrap=lines;lines=0;p.text(ctx,narrow,text,{...style,'--office-cell-wrap-text':'true'});const nativeWrap=lines;
        delete ctx.font;ctx.measureText=measure;ctx.fillText=draw;const clip=ctx.clip,parity=[];let clips=0;ctx.clip=function(...args){clips++;return clip.apply(this,args)};
        for(const [width,height,patch,value]of [[100,30,{},123],[8,30,{},123],[100,8,{},123],[100,30,{'font-size':'40pt'},123],[100,30,{'font-style':'italic','--office-cell-horizontal':'left'},123],[100,30,{'--office-cell-text-rotation':'30'},123],[30,30,{'--office-cell-wrap-text':'true'},123456789],[100,30,{},' space '],[100,30,{},false]]){
          const target={x:8,y:2,width,height},scalar={...cell,value},css={...style,...patch};ctx.clearRect(0,0,canvas.width,canvas.height);p.text(ctx,target,scalar,css);const individual=ctx.getImageData(0,0,canvas.width,canvas.height).data;ctx.clearRect(0,0,canvas.width,canvas.height);clips=0;p.paintTextBatch(ctx,()=>p.text(ctx,target,scalar,css));const batched=ctx.getImageData(0,0,canvas.width,canvas.height).data;let mismatches=0;for(let i=0;i<individual.length;i++)if(individual[i]!==batched[i])mismatches++;parity.push({mismatches,clips});
        }ctx.clip=clip;p.dispose();await window.__workbookUIEditor.dispose();await s.dispose();return {face,cached,batchReads,recovered,measuredAgain,singleLine,cssWrap,nativeWrap,parity};
      })()`);
      expect(result.cached).toEqual({ writes: 0, measures: 0, face: result.face });
      expect(result.batchReads).toBe(1); expect(result.recovered).toEqual({ writes: 1, face: result.face }); expect(result.measuredAgain).toBe(true);
      expect(result.parity.every((value: any) => value.mismatches === 0)).toBe(true); expect(result.parity[0].clips).toBe(0); expect(result.parity.slice(1, 4).map((value: any) => value.clips)).toEqual([1, 1, 1]);
      expect(result.singleLine).toBe(1); expect(result.cssWrap).toBeGreaterThan(1); expect(result.nativeWrap).toBeGreaterThan(1);
    } finally { await harness.close(); }
  });
  it.each([1, 2])("matches individual-cell painting pixels for batched scroll frames at DPR %s", async dpr => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, dpr });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
        await window.openWorkbook();const editor=window.__workbookUIEditor,s=window.workbookSession,surface=editor.surface,canvas=surface.gridCanvas,ctx=canvas.getContext('2d'),painter=surface.painter,batch=painter.paintTextBatch;
        await s.setCells([{sheetId:'s1',row:0,column:2,cell:{value:'Overflowing frozen header text across blank cells'}},...[3,4,5].map(column=>({sheetId:'s1',row:0,column,cell:{value:null}}))]);await surface.settled();const cases=[];
        for(const [dx,dy]of [[4,48],[-4,-48],[8,20],[-4,40],[0,-20],[160,0],[-160,0],[0,400],[160,0],[-160,0],[0,-400],[.25,0]]){
          surface.scroller.scrollBy(dx,dy);await surface.settled();const batched=ctx.getImageData(0,0,canvas.width,canvas.height).data;
          painter.paintTextBatch=(ctx,paint)=>paint();surface.invalidate();await surface.settled();const individual=ctx.getImageData(0,0,canvas.width,canvas.height).data;painter.paintTextBatch=batch;let mismatches=0,first;
          for(let i=0;i<individual.length;i++)if(individual[i]!==batched[i]){mismatches++;first??={i,a:batched[i],b:individual[i]}}cases.push({dx,dy,mismatches,first});
        }
        const digest=await window.workbookDigest(false);await editor.dispose();await s.dispose();return {cases,digest};
      })()`);
      expect(result.cases).toEqual(result.cases.map((value: any) => ({ dx: value.dx, dy: value.dy, mismatches: 0, first: undefined })));
      expect(result.digest).toBe(0);
    } finally { await harness.close(); }
  });
  it("draws every native icon family and source themed signed bars with standard Canvas primitives", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<{ icons: { set: string; index: number; painted: number }[]; positive: number[]; negative: number[]; axis: number[]; empty: number[]; rtl: number[]; digest: number }>(`(async()=>{
        await window.openWorkbook();const v=window.doffiWorkbook,canvas=document.createElement('canvas');canvas.width=120;canvas.height=30;const ctx=canvas.getContext('2d'),sets=['3Arrows','3ArrowsGray','3Flags','3TrafficLights1','3TrafficLights2','3Signs','3Symbols','3Symbols2','4Arrows','4ArrowsGray','4RedToBlack','4Rating','4TrafficLights','5Arrows','5ArrowsGray','5Rating','5Quarters','3Stars','3Triangles','5Boxes','NoIcons'],icons=[];
        for(const set of sets)for(let index=0;index<Math.max(1,v.workbookNativeIconCount(set));index++){ctx.clearRect(0,0,120,30);v.paintWorkbookNativeIcon(ctx,{set,index},1,1,20);const data=ctx.getImageData(0,0,24,24).data;let painted=0;for(let at=3;at<data.length;at+=4)if(data[at])painted++;icons.push({set,index,painted});}
        const painter=new v.WorkbookCanvasCellPainter(document,window.workbookSession.getStyles().workbook,'.xlsx-theme{--office-theme-accent1:#ff0000}.positive{--office-scale-color:var(--office-theme-accent1);--office-scale-tint:.5}.negative{--office-scale-color:#0000ff}.axis{--office-scale-color:#000000}'),color=cls=>painter.color(painter.classStyle(cls),'--office-scale','#000');
        const bar={kind:'dataBar',ruleId:'native',sheetId:'s1',ranges:[],origin:{row:0,column:0},priority:1,showValue:false,stopIfTrue:false,dialect:'x14',minimum:-100,maximum:100,minLength:0,maxLength:100,fillClass:'positive',gradient:false,border:false,direction:'context',axisPosition:'automatic',axisClass:'axis',negativeBarColorSameAsPositive:false,negativeFillClass:'negative',negativeBarBorderColorSameAsPositive:true};
        ctx.clearRect(0,0,120,30);v.paintWorkbookNativeVisual(ctx,{x:0,y:0,width:100,height:24},100,bar,color);const positive=[...ctx.getImageData(70,10,1,1).data],empty=[...ctx.getImageData(10,10,1,1).data];ctx.clearRect(0,0,120,30);v.paintWorkbookNativeVisual(ctx,{x:0,y:0,width:100,height:24},-100,bar,color);const negative=[...ctx.getImageData(10,10,1,1).data],axis=[...ctx.getImageData(50,10,1,1).data];
        ctx.clearRect(0,0,120,30);v.paintWorkbookNativeVisual(ctx,{x:0,y:0,width:100,height:24},-100,{...bar,direction:'rightToLeft'},color);const rtl=[...ctx.getImageData(70,10,1,1).data],digest=await window.workbookDigest(false);painter.dispose();await window.__workbookUIEditor.dispose();await window.workbookSession.dispose();return {icons,positive,negative,axis,empty,rtl,digest};
      })()`);
      expect(result.icons).toHaveLength(76); expect(result.icons.find(icon => icon.set === "NoIcons")!.painted).toBe(0);
      expect(result.icons.filter(icon => icon.set !== "NoIcons").every(icon => icon.painted > 15)).toBe(true);
      expect(result.positive).toEqual([255, 128, 128, 255]); expect(result.negative).toEqual([0, 0, 255, 255]); expect(result.rtl).toEqual(result.negative); expect(result.axis).toEqual([0, 0, 0, 255]); expect(result.empty[3]).toBe(0); expect(result.digest).toBe(0);
    } finally { await harness.close(); }
  });
  it("consumes revision-current native thresholds from the real Worker and recomputes their pixels after atomic edit and Undo", async () => {
    const base = { sheetId: "s1", origin: { row: 1, column: 3 }, dialect: "legacy", showValue: false, stopIfTrue: false };
    const nativeVisualRules = [
      { ...base, kind: "dataBar", ruleId: "native-bar", priority: 1, ranges: [{ from: { row: 1, column: 3 }, to: { row: 9, column: 3 } }], thresholds: [{ type: "min", gte: true }, { type: "max", gte: true }], minLength: 10, maxLength: 90, fillClass: "native-green", gradient: false, border: false, direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true },
      { ...base, origin: { row: 1, column: 4 }, kind: "iconSet", ruleId: "native-icons", priority: 2, ranges: [{ from: { row: 1, column: 4 }, to: { row: 9, column: 4 } }], thresholds: [{ type: "percent", value: 0, gte: true }, { type: "percent", value: 33, gte: true }, { type: "percent", value: 67, gte: true }], iconSet: "3Arrows", percent: true, reverse: false },
      { ...base, origin: { row: 1, column: 5 }, kind: "iconSet", ruleId: "ambiguous-icons", priority: 3, ranges: [{ from: { row: 1, column: 5 }, to: { row: 9, column: 5 } }], thresholds: [{ type: "num", value: 0, gte: true }, { type: "num", value: 70, gte: true }, { type: "num", value: 140, gte: true }], iconSet: "3Arrows", percent: true, reverse: false },
    ];
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, nativeVisualRules, themeCss: ".xlsx-theme{--office-theme-accent1:#008800}.native-green{--office-scale-color:var(--office-theme-accent1)}" });
    try {
      const result = await harness.page.evaluate<{ before: number[][]; after: number[][]; undo: number[][]; ambiguous: number[]; diagnostics: { reason: string }[]; digest: number; errors: string[] }>(`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,surface=e.surface,ctx=surface.gridCanvas.getContext('2d');
        const pixels=()=>{const bar=surface.cellRect(4,3),icon=surface.cellRect(4,4);return [[...ctx.getImageData(Math.floor(bar.x+20),Math.floor(bar.y+10),1,1).data],[...ctx.getImageData(Math.floor(icon.x+9),Math.floor(icon.y+10),1,1).data]]};
        const source=surface.cellRect(4,5),ambiguous=[...ctx.getImageData(Math.floor(source.x+9),Math.floor(source.y+10),1,1).data],before=pixels();await s.setCells([{sheetId:'s1',row:9,column:3,cell:{value:2000}},{sheetId:'s1',row:9,column:4,cell:{value:2000}}]);await surface.settled();const after=pixels();await s.undo();await surface.settled();const undo=pixels(),digest=await window.workbookDigest(false),diagnostics=window.__workbookDiagnostics??[],errors=window.__workbookErrors;await e.dispose();await s.dispose();return {before,after,undo,ambiguous,digest,diagnostics,errors};
      })()`);
      expect(result.before[0]).toEqual([0, 136, 0, 255]); expect(result.after[0]).toEqual([255, 255, 255, 255]); expect(result.before[1]).toEqual([228, 183, 57, 255]); expect(result.after[1]).toEqual([212, 75, 75, 255]); expect(result.undo).toEqual(result.before); expect(result.ambiguous).toEqual([228, 183, 57, 255]); expect(result.digest).toBe(0); expect(result.diagnostics.length).toBeGreaterThan(0); expect(result.diagnostics.every(issue => issue.reason === "legacy-percent-type-ambiguity")).toBe(true); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("keeps hidden final frozen row and column out of four-pane hit geometry", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, freezeRows: 6, freezeColumns: 7 });
    try {
      const result = await harness.page.evaluate(`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=e.surface,rowHeight=(await window.workbookSession.queryAxisPosition("s1",0,0)).height,before=s.cellRect(4,5),hidden=[s.cellRect(5,0),s.cellRect(0,6)],edge=s.cellRect(6,7);s.scroller.scrollBy(72,rowHeight);await s.settled();const after=s.cellRect(4,5),hit=s.hitTest(edge.x+4,edge.y+4),frozen=s.hitTest(before.x+4,before.y+4);await e.dispose();await window.workbookSession.dispose();return {before,after,hidden,edge,hit,frozen,rowHeight};
      })()`) as { rowHeight: number; before: unknown; after: unknown; hidden: unknown[]; edge: { x: number; y: number }; hit: { row: number; column: number }; frozen: { row: number; column: number } };
      expect(result.hidden).toEqual([undefined, undefined]); expect(result.after).toEqual(result.before); expect(result.edge).toMatchObject({ x: 480, y: 24 + result.rowHeight * 5 }); expect(result.hit).toMatchObject({ row: 7, column: 8 }); expect(result.frozen).toMatchObject({ row: 4, column: 5 });
    } finally { await harness.close(); }
  });
  it("imports legacy and x14 native XML into the real Worker, paints signed/custom rules, edits and exports native rules losslessly", async () => {
    const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/01-values-text.xlsx", import.meta.url)))));
    files.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(nativeVisualWorksheet));
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: writeOpcZip(files) });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
        await window.openWorkbook();const v=window.doffiWorkbook,office=window.workbookOffice,e=window.__workbookUIEditor,s=window.workbookSession,surface=e.surface,ctx=surface.gridCanvas.getContext('2d'),sheet=s.getStyles().workbook.sheets[0].sheetId,defs=s.getStyles().workbook.visualRules;
        const sample=(row,col,ratio=.25)=>{const box=surface.cellRect(row,col);return [...ctx.getImageData(Math.floor(box.x+box.width*ratio),Math.floor(box.y+box.height/2),1,1).data]},bar=()=>sample(2,0),before=bar(),negative=sample(0,2,.1),positive=sample(3,2,.6),noIcon=sample(3,3,.1);
        const response=await s.readVisualRules(sheet,[{row:1,column:0},{row:1,column:1},{row:0,column:2},{row:2,column:3}]);
        await s.setCell(sheet,3,0,{value:200});await surface.settled();const after=bar(),changed=await s.readVisualRules(sheet,[{row:1,column:0}]);await s.undo();await surface.settled();const undo=bar(),digest=await window.workbookDigest(false)+(window.__workbookUIDigestCalls??0);
        await s.setCell(sheet,3,0,{value:200});await s.flush();const output=await office.exportChunkedPackageToXlsx(window.workbookStore),originalFiles=office.readDocumentZip(window.__workbookImportBytes),outputFiles=office.readDocumentZip(output.bytes),decode=bytes=>new TextDecoder().decode(bytes),original=decode(originalFiles.get('xl/worksheets/sheet1.xml')),current=decode(outputFiles.get('xl/worksheets/sheet1.xml')),nativePreserved=current.slice(current.indexOf('<conditionalFormatting'))===original.slice(original.indexOf('<conditionalFormatting'));
        const reopenedStore=window.createWorkbookMemoryStore();await office.importXlsxToChunkedPackage(output.bytes,reopenedStore,{documentId:'native-reopen'});const reopened=v.createWorkbookKernelSession({actorId:'reopen',store:reopenedStore,clientOptions:{createWorker:()=>new Worker('/worker.js')}});await reopened.open();const cell=await reopened.getCell(sheet,3,0),reopenedRules=await reopened.readVisualRules(sheet,[{row:1,column:0}]),count=reopened.getStyles().workbook.visualRules.length;await reopened.dispose();const errors=window.__workbookErrors;await e.dispose();await s.dispose();return {defs,before,after,undo,negative,positive,noIcon,response,changed,digest,nativePreserved,cell,reopenedRules,count,errors};
      })()`);
      expect(result.defs).toHaveLength(4); expect(result.response.rules).toEqual(expect.arrayContaining([expect.objectContaining({ kind: "dataBar", dialect: "legacy", minimum: 0, maximum: 20 }), expect.objectContaining({ kind: "iconSet", dialect: "legacy", cuts: [{ value: 3, gte: true }, { value: 7, gte: true }] }), expect.objectContaining({ kind: "dataBar", dialect: "x14", minimum: -10, maximum: 20, border: true, gradient: false }), expect.objectContaining({ kind: "iconSet", dialect: "x14", cuts: [{ value: 10, gte: true }, { value: 18, gte: true }], icons: [{ set: "3Triangles", index: 0 }, { set: "3Stars", index: 1 }, { set: "NoIcons", index: 0 }] })]));
      // Chromium may dither a repainted gradient by one 8-bit channel step; solid paints remain exact below.
      expect(result.before[2]).toBeGreaterThan(result.before[0] + 20); expect(result.after).toEqual([255, 255, 255, 255]); result.undo.forEach((channel: number, index: number) => expect(Math.abs(channel - result.before[index])).toBeLessThanOrEqual(1)); expect(result.negative).toEqual([170, 0, 0, 255]); expect(result.positive).toEqual([0, 170, 0, 255]); expect(result.noIcon).toEqual([255, 255, 255, 255]); expect(result.response.issues).toEqual([expect.objectContaining({ reason: "legacy-percent-type-ambiguity" })]); expect(result.changed.rules[0].maximum).toBe(200); expect(result.digest).toBe(0); expect(result.nativePreserved).toBe(true); expect(result.cell.value).toBe(200); expect(result.reopenedRules.rules[0].maximum).toBe(200); expect(result.count).toBe(4); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });
});

it("projects native RTL cells, frozen panes, merged hits, handles, keyboard and edit controls without mirroring glyphs",async()=>{
  const files=new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/01-values-text.xlsx",import.meta.url)))));
  const xml=new TextDecoder().decode(files.get("xl/worksheets/sheet1.xml"))
    .replace('<sheetView workbookViewId="0"/>','<sheetView workbookViewId="0" rightToLeft="1"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView>')
    .replace('<sheetData>','<cols><col min="4" max="4" width="13" hidden="1" customWidth="1"/></cols><sheetData>')
    .replace('</sheetData>','<row r="500"><c r="AZ500"><v>123</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="E4:G4"/></mergeCells>');
  files.set("xl/worksheets/sheet1.xml",new TextEncoder().encode(xml));
  const harness=await createWorkbookUIBrowser({rows:100,columns:20,formulas:20,importBytes:writeOpcZip(files)});
  try {
    const result=await harness.page.evaluate(async()=>{
      await window.openWorkbook();
      const e=window.__workbookUIEditor,s=window.workbookSession,v=e.surface;
      const canvas=v.gridCanvas;
      const a=v.cellRect(0,0),b=v.cellRect(1,1),m=v.cellRect(3,5);
      const hit=(box:any)=>v.hitTest(box.x+box.width/2,box.y+box.height/2);
      const corner=v.hitTest(a.x+a.width+20,10),header=v.hitTest(a.x+2,10);
      const row=v.hitTest(a.x+a.width+20,b.y+6), merged=hit(m),hidden=v.cellRect(1,3);
      const point={row:1,column:1};
      e.select({from:point,to:point});
      const handle=v.hitTest(b.x+2,b.y+b.height-2);
      v.element.focus();
      v.element.dispatchEvent(new KeyboardEvent("keydown",{key:"ArrowLeft",bubbles:true,cancelable:true}));
      await e.settled();
      const left=e.selection.to;
      v.element.dispatchEvent(new KeyboardEvent("keydown",{key:"ArrowRight",bubbles:true,cancelable:true}));
      await e.settled();
      const right=e.selection.to;
      e.setMode("readonly");
      const same=canvas===v.gridCanvas && v.cellRect(0,0).x===a.x;
      e.setMode("edit");
      v.setZoom(1.25);
      await v.settled();
      const frozen=v.cellRect(0,0);
      await v.scrollToCell(499,51,"start");
      await v.settled();
      const edge=v.cellRect(499,51),target=hit(edge),frozenAfter=v.cellRect(0,0);
      const clipped=v.editingRect(499,51);
      await e.beginEdit(499,51);
      const input=e.floatingEditor.element.getBoundingClientRect(),host=v.element.getBoundingClientRect();
      const aligned=Math.abs((input.left-host.left)/v.zoom-clipped.x)<3;
      e.cancelEdit();
      const track=v.element.querySelector('[data-workbook-scrollbar="horizontal"]');
      const thumb=parseFloat(track.firstElementChild.style.left);
      const visible=v.element.querySelectorAll("canvas").length;
      const digest=await window.workbookDigest(false);
      await e.dispose();await s.dispose();
      return {a,b,m,corner,header,row,merged,hidden,handle,left,right,same,frozen,frozenAfter,edge,target,aligned,thumb,visible,digest};
    });
    expect(result.a.x).toBeGreaterThan(result.b.x);
    expect(result.b.x+result.b.width).toBeCloseTo(result.a.x);
    expect(result.m.width).toBeGreaterThan(2*result.b.width);
    expect(result.hidden).toBeUndefined();
    expect(result).toMatchObject({corner:{region:"corner"},header:{region:"colHeader",column:0,resize:"column"},row:{region:"rowHeader",row:1},
      merged:{region:"cell",row:3,column:4},handle:{region:"fillHandle"},left:{row:1,column:2},right:{row:1,column:1},same:true,
      target:{row:499,column:51},aligned:true,visible:2,digest:0});
    expect(result.frozenAfter).toEqual(result.frozen);
    expect(result.edge.x+result.edge.width).toBeLessThanOrEqual(result.frozen.x+1);
    expect(result.thumb).toBeCloseTo(0);
    expect(harness.errors).toEqual([]);
  } finally {await harness.close();}
},30000);
