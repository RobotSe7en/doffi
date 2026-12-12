import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordDrawing, WordDrawingChanges, WordDrawingMeasurements } from "@doffi/core";
import type { WordV3Editor } from "./editor.js";
import { wordV3DomPoint } from "./selection.js";

/** Selection, gestures and text-story entry over the current Kernel drawings.
 * The overlay and in-progress transforms are disposable paint. Only pointer-up
 * commits geometry; Escape and pointercancel preserve both source and history. */
export class WordV3DrawingInteraction {
  readonly element: HTMLElement;
  private selected: readonly string[] = [];
  private textRoot: HTMLElement | undefined;
  private textObject: string | undefined;
  private cancelGesture: (() => void) | undefined;
  private scheduled: number | undefined;
  private disposed = false;
  private readonly observer: MutationObserver;
  private readonly offs: (() => void)[] = [];
  constructor(readonly editor: WordV3Editor, readonly changed: (ids: readonly string[]) => void) {
    const {canvas}=editor,document=canvas.stage.ownerDocument,view=document.defaultView!;
    this.element=document.createElement("div");this.element.dataset.wordV3DrawingSelection="";this.element.contentEditable="false";this.element.style.cssText="position:absolute;inset:0;pointer-events:none;z-index:8";canvas.element.shadowRoot!.append(this.element);
    canvas.stage.addEventListener("pointerdown",this.pointer,true);canvas.stage.addEventListener("dblclick",this.doubleClick,true);canvas.stage.addEventListener("keydown",this.key,true);
    canvas.element.addEventListener("scroll",this.schedule,{passive:true});
    this.offs.push(()=>{canvas.stage.removeEventListener("pointerdown",this.pointer,true);canvas.stage.removeEventListener("dblclick",this.doubleClick,true);canvas.stage.removeEventListener("keydown",this.key,true);canvas.element.removeEventListener("scroll",this.schedule);});
    this.offs.push(editor.session.subscribe(()=>this.schedule()));
    this.observer=new view.MutationObserver(()=>this.schedule());this.observer.observe(canvas.stage,{childList:true,subtree:true});
  }
  get selectedIds(): readonly string[] {return this.selected;}
  get editingText(): boolean {return !!this.textRoot;}
  select(ids: readonly string[]): void {
    const live=new Set(this.editor.session.getDrawings().map(drawing=>drawing.nodeId));
    this.selected=[...new Set(ids)].filter(id=>live.has(id));this.changed(this.selected);this.paint();
  }
  private visibleFrame(frame: HTMLElement): boolean {
    const rect = frame.getBoundingClientRect(), css = frame.ownerDocument.defaultView!.getComputedStyle(frame);
    return (rect.width > 0 || rect.height > 0) && css.visibility !== "hidden" && css.display !== "none";
  }
  private frame(id: string): HTMLElement | null {
    const candidates = this.editor.canvas.stage.querySelectorAll<HTMLElement>('[data-sdk-word-object="' + CSS.escape(id) + '"]');
    for (const frame of candidates) if (this.visibleFrame(frame)) return frame;
    return null;
  }
  private schedule=():void=>{if(this.disposed||this.scheduled!==undefined)return;this.scheduled=this.editor.canvas.element.ownerDocument.defaultView!.requestAnimationFrame(()=>{this.scheduled=undefined;this.paint();});};
  private pointer=(event:PointerEvent):void=>{
    const target=event.composedPath()[0] as Element,frame=target.closest?.<HTMLElement>("[data-sdk-word-object]");
    if(this.textRoot?.contains(target))return;
    this.endText();
    if(!frame){if(this.selected.length)this.select([]);return;}
    if(event.button!==0)return;
    const id=frame.dataset.sdkWordObject!;
    event.preventDefault();event.stopImmediatePropagation();
    const next=event.shiftKey||event.ctrlKey||event.metaKey?this.selected.includes(id)?this.selected.filter(value=>value!==id):[...this.selected,id]:this.selected.includes(id)?this.selected:[id];
    this.select(next);this.editor.canvas.stage.focus({preventScroll:true});
    if(this.editor.editable&&this.selected.includes(id))this.begin(event,"move");
  };
  private doubleClick=(event:MouseEvent):void=>{
    const target=event.composedPath()[0] as Element,frame=target.closest?.<HTMLElement>("[data-sdk-word-object]");
    if (frame) void this.editText(frame.dataset.sdkWordObject!, event).catch(error => this.editor.error(error));
  };
  async editText(nodeId: string, event?: MouseEvent): Promise<void> {
    let frame = this.frame(nodeId);
    if(!frame||!this.editor.editable)return;
    const drawing = this.editor.session.getDrawings().find(d => d.nodeId === nodeId);
    if (!drawing || (drawing.kind !== "shape" && drawing.kind !== "textBox")) return;
    event?.preventDefault();event?.stopImmediatePropagation();this.cancelGesture?.();this.endText();
    if (!drawing.textStoryId) {
      await this.editor.run(() => this.editor.session.ensureDrawingText(nodeId));
      if (this.disposed || !this.editor.editable || !this.selected.includes(nodeId)) return;
      frame = this.frame(nodeId);
      if (!frame) return;
    }
    const root=frame.querySelector<HTMLElement>(".sdk-word-drawing-text");if(!root)return;
    const span=root.querySelector<HTMLElement>("[data-word-source-node]");
    if(!span)return;
    const id=span.dataset.wordSourceNode!,session=this.editor.session,chunkId=session.loadedChunkIds.find(chunk=>session.getChunk(chunk)?.nodes.has(id));
    if(!chunkId)return;
    root.dataset.wordChunkId=chunkId;root.contentEditable="true";this.textRoot=root;this.textObject=frame.dataset.sdkWordObject;
    const document=root.ownerDocument as Document&{caretRangeFromPoint?(x:number,y:number):Range|null},hit=event && document.caretRangeFromPoint?.(event.clientX,event.clientY),point=hit&&root.contains(hit.startContainer)?wordV3DomPoint(this.editor.canvas.stage,hit.startContainer,hit.startOffset):undefined;
    this.editor.selection.set(point??{chunkId,nodeId:id,offset:Number(span.dataset.wordFrom??0)});this.editor.canvas.stage.focus({preventScroll:true});this.editor.input.restore();this.editor.changedSelection();this.paint();
  };
  private endText():void {if(this.textRoot)this.textRoot.contentEditable="false";this.textRoot=undefined;this.textObject=undefined;}
  private key=(event:KeyboardEvent):void=>{
    if(event.key==="Escape"){this.cancelGesture?.();this.endText();if(this.selected.length){event.preventDefault();event.stopPropagation();this.select([]);}return;}
    if(this.textRoot||!this.selected.length||!this.editor.editable)return;
    if(event.key==="Delete"||event.key==="Backspace"){event.preventDefault();event.stopImmediatePropagation();const ids=this.selected;void this.editor.run(()=>this.editor.session.removeDrawings(ids)).then(()=>this.select([])).catch(error=>this.editor.error(error));}
    else if(["ArrowLeft","ArrowRight","ArrowUp","ArrowDown"].includes(event.key)){
      event.preventDefault();event.stopImmediatePropagation();const step=event.shiftKey?10:1,dx=event.key==="ArrowLeft"?-step:event.key==="ArrowRight"?step:0,dy=event.key==="ArrowUp"?-step:event.key==="ArrowDown"?step:0;
      void this.editor.run(()=>this.editor.session.updateDrawings(this.topLevel().map(drawing=>({nodeId:drawing.nodeId,changes:this.moved(drawing,dx,dy)})))).catch(error=>this.editor.error(error));
    }
  };
  selectedRoots(): readonly string[] {
    return this.selected.length < 2 ? this.selected : this.topLevel().map(drawing => drawing.nodeId);
  }
  async changeGrouping(action: "group" | "ungroup"): Promise<void> {
    const selected = this.selected;
    await this.editor.idle();
    if (this.disposed || !this.editor.editable || selected !== this.selected)
      throw new DocumentError("InvalidOperation", "绘图选区已改变。");
    const drawings = this.topLevel(), ids = drawings.map(d => d.nodeId);
    const measurements = this.groupMeasurements(drawings);
    if (action === "group") this.select([await this.editor.session.groupDrawings(ids, measurements)]);
    else {
      if (ids.length !== 1) throw new DocumentError("InvalidOperation", "请选择一个组合。");
      this.select(await this.editor.session.ungroupDrawing(ids[0]!, measurements));
    }
  }
  /** Use native point measurements, never the rotated or zoomed screen rectangle. */
  private groupMeasurements(drawings: readonly DeepReadonly<WordDrawing>[]): WordDrawingMeasurements | undefined {
    if (!drawings.some(({ layout }) => layout.relativeWidth || layout.relativeHeight || layout.alignH || layout.alignV)) return;
    // A drawing can have both a hidden measurement copy and a visible frame.
    // Inspect mounted objects once for the selection, before any mutation.
    const selected = new Set(drawings.map(d => d.nodeId));
    const frames = new Map<string, HTMLElement>();
    for (const frame of this.editor.canvas.stage.querySelectorAll<HTMLElement>("[data-sdk-word-object]")) {
      const id = frame.dataset.sdkWordObject!;
      if (selected.has(id) && !frames.has(id) && this.visibleFrame(frame)) frames.set(id, frame);
    }
    const boxes = new Map(drawings.map(({ nodeId, geometry, layout }) => {
      const data = frames.get(nodeId)?.dataset;
      if ((layout.relativeWidth && data?.sdkWordWidth === undefined) ||
          (layout.relativeHeight && data?.sdkWordHeight === undefined) ||
          (layout.alignH && data?.sdkWordPositionX === undefined) ||
          (layout.alignV && data?.sdkWordPositionY === undefined))
        throw new DocumentError("InvalidOperation", "请先将相对尺寸或对齐的绘图对象显示在页面上。");
      return [nodeId, {
        x: Number(data?.sdkWordPositionX ?? geometry.x), y: Number(data?.sdkWordPositionY ?? geometry.y),
        width: Number(data?.sdkWordWidth ?? geometry.width), height: Number(data?.sdkWordHeight ?? geometry.height),
      }] as const;
    }));
    return { boxes, expectedVersionVector: this.editor.session.getVersionVector() };
  }
  private topLevel(): readonly DeepReadonly<WordDrawing>[] {
    const parents = this.editor.session.drawingParents(), selected = new Set(this.selected);
    return this.editor.session.getDrawings().filter(drawing => {
      if (!selected.has(drawing.nodeId)) return false;
      for (let parent = parents.get(drawing.nodeId); parent; parent = parents.get(parent))
        if (selected.has(parent)) return false;
      return true;
    });
  }
  private moved(drawing:DeepReadonly<WordDrawing>,dx:number,dy:number,clearH=dx!==0,clearV=dy!==0):WordDrawingChanges {
    const frame=this.frame(drawing.nodeId),resolvedX=Number(frame?.dataset.sdkWordPositionX),resolvedY=Number(frame?.dataset.sdkWordPositionY);
    // The renderer publishes the resolved offset in the native reference box.
    // Preserve it when a gesture turns alignment into an explicit position.
    const x=clearH&&drawing.layout.alignH&&Number.isFinite(resolvedX)?resolvedX:drawing.geometry.x,y=clearV&&drawing.layout.alignV&&Number.isFinite(resolvedY)?resolvedY:drawing.geometry.y;
    return {geometry:{...drawing.geometry,x:x+dx,y:y+dy},...clearH&&drawing.layout.alignH||clearV&&drawing.layout.alignV?{layout:{...clearH&&drawing.layout.alignH?{alignH:null}:{},...clearV&&drawing.layout.alignV?{alignV:null}:{}}}:{}};
  }
  private begin(event:PointerEvent,action:"move"|"resize",corner="se"):void {
    this.cancelGesture?.();const editor=this.editor,drawings=this.topLevel();if(!drawings.length)return;
    const document=this.element.ownerDocument,originals=drawings.map(drawing=>{const frame=this.frame(drawing.nodeId);return {drawing,frame,transform:frame?.style.transform??""};}),origin={x:event.clientX,y:event.clientY};let dx=0,dy=0,ended=false;
    const move=(next:PointerEvent):void=>{if(next.pointerId!==event.pointerId)return;dx=(next.clientX-origin.x)*.75/editor.canvas.zoom;dy=(next.clientY-origin.y)*.75/editor.canvas.zoom;if(action==="move")for(const value of originals)if(value.frame)value.frame.style.transform="translate("+(dx*4/3)+"px,"+(dy*4/3)+"px) "+value.transform;this.paint();};
    const cleanup=():void=>{if(ended)return;ended=true;document.removeEventListener("pointermove",move);document.removeEventListener("pointerup",up);document.removeEventListener("pointercancel",cancel);for(const value of originals)if(value.frame)value.frame.style.transform=value.transform;this.cancelGesture=undefined;this.paint();};
    const cancel=(next:PointerEvent):void=>{if(next.pointerId===event.pointerId)cleanup();};
    const up=(next:PointerEvent):void=>{if(next.pointerId!==event.pointerId)return;move(next);cleanup();if(Math.abs(dx)+Math.abs(dy)<.01)return;
      const edits=drawings.map(drawing=>{const g=drawing.geometry;if(action==="move")return{nodeId:drawing.nodeId,changes:this.moved(drawing,dx,dy)};const angle=g.rotation*Math.PI/180,x=dx*Math.cos(angle)+dy*Math.sin(angle),y=-dx*Math.sin(angle)+dy*Math.cos(angle),west=corner.includes("w"),north=corner.includes("n"),width=Math.max(1,g.width+(west?-x:x)),height=Math.max(1,g.height+(north?-y:y)),changes=this.moved(drawing,west?g.width-width:0,north?g.height-height:0,width!==g.width,height!==g.height);return{nodeId:drawing.nodeId,changes:{...changes,geometry:{...changes.geometry!,width,height}}};});
      void editor.run(()=>editor.session.updateDrawings(edits)).catch(error=>editor.error(error));
    };
    this.cancelGesture=cleanup;document.addEventListener("pointermove",move);document.addEventListener("pointerup",up);document.addEventListener("pointercancel",cancel);
  }
  paint():void {
    if(this.disposed)return;
    if(this.textObject){
      if(!this.editor.editable)this.endText();
      else{
        // Loading an imported story can replace its floating projection. Keep
        // the active editor attached to that current source projection.
        const root=this.frame(this.textObject)?.querySelector<HTMLElement>(".sdk-word-drawing-text");
        if (!root && !this.editor.session.getDrawings().some(d => d.nodeId === this.textObject && "textStoryId" in d && d.textStoryId))
          this.endText();
        if (root) {
          const nodeId=root.querySelector<HTMLElement>("[data-word-source-node]")?.dataset.wordSourceNode;
          const chunkId=nodeId&&this.editor.session.loadedChunkIds.find(id=>this.editor.session.getChunk(id)?.nodes.has(nodeId));
          if(chunkId&&(root!==this.textRoot||root.dataset.wordChunkId!==chunkId)){if(this.textRoot&&root!==this.textRoot)this.textRoot.contentEditable="false";root.dataset.wordChunkId=chunkId;root.contentEditable="true";this.textRoot=root;this.editor.input.restore();}
        }
      }
    }
    for (const frame of this.editor.canvas.stage.querySelectorAll<HTMLElement>("[data-sdk-word-selected]")) frame.removeAttribute("data-sdk-word-selected");
    this.element.replaceChildren();const canvas=this.editor.canvas,bounds=canvas.element.getBoundingClientRect();
    for(const id of this.selected){if(id===this.textObject)continue;const frame=this.frame(id);if(!frame)continue;frame.dataset.sdkWordSelected="";const rect=frame.getBoundingClientRect();if(!rect.width&&!rect.height)continue;const box=this.element.ownerDocument.createElement("div");box.dataset.wordDrawingSelection=id;box.style.cssText=`position:absolute;left:${rect.left-bounds.left+canvas.element.scrollLeft}px;top:${rect.top-bounds.top+canvas.element.scrollTop}px;width:${rect.width}px;height:${rect.height}px;border:1px solid #2f5496;box-sizing:border-box;pointer-events:none`;
      if(this.editor.editable)for(const corner of["nw","ne","sw","se"]){const handle=this.element.ownerDocument.createElement("button");handle.type="button";handle.setAttribute("aria-label","缩放对象 "+corner);handle.style.cssText=`position:absolute;width:9px;height:9px;min-width:0;padding:0;border:1px solid #2f5496;background:white;pointer-events:auto;${corner.includes("n")?"top":"bottom"}:-5px;${corner.includes("w")?"left":"right"}:-5px;cursor:${corner}-resize`;handle.addEventListener("pointerdown",event=>{event.preventDefault();event.stopPropagation();if(!this.selected.includes(id))this.select([id]);this.begin(event,"resize",corner);});box.append(handle);}this.element.append(box);
    }
  }
  dispose():void {if(this.disposed)return;this.disposed=true;this.cancelGesture?.();this.endText();this.observer.disconnect();this.offs.splice(0).forEach(off=>off());if(this.scheduled!==undefined)this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled);this.element.remove();}
}
