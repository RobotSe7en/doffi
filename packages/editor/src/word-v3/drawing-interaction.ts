import { WordDrawingCanvas } from "./drawing-canvas.js";
import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordDrawing, WordDrawingChanges, WordDrawingMeasurements } from "@doffi/core";
import type { WordEditorController } from "./editor.js";
import { wordV3DomPoint } from "./selection.js";

// The dragged corner moves in page coordinates. Keep its opposite corner
// fixed as the rectangle changes size around its rotated centre.
function wordResizeDelta(drawing: DeepReadonly<WordDrawing>, corner: string, dx: number, dy: number) {
  const g = drawing.geometry;
  const angle = g.rotation * Math.PI / 180, cos = Math.cos(angle), sin = Math.sin(angle);
  const sx = corner.includes("w") ? -1 : 1, sy = corner.includes("n") ? -1 : 1;
  const x = sx * (dx * cos + dy * sin), y = sy * (dy * cos - dx * sin);
  let width = Math.max(1, g.width + x), height = Math.max(1, g.height + y);
  if (drawing.layout.lockAspectRatio && g.width > 0 && g.height > 0) {
    // Project the drag onto the original diagonal in the unrotated frame.
    const scale = Math.max(1 / Math.min(g.width, g.height),
      1 + (x * g.width + y * g.height) / (g.width ** 2 + g.height ** 2));
    width = g.width * scale;
    height = g.height * scale;
  }
  const dw = width - g.width, dh = height - g.height;
  const cx = (sx * dw * cos - sy * dh * sin) / 2, cy = (sx * dw * sin + sy * dh * cos) / 2;
  return { width, height, cx, cy, x: cx - dw / 2, y: cy - dh / 2 };
}

/** Selection, gestures and text-story entry over the current Kernel drawings.
 * The overlay and in-progress transforms are disposable paint. Only pointer-up
 * commits geometry; Escape and pointercancel preserve both source and history. */
export class WordV3DrawingInteraction {
  readonly element: HTMLElement;
  readonly tools:WordDrawingCanvas;
  private selected: readonly string[] = [];
  private readonly painted = new Map<string, { frame: HTMLElement; box: HTMLElement }>();
  private readonly resizing = new Map<string, { width: number; height: number }>();
  private textRoot: HTMLElement | undefined;
  private textObject: string | undefined;
  private cancelGesture: (() => void) | undefined;
  private scheduled: number | undefined;
  private disposed = false;
  private readonly observer: MutationObserver;
  private readonly offs: (() => void)[] = [];
  constructor(readonly editor: WordEditorController, readonly changed: (ids: readonly string[]) => void) {
    const {canvas}=editor,document=canvas.stage.ownerDocument,view=document.defaultView!;
    this.tools=new WordDrawingCanvas(editor,()=>this.selected,id=>this.frame(id),ids=>this.select(ids));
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
  private schedule=():void=>{if(this.disposed||this.scheduled!==undefined||(!this.selected.length&&!this.textObject))return;this.scheduled=this.editor.canvas.element.ownerDocument.defaultView!.requestAnimationFrame(()=>{this.scheduled=undefined;this.paint();});};
  private pointer=(event:PointerEvent):void=>{
    const target=event.composedPath()[0] as Element,frame=target.closest?.<HTMLElement>("[data-sdk-word-object]");
    if(this.textRoot?.contains(target))return;
    this.endText();
    if(this.tools.pointer(event))return;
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
    if(event.key==="Escape"){this.tools.reset();this.cancelGesture?.();this.endText();if(this.selected.length){event.preventDefault();event.stopPropagation();this.select([]);}return;}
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
  async arrange(axis:"x"|"y",mode:"start"|"middle"|"end"|"distribute"):Promise<void> {
    const drawings=this.topLevel();
    if(!drawings.length)return;
    if(drawings.length===1&&mode!=="distribute"){
      const layout:WordDrawingChanges["layout"]=axis==="x"?{mode:"floating",horizontal:"margin",alignH:mode==="start"?"left":mode==="end"?"right":"center"}:{mode:"floating",vertical:"margin",alignV:mode==="start"?"top":mode==="end"?"bottom":"center"};
      return this.editor.session.updateDrawing(drawings[0]!.nodeId,{layout});
    }
    const ratio=.75/this.editor.canvas.displayScale;
    const boxes=drawings.map(drawing=>{
      const frame=this.frame(drawing.nodeId);
      if(!frame)throw new DocumentError("InvalidOperation","请先将所选对象滚动到可见区域。");
      const box=frame.getBoundingClientRect();
      return {drawing,start:axis==="x"?box.left:box.top,size:axis==="x"?box.width:box.height};
    }).sort((a,b)=>a.start-b.start);
    const left=boxes[0]!.start,right=Math.max(...boxes.map(b=>b.start+b.size));
    const gap=(right-left-boxes.reduce((total,b)=>total+b.size,0))/(boxes.length-1);
    let cursor=left;
    await this.editor.session.updateDrawings(boxes.map(({drawing,start,size})=>{
      const target=mode==="start"?left:mode==="middle"?(left+right-size)/2:mode==="end"?right-size:cursor;
      const delta=(target-start)*ratio;
      cursor+=size+gap;
      return {nodeId:drawing.nodeId,changes:this.moved(drawing,axis==="x"?delta:0,axis==="y"?delta:0)};
    }));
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
    const move = (next: PointerEvent): void => {
      if (next.pointerId !== event.pointerId) return;
      dx = (next.clientX - origin.x) * .75 / editor.canvas.displayScale;
      dy = (next.clientY - origin.y) * .75 / editor.canvas.displayScale;
      for (const { frame, drawing, transform } of originals) {
        if (!frame) continue;
        if (action === "move") frame.style.transform = `translate(${dx}pt,${dy}pt) ${transform}`;
        else {
          const g = drawing.geometry, delta = wordResizeDelta(drawing, corner, dx, dy);
          this.resizing.set(drawing.nodeId, delta);
          const x = g.width ? delta.width / g.width : 1, y = g.height ? delta.height / g.height : 1;
          frame.style.transform = `translate(${delta.cx}pt,${delta.cy}pt) ${transform} scale(${x},${y})`;
        }
      }
      this.schedule();
    };
    const cleanup=():void=>{if(ended)return;ended=true;document.removeEventListener("pointermove",move);document.removeEventListener("pointerup",up);document.removeEventListener("pointercancel",cancel);for(const value of originals)if(value.frame)value.frame.style.transform=value.transform;this.cancelGesture=undefined;this.resizing.clear();this.paint();};
    const cancel=(next:PointerEvent):void=>{if(next.pointerId===event.pointerId)cleanup();};
    const up=(next:PointerEvent):void=>{if(next.pointerId!==event.pointerId)return;move(next);cleanup();if(Math.abs(dx)+Math.abs(dy)<.01)return;
      const edits = drawings.map(drawing => {
        if (action === "move") return { nodeId: drawing.nodeId, changes: this.moved(drawing, dx, dy) };
        const g = drawing.geometry, { x, y, width, height } = wordResizeDelta(drawing, corner, dx, dy);
        const changes = this.moved(drawing, x, y, x !== 0 || width !== g.width, y !== 0 || height !== g.height);
        return { nodeId: drawing.nodeId, changes: { ...changes, geometry: { ...changes.geometry!, width, height } } };
      });
      void editor.run(()=>editor.session.updateDrawings(edits)).catch(error=>editor.error(error));
    };
    this.cancelGesture=cleanup;document.addEventListener("pointermove",move);document.addEventListener("pointerup",up);document.addEventListener("pointercancel",cancel);
  }
  paint():void {
    if(this.disposed)return;
    this.tools.redraw();
    if(!this.selected.length && !this.textObject && !this.painted.size)return;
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
    // Keep handles mounted across animation frames. Replacing the active
    // button between pointerdown and pointerup loses its identity and focus.
    for (const [id, { frame, box }] of this.painted) {
      if (this.selected.length===1 && id !== this.textObject && this.selected.includes(id) &&
          this.editor.editable === box.hasChildNodes() && frame.isConnected && this.visibleFrame(frame)) continue;
      frame.removeAttribute("data-sdk-word-selected");
      box.remove();
      this.painted.delete(id);
    }
    if (this.selected.length!==1) return;
    const canvas = this.editor.canvas, bounds = canvas.element.getBoundingClientRect();
    for (const id of this.selected) {
      if (id === this.textObject) continue;
      const previous = this.painted.get(id);
      const frame = previous?.frame ?? this.frame(id);
      if (!frame) continue;
      const rect = frame.getBoundingClientRect(), box = previous?.box ?? this.element.ownerDocument.createElement("div");
      const angle = Number(/rotate\(([-.\d]+)deg\)/.exec(frame.style.transform)?.[1] ?? 0);
      const size = this.resizing.get(id);
      const width = angle ? (size ? size.width / .75 : frame.offsetWidth) * canvas.displayScale : rect.width;
      const height = angle ? (size ? size.height / .75 : frame.offsetHeight) * canvas.displayScale : rect.height;
      const left = rect.left + (rect.width - width) / 2 - bounds.left + canvas.element.scrollLeft;
      const top = rect.top + (rect.height - height) / 2 - bounds.top + canvas.element.scrollTop;
      box.style.cssText = `position:absolute;left:${left}px;top:${top}px;width:${width}px;height:${height}px;transform:rotate(${angle}deg);border:1px solid #2f5496;box-sizing:border-box;pointer-events:none`;
      if (previous) continue;
      frame.dataset.sdkWordSelected = "";
      box.dataset.wordDrawingSelection = id;
      this.painted.set(id, { frame, box });
      if(this.editor.editable)for(const corner of["nw","ne","sw","se"]){const handle=this.element.ownerDocument.createElement("button");handle.type="button";handle.setAttribute("aria-label","缩放对象 "+corner);handle.style.cssText=`position:absolute;width:9px;height:9px;min-width:0;padding:0;border:1px solid #2f5496;background:white;pointer-events:auto;${corner.includes("n")?"top":"bottom"}:-5px;${corner.includes("w")?"left":"right"}:-5px;cursor:${corner}-resize`;handle.addEventListener("pointerdown",event=>{event.preventDefault();event.stopPropagation();if(!this.selected.includes(id))this.select([id]);this.begin(event,"resize",corner);});box.append(handle);}this.element.append(box);
    }
  }
  dispose():void {if(this.disposed)return;this.disposed=true;this.tools.dispose();this.cancelGesture?.();this.endText();this.observer.disconnect();this.offs.splice(0).forEach(off=>off());if(this.scheduled!==undefined)this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled);this.element.remove();}
}
