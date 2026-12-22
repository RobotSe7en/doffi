import { wordNodeChunk } from "@doffi/core";
import { DocumentError } from "@doffi/core";
import type { WordAnnotationView, WordKernelSession, WordNodeView, WordSourceNode } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { wordDomBoundary } from "./selection.js";
import type { WordSelection } from "./selection.js";

type Region=NonNullable<WordAnnotationView["region"]>;
type PageRegion={pageIndex:number;x:number;y:number;width:number;height:number};
type Message={id:string;body:string;reply:boolean;status:string;editable:boolean};
type ThreadAnnotation = WordAnnotationView & { readonly replyTo?: string };
interface Marker { readonly annotation: ThreadAnnotation; readonly button: HTMLButtonElement }
/** Viewport-only highlights and one reusable thread composer. Permanent ItemIds
 * stay in the session; scrolling never reconstructs the thread or its buffer. */
export class WordAnnotations {
  readonly element: HTMLElement;
  readonly highlights: HTMLCanvasElement;
  private readonly markers: HTMLElement;
  private readonly toolbar: HTMLButtonElement;
  private readonly thread: HTMLElement;
  private readonly messages: HTMLElement;
  private readonly composer: HTMLTextAreaElement;
  private readonly submit: HTMLButtonElement;
  private readonly resolve: HTMLButtonElement;
  private readonly markerEntries: Marker[] = [];
  private selected: string | undefined;
  private creating = false;
  private objectId: string | undefined;
  private displayed: readonly Message[]|undefined;
  private region:Region|undefined;
  private disposed = false;
  private generation = 0;
  private readonly bodyChunks = new Map<string, string>();
  private hadHighlights = false;
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, readonly selection: WordSelection,
    private readonly run: <T>(work: () => Promise<T>) => Promise<T>, private readonly editable: () => boolean, private readonly error: (error: unknown) => void, private readonly showNewAnnotationButton: boolean = true) {
    const document = canvas.element.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.doffiWordAnnotations = "";
    this.element.contentEditable = "false"; this.element.style.cssText = "position:absolute;inset:0;pointer-events:none;z-index:7";
    this.highlights = document.createElement("canvas"); this.highlights.dataset.doffiWordAnnotationHighlights = ""; this.highlights.setAttribute("aria-hidden", "true");
    this.highlights.style.cssText = "position:absolute;left:0;top:0;pointer-events:none";
    this.markers = document.createElement("div");
    this.toolbar = document.createElement("button"); this.toolbar.type = "button"; this.toolbar.textContent = "新建批注"; this.toolbar.dataset.doffiWordNewAnnotation = "";
    this.toolbar.hidden = !this.showNewAnnotationButton || !this.editable();
    this.toolbar.style.cssText = "position:absolute;right:16px;pointer-events:auto";
    this.toolbar.addEventListener("pointerdown", event => event.preventDefault()); this.toolbar.addEventListener("click", () => this.openComposer());
    this.thread = document.createElement("aside"); this.thread.dataset.doffiWordAnnotationThread = ""; this.thread.setAttribute("aria-label", "批注线程");
    this.thread.style.cssText = "position:absolute;right:calc(16px + var(--doffi-word-thread-offset,0px));width:260px;max-height:360px;overflow:auto;padding:10px;background:white;border:1px solid #b6bac6;box-shadow:0 3px 12px #0002;pointer-events:auto;font:13px sans-serif";
    this.messages = document.createElement("div"); this.messages.style.cssText = "white-space:pre-wrap;overflow-wrap:break-word";
    this.composer = document.createElement("textarea"); this.composer.dataset.doffiWordAnnotationReply = ""; this.composer.setAttribute("aria-label", "批注内容或回复"); this.composer.style.cssText = "box-sizing:border-box;width:100%;min-height:60px";
    this.submit = document.createElement("button"); this.submit.type = "button"; this.submit.textContent = "发送";
    this.submit.addEventListener("click", () => { void this.submitBody().catch(this.error); });
    this.resolve = document.createElement("button"); this.resolve.type = "button"; this.resolve.dataset.doffiWordResolveAnnotation = "";
    this.resolve.addEventListener("click", () => { const annotation = this.current(); if (annotation) void this.run(() => this.session.resolveAnnotation(annotation.annotationId, annotation.status !== "resolved")).catch(this.error); });
    const close = document.createElement("button"); close.type = "button"; close.textContent = "关闭"; close.addEventListener("click", () => this.close());
    this.thread.append(this.messages, this.composer, this.submit, this.resolve, close);
    this.thread.hidden = true; this.element.append(this.highlights, this.markers, this.toolbar, this.thread); canvas.element.shadowRoot!.append(this.element);
  }
  get selectedAnnotationId(): string | undefined { return this.selected; }
  async navigate(direction: -1 | 1): Promise<void> {
    const shared=this.session.getStyles().word;
    const owners=new Set(Object.values(shared.annotationChunks));
    for(const thread of this.annotations())owners.add(thread.chunkId);
    const chunks=shared.chunks.filter(c=>owners.has(c.chunkId)).map(c=>c.chunkId);
    if(!chunks.length)return;
    const index=chunks.indexOf(this.current()?.chunkId??"");
    const start=index===-1?(direction>0?0:chunks.length-1):index;
    for(let n=0;n<=chunks.length;n++){
      const id=chunks[(start+n*direction+chunks.length)%chunks.length]!;
      await this.session.ensureChunksLoaded([id]);
      const roots=this.session.getAnnotations(id).filter(a=>!a.replyTo&&a.status!=="closed")
        .sort((a,b)=>(a.range?.from??0)-(b.range?.from??0)||a.annotationId.localeCompare(b.annotationId));
      const at=n===0?roots.findIndex(a=>a.annotationId===this.selected):-1;
      const next=at===-1?(direction>0?0:roots.length-1):at+direction;
      if(roots[next]){await this.open(roots[next].annotationId);return;}
    }
  }
  private annotations(): readonly ThreadAnnotation[] { return this.session.getAnnotations() as readonly ThreadAnnotation[]; }
  private current(): ThreadAnnotation | undefined { return this.annotations().find(annotation => annotation.annotationId === this.selected); }
  private root(annotation: ThreadAnnotation, all: readonly ThreadAnnotation[]): string {
    const seen = new Set<string>(); let current = annotation;
    while (current.replyTo && !seen.has(current.annotationId)) { seen.add(current.annotationId); const parent = all.find(a => a.annotationId === current.replyTo); if (!parent) break; current = parent; }
    return current.annotationId;
  }
  private pageRegion(selection?:PageRegion):Region|undefined{
    if(!selection)return;
    const {pageIndex,...rect}=selection;
    const band=this.canvas.layout.page(pageIndex);
    const page=this.canvas.stage.querySelector<HTMLElement>('[data-word-page-index="'+pageIndex+'"]');
    const surfaceId=this.session.getStyles().word.metadata.sections[band.sectionIndex]?.rootNodeId;
    const source=page?.querySelector<HTMLElement>("[data-word-source-node]")?.dataset.wordSourceNode??
      page?.querySelector<HTMLElement>("table[data-node-id]")?.dataset.nodeId;
    if(!source||!surfaceId||!rect.width||!rect.height)throw new DocumentError("InvalidOperation","请在可见页面中重新选择区域。");
    return {kind:"region",surfaceId,rect,nodeIds:[source],layoutKey:"word-pages",pageId:String(pageIndex)};
  }
  async reanchor(annotationId:string,objectId?:string,selection?:PageRegion):Promise<void>{
    if(!this.editable())throw new DocumentError("InvalidOperation","当前模式不允许重定位批注。");
    const region=this.pageRegion(selection);
    const target=region?.nodeIds[0]??objectId;
    await this.run(async()=>{
      if(target)return this.session.reanchorAnnotation(annotationId,{kind:"node-item",nodeId:target},region);
      const parts=await this.selection.parts();
      if(parts.length!==1)throw new DocumentError("InvalidOperation","请在一个段落内选择文字。");
      const part=parts[0]!;
      const anchor=await this.session.createTextAnchor({chunkId:part.chunkId,nodeId:part.node.nodeId},part.from,part.to);
      return this.session.reanchorAnnotation(annotationId,anchor);
    });
    await this.open(annotationId);
  }
  async create(body: string, objectId?:string,region?:Region): Promise<string> {
    if (!this.editable()) throw new DocumentError("InvalidOperation", "Comments need edit mode.");
    return this.run(async () => {
      if(region)return this.session.addAnnotation({kind:"node-item",nodeId:region.nodeIds[0]!},body,{region});
      if (objectId) return this.session.addAnnotation({kind:"node-item",nodeId:objectId},body);
      const range = this.selection.ordered();
      if (!range || range[0].chunkId !== range[1].chunkId || range[0].nodeId !== range[1].nodeId) throw new DocumentError("InvalidOperation", "Select a caret or text in one paragraph to create a comment.");
      const parts = await this.selection.parts();
      if (parts.length !== 1) throw new DocumentError("InvalidOperation", "Select a caret or text in one paragraph to create a comment.");
      const part = parts[0]!, anchor = await this.session.createTextAnchor({ chunkId: part.chunkId, nodeId: part.node.nodeId }, part.from, part.to);
      return this.session.addAnnotation(anchor, body);
    });
  }
  async reply(annotationId: string, body: string): Promise<string> {
    if (!this.editable()) throw new DocumentError("InvalidOperation", "Replies need edit mode.");
    return this.run(async () => {
      const annotation = this.annotations().find(value => value.annotationId === annotationId);
      if (!annotation) throw new DocumentError("InvalidOperation", "The comment is unavailable.");
      return this.session.addAnnotation(annotation.anchor, body, { replyTo: annotationId,...(annotation.region?{region:annotation.region}:{}) });
    });
  }
  openComposer(objectId?:string,selection?:PageRegion): void { if (!this.editable() || this.disposed) return; this.region=this.pageRegion(selection);this.objectId=objectId; this.generation++; this.selected = undefined; this.creating = true; this.displayed=undefined; this.composer.value = ""; this.thread.hidden = false; this.renderThread(); this.paint(); this.composer.focus(); }
  async open(annotationId: string): Promise<void> {
    const all = this.annotations(), annotation = all.find(value => value.annotationId === annotationId);
    if (!annotation) throw new DocumentError("InvalidOperation", "The comment is unavailable.");
    const generation = ++this.generation;
    this.selected = this.root(annotation, all); this.creating = false; this.displayed=undefined; this.composer.value = ""; this.thread.hidden = false;
    const thread = all.filter(value => this.root(value, all) === this.selected), bodyIds = thread.flatMap(value => [value.original && "bodyNodeId" in value.original ? value.original.bodyNodeId : undefined, ...(value.original?.replies ?? []).map(reply => "bodyNodeId" in reply ? reply.bodyNodeId : undefined)]).filter((id): id is string => !!id);
    const shared = this.session.getStyles().word, chunks = new Set<string>();
    for (const id of bodyIds) {
      const story = shared.metadata.word?.stories.find(value => value.rootNodeId === id), chunkId = wordNodeChunk(shared, id) ?? (story ? shared.chunks.find(value => value.storyIds.includes(story.storyId))?.chunkId : undefined);
      if (!chunkId) throw new DocumentError("InvalidDocument", "The stored comment body is not indexed.");
      this.bodyChunks.set(id, chunkId); chunks.add(chunkId);
    }
    await this.session.ensureChunksLoaded([...chunks]);
    if (this.disposed || generation !== this.generation) return;
    const range = annotation.range ?? annotation.ranges?.[0], nodeId = range?.nodeId ?? (annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : undefined);
    if(annotation.status!=="needs_reanchor"){
      if(annotation.region?.layoutKey==="word-pages"&&Number(annotation.region.pageId)<this.canvas.layout.pageCount())await this.canvas.jumpToPage(Number(annotation.region.pageId));
      else if(nodeId)await this.canvas.jumpToNode(nodeId, annotation.chunkId);
    }
    this.renderThread(); this.paint();
  }
  close(): void { this.region=undefined;this.objectId=undefined; this.generation++; this.thread.hidden = true; this.selected = undefined; this.creating = false; this.composer.value = ""; }
  private async submitBody(): Promise<void> {
    if (!this.composer.value.trim()) return;
    const body = this.composer.value, id = this.creating ? await this.create(body,this.objectId,this.region) : this.selected ? await this.reply(this.selected, body) : undefined;
    if (id) { this.composer.value = ""; this.creating = false; this.selected ??= id; this.displayed=undefined; this.renderStructure(); }
  }
  private bodyText(bodyNodeId: string | undefined): string {
    if (!bodyNodeId) return "";
    const chunkId = this.bodyChunks.get(bodyNodeId), node = chunkId ? this.session.getChunk(chunkId)?.nodes.get(bodyNodeId) : undefined;
    const sourceText = (source: WordSourceNode): string => source.kind === "text" ? source.text : source.kind === "chunks" ? "" : source.tagName === "img" ? "[图片]" : source.tagName === "br" ? "\n" : source.children.map(sourceText).join("");
    const text = (value: WordNodeView): string => value.runs ? value.runs.map(run => run.embed ? sourceText(run.embed.source) : run.text).join("") : value.text ?? value.children.map(text).filter(Boolean).join("\n");
    return node ? text(node) : "";
  }
  threadMessages(id?:string):readonly Message[]{
    if(!id)return [];
    const all=this.annotations();
    const values=all.filter(annotation=>annotation.annotationId===id||annotation.replyTo===id);
    return values.flatMap(annotation=>[{id:annotation.annotationId,reply:!!annotation.replyTo,
      body:annotation.body||(annotation.original&&"instruction" in annotation.original?annotation.original.instruction:
        this.bodyText(annotation.original?.bodyNodeId))||"",status:annotation.status,editable:true},
      ...(annotation.original?.replies??[]).map(reply=>({id:reply.replyId,reply:true,body:reply.instruction??this.bodyText(reply.bodyNodeId),status:reply.status??"open",editable:false}))]);
  }
  editBody(id:string,body:string):Promise<void>{
    if(!this.editable())return Promise.reject(new DocumentError("InvalidOperation","当前模式不允许编辑批注。"));
    return this.run(()=>this.session.updateAnnotation(id,{body}));
  }
  private renderThread():void{
    const selected=this.current(),messages=this.threadMessages(this.selected);
    if(messages.length!==this.displayed?.length||messages.some((message,i)=>{
      const prior=this.displayed?.[i];return prior?.id!==message.id||prior.body!==message.body||prior.status!==message.status;
    })){
      this.displayed=messages;this.messages.replaceChildren();
      if(this.creating)this.messages.textContent=this.region?"在所选区域上新建批注":this.objectId?"在所选对象上新建批注":"在所选文字上新建批注";
      for(const value of messages){const message=this.element.ownerDocument.createElement("p");message.dataset.doffiWordAnnotationMessage=value.id;message.textContent=(value.reply?"回复：":"")+value.body;this.messages.append(message);}
    }
    this.composer.hidden = !this.editable(); this.submit.hidden = !this.editable(); this.resolve.hidden = !this.editable() || !selected;
    this.resolve.textContent = selected?.status === "resolved" ? "重新打开" : "解决";
  }
  renderStructure(): void {
    if (this.disposed) return;
    const buttons = new Map(this.markerEntries.map(({ annotation, button }) => [annotation.annotationId, button]));
    this.markerEntries.length = 0;
    this.toolbar.hidden = !this.showNewAnnotationButton || !this.editable();
    for (const annotation of this.annotations()) {
      if (annotation.replyTo || annotation.status === "closed") continue;
      const nodeId = annotation.range?.nodeId ?? annotation.ranges?.[0]?.nodeId ?? (annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : undefined);
      if (!nodeId || !this.canvas.stage.querySelector('[data-node-id="' + CSS.escape(nodeId) + '"]')) continue;
      const { annotationId } = annotation;
      let button = buttons.get(annotationId);
      if (!button) {
        button = this.element.ownerDocument.createElement("button"); button.type = "button"; button.dataset.doffiWordAnnotation = annotationId;
        button.style.cssText = "position:absolute;pointer-events:auto;background:#fff3b8;border:1px solid #b79e39;border-radius:3px;font:11px sans-serif";
        button.addEventListener("pointerdown", event => event.preventDefault());
        button.addEventListener("click", () => { void this.open(annotationId).catch(this.error); });
      }
      buttons.delete(annotationId);
      const label = annotation.status === "resolved" ? "✓" : "批注";
      if (button.textContent !== label) button.textContent = label;
      if (button.getAttribute("aria-label") !== annotation.body) button.setAttribute("aria-label", annotation.body);
      const at = this.markers.children[this.markerEntries.length] ?? null;
      if (at !== button) this.markers.insertBefore(button, at);
      this.markerEntries.push({ annotation, button });
    }
    for (const button of buttons.values()) button.remove();
    if (!this.thread.hidden) this.renderThread(); this.paint();
  }
  paint(): void {
    if (this.disposed) return;
    const element = this.canvas.element;
    this.toolbar.style.top = element.scrollTop + 12 + "px"; this.thread.style.top = element.scrollTop + 46 + "px";
    if (!this.markerEntries.length && !this.hadHighlights) return;
    const width = element.clientWidth, height = element.clientHeight, dpr = Math.min(2, element.ownerDocument.defaultView!.devicePixelRatio || 1);
    this.highlights.style.top = element.scrollTop + "px"; this.highlights.style.left = element.scrollLeft + "px";
    this.highlights.style.width = width + "px"; this.highlights.style.height = height + "px";
    const w = Math.min(4096, Math.ceil(width * dpr)), h = Math.min(4096, Math.ceil(height * dpr));
    if (this.highlights.width !== w) this.highlights.width = w; if (this.highlights.height !== h) this.highlights.height = h;
    const context = this.highlights.getContext("2d"); if (!context) return;
    context.setTransform(w / Math.max(1, width), 0, 0, h / Math.max(1, height), 0, 0); context.clearRect(0, 0, width, height);
    if (!this.markerEntries.length) { this.hadHighlights = false; return; }
    this.hadHighlights = true;
    const bounds = element.getBoundingClientRect();
    for (const { annotation, button } of this.markerEntries) {
      let first: DOMRect | undefined;
      for (const part of annotation.ranges ?? (annotation.range ? [annotation.range] : [])) {
        const start = wordDomBoundary(this.canvas.stage, { chunkId: annotation.chunkId, nodeId: part.nodeId, offset: part.from }), end = wordDomBoundary(this.canvas.stage, { chunkId: annotation.chunkId, nodeId: part.nodeId, offset: part.to });
        if (!start || !end) continue;
        const range = element.ownerDocument.createRange(); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset);
        context.fillStyle = annotation.status === "resolved" ? "rgba(170,180,190,.12)" : "rgba(255,205,30,.24)";
        for (const rect of range.getClientRects()) { if (!rect.height || rect.bottom <= bounds.top || rect.top >= bounds.bottom) continue; first ??= rect; context.fillRect(rect.left - bounds.left, rect.top - bounds.top, rect.width, rect.height); }
        if (!first && part.from === part.to) {
          const node = start.node.nodeType === 1 ? start.node as Element : start.node.parentElement;
          const paragraph = node?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li,blockquote"), rect = paragraph?.getBoundingClientRect();
          if (rect?.height) first = new (element.ownerDocument.defaultView!.DOMRect)(rect.left, rect.top, 0, rect.height);
        }
      }
      if(annotation.region?.layoutKey==="word-pages"&&annotation.status!=="needs_reanchor"){
        const page=this.canvas.stage.querySelector<HTMLElement>('[data-word-page-index="'+Number(annotation.region.pageId)+'"]')?.getBoundingClientRect();
        if(page){
          const rect=annotation.region.rect,ratio=this.canvas.displayScale/.75;
          first=new (element.ownerDocument.defaultView!.DOMRect)(page.left+rect.x*ratio,page.top+rect.y*ratio,rect.width*ratio,rect.height*ratio);
          context.fillStyle="rgba(255,205,30,.24)";
          context.fillRect(first.left-bounds.left,first.top-bounds.top,first.width,first.height);
        }
      }else if (!first && annotation.anchor.kind === "node-item") first = this.canvas.stage.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(annotation.anchor.nodeId) + '"]')?.getBoundingClientRect();
      button.hidden = !first || first.bottom <= bounds.top || first.top >= bounds.bottom;
      if (first) { button.style.left = Math.min(width - 42, Math.max(0, first.right - bounds.left + element.scrollLeft + 4)) + "px"; button.style.top = first.top - bounds.top + element.scrollTop + "px"; }
    }
  }
  dispose(): void { this.disposed = true; this.generation++; this.bodyChunks.clear(); this.markerEntries.splice(0); this.highlights.width = 0; this.highlights.height = 0; this.element.replaceChildren(); this.element.remove(); }
}
