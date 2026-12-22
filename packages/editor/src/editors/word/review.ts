import type { WordPoint } from "./selection.js";
import type { WordChunkView, WordKernelSession, WordRevision, WordNodeView } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
interface RevisionEntry {id:string;chunkId:string;revision?:WordRevision}
const pageSize=40;
function position(node:WordNodeView,id:string,inside=false): {nodeId:string;from:number;to:number}|undefined {
  const active=inside||node.nodeId===id;
  if(node.text!==undefined){
    if(active)return {nodeId:node.nodeId,from:0,to:node.text.length};
    const run=node.runs?.find(item=>item.path.some(element=>element.attributes["data-node-id"]===id)||item.embed?.source.attributes["data-node-id"]===id);
    if(run)return {nodeId:node.nodeId,from:run.from,to:run.to};
  }
  for(const child of node.children){const found=position(child,id,active);if(found)return found;}
  return;
}
/** Batch review remains one session command; opening the list loads only chunks
 * declared by the revision index, never a full-document DOM. */
export class WordReview {
  readonly element: HTMLElement;
  private readonly toggle: HTMLButtonElement;
  private readonly panel: HTMLElement;
  private readonly list: HTMLElement;
  private opened = false;
  private disposed = false;
  private active: string|undefined;
  private visible: RevisionEntry[]=[];
  private readonly sourceEntries=new WeakMap<WordChunkView,RevisionEntry[]>();
  private loadedEntries(view:WordChunkView):readonly RevisionEntry[]{
    const previous=this.sourceEntries.get(view);if(previous)return previous;
    const rows:RevisionEntry[]=[];
    for(const record of view.records)if(record.field==="revisions"){
      const revision=record.value as unknown as WordRevision;
      rows.push({id:revision.revisionId??revision.nodeId,chunkId:view.chunkId,revision});
    }
    // Map only pending identities. CRDT map ordering and author timestamps
    // need not be document order (notably after digit 9 and remote changes).
    if(rows.length>1){
      const wanted=new Set(rows.map(row=>row.revision!.nodeId));
      const indices=new Map<string,number>();
      const tag=(id?:string)=>{if(id&&wanted.delete(id))indices.set(id,indices.size);};
      const visit=(node:WordNodeView)=>{
        if(!wanted.size)return;
        tag(node.nodeId);
        for(const run of node.runs??[]){
          for(const item of run.path)tag(item.attributes["data-node-id"]);
          tag(run.embed?.source.attributes["data-node-id"]);
        }
        node.children.forEach(visit);
      };
      view.blocks.forEach(visit);
      rows.sort((a,b)=>(indices.get(a.revision!.nodeId)??Infinity)-(indices.get(b.revision!.nodeId)??Infinity));
    }
    this.sourceEntries.set(view,rows);return rows;
  }
  private paintedActive: string|undefined;
  private buttonsEnabled=false;
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, private readonly run: <T>(work: () => Promise<T>) => Promise<T>, private readonly editable: () => boolean, private readonly error: (error: unknown) => void,private readonly select?: (a:WordPoint,b:WordPoint)=>void) {
    const document = canvas.element.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.doffiWordReview = ""; this.element.contentEditable = "false";
    this.element.style.cssText = "position:absolute;left:12px;z-index:8;pointer-events:auto;font:13px sans-serif";
    this.toggle = document.createElement("button"); this.toggle.type = "button"; this.toggle.textContent = "审阅修订"; this.toggle.addEventListener("click", () => { if (this.opened) { this.opened = false; this.panel.hidden = true; } else void this.open().catch(this.error); });
    this.panel = document.createElement("aside"); this.panel.setAttribute("aria-label", "修订审阅"); this.panel.hidden = true; this.panel.style.cssText = "width:280px;max-height:360px;overflow:auto;background:white;border:1px solid #b6bac6;padding:8px";
    for (const [label, decision] of [["接受全部", "accept"], ["拒绝全部", "reject"]] as const) {
      const button = document.createElement("button"); button.type = "button"; button.textContent = label; button.dataset.doffiWordReviewAll = decision;
      button.addEventListener("click", () => { void this.review("all", decision).catch(this.error); }); this.panel.append(button);
    }
    for(const [label,step] of [["上一条修订",-1],["下一条修订",1]] as const){
      const button=document.createElement("button");button.type="button";button.textContent=label;
      button.addEventListener("click",()=>{void this.navigate(step).catch(this.error);});this.panel.append(button);
    }
    this.list = document.createElement("div"); this.panel.append(this.list); this.element.append(this.toggle, this.panel); canvas.element.shadowRoot!.append(this.element);
  }
  /** The sparse owner directory covers unopened chunks. A loaded projection
   * replaces its own entry so that an unflushed review is never resurrected. */
  private entries(): RevisionEntry[]{
    const directory=this.session.getStyles().word;
    const loaded=new Set(this.session.loadedChunkIds);
    const byChunk=new Map<string,RevisionEntry[]>();
    const add=(entry:RevisionEntry)=>{
      const rows=byChunk.get(entry.chunkId)??[];
      rows.push(entry);byChunk.set(entry.chunkId,rows);
    };
    for(const [id,owners] of Object.entries(directory.revisionChunks)){
      const chunkId=owners.find(owner=>!loaded.has(owner));
      if(chunkId)add({id,chunkId});
    }
    for(const chunkId of loaded){
      const view=this.session.getChunk(chunkId);
      if(view)for(const row of this.loadedEntries(view))add(row);
    }
    const unique=new Map<string,RevisionEntry>();
    for(const descriptor of directory.chunks)for(const row of byChunk.get(descriptor.chunkId)??[]){
      if(row.revision||!unique.has(row.id))unique.set(row.id,row);
    }
    return [...unique.values()];
  }
  get canReview():boolean{
    const p=this.session.getStyles().word.metadata.word?.protection;
    return this.editable()&&(!p?.enforcement||p.edit!=="trackedChanges");
  }
  async open(): Promise<void> {
    this.opened = true; this.panel.hidden = false; this.renderStructure();
  }
  navigate(step:1|-1):Promise<void>{
    const entries=this.entries();
    if(!entries.length)return Promise.resolve();
    const at=entries.findIndex(item=>item.id===this.active);
    return this.focus(entries[((at<0&&step===-1?0:at)+step+entries.length)%entries.length]!);
  }
  private focus(entry:RevisionEntry):Promise<void>{
    return this.run(async()=>{
      const {chunkId,id}=entry;
      const [view]=await this.session.ensureChunksLoaded([chunkId]);
      if(!view||this.disposed)return;
      const revision=view.records.find(record=>{
        if(record.field!=="revisions")return false;
        const revision=record.value as unknown as WordRevision;
        return (revision.revisionId??revision.nodeId)===id;
      })?.value as unknown as WordRevision|undefined;
      if(!revision)return;
      this.active=id;
      for(const block of view.blocks){
        const point=position(block,revision.nodeId);
        if(!point)continue;
        if(this.canvas.layout.chunkIds.includes(chunkId))await this.canvas.jumpToNode(block.nodeId,chunkId);
        this.select?.({chunkId,nodeId:point.nodeId,offset:point.from},{chunkId,nodeId:point.nodeId,offset:point.to});
        break;
      }
      this.renderStructure();
    });
  }
  current(decision:"accept"|"reject"):Promise<void>{
    const entries=this.entries(),entry=entries.find(item=>item.id===this.active)??entries[0];
    return entry?this.review([entry.id],decision):Promise.resolve();
  }
  review(ids:readonly string[]|"all",decision:"accept"|"reject"):Promise<void>{
    if(!this.canReview)return Promise.reject(new Error("当前保护或编辑模式禁止审批修订。"));
    const entries=ids==="all"?[]:this.entries();
    const at=ids==="all"?-1:entries.findIndex(item=>ids.includes(item.id));
    return this.run(async()=>{
      await this.session.reviewRevisions(ids,decision);
      const remaining=at===-1?[]:this.entries();
      this.active=(remaining[at]??remaining.at(-1))?.id;
    });
  }
  renderStructure():void{
    if(this.disposed)return;
    this.element.hidden=!this.editable();
    if(!this.opened){this.paint();return;}
    const entries=this.entries(),active=entries.findIndex(item=>item.id===this.active);
    const start=Math.max(0,Math.min(active-Math.floor(pageSize/2),entries.length-pageSize));
    const visible=entries.slice(start,start+pageSize),enabled=this.canReview;
    if(this.buttonsEnabled!==enabled||this.paintedActive!==this.active||visible.length!==this.visible.length||
      visible.some((entry,i)=>entry.id!==this.visible[i]?.id||entry.revision!==this.visible[i]?.revision)){
      this.visible=visible;
      this.paintedActive=this.active;
      this.buttonsEnabled=enabled;
      this.list.replaceChildren();
      const doc=this.element.ownerDocument;
      for(const button of this.panel.querySelectorAll<HTMLButtonElement>("[data-doffi-word-review-all]"))button.disabled=!enabled;
      for(const entry of visible){
        const {id,revision}=entry;
        const row=doc.createElement("div");row.dataset.doffiWordRevision=id;
        const label=doc.createElement("button");label.type="button";
        label.textContent=revision?(revision.author??"")+" · "+revision.kind:"定位修订";
        label.setAttribute("aria-current",String(id===this.active));
        label.addEventListener("click",()=>{void this.focus(entry).catch(this.error);});row.append(label);
        for(const [text,decision] of [["接受","accept"],["拒绝","reject"]] as const){
          const button=doc.createElement("button");button.type="button";button.textContent=text;button.disabled=!enabled;
          button.addEventListener("click",()=>{void this.review([id],decision).catch(this.error);});row.append(button);
        }
        this.list.append(row);
      }
    }
    this.paint();
  }
  paint(): void { if (!this.disposed) this.element.style.top = this.canvas.element.scrollTop + 12 + "px"; }
  dispose(): void { this.disposed = true; this.element.replaceChildren(); this.element.remove(); }
}
