import type { WordKernelSession, WordRevision } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
/** Batch review remains one session command; opening the list loads only chunks
 * declared by the revision index, never a full-document DOM. */
export class WordV3Review {
  readonly element: HTMLElement;
  private readonly toggle: HTMLButtonElement;
  private readonly panel: HTMLElement;
  private readonly list: HTMLElement;
  private opened = false;
  private disposed = false;
  private signature = "";
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, private readonly run: <T>(work: () => Promise<T>) => Promise<T>, private readonly editable: () => boolean, private readonly error: (error: unknown) => void) {
    const document = canvas.element.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.wordV3Review = ""; this.element.contentEditable = "false";
    this.element.style.cssText = "position:absolute;left:12px;z-index:8;pointer-events:auto;font:13px sans-serif";
    this.toggle = document.createElement("button"); this.toggle.type = "button"; this.toggle.textContent = "审阅修订"; this.toggle.addEventListener("click", () => { if (this.opened) { this.opened = false; this.panel.hidden = true; } else void this.open().catch(this.error); });
    this.panel = document.createElement("aside"); this.panel.setAttribute("aria-label", "修订审阅"); this.panel.hidden = true; this.panel.style.cssText = "width:280px;max-height:360px;overflow:auto;background:white;border:1px solid #b6bac6;padding:8px";
    for (const [label, decision] of [["接受全部", "accept"], ["拒绝全部", "reject"]] as const) {
      const button = document.createElement("button"); button.type = "button"; button.textContent = label; button.dataset.wordV3ReviewAll = decision;
      button.addEventListener("click", () => { void this.review("all", decision).catch(this.error); }); this.panel.append(button);
    }
    this.list = document.createElement("div"); this.panel.append(this.list); this.element.append(this.toggle, this.panel); canvas.element.shadowRoot!.append(this.element);
  }
  async open(): Promise<void> {
    const ids = [...new Set(Object.values(this.session.getStyles().word.revisionChunks).flat())]; await this.session.ensureChunksLoaded(ids);
    this.opened = true; this.panel.hidden = false; this.renderStructure();
  }
  review(ids: readonly string[] | "all", decision: "accept" | "reject"): Promise<void> { if (!this.editable()) return Promise.reject(new Error("Revision review needs edit mode.")); return this.run(() => this.session.reviewRevisions(ids, decision)); }
  renderStructure(): void {
    if (this.disposed) return; this.element.hidden = !this.editable(); if (!this.opened) { this.paint(); return; }
    const revisions = new Map<string, WordRevision>();
    for (const id of this.session.loadedChunkIds) for (const record of this.session.getChunk(id)?.records ?? []) if (record.field === "revisions") { const revision = record.value as unknown as WordRevision; revisions.set(revision.revisionId ?? revision.nodeId, revision); }
    const signature = JSON.stringify([...revisions].map(([id, revision]) => [id, revision.kind, revision.author]));
    if (signature !== this.signature) {
      this.signature = signature; this.list.replaceChildren();
      for (const [id, revision] of revisions) {
        const row = this.element.ownerDocument.createElement("div"); row.dataset.wordV3Revision = id; const label = this.element.ownerDocument.createElement("span"); label.textContent = (revision.author ?? "") + " · " + revision.kind; row.append(label);
        for (const [text, decision] of [["接受", "accept"], ["拒绝", "reject"]] as const) { const button = this.element.ownerDocument.createElement("button"); button.type = "button"; button.textContent = text; button.addEventListener("click", () => { void this.review([id], decision).catch(this.error); }); row.append(button); }
        this.list.append(row);
      }
    }
    this.paint();
  }
  paint(): void { if (!this.disposed) this.element.style.top = this.canvas.element.scrollTop + 12 + "px"; }
  dispose(): void { this.disposed = true; this.element.replaceChildren(); this.element.remove(); }
}
