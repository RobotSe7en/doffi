import type { ActorPresence, SuggestionHunk, WordKernelSession } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { wordV3DomBoundary } from "./selection.js";
import type { WordV3Point, WordV3Selection } from "./selection.js";
export class WordV3Collaboration {
  private readonly layer: HTMLElement;
  /** A host that supplies its own review permissions owns the controls. */
  canReview = () => true;
  private presenceTimer: number | undefined;
  private disposed = false;
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, readonly selection: WordV3Selection, readonly run: <T>(work: () => Promise<T>) => Promise<T>, readonly error: (error: unknown) => void) {
    this.layer = canvas.stage.ownerDocument.createElement("div"); this.layer.dataset.wordV3Collaboration = "";
    this.layer.contentEditable = "false"; this.layer.style.cssText = "position:absolute;inset:0;pointer-events:none;z-index:5"; canvas.stage.append(this.layer);
  }
  acceptHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.run(() => this.session.acceptHunk(branchId, hunkId)); }
  rejectHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.run(() => this.session.rejectHunk(branchId, hunkId)); }
  acceptBranch(branchId: `sug:${string}`): Promise<void> { return this.run(() => this.session.acceptBranch(branchId)); }
  rejectBranch(branchId: `sug:${string}`): Promise<void> { return this.run(() => this.session.rejectBranch(branchId)); }
  revertAgentRun(agentRunId: string): Promise<void> { return this.run(() => this.session.revertAgentRun(agentRunId)); }
  sendPresence(status: "idle" | "typing" = "idle"): void {
    if (this.presenceTimer !== undefined || this.disposed) return;
    this.presenceTimer = this.canvas.element.ownerDocument.defaultView!.setTimeout(() => {
      this.presenceTimer = undefined; const point = this.selection.range?.focus;
      if (point) this.session.sendPresence({ chunkId: point.chunkId, anchor: point.item ? { kind: "item-range", chunkId: point.chunkId, start: point.item, end: point.item, bias: point.side ?? "after", quoteFallback: "" } : { kind: "node-item", nodeId: point.nodeId }, status });
    }, 40);
  }
  private point(hunk: SuggestionHunk): WordV3Point | undefined {
    const loaded = this.session.loadedChunk(hunk.chunkId), payload = hunk.operation.payload;
    let offset: number | undefined;
    if (payload.kind === "text-insert") {
      // Repeated suggestions at the same gap may name another pending
      // insertion on the right. Its left neighbor still belongs to main.
      const right = payload.right && loaded.index.locate(payload.right);
      const left = !right && payload.left && loaded.index.locate(payload.left);
      offset = right ? right.offset : left ? left.offset + (left.deleted ? 0 : 1) : 0;
    }
    else if (payload.kind === "text-delete") { const first = payload.spans[0]; offset = first ? loaded.index.locate(first.start)?.offset : undefined; }
    else if ("nodeId" in payload) { const node = loaded.view.nodes.get(payload.nodeId); if (node) return { chunkId: hunk.chunkId, nodeId: node.nodeId, offset: 0 }; }
    if (offset === undefined) return undefined;
    const node = [...loaded.view.nodes.values()].find(n => n.from !== undefined && n.to !== undefined && n.from <= offset! && n.to >= offset!);
    return node ? { chunkId: hunk.chunkId, nodeId: node.nodeId, offset: Math.max(0, offset - node.from!) } : undefined;
  }
  private rect(point: WordV3Point): DOMRect | undefined {
    const boundary = wordV3DomBoundary(this.canvas.stage, point); if (!boundary) return undefined;
    const range = this.canvas.stage.ownerDocument.createRange(); range.setStart(boundary.node, boundary.offset); range.collapse(true);
    return range.getClientRects()[0] ?? boundary.node.parentElement?.getBoundingClientRect();
  }
  render(): void {
    if (this.disposed) return; this.layer.replaceChildren(); const bounds = this.canvas.stage.getBoundingClientRect(), mounted = new Set([...this.canvas.stage.querySelectorAll<HTMLElement>("[data-word-chunk-id]")].map(e => e.dataset.wordChunkId!));
    for (const id of mounted) for (const hunk of this.session.getChunk(id)?.suggestions ?? []) {
      if (hunk.status !== "pending") continue;
      const point = this.point(hunk), rect = point ? this.rect(point) : undefined; if (!rect) continue;
      const bar = this.canvas.stage.ownerDocument.createElement("span"); bar.dataset.wordV3Hunk = hunk.hunkId; bar.dataset.wordV3Branch = hunk.branchId;
      bar.style.cssText = `position:absolute;left:${rect.left - bounds.left}px;top:${rect.top - bounds.top}px;background:#fff2ad;white-space:pre-wrap;pointer-events:auto;font:12px sans-serif;max-width:320px`;
      const text = this.canvas.stage.ownerDocument.createElement("span"), payload = hunk.operation.payload;
      text.textContent = payload.kind === "text-insert" ? payload.text : payload.kind === "text-delete" ? payload.spans.map(span => this.session.loadedChunk(id).projection.text.slice(this.session.loadedChunk(id).index.locate(span.start)?.offset ?? 0, (this.session.loadedChunk(id).index.locate(span.start)?.offset ?? 0) + span.length)).join("") : "格式或结构建议";
      text.style.textDecoration = payload.kind === "text-delete" ? "line-through" : "underline"; bar.append(text);
      if (this.canReview()) for (const [label, action] of [["采纳", () => this.acceptHunk(hunk.branchId, hunk.hunkId)], ["拒绝", () => this.rejectHunk(hunk.branchId, hunk.hunkId)], ["整支采纳", () => this.acceptBranch(hunk.branchId)], ["整支拒绝", () => this.rejectBranch(hunk.branchId)]] as const) {
        const button = this.canvas.stage.ownerDocument.createElement("button"); button.type = "button"; button.textContent = label;
        button.addEventListener("pointerdown", event => event.preventDefault()); button.addEventListener("click", () => { if (this.canReview()) void action().catch(this.error); }); bar.append(button);
      }
      this.layer.append(bar);
    }
    for (const presence of this.session.getPresence()) this.presence(presence, bounds);
  }
  private presence(presence: ActorPresence, bounds: DOMRect): void {
    if (!presence.chunkId || !this.session.getChunk(presence.chunkId)) return;
    const anchor = presence.anchor; let point: WordV3Point | undefined;
    if (anchor?.kind === "node-item") point = { chunkId: presence.chunkId, nodeId: anchor.nodeId, offset: 0 };
    if (anchor?.kind === "item-range") {
      const loaded = this.session.loadedChunk(presence.chunkId), location = loaded.index.locate(anchor.start), node = location ? [...loaded.view.nodes.values()].find(n => n.from !== undefined && n.to !== undefined && n.from <= location.offset && n.to >= location.offset) : undefined;
      if (node && location) point = { chunkId: presence.chunkId, nodeId: node.nodeId, offset: location.offset - node.from! };
    }
    const rect = point ? this.rect(point) : undefined; if (!rect) return;
    const label = this.canvas.stage.ownerDocument.createElement("span"); label.dataset.wordV3Presence = presence.actorId;
    label.textContent = (presence.displayName ?? presence.actorId) + " · " + (presence.status ?? "idle");
    label.style.cssText = `position:absolute;left:${rect.left - bounds.left}px;top:${rect.top - bounds.top}px;border-left:2px solid #536acd;background:#e4e8ff;font:11px sans-serif;pointer-events:none`;
    if (presence.actorKind === "agent" && presence.agentRunId && this.session.options.allowDirectCommit && this.canReview()) {
      const revert = this.canvas.stage.ownerDocument.createElement("button"); revert.type = "button"; revert.textContent = "撤回本轮"; revert.style.pointerEvents = "auto";
      revert.addEventListener("pointerdown", event => event.preventDefault()); revert.addEventListener("click", () => { if (this.canReview()) void this.revertAgentRun(presence.agentRunId!).catch(this.error); }); label.append(revert);
    }
    this.layer.append(label);
  }
  dispose(): void { this.disposed = true; if (this.presenceTimer !== undefined) this.canvas.element.ownerDocument.defaultView!.clearTimeout(this.presenceTimer); this.presenceTimer = undefined; this.layer.replaceChildren(); this.layer.remove(); }
}
