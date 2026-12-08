import { compareOperations, itemKey } from "../kernel/fugue-text.js";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import { inverse, multiply, point, presentationTransforms } from "./geometry-transforms.js";
import type { PresentationGeometry } from "../contracts/presentation.js";
import type { DocumentNode } from "../runtime.js";
import { isValidCssPropertyValue, normalizeCss, removeInlineStyle, setInlineStyles } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { validateAssetFormat } from "../document/assets.js";
import { AssetCacheManager } from "../chunk-package/asset-cache.js";
import type { CachedAsset } from "../chunk-package/asset-cache.js";
import { BoundedSyncHistory, opEnd, vectorSeq } from "../chunk-package/sync-history.js";
import { decodeChunkManifest, decodeChunkSnapshot, decodeOpLogFrame, encodeChunkManifest, encodeChunkSnapshot, encodeOpLogFrame } from "../chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../chunk-package/sync-codec.js";
import type { ChunkManifest } from "../chunk-package/schema.js";
import { createKernelClient } from "../worker/kernel-worker-client.js";
import type { KernelClient, KernelClientOptions } from "../worker/kernel-worker-client.js";
import type { ActorPresence, BranchId, ChunkProjectionSnapshot, ItemRangeAnchor, ItemSpan, KernelActorOptions, KernelApplyResult, KernelMarkKey, KernelOpOptions, KernelOpPayload, KernelValue, OpEnvelope, SyncTransport } from "../kernel/types.js";
import type { PresentationMetadata, PresentationObject } from "../contracts/presentation.js";
import { presentationPositionBetween, presentationPositionValid, validatePresentationSharedData } from "./schema.js";
import { presentationStore, readPresentationStyles, setPresentationStyles } from "./storage.js";
import { projectSlideChunk, SlideTextIndex, slideMarkStyle } from "./slide-projection.js";
import { PRESENTATION_TEXT_START, PRESENTATION_TEXT_END, presentationItem, presentationValue } from "./types.js";
import type { PresentationCasReference, PresentationV3ObjectInput, PresentationPackageStore, PresentationStyles, SlideAnnotation, SlideChunkDescriptor, SlideChunkView, SlideNodeView } from "./types.js";
export interface PresentationKernelSessionOptions extends KernelActorOptions {
    readonly store: PresentationPackageStore;
    readonly client?: KernelClient;
    readonly clientOptions?: Omit<KernelClientOptions, "actorId" | "actorKind" | "allowDirectCommit" | "initialSequence" | "initialClock">;
    readonly assetCache?: AssetCacheManager;
    readonly transport?: SyncTransport;
    readonly collaborationMode?: "suggestion_overlay" | "direct_commit";
    readonly agentRunId?: string;
}
export type PresentationNodeTarget = {
    readonly chunkId: string;
    readonly nodeId: string;
};
/** All targets and UTF-16 ranges refer to the state before this atomic batch. */
export type PresentationAtomicEdit =
    | { readonly kind: "setObjectProperties"; readonly target: PresentationNodeTarget; readonly properties: Readonly<Record<string, KernelValue>> }
    | { readonly kind: "deleteObject"; readonly target: PresentationNodeTarget }
    | { readonly kind: "reorderObject"; readonly target: PresentationNodeTarget; readonly beforeNodeId?: string }
    | { readonly kind: "ungroupObject"; readonly target: PresentationNodeTarget }
    | { readonly kind: "replaceText"; readonly target: PresentationNodeTarget; readonly from: number; readonly to: number; readonly text: string }
    | { readonly kind: "formatText"; readonly target: PresentationNodeTarget; readonly from: number; readonly to: number; readonly format: PresentationTextFormat };
export interface PresentationAtomicEditOptions extends KernelOpOptions {
    /** Optional local identity guard for ItemId-to-offset projections. The
     * check runs inside the same session queue as the eventual commit. */
    readonly expectedProjections?: readonly ChunkProjectionSnapshot[];
}
export interface PresentationTextFormat {
    readonly bold?: boolean | null;
    readonly italic?: boolean | null;
    readonly underline?: boolean | null;
    readonly color?: string | null;
    readonly fontSize?: number | string | null;
    readonly ascii?: string | null;
    readonly hAnsi?: string | null;
    readonly eastAsia?: string | null;
    readonly cs?: string | null;
}
interface Loaded {
    readonly projection: ChunkProjectionSnapshot;
    readonly index: SlideTextIndex;
    readonly view: SlideChunkView;
}
interface Inverse {
    readonly chunkId: string;
    readonly payload: KernelOpPayload;
}
interface History {
    readonly chunks: readonly string[];
    readonly inverse: readonly Inverse[];
    readonly branch: BranchId;
}
const fail = (message: string): never => { throw new DocumentError("InvalidOperation", message); };
const validText = (text: string): void => { if (typeof text !== "string" || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(text))
    fail("Text contains invalid Unicode or source controls."); };
const imported = (op: OpEnvelope): boolean => op.actorKind === "system" && op.opId.actor.startsWith("presentation-import:");
const key = itemKey;
class SlideTransaction {
    readonly operations: OpEnvelope[] = [];
    readonly inverse: Inverse[] = [];
    private readonly registers = new Map<string, KernelValue | undefined>();
    constructor(readonly session: PresentationKernelSession, readonly options: KernelOpOptions = {}) { }
    op(chunkId: string, payload: KernelOpPayload, inverse?: KernelOpPayload): OpEnvelope { const op = this.session.allocate(chunkId, payload, this.options); this.operations.push(op); if (inverse)
        this.inverse.unshift({ chunkId, payload: inverse }); return op; }
    set(chunkId: string, nodeId: string, field: string, value: KernelValue): void { const id = JSON.stringify([chunkId, nodeId, field]), previous = this.registers.has(id) ? this.registers.get(id) : this.session.loadedChunk(chunkId).projection.properties[nodeId]?.[field]; this.registers.set(id, value); this.op(chunkId, { kind: "map-set", nodeId, key: field, value }, previous === undefined ? { kind: "map-delete", nodeId, key: field } : { kind: "map-set", nodeId, key: field, value: previous }); }
    remove(chunkId: string, nodeId: string, field: string): void {
        const id = JSON.stringify([chunkId, nodeId, field]), previous = this.registers.has(id) ? this.registers.get(id) : this.session.loadedChunk(chunkId).projection.properties[nodeId]?.[field];
        this.registers.set(id, undefined);
        if (previous !== undefined) this.op(chunkId, { kind: "map-delete", nodeId, key: field }, { kind: "map-set", nodeId, key: field, value: previous });
    }
    create(chunkId: string, nodeId: string, parentId: string | null, position: string, tagName: string): void { this.op(chunkId, { kind: "tree-create", nodeId, parentId, position, nodeKind: tagName === "#text" ? "text" : "element" }, { kind: "tree-delete", nodeId, deleted: true }); this.set(chunkId, nodeId, "tagName", tagName); this.set(chunkId, nodeId, "sourceIdentity", tagName !== "#text"); if (tagName !== "#text")
        this.set(chunkId, nodeId, "attr:data-node-id", nodeId); }
    deleted(chunkId: string, nodeId: string, deleted: boolean): void { const old = this.session.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === nodeId)?.deleted ?? false; this.op(chunkId, { kind: "tree-delete", nodeId, deleted }, { kind: "tree-delete", nodeId, deleted: old }); }
    move(chunkId: string, nodeId: string, parentId: string | null, position: string): void { const old = this.session.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === nodeId) ?? fail("Unknown object."); this.op(chunkId, { kind: "tree-move", nodeId, parentId, position }, { kind: "tree-move", nodeId, parentId: old.parentId, position: old.position }); }
    insert(chunkId: string, from: number, text: string): OpEnvelope { const index = this.session.loadedChunk(chunkId).index, op = this.op(chunkId, { kind: "text-insert", left: from > 0 ? index.itemAt(from - 1) : null, right: from < index.length ? index.itemAt(from) : null, text }); this.inverse.unshift({ chunkId, payload: { kind: "text-delete", spans: [{ start: op.opId, length: text.length }] } }); return op; }
    delete(chunkId: string, spans: readonly ItemSpan[]): void { if (!spans.length)
        return; const op = this.op(chunkId, { kind: "text-delete", spans }); this.inverse.unshift({ chunkId, payload: { kind: "text-restore", spans, deletion: op.opId } }); }
    mark(chunkId: string, from: number, to: number, field: KernelMarkKey, value: KernelValue): void { if (to <= from)
        return; const loaded = this.session.loadedChunk(chunkId), active = loaded.projection.marks.filter(m => m.key === field && m.from < to && m.to > from), points = [...new Set([from, to, ...active.flatMap(m => [Math.max(from, m.from), Math.min(to, m.to)])])].sort((a, b) => a - b); const payload = (a: number, b: number, v: KernelValue): KernelOpPayload => ({ kind: "mark", start: loaded.index.itemAt(a), end: loaded.index.itemAt(b - 1), key: field, value: v, expand: "after", context: loaded.index.spans(Math.max(0, a - 1), Math.min(loaded.index.length, b + 1)) }); this.op(chunkId, payload(from, to, value)); for (let i = 0; i < points.length - 1; i++) {
        const a = points[i]!, b = points[i + 1]!;
        this.inverse.unshift({ chunkId, payload: payload(a, b, active.find(m => m.from <= a && m.to >= b)?.value ?? null) });
    } }
}
/** Per-session isolated state over the shared Worker client; the host owns I/O. */
export class PresentationKernelSession {
    readonly client: KernelClient;
    readonly assetCache: AssetCacheManager;
    private readonly store: PresentationPackageStore;
    private manifest!: ChunkManifest;
    private styles!: PresentationStyles;
    private readonly loaded = new Map<string, Loaded>();
    private readonly pending = new Map<string, Promise<SlideChunkView>>();
    private readonly catalogClocks = new Map<string, OpEnvelope>();
    private readonly history = new BoundedSyncHistory(imported);
    get canUndo(): boolean { return this.undoStack.length > 0; }
    get canRedo(): boolean { return this.redoStack.length > 0; }
    private readonly undoStack: History[] = [];
    private readonly redoStack: History[] = [];
    private readonly branches = new Map<string, Set<string>>();
    private readonly runs = new Map<string, Set<string>>();
    private collaborationDirty = false;
    private readonly peers = new Map<string, ActorPresence>();
    private readonly unsubs: (() => void)[] = [];
    private readonly listeners = new Set<(chunkIds: readonly string[]) => void>();
    private queue: Promise<unknown> = Promise.resolve();
    private sequence = 0;
    private clock = 0;
    private serial = 0;
    private opened = false;
    private disposed = false;
    private connected = false;
    private syncError: unknown;
    constructor(readonly options: PresentationKernelSessionOptions) { if (!options.actorId)
        fail("An actor identity is required."); this.store = presentationStore(options.store); this.client = options.client ?? createKernelClient({ ...options.clientOptions, actorId: options.actorId, ...(options.actorKind ? { actorKind: options.actorKind } : {}), ...(options.allowDirectCommit !== undefined ? { allowDirectCommit: options.allowDirectCommit } : {}), ...(options.initialSequence !== undefined ? { initialSequence: options.initialSequence } : {}), ...(options.initialClock !== undefined ? { initialClock: options.initialClock } : {}) }); this.assetCache = options.assetCache ?? new AssetCacheManager({ maxBytes: 128 * 1024 * 1024 }); if (this.assetCache.maxBytes > 150 * 1024 * 1024)
        fail("Presentation media cache exceeds the 150 MiB budget."); }
    private ready(): void { if (!this.opened || this.disposed)
        fail("The presentation session is not open."); }
    private enqueue<T>(work: () => Promise<T>): Promise<T> { const result = this.queue.then(work); this.queue = result.catch(() => undefined); return result; }
    private branch(): BranchId { return this.options.actorKind === "agent" && this.options.collaborationMode !== "direct_commit" ? `sug:${this.options.agentRunId ?? this.options.actorId}` : "main"; }
    async open(options: {
        readonly initialChunkIds?: readonly string[];
    } = {}): Promise<readonly SlideChunkView[]> {
        if (this.opened || this.disposed)
            fail("A presentation session opens once.");
        const bytes = await this.store.readManifest();
        this.manifest = decodeChunkManifest(bytes);
        if (this.manifest.kind !== "presentation")
            fail("A presentation package is required.");
        const shared = await this.store.readStyles();
        this.styles = readPresentationStyles(shared.tokens, shared.themeCss);
        for (const descriptor of this.styles.presentation.slides)
            if (!this.manifest.chunkIndex[descriptor.chunkId])
                fail("The slide index references a missing chunk.");
        for (const [id, op] of Object.entries(this.styles.presentation.catalogOperations ?? {}))
            this.catalogClocks.set(id, op);
        this.history.seed(this.manifest.versionVector, this.styles.presentation.slides.map(s => `presentation-import:${s.chunkId}`));
        this.sequence = Math.max(this.options.initialSequence ?? 0, this.manifest.versionVector[this.options.actorId] ?? 0, this.manifest.allocationHighWater?.actors[this.options.actorId] ?? 0);
        this.clock = Math.max(this.options.initialClock ?? 0, this.manifest.allocationHighWater?.clock ?? 0, ...Object.values(this.manifest.chunkIndex).map(c => c.compactedClock ?? 0));
        for (const [id, chunks] of Object.entries(this.styles.presentation.collaboration?.branchChunks ?? {}))
            this.branches.set(id, new Set(chunks));
        for (const [id, chunks] of Object.entries(this.styles.presentation.collaboration?.agentRunChunks ?? {}))
            this.runs.set(id, new Set(chunks));
        await this.client.openPackage(bytes);
        this.opened = true;
        const first = this.getSlides()[0], views = await this.ensureChunksLoaded(options.initialChunkIds ?? (first ? [first.chunkId] : []));
        if (this.options.transport) {
            this.unsubs.push(this.options.transport.onSyncFrame(frame => { void this.enqueue(() => this.receive(frame)).catch(error => { this.syncError = error; }); }), this.options.transport.onPresence(p => this.peers.set(p.actorId, p)));
            await this.connect();
        }
        return views;
    }
    get loadedChunkIds(): readonly string[] { return [...this.loaded.keys()]; }
    getStyles(): PresentationStyles { this.ready(); return this.styles; }
    getSlides(): readonly SlideChunkDescriptor[] { return this.styles.presentation.slides.map(s => this.loaded.get(s.chunkId)?.view.descriptor ?? s).filter(s => !s.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.chunkId < b.chunkId ? -1 : 1); }
    getSlide(chunkId: string): SlideChunkView | undefined { return this.loaded.get(chunkId)?.view; }
    loadedChunk(chunkId: string): Loaded { return this.loaded.get(chunkId) ?? fail("The slide has not been loaded."); }
    onChange(listener: (chunkIds: readonly string[]) => void): () => void { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; }
    allocate(chunkId: string, payload: KernelOpPayload, options: KernelOpOptions = {}): OpEnvelope { const run = options.agentRunId ?? this.options.agentRunId ?? (this.options.actorKind === "agent" ? this.options.actorId : undefined); const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId: options.branchId ?? this.branch(), actorKind: this.options.actorKind ?? "human", ...(run ? { agentRunId: run } : {}), payload }; this.sequence += (payload.kind === "text-insert" ? payload.text.length : 1) - 1; return op; }
    private observe(operations: readonly OpEnvelope[]): void { for (const op of operations) {
        this.clock = Math.max(this.clock, op.clock);
        if (op.opId.actor === this.options.actorId)
            this.sequence = Math.max(this.sequence, opEnd(op));
        if (op.branchId !== "main") {
            const chunks = this.branches.get(op.branchId) ?? new Set<string>();
            if (!chunks.has(op.chunkId)) { chunks.add(op.chunkId); this.collaborationDirty = true; }
            this.branches.set(op.branchId, chunks);
        }
        if (op.agentRunId) {
            const chunks = this.runs.get(op.agentRunId) ?? new Set<string>();
            if (!chunks.has(op.chunkId)) { chunks.add(op.chunkId); this.collaborationDirty = true; }
            this.runs.set(op.agentRunId, chunks);
        }
    } }
    private cache(projection: ChunkProjectionSnapshot): Loaded { const index = new SlideTextIndex(projection), projected = projectSlideChunk(projection, this.styles, index), value = { projection, index, view: { ...projected, descriptor: { ...projected.descriptor, commentCount: projected.annotations.length } } }; this.loaded.set(projection.chunkId, value); return value; }
    private async ensure(chunkId: string): Promise<SlideChunkView> {
        this.ready();
        const loaded = this.loaded.get(chunkId);
        if (loaded)
            return loaded.view;
        const existing = this.pending.get(chunkId);
        if (existing)
            return existing;
        if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, chunkId))
            fail("The slide is not indexed.");
        const promise = (async () => {
            const stored = await this.store.readChunk(chunkId), tail = stored.opLog?.length ? decodeOpLogFrame(stored.opLog) : [];
            if (tail.some(op => op.chunkId !== chunkId)) fail("The slide delta has another chunk identity.");
            const projection = await this.client.loadChunk(chunkId, stored.snapshot ?? encodeChunkSnapshot({ formatVersion: 2, chunkId, operations: [], versionVector: {} }));
            this.observe(tail);
            for (const op of tail) this.history.observe(op);
            if (tail.length) await this.client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: tail }));
            const current = tail.length || this.branch() !== "main" ? (await this.client.querySemanticSlice({ chunkIds: [chunkId], branchId: this.branch() })).chunks[0]! : projection;
            return this.cache(current).view;
        })();
        this.pending.set(chunkId, promise);
        try {
            return await promise;
        }
        finally {
            this.pending.delete(chunkId);
        }
    }
    async ensureChunksLoaded(chunkIds: readonly string[]): Promise<readonly SlideChunkView[]> { const result: SlideChunkView[] = []; for (const id of chunkIds)
        result.push(await this.ensure(id)); return result; }
    async loadSlide(indexOrChunkId: number | string): Promise<SlideChunkView> { const id = typeof indexOrChunkId === "number" ? this.getSlides()[indexOrChunkId]?.chunkId : indexOrChunkId; return this.ensure(id ?? fail("Slide index is outside the presentation.")); }
    private async refresh(ids: readonly string[]): Promise<void> { const loaded = ids.filter(id => this.loaded.has(id)); if (loaded.length)
        for (const projection of (await this.client.querySemanticSlice({ chunkIds: loaded, branchId: this.branch() })).chunks)
            this.cache(projection); }
    private async persist(operations: readonly OpEnvelope[]): Promise<void> {
        const chunks = new Map<string, OpEnvelope[]>();
        for (const op of operations) {
            this.history.observe(op);
            const batch = chunks.get(op.chunkId) ?? [];
            batch.push(op);
            chunks.set(op.chunkId, batch);
        }
        for (const [id, batch] of chunks)
            await this.store.writeChunkDelta(id, encodeOpLogFrame(batch));
        let changed = false;
        const slides = this.styles.presentation.slides.map(slide => {
            let next = slide;
            for (const op of operations)
                if (op.chunkId === slide.chunkId && op.branchId === "main") {
                    const p = op.payload, field = p.kind === "map-set" && p.nodeId === slide.rootNodeId && p.key === "slidePosition" ? "position" : (p.kind === "tree-delete" || p.kind === "tree-create") && p.nodeId === slide.rootNodeId ? "deleted" : undefined;
                    if (!field)
                        continue;
                    const id = `${slide.chunkId}:${field}`, prior = this.catalogClocks.get(id);
                    if (prior && compareOperations(prior, op) >= 0)
                        continue;
                    this.catalogClocks.set(id, op);
                    next = field === "position" ? { ...next, position: String((p as {
                            value: KernelValue;
                        }).value) } : { ...next, deleted: p.kind === "tree-create" ? false : (p as {
                            deleted: boolean;
                        }).deleted };
                    changed = true;
                }
            return next;
        });
        if (changed || this.collaborationDirty) {
            const collaboration = { branchChunks: Object.fromEntries([...this.branches].map(([id, ids]) => [id, [...ids]])), agentRunChunks: Object.fromEntries([...this.runs].map(([id, ids]) => [id, [...ids]])) };
            this.styles = setPresentationStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.presentation, slides, collaboration, catalogOperations: Object.fromEntries(this.catalogClocks) });
            await this.store.writeStyles(this.styles.tokens, this.styles.themeCss);
            this.collaborationDirty = false;
        }
    }
    private async finish(result: KernelApplyResult, broadcast = true): Promise<void> { this.observe(result.operations); await this.persist(result.operations); await this.refresh(result.changedChunkIds); if (broadcast && this.connected)
        this.broadcast(result.operations); for (const listener of this.listeners)
        listener(result.changedChunkIds); }
    private broadcast(operations: readonly OpEnvelope[]): void {
        const chunks = new Map<string, OpEnvelope[]>();
        for (const op of operations) {
            const group = chunks.get(op.chunkId) ?? [];
            group.push(op);
            chunks.set(op.chunkId, group);
        }
        for (const ops of chunks.values()) {
            const descriptor = ops.find(op => op.payload.kind === "map-set" && op.payload.key === "slide"), rootId = descriptor?.payload.kind === "map-set" ? (descriptor.payload.value as unknown as SlideChunkDescriptor).rootNodeId : undefined;
            const header = rootId ? ops.filter(op => op.payload.kind === "tree-create" && op.payload.nodeId === rootId || op.payload.kind === "map-set" && op.payload.nodeId === rootId && ["slide", "attr:data-office-kind", "slidePosition"].includes(op.payload.key)) : [];
            const first = new Set(header), ordered = [...header, ...ops.filter(op => !first.has(op))];
            for (let i = 0; i < ordered.length; i += 256)
                this.options.transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: ordered.slice(i, i + 256) }));
        }
    }
    private edit<T>(work: (tx: SlideTransaction) => Promise<T>, options: KernelOpOptions = {}): Promise<T> { return this.enqueue(async () => { this.ready(); const tx = new SlideTransaction(this, options), value = await work(tx); if (tx.operations.length) {
        if (tx.operations[0]!.branchId !== "main" && tx.operations.length > 1) {
            const chunkId = tx.operations[0]!.chunkId, root = this.styles.presentation.slides.find(slide => slide.chunkId === chunkId)!.rootNodeId;
            tx.op(chunkId, { kind: "map-set", nodeId: root, key: `presentation-command:${key(tx.operations[0]!.opId)}`, value: tx.operations.map(op => key(op.opId)) });
        }
        await this.finish(await this.client.applyLocalOps(tx.operations));
        this.undoStack.push({ chunks: [...new Set(tx.operations.map(op => op.chunkId))], inverse: tx.inverse, branch: tx.operations[0]!.branchId });
        this.redoStack.length = 0;
    } return value; }); }
    private async target(target: PresentationNodeTarget): Promise<SlideNodeView> { await this.ensure(target.chunkId); return this.loadedChunk(target.chunkId).view.nodes.get(target.nodeId) ?? fail("The target object is absent or deleted."); }
    private id(prefix: string): string { return `${prefix}-${this.options.actorId.replace(/[^A-Za-z0-9_-]/g, "_").slice(0, 64)}-${this.sequence + 1}-${++this.serial}`; }
    /** Validate/build every command before the single Worker commit and undo
     * entry. No partially applied geometry, text or deletion is observable. */
    applyAtomicEdits(commands: readonly PresentationAtomicEdit[], options: PresentationAtomicEditOptions = {}): Promise<void> {
        return this.edit(async tx => {
            if (!Array.isArray(commands) || commands.length > 10000) fail("Presentation command budget exceeded.");
            if (options.expectedProjections) {
                if (!Array.isArray(options.expectedProjections) || options.expectedProjections.length > 10000) fail("Invalid presentation projection guards.");
                for (const projection of options.expectedProjections) {
                    if (!projection || typeof projection.chunkId !== "string") fail("Invalid presentation projection guard.");
                    if (this.loaded.get(projection.chunkId)?.projection !== projection) throw new DocumentError("RevisionConflict", "Presentation projection changed before atomic commit.");
                }
            }
            const ungrouped = new Map<string, Set<string>>();
            for (const command of commands) {
                if (!command || !command.target || typeof command.target.chunkId !== "string" || typeof command.target.nodeId !== "string") fail("Invalid presentation command target.");
                if (command.kind === "ungroupObject") { await this.target(command.target); const ids = ungrouped.get(command.target.chunkId) ?? new Set<string>(); ids.add(command.target.nodeId); ungrouped.set(command.target.chunkId, ids); }
            }
            for (const [chunkId, ids] of ungrouped) for (const id of ids) {
                let parent = this.loadedChunk(chunkId).view.nodes.get(id)?.parentId;
                while (parent) { if (ids.has(parent)) fail("Nested groups must be ungrouped in separate atomic commands."); parent = this.loadedChunk(chunkId).view.nodes.get(parent)?.parentId; }
            }
            const replaced = new Map<string, { from: number; to: number }[]>();
            for (const command of commands) {
                if (command.kind === "setObjectProperties") await this.writeObjectProperties(tx, command.target, command.properties);
                else if (command.kind === "deleteObject") { await this.target(command.target); tx.deleted(command.target.chunkId, command.target.nodeId, true); }
                else if (command.kind === "reorderObject") await this.writeObjectOrder(tx, command.target, command.beforeNodeId);
                else if (command.kind === "ungroupObject") await this.writeUngroup(tx, command.target);
                else if (command.kind === "replaceText") {
                    const id = JSON.stringify([command.target.chunkId, command.target.nodeId]), ranges = replaced.get(id) ?? [];
                    if (ranges.some(range => command.from < range.to && command.to > range.from)) fail("Atomic text replacements must not overlap.");
                    ranges.push({ from: command.from, to: command.to }); replaced.set(id, ranges);
                    await this.writeText(tx, command.target, command.from, command.to, command.text);
                } else if (command.kind === "formatText") await this.writeTextFormat(tx, command.target, command.from, command.to, command.format);
                else fail("Unknown presentation command.");
            }
        }, options);
    }
    setObjectProperties(target: PresentationNodeTarget, properties: Readonly<Record<string, KernelValue>>, options: KernelOpOptions = {}): Promise<void> { return this.applyAtomicEdits([{ kind: "setObjectProperties", target, properties }], options); }
    private async writeObjectProperties(tx: SlideTransaction, target: PresentationNodeTarget, properties: Readonly<Record<string, KernelValue>>): Promise<void> {
        if (!properties || typeof properties !== "object" || Array.isArray(properties)) fail("Invalid object properties.");
        const node = await this.target(target), transforms = ["x", "y", "width", "height", "rotation", "flipH", "flipV"];
        const entries: [string, string][] = [], clearPrefixes: string[] = [];
        for (const [field, value] of Object.entries(properties)) {
            if (transforms.includes(field)) {
                if (["flipH", "flipV"].includes(field) ? typeof value !== "boolean" : typeof value !== "number" || !Number.isFinite(value) || ["width", "height"].includes(field) && value <= 0)
                    fail("Invalid object geometry.");
                tx.set(target.chunkId, target.nodeId, field, value);
            } else if (field === "fillColor" || field === "strokeColor") {
                if (value !== null && (typeof value !== "string" || !isValidCssPropertyValue("color", value) || /[;{}!]|var\(/i.test(value))) fail("Invalid object color.");
                const prefix = field === "fillColor" ? "--office-fill" : "--office-line";
                clearPrefixes.push(prefix);
                entries.push([prefix + "-kind", value === null ? "none" : "solid"], [prefix + "-color", value === null ? "transparent" : value as string]);
                // An explicit paint replaces imported transforms/references, not just its base color.
            } else if (field === "fillOpacity" || field === "strokeWidth") {
                if (typeof value !== "number" || !Number.isFinite(value) || value < 0 || field === "fillOpacity" && value > 1) fail("Invalid object paint dimension.");
                entries.push(field === "fillOpacity" ? ["--office-fill-alpha", String(value)] : ["--office-line-width", value + "px"]);
            } else fail("Unknown object property.");
        }
        if (transforms.some(field => Object.prototype.hasOwnProperty.call(properties, field))) {
            const geometry = this.transforms(target.chunkId, tx.operations).geometry(target.nodeId);
            for (const [field, value] of Object.entries(geometry))
                if (node.attributes[`data-office-${field === "flipH" ? "flip-h" : field === "flipV" ? "flip-v" : field}`] === undefined && properties[field] === undefined) tx.set(target.chunkId, target.nodeId, field, value);
            this.updateConnectors(tx, target.chunkId, target.nodeId);
        }
        if (entries.length) {
            const prior = [...tx.operations].reverse().find(op => op.chunkId === target.chunkId && op.payload.kind === "map-set" && op.payload.nodeId === target.nodeId && op.payload.key === "attr:style");
            let css = prior?.payload.kind === "map-set" ? String(prior.payload.value) : node.attributes.style ?? "";
            for (const prefix of clearPrefixes) for (const suffix of ["source", "reference-prefix", "color-transforms", "tint", "shade", "lum-mod", "lum-off", "alpha"]) css = removeInlineStyle(css, prefix + "-" + suffix, DEFAULT_DOCUMENT_READ_LIMITS);
            if (clearPrefixes.includes("--office-line")) entries.unshift(["--office-line-alpha", "1"]);
            tx.set(target.chunkId, target.nodeId, "attr:style", normalizeCss(setInlineStyles(css, entries, DEFAULT_DOCUMENT_READ_LIMITS), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 }));
        }
    }
    moveObject(target: PresentationNodeTarget, x: number, y: number, options?: KernelOpOptions): Promise<void> { return this.setObjectProperties(target, { x, y }, options); }
    resizeObject(target: PresentationNodeTarget, width: number, height: number, options?: KernelOpOptions): Promise<void> { return this.setObjectProperties(target, { width, height }, options); }
    rotateObject(target: PresentationNodeTarget, rotation: number, options?: KernelOpOptions): Promise<void> { return this.setObjectProperties(target, { rotation }, options); }
    deleteObject(target: PresentationNodeTarget, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "deleteObject", target }], options); }
    private createText(tx: SlideTransaction, chunkId: string, parentId: string, text: string): string { validText(text); const id = this.id("text"), content = PRESENTATION_TEXT_START + text + PRESENTATION_TEXT_END; tx.create(chunkId, id, parentId, presentationPositionBetween(), "#text"); const op = tx.insert(chunkId, this.loadedChunk(chunkId).index.length, content); tx.set(chunkId, id, "textStart", presentationValue(op.opId)); tx.set(chunkId, id, "textEnd", presentationValue(presentationItem(op.opId, content.length - 1))); return id; }
    private insert(tx: SlideTransaction, chunkId: string, input: PresentationV3ObjectInput, parentId?: string): string {
        const view = this.loadedChunk(chunkId).view, id = input.object.nodeId || this.id("object"), parent = parentId ?? view.descriptor.rootNodeId;
        if (view.nodes.has(id))
            fail("An object identity already exists.");
        const siblings = view.projection.nodes.filter(n => n.parentId === parent && !n.deleted), last = siblings[siblings.length - 1];
        const tagName = input.tagName ?? ("div");
        if (!["div", "img", "table", "section"].includes(tagName))
            fail("Unsupported object element.");
        tx.create(chunkId, id, parent, presentationPositionBetween(last?.position), tagName);
        tx.set(chunkId, id, "object", presentationValue({ ...input.object, nodeId: id }));
        tx.set(chunkId, id, "attr:data-office-kind", input.object.kind);
        for (const [field, value] of Object.entries(input.attributes ?? {})) {
            if (input.object.kind === "image" && field === "src")
                continue;
            if (field === "style")
                normalizeCss(value, "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
            if (/^on/i.test(field) || ["srcdoc", "href"].includes(field) || field === "src" && !value.startsWith("assets/"))
                fail("Executable or unauthorized object attributes are forbidden.");
            tx.set(chunkId, id, `attr:${field}`, value);
        }
        if (input.object.kind === "image" && input.attributes?.src) {
            const path = input.attributes.src;
            if (!path.startsWith("assets/") || path.includes(".."))
                fail("Unauthorized image path.");
            const image = this.id("image-source");
            tx.create(chunkId, image, id, presentationPositionBetween(), "img");
            tx.set(chunkId, image, "attr:src", path);
            tx.set(chunkId, image, "attr:alt", input.object.name ?? "Image");
        }
        if (input.geometry)
            for (const [field, value] of Object.entries(input.geometry)) {
                if (typeof value === "number" && (!Number.isFinite(value) || ["width", "height"].includes(field) && value <= 0))
                    fail("Invalid object geometry.");
                tx.set(chunkId, id, field, value);
            }
        if (input.text !== undefined) {
            const paragraph = this.id("paragraph");
            tx.create(chunkId, paragraph, id, presentationPositionBetween(), "p");
            this.createText(tx, chunkId, paragraph, input.text);
        }
        return id;
    }
    insertObject(chunkId: string, input: PresentationV3ObjectInput, options?: KernelOpOptions): Promise<string> { return this.edit(async (tx) => { await this.ensure(chunkId); return this.insert(tx, chunkId, input); }, options); }
    insertTextBox(chunkId: string, text: string, geometry: NonNullable<PresentationV3ObjectInput["geometry"]>, options?: KernelOpOptions): Promise<string> { return this.insertObject(chunkId, { object: { kind: "text", nodeId: this.id("textbox") }, text, geometry }, options); }
    reorderObject(target: PresentationNodeTarget, beforeNodeId?: string, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "reorderObject", target, ...(beforeNodeId ? { beforeNodeId } : {}) }], options); }
    private async writeObjectOrder(tx: SlideTransaction, target: PresentationNodeTarget, beforeNodeId?: string): Promise<void> {
        const node = await this.target(target), nodes = new Map(this.loadedChunk(target.chunkId).projection.nodes.map(value => [value.nodeId, { ...value }]));
        for (const op of tx.operations) if (op.chunkId === target.chunkId) {
            const payload = op.payload;
            if (payload.kind === "tree-move") { const old = nodes.get(payload.nodeId); if (old) nodes.set(payload.nodeId, { ...old, parentId: payload.parentId, position: payload.position }); }
            if (payload.kind === "tree-delete") { const old = nodes.get(payload.nodeId); if (old) nodes.set(payload.nodeId, { ...old, deleted: payload.deleted }); }
        }
        const siblings = [...nodes.values()].filter(n => n.parentId === node.parentId && n.nodeId !== node.nodeId && !n.deleted).sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId < b.nodeId ? -1 : 1);
        const at = beforeNodeId ? siblings.findIndex(n => n.nodeId === beforeNodeId) : siblings.length;
        if (at < 0) fail("The target layer is not a sibling.");
        tx.move(target.chunkId, target.nodeId, node.parentId, presentationPositionBetween(siblings[at - 1]?.position, siblings[at]?.position));
    }
    groupObjects(chunkId: string, nodeIds: readonly string[], options?: KernelOpOptions): Promise<string> { return this.edit(async (tx) => { await this.ensure(chunkId); if (nodeIds.length < 2 || new Set(nodeIds).size !== nodeIds.length)
        fail("A group needs distinct objects."); const nodes = nodeIds.map(id => this.loadedChunk(chunkId).view.nodes.get(id) ?? fail("A grouped object is absent.")), parent = nodes[0]!.parentId; if (!parent || nodes.some(n => n.parentId !== parent || n.properties.object === undefined))
        fail("Only sibling objects can be grouped."); const id = this.insert(tx, chunkId, { object: { kind: "group", nodeId: this.id("group") }, geometry: { x: 0, y: 0, width: this.styles.presentation.metadata.presentation.size.width, height: this.styles.presentation.metadata.presentation.size.height } }, parent ?? fail("Missing group parent.")); for (const [k, v] of Object.entries({ x: 0, y: 0, width: this.styles.presentation.metadata.presentation.size.width, height: this.styles.presentation.metadata.presentation.size.height }))
        tx.set(chunkId, id, `attr:data-office-child-${k}`, String(v)); let previous: string | undefined; for (const node of nodes) {
        previous = presentationPositionBetween(previous);
        tx.move(chunkId, node.nodeId, id, previous);
    } return id; }, options); }
    private transforms(chunkId: string, changes: readonly OpEnvelope[] = []): ReturnType<typeof presentationTransforms> {
        const view = this.loadedChunk(chunkId).view, nodes = new Map<string, DocumentNode>();
        const addShared = (node: import("./types.js").PresentationSourceNode, parentNodeId: string | null): void => {
            if (node.kind !== "element")
                return;
            const id = node.attributes["data-node-id"], parent = id ?? parentNodeId;
            if (id)
                nodes.set(id, { nodeId: id, tagName: node.tagName, parentNodeId, attributes: node.attributes, childNodeIds: [], text: "", html: "" });
            for (const child of node.children)
                addShared(child, parent);
        };
        addShared(this.styles.presentation.shell, null);
        for (const node of view.nodes.values()) {
            const attributes = { ...node.attributes };
            for (const op of changes)
                if (op.payload.kind === "map-set" && op.payload.nodeId === node.nodeId && ["x", "y", "width", "height", "rotation", "flipH", "flipV"].includes(op.payload.key))
                    attributes[`data-office-${op.payload.key === "flipH" ? "flip-h" : op.payload.key === "flipV" ? "flip-v" : op.payload.key}`] = String(op.payload.value);
            nodes.set(node.nodeId, { nodeId: node.nodeId, tagName: node.tagName, parentNodeId: node.parentId, attributes, childNodeIds: node.children.map(c => c.nodeId), text: node.text ?? "", html: "" });
        }
        const p = this.styles.presentation.metadata.presentation;
        return presentationTransforms({ ...p, slides: this.getSlides().map(s => s.slide), objects: [...p.objects, ...view.objects.map(object => { const edits = changes.filter(op => op.payload.kind === "map-set" && op.payload.nodeId === object.nodeId && op.payload.key === "object"); const last = edits[edits.length - 1]; return last?.payload.kind === "map-set" ? last.payload.value as unknown as typeof object : object; })] }, { peekNode: id => nodes.get(id) });
    }
    private updateConnectors(tx: SlideTransaction, chunkId: string, changedId: string): void {
        const view = this.loadedChunk(chunkId).view, transforms = this.transforms(chunkId, tx.operations);
        const influenced = (id: string): boolean => { let node = view.nodes.get(id); while (node) {
            if (node.nodeId === changedId)
                return true;
            node = node.parentId ? view.nodes.get(node.parentId) : undefined;
        } return false; };
        for (const object of view.objects) {
            const updated = tx.operations.filter(op => op.payload.kind === "map-set" && op.payload.nodeId === object.nodeId && op.payload.key === "object").slice(-1)[0], candidate = updated?.payload.kind === "map-set" ? updated.payload.value as unknown as PresentationObject : object;
            if (candidate.kind !== "connector" || !candidate.startNodeId && !candidate.endNodeId || candidate.nodeId !== changedId && ![candidate.startNodeId, candidate.endNodeId].some(id => !!id && influenced(id)))
                continue;
            const geometry = transforms.geometry(candidate.nodeId), world = transforms.world(candidate.nodeId), parent = inverse(transforms.parent(candidate.nodeId)), a = point(parent, candidate.startNodeId ? transforms.endpoint(candidate.startNodeId, candidate.startSite ?? 0) : point(world, { x: 0, y: 0 })), b = point(parent, candidate.endNodeId ? transforms.endpoint(candidate.endNodeId, candidate.endSite ?? 0) : point(world, { x: geometry.width, y: geometry.height }));
            const next: PresentationGeometry = { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(b.x - a.x), height: Math.abs(b.y - a.y), rotation: 0, flipH: b.x < a.x, flipV: b.y < a.y };
            for (const [field, value] of Object.entries(next))
                tx.set(chunkId, candidate.nodeId, field, value);
        }
    }
    ungroupObject(target: PresentationNodeTarget, options?: KernelOpOptions): Promise<void> {
        return this.applyAtomicEdits([{ kind: "ungroupObject", target }], options);
    }
    private async writeUngroup(tx: SlideTransaction, target: PresentationNodeTarget): Promise<void> {
            const node = await this.target(target), object = node.properties.object as unknown as PresentationObject;
            if (object?.kind !== "group" || !node.parentId)
                fail("The target is not a group.");
            const transforms = this.transforms(target.chunkId, tx.operations), parentInverse = inverse(transforms.parent(node.nodeId));
            let previous = this.loadedChunk(target.chunkId).projection.nodes.find(n => n.nodeId === target.nodeId)!.position;
            for (const child of node.children) {
                const before = transforms.geometry(child.nodeId), matrix = multiply(parentInverse, transforms.world(child.nodeId)), sx = Math.hypot(matrix[0], matrix[1]), sy = Math.hypot(matrix[2], matrix[3]);
                if (!sx || !sy || Math.abs(matrix[0] * matrix[2] + matrix[1] * matrix[3]) > 1e-7 * sx * sy)
                    throw new DocumentError("UnsupportedFeature", "A sheared group must retain its native group transform.");
                const center = point(matrix, { x: before.width / 2, y: before.height / 2 }), width = before.width * sx, height = before.height * sy, flipH = transforms.geometry(node.nodeId).flipH !== before.flipH;
                const geometry: PresentationGeometry = { x: center.x - width / 2, y: center.y - height / 2, width, height, rotation: Math.atan2(matrix[1] * (flipH ? -1 : 1), matrix[0] * (flipH ? -1 : 1)) * 180 / Math.PI, flipH, flipV: (matrix[0] * matrix[3] - matrix[1] * matrix[2] < 0) !== flipH };
                for (const [field, value] of Object.entries(geometry))
                    tx.set(target.chunkId, child.nodeId, field, value);
                previous = presentationPositionBetween(previous);
                tx.move(target.chunkId, child.nodeId, node.parentId ?? fail("Missing group parent."), previous);
            }
            tx.deleted(target.chunkId, target.nodeId, true);
    }
    private leaves(node: SlideNodeView): SlideNodeView[] { return node.from !== undefined ? [node] : node.children.flatMap(child => this.leaves(child)); }
    private ranges(node: SlideNodeView, from: number, to: number): {
        leaf: SlideNodeView;
        from: number;
        to: number;
    }[] {
        const text = node.text ?? "";
        if (![from, to].every(Number.isSafeInteger) || from < 0 || to < from || to > text.length)
            fail("Text range is outside its object.");
        for (const offset of [from, to])
            if (offset > 0 && offset < text.length && /[\ud800-\udbff]/.test(text[offset - 1]!) && /[\udc00-\udfff]/.test(text[offset]!))
                fail("Text range splits a UTF-16 surrogate pair.");
        let offset = 0;
        return this.leaves(node).flatMap(leaf => { const length = leaf.text?.length ?? 0, a = Math.max(from, offset), b = Math.min(to, offset + length), include = b > a || from === to && from >= offset && from <= offset + length; const result = include ? [{ leaf, from: leaf.from! + a - offset, to: leaf.from! + b - offset }] : []; offset += length; return result; });
    }
    replaceText(target: PresentationNodeTarget, from: number, to: number, text: string, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "replaceText", target, from, to, text }], options); }
    private async writeText(tx: SlideTransaction, target: PresentationNodeTarget, from: number, to: number, text: string): Promise<void> { validText(text); const node = await this.target(target), ranges = this.ranges(node, from, to); if (!ranges.length) {
        if (from || to)
            fail("No editable text exists.");
        this.createText(tx, target.chunkId, target.nodeId, text);
        return;
    } for (const range of ranges)
        tx.delete(target.chunkId, this.loadedChunk(target.chunkId).index.spans(range.from, range.to)); if (text)
        tx.insert(target.chunkId, ranges[0]!.from, text); }
    insertText(target: PresentationNodeTarget, at: number, text: string, options?: KernelOpOptions): Promise<void> { return this.replaceText(target, at, at, text, options); }
    deleteText(target: PresentationNodeTarget, from: number, to: number, options?: KernelOpOptions): Promise<void> { return this.replaceText(target, from, to, "", options); }
    formatText(target: PresentationNodeTarget, from: number, to: number, format: PresentationTextFormat, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "formatText", target, from, to, format }], options); }
    private async writeTextFormat(tx: SlideTransaction, target: PresentationNodeTarget, from: number, to: number, format: PresentationTextFormat): Promise<void> { if (!format || typeof format !== "object" || Array.isArray(format)) fail("Invalid text format."); const node = await this.target(target), ranges = this.ranges(node, from, to); for (const range of ranges)
        for (const [field, value] of Object.entries(format)) {
            if (!["bold", "italic", "underline", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs"].includes(field) || value === undefined)
                fail("Unknown or missing text format.");
            normalizeCss(slideMarkStyle(field, value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
            tx.mark(target.chunkId, range.from, range.to, field as KernelMarkKey, value);
        } }
    setNotes(chunkId: string, text: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { validText(text); const view = await this.ensure(chunkId), stories = (view.records.stories ?? []) as unknown as PresentationMetadata["stories"], notes = stories.find(s => s.kind === "notes"); if (notes) {
        const node = view.nodes.get(notes.bodyNodeId ?? notes.rootNodeId) ?? fail("Notes source is absent.");
        const ranges = this.ranges(node, 0, node.text?.length ?? 0);
        for (const range of ranges)
            tx.delete(chunkId, this.loadedChunk(chunkId).index.spans(range.from, range.to));
        if (ranges.length) {
            if (text)
                tx.insert(chunkId, ranges[0]!.from, text);
        }
        else
            this.createText(tx, chunkId, node.nodeId, text);
    }
    else {
        const root = this.id("notes-root"), body = this.id("notes-body"), paragraph = this.id("notes-p"), storyId = this.id("notes");
        tx.create(chunkId, root, null, presentationPositionBetween(view.projection.nodes.filter(n => n.parentId === null).slice(-1)[0]?.position), "section");
        tx.set(chunkId, root, "attr:data-office-kind", "notes");
        tx.set(chunkId, root, "attr:data-office-story", "notes");
        tx.create(chunkId, body, root, presentationPositionBetween(), "div");
        tx.set(chunkId, body, "object", presentationValue({ kind: "text", nodeId: body }));
        tx.set(chunkId, body, "attr:data-office-kind", "text");
        for (const [field, value] of Object.entries({ x: 0, y: 0, width: (this.styles.presentation.metadata.presentation.notesSize ?? this.styles.presentation.metadata.presentation.size).width, height: (this.styles.presentation.metadata.presentation.notesSize ?? this.styles.presentation.metadata.presentation.size).height }))
            tx.set(chunkId, body, field, value);
        tx.create(chunkId, paragraph, body, presentationPositionBetween(), "p");
        this.createText(tx, chunkId, paragraph, text);
        tx.set(chunkId, view.descriptor.rootNodeId, "record:stories", presentationValue([...stories, { kind: "notes", rootNodeId: root, bodyNodeId: body, storyId, slideId: view.descriptor.slideId }]));
    } }, options); }
    private tableGrid(table: SlideNodeView): {
        readonly rows: SlideNodeView[];
        readonly grid: {
            readonly node: SlideNodeView;
            readonly row: number;
            readonly col: number;
            readonly rows: number;
            readonly cols: number;
        }[][];
        readonly columns: number;
    } {
        const object = table.properties.object as unknown as PresentationObject;
        if (object?.kind !== "table")
            fail("A table object is required.");
        const rows = [...this.walk(table)].filter(n => n.tagName === "tr"), columns = (object as Extract<PresentationObject, {
            kind: "table";
        }>).grid.length, grid: {
            node: SlideNodeView;
            row: number;
            col: number;
            rows: number;
            cols: number;
        }[][] = Array.from({ length: rows.length }, () => []);
        for (const [y, row] of rows.entries()) {
            let x = 0;
            for (const cell of row.children.filter(c => c.tagName === "td" || c.tagName === "th")) {
                while (grid[y]![x])
                    x++;
                const width = Number(cell.attributes.colspan ?? 1), height = Number(cell.attributes.rowspan ?? 1) || rows.length - y, origin = { node: cell, row: y, col: x, rows: height, cols: width };
                for (let a = y; a < y + height; a++)
                    for (let b = x; b < x + width; b++) {
                        if (!grid[a] || b >= columns || grid[a]![b])
                            fail("The table grid is invalid.");
                        grid[a]![b] = origin;
                    }
                x += width;
            }
        }
        return { rows, grid, columns };
    }
    private createTableCell(tx: SlideTransaction, chunkId: string, rowId: string, position: string, text = ""): string {
        const cell = this.id("cell"), paragraph = this.id("cell-p");
        tx.create(chunkId, cell, rowId, position, "td");
        tx.create(chunkId, paragraph, cell, presentationPositionBetween(), "p");
        this.createText(tx, chunkId, paragraph, text);
        return cell;
    }
    insertTable(chunkId: string, rows: number, columns: number, geometry: NonNullable<PresentationV3ObjectInput["geometry"]>, options?: KernelOpOptions): Promise<string> {
        return this.edit(async (tx) => {
            await this.ensure(chunkId);
            if (![rows, columns].every(n => Number.isSafeInteger(n) && n > 0) || rows * columns > 10000)
                fail("Table dimensions exceed the command budget.");
            const id = this.insert(tx, chunkId, { object: { kind: "table", nodeId: this.id("table-object"), grid: Array.from({ length: columns }, () => geometry.width / columns) }, geometry }), table = this.id("table"), body = this.id("tbody");
            tx.create(chunkId, table, id, presentationPositionBetween(), "table");
            tx.create(chunkId, body, table, presentationPositionBetween(), "tbody");
            let rowPosition: string | undefined;
            for (let y = 0; y < rows; y++) {
                const row = this.id("row");
                rowPosition = presentationPositionBetween(rowPosition);
                tx.create(chunkId, row, body, rowPosition, "tr");
                let columnPosition: string | undefined;
                for (let x = 0; x < columns; x++) {
                    columnPosition = presentationPositionBetween(columnPosition);
                    this.createTableCell(tx, chunkId, row, columnPosition);
                }
            }
            return id;
        }, options);
    }
    setTableColumnWidths(target: PresentationNodeTarget, widths: readonly number[], options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const table = await this.target(target), object = table.properties.object as unknown as Extract<PresentationObject, {
        kind: "table";
    }>; if (object?.kind !== "table" || widths.length !== object.grid.length || widths.some(n => !Number.isFinite(n) || n <= 0))
        fail("Invalid table column widths."); tx.set(target.chunkId, target.nodeId, "object", presentationValue({ ...object, grid: widths })); }, options); }
    setTableRowHeight(target: PresentationNodeTarget, row: number, height: number, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const table = await this.target(target), source = this.tableGrid(table).rows[row] ?? fail("Unknown table row."); if (!Number.isFinite(height) || height <= 0)
        fail("Invalid table row height."); tx.set(target.chunkId, source.nodeId, "attr:style", (source.attributes.style ?? "") + `;height:${height}pt`); }, options); }
    insertTableRow(target: PresentationNodeTarget, at: number, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table);
            if (!Number.isSafeInteger(at) || at < 0 || at > layout.rows.length)
                fail("Unknown table row insertion boundary.");
            const parent = layout.rows[0]?.parentId ?? fail("A table row parent is absent."), projection = this.loadedChunk(target.chunkId).projection, position = (id?: string): string | undefined => projection.nodes.find(n => n.nodeId === id)?.position;
            const row = this.id("row");
            tx.create(target.chunkId, row, parent, presentationPositionBetween(position(layout.rows[at - 1]?.nodeId), position(layout.rows[at]?.nodeId)), "tr");
            let previous: string | undefined;
            const extended = new Set<string>();
            for (let col = 0; col < layout.columns; col++) {
                const above = layout.grid[at - 1]?.[col];
                if (above && above.row + above.rows > at) {
                    if (!extended.has(above.node.nodeId))
                        tx.set(target.chunkId, above.node.nodeId, "attr:rowspan", String(above.rows + 1));
                    extended.add(above.node.nodeId);
                    continue;
                }
                previous = presentationPositionBetween(previous);
                this.createTableCell(tx, target.chunkId, row, previous);
            }
        }, options);
    }
    deleteTableRow(target: PresentationNodeTarget, at: number, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table), row = layout.rows[at] ?? fail("Unknown table row.");
            if (layout.rows.length <= 1)
                fail("The last table row cannot be removed.");
            const origins = new Set(layout.grid[at]!.map(cell => cell));
            for (const origin of origins)
                if (origin.rows > 1) {
                    tx.set(target.chunkId, origin.node.nodeId, "attr:rowspan", String(origin.rows - 1));
                    if (origin.row === at) {
                        const next = layout.rows[at + 1]!, nextCells = next.children.filter(n => n.tagName === "td" || n.tagName === "th"), before = nextCells.find(n => { const match = layout.grid[at + 1]!.find(c => c.node.nodeId === n.nodeId); return (match?.col ?? Infinity) > origin.col; }), siblings = this.loadedChunk(target.chunkId).projection.nodes.filter(n => n.parentId === next.nodeId && !n.deleted), index = before ? siblings.findIndex(n => n.nodeId === before.nodeId) : siblings.length;
                        tx.move(target.chunkId, origin.node.nodeId, next.nodeId, presentationPositionBetween(siblings[index - 1]?.position, siblings[index]?.position));
                    }
                }
            tx.deleted(target.chunkId, row.nodeId, true);
        }, options);
    }
    insertTableColumn(target: PresentationNodeTarget, at: number, width = 72, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table), object = table.properties.object as unknown as Extract<PresentationObject, {
                kind: "table";
            }>;
            if (!Number.isSafeInteger(at) || at < 0 || at > layout.columns || !Number.isFinite(width) || width <= 0)
                fail("Invalid table column insertion.");
            const widths = [...object.grid];
            widths.splice(at, 0, width);
            tx.set(target.chunkId, table.nodeId, "object", presentationValue({ ...object, grid: widths }));
            const extended = new Set<string>();
            for (const [y, row] of layout.rows.entries()) {
                const previous = layout.grid[y]![at - 1];
                if (previous && previous.col + previous.cols > at) {
                    if (!extended.has(previous.node.nodeId))
                        tx.set(target.chunkId, previous.node.nodeId, "attr:colspan", String(previous.cols + 1));
                    extended.add(previous.node.nodeId);
                    continue;
                }
                const cells = this.loadedChunk(target.chunkId).projection.nodes.filter(n => n.parentId === row.nodeId && !n.deleted), before = layout.grid[y]![at], index = before && before.row === y ? cells.findIndex(n => n.nodeId === before.node.nodeId) : cells.length;
                this.createTableCell(tx, target.chunkId, row.nodeId, presentationPositionBetween(cells[index - 1]?.position, cells[index]?.position));
            }
        }, options);
    }
    deleteTableColumn(target: PresentationNodeTarget, at: number, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const table = await this.target(target), layout = this.tableGrid(table), object = table.properties.object as unknown as Extract<PresentationObject, {
        kind: "table";
    }>; if (!Number.isSafeInteger(at) || at < 0 || at >= layout.columns || layout.columns <= 1)
        fail("Invalid table column deletion."); const widths = [...object.grid]; widths.splice(at, 1); tx.set(target.chunkId, table.nodeId, "object", presentationValue({ ...object, grid: widths })); const origins = new Set(layout.grid.map(row => row[at]!)); for (const origin of origins)
        if (origin.cols > 1)
            tx.set(target.chunkId, origin.node.nodeId, "attr:colspan", String(origin.cols - 1));
        else
            tx.deleted(target.chunkId, origin.node.nodeId, true); }, options); }
    mergeTableCells(target: PresentationNodeTarget, fromRow: number, fromCol: number, toRow: number, toCol: number, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table);
            if (![fromRow, fromCol, toRow, toCol].every(Number.isSafeInteger) || fromRow < 0 || fromCol < 0 || toRow < fromRow || toCol < fromCol || toRow >= layout.rows.length || toCol >= layout.columns)
                fail("Invalid merge rectangle.");
            const origins = new Set(layout.grid.slice(fromRow, toRow + 1).flatMap(row => row.slice(fromCol, toCol + 1))), first = layout.grid[fromRow]![fromCol]!;
            for (const origin of origins)
                if (origin.row < fromRow || origin.col < fromCol || origin.row + origin.rows > toRow + 1 || origin.col + origin.cols > toCol + 1)
                    fail("The merge rectangle cuts an existing merge.");
            tx.set(target.chunkId, first.node.nodeId, "attr:rowspan", String(toRow - fromRow + 1));
            tx.set(target.chunkId, first.node.nodeId, "attr:colspan", String(toCol - fromCol + 1));
            const extra = [...origins].filter(o => o !== first).map(o => o.node.text ?? "").filter(Boolean).join("\n"), ranges = this.ranges(first.node, first.node.text?.length ?? 0, first.node.text?.length ?? 0);
            if (extra && ranges.length)
                tx.insert(target.chunkId, ranges[0]!.from, (first.node.text ? "\n" : "") + extra);
            for (const origin of origins)
                if (origin !== first)
                    tx.deleted(target.chunkId, origin.node.nodeId, true);
        }, options);
    }
    splitTableCell(target: PresentationNodeTarget, row: number, column: number, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table), origin = layout.grid[row]?.[column] ?? fail("Unknown merged table cell.");
            tx.set(target.chunkId, origin.node.nodeId, "attr:rowspan", "1");
            tx.set(target.chunkId, origin.node.nodeId, "attr:colspan", "1");
            for (let y = origin.row; y < origin.row + origin.rows; y++) {
                const row = layout.rows[y]!, siblings = this.loadedChunk(target.chunkId).projection.nodes.filter(n => n.parentId === row.nodeId && !n.deleted), beforeOrigin = layout.grid[y]![origin.col + origin.cols], before = beforeOrigin && beforeOrigin.row === y ? siblings.findIndex(n => n.nodeId === beforeOrigin.node.nodeId) : siblings.length;
                let previous = y === origin.row ? siblings.find(n => n.nodeId === origin.node.nodeId)?.position : siblings[before - 1]?.position;
                for (let x = origin.col; x < origin.col + origin.cols; x++)
                    if (y !== origin.row || x !== origin.col) {
                        previous = presentationPositionBetween(previous, siblings[before]?.position);
                        this.createTableCell(tx, target.chunkId, row.nodeId, previous);
                    }
            }
        }, options);
    }
    setTableCellText(target: PresentationNodeTarget, row: number, column: number, text: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { validText(text); const table = await this.target(target), layout = this.tableGrid(table), cell = layout.grid[row]?.[column]?.node ?? fail("The table cell is outside its grid."); const ranges = this.ranges(cell, 0, cell.text?.length ?? 0); for (const range of ranges)
        tx.delete(target.chunkId, this.loadedChunk(target.chunkId).index.spans(range.from, range.to)); if (ranges.length) {
        if (text)
            tx.insert(target.chunkId, ranges[0]!.from, text);
    }
    else
        this.createText(tx, target.chunkId, cell.nodeId, text); }, options); }
    private *walk(node: SlideNodeView): Generator<SlideNodeView> { yield node; for (const child of node.children)
        yield* this.walk(child); }
    insertChart(chunkId: string, kind: "column" | "line" | "pie", data: Omit<PresentationMetadata["dataSets"][number], "dataSetId">, geometry: NonNullable<PresentationV3ObjectInput["geometry"]>, options?: KernelOpOptions): Promise<string> {
        return this.edit(async (tx) => { const view = await this.ensure(chunkId); if (!data.series.length || data.series.some(series => series.values.length !== data.categories.length || series.values.some(value => value !== null && (!Number.isFinite(value) || kind === "pie" && value < 0))) || kind === "pie" && data.series.length !== 1)
            fail("Invalid chart constants."); const chartId = this.id("chart"), dataSetId = this.id("chart-data"), nodeId = this.insert(tx, chunkId, { object: { kind: "chart", nodeId: this.id("chart-object"), chartId }, geometry }); tx.set(chunkId, view.descriptor.rootNodeId, "record:charts", presentationValue([...(view.records.charts ?? []) as unknown as PresentationMetadata["charts"], { chartId, nodeId, dataSetId, kind, legend: "right", showLabels: false }])); tx.set(chunkId, view.descriptor.rootNodeId, "record:dataSets", presentationValue([...(view.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"], { ...data, dataSetId }])); return chartId; }, options);
    }
    bindConnector(target: PresentationNodeTarget, bindings: {
        readonly startNodeId?: string;
        readonly endNodeId?: string;
        readonly startSite?: number;
        readonly endSite?: number;
    }, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => { const node = await this.target(target), view = this.loadedChunk(target.chunkId).view, object = node.properties.object as unknown as PresentationObject; if (object?.kind !== "connector")
            fail("A connector object is required."); for (const id of [bindings.startNodeId, bindings.endNodeId])
            if (id && (!view.objects.some(o => o.nodeId === id) || id === target.nodeId))
                fail("A connector target must be another slide object."); for (const site of [bindings.startSite, bindings.endSite])
            if (site !== undefined && (!Number.isSafeInteger(site) || site < 0))
                fail("Invalid connector site."); tx.set(target.chunkId, target.nodeId, "object", presentationValue({ ...object, ...bindings })); this.updateConnectors(tx, target.chunkId, target.nodeId); }, options);
    }
    setChartData(chunkId: string, chartId: string, data: Omit<PresentationMetadata["dataSets"][number], "dataSetId">, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId), charts = (view.records.charts ?? []) as unknown as PresentationMetadata["charts"], chart = charts.find(c => c.chartId === chartId) ?? fail("Unknown slide chart."); if (!data.series.length || data.series.some(s => s.values.length !== data.categories.length || s.values.some(v => v !== null && !Number.isFinite(v))))
        fail("Invalid chart constants."); const sets = (view.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"]; tx.set(chunkId, view.descriptor.rootNodeId, "record:dataSets", presentationValue(sets.map(s => s.dataSetId === chart.dataSetId ? { ...data, dataSetId: chart.dataSetId } : s))); }, options); }
    createTextAnchor(target: PresentationNodeTarget, from: number, to: number): Promise<ItemRangeAnchor> { return this.enqueue(async () => { const node = await this.target(target), ranges = this.ranges(node, from, to); if (!ranges.length || to <= from)
        fail("A text anchor requires a nonempty range."); const index = this.loadedChunk(target.chunkId).index, a = ranges[0]!.from, b = ranges[ranges.length - 1]!.to; return { kind: "item-range", chunkId: target.chunkId, start: index.itemAt(a), end: index.itemAt(b - 1), bias: "after", quoteFallback: (node.text ?? "").slice(from, to), originalSpans: ranges.flatMap(r => index.spans(r.from, r.to)) }; }); }
    addAnnotation(chunkId: string, anchor: SlideAnnotation["anchor"], body: string, format: "classic" | "modern" = "modern", options?: KernelOpOptions): Promise<string> { return this.edit(async (tx) => { const view = await this.ensure(chunkId); if (!body || anchor.kind === "item-range" && anchor.chunkId !== chunkId || anchor.kind === "node-item" && !view.nodes.has(anchor.nodeId))
        fail("Invalid annotation target or body."); const id = this.id("comment"); tx.set(chunkId, view.descriptor.rootNodeId, `annotation:${id}`, presentationValue({ annotationId: id, anchor, body, status: "open", format })); return id; }, options); }
    updateAnnotation(chunkId: string, annotationId: string, changes: Partial<Pick<SlideAnnotation, "body" | "status"> & {
        readonly anchor: SlideAnnotation["anchor"];
    }>, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const view = await this.ensure(chunkId), annotation = view.annotations.find(a => a.annotationId === annotationId) ?? fail("Unknown annotation.");
            if (changes.body !== undefined) {
                validText(changes.body);
                if (!changes.body)
                    fail("A comment body cannot be empty.");
                if (annotation.original?.bodyNodeId) {
                    const body = view.nodes.get(annotation.original.bodyNodeId) ?? fail("The imported comment body is absent."), ranges = this.ranges(body, 0, body.text?.length ?? 0);
                    for (const range of ranges)
                        tx.delete(chunkId, this.loadedChunk(chunkId).index.spans(range.from, range.to));
                    if (ranges.length)
                        tx.insert(chunkId, ranges[0]!.from, changes.body);
                    else
                        this.createText(tx, chunkId, body.nodeId, changes.body);
                }
            }
            tx.set(chunkId, view.descriptor.rootNodeId, `annotation:${annotationId}`, presentationValue({ ...annotation, ...changes, ...(changes.anchor ? { reanchored: true, anchors: changes.anchor.kind === "item-range" ? [changes.anchor] : [] } : {}) }));
        }, options);
    }
    removeAnnotation(chunkId: string, annotationId: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId); tx.set(chunkId, view.descriptor.rootNodeId, `annotation:${annotationId}`, null); }, options); }
    async insertMedia(chunkId: string, bytes: Uint8Array, mimeType: string, geometry: NonNullable<PresentationV3ObjectInput["geometry"]>, options?: KernelOpOptions): Promise<string> {
        validatePresentationMedia(bytes, mimeType);
        for (const [name, value] of Object.entries(geometry))
            if (typeof value === "number" && (!Number.isFinite(value) || ["width", "height"].includes(name) && value <= 0))
                fail("Invalid media geometry.");
        const result = await this.store.putAsset(bytes, mimeType), extension = mimeType === "image/jpeg" ? "jpg" : mimeType.split("/")[1]!, ref: PresentationCasReference = { ...result, mimeType, path: `assets/${result.sha256}.${extension}` };
        let poster = ref;
        if (!mimeType.startsWith("image/")) {
            const bytes = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 4, 0, 0, 0, 181, 28, 12, 2, 0, 0, 0, 11, 73, 68, 65, 84, 120, 218, 99, 252, 255, 31, 0, 3, 3, 2, 0, 239, 154, 67, 105, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130]);
            validatePresentationMedia(bytes, "image/png");
            const stored = await this.store.putAsset(bytes, "image/png");
            poster = { ...stored, mimeType: "image/png", path: `assets/${stored.sha256}.png` };
        }
        return this.edit(async (tx) => {
            await this.ensure(chunkId);
            const id = this.insert(tx, chunkId, { object: { kind: "image", nodeId: this.id("media") }, geometry, attributes: { src: poster.path } });
            tx.set(chunkId, id, "asset", presentationValue({ ...ref, ...(poster !== ref ? { posterSha256: poster.sha256 } : {}) }));
            if (poster !== ref) {
                tx.set(chunkId, id, "media", presentationValue(ref));
                tx.set(chunkId, id, "attr:data-office-media-src", ref.path);
                const imageOp = tx.operations.find(op => op.payload.kind === "map-set" && op.payload.key === "attr:src" && op.payload.value === poster.path);
                if (imageOp?.payload.kind === "map-set")
                    tx.set(chunkId, imageOp.payload.nodeId, "asset", presentationValue(poster));
            }
            return id;
        }, options);
    }
    insertImage(chunkId: string, bytes: Uint8Array, mimeType: string, geometry: NonNullable<PresentationV3ObjectInput["geometry"]>, options?: KernelOpOptions): Promise<string> { if (!mimeType.startsWith("image/"))
        return Promise.reject(new DocumentError("UnsupportedFeature", "An image MIME type is required.")); return this.insertMedia(chunkId, bytes, mimeType, geometry, options); }
    async loadAsset(ref: PresentationCasReference): Promise<CachedAsset> { this.ready(); return this.assetCache.load(ref.sha256, ref.mimeType, ref.byteLength, this.store); }
    async readMediaRange(ref: PresentationCasReference, offset: number, length: number): Promise<Uint8Array> { this.ready(); if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > ref.byteLength)
        fail("Media range is outside the resource."); return this.store.readRange(ref.sha256, offset, length); }
    async resolvePlayableUrl(ref: PresentationCasReference): Promise<string | undefined> { this.ready(); return this.store.resolvePlayableUrl?.(ref.sha256, ref.mimeType); }
    private async register(descriptor: SlideChunkDescriptor, load = true): Promise<void> {
        const snapshots = new Map<string, Uint8Array>();
        for (const id of this.loaded.keys())
            snapshots.set(id, await this.client.exportChunkSnapshot(id));
        this.styles = setPresentationStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.presentation, slides: [...this.styles.presentation.slides.filter(s => s.chunkId !== descriptor.chunkId), descriptor] });
        const latest = decodeChunkManifest(await this.store.readManifest());
        this.manifest = { ...latest, chunkIndex: { ...latest.chunkIndex, [descriptor.chunkId]: { snapshotPath: `chunks/${descriptor.chunkId}.snap.bin`, opLogPath: `chunks/${descriptor.chunkId}.oplog.bin` } }, allocationHighWater: { actors: { ...latest.allocationHighWater?.actors, [this.options.actorId]: this.sequence }, clock: this.clock } };
        await this.store.writeManifest(encodeChunkManifest(this.manifest));
        await this.store.writeStyles(this.styles.tokens, this.styles.themeCss);
        await this.client.openPackage(encodeChunkManifest(this.manifest));
        this.loaded.clear();
        for (const [id, bytes] of snapshots)
            this.cache(await this.client.loadChunk(id, bytes));
        if (load)
            await this.ensure(descriptor.chunkId);
    }
    addSlide(options: {
        readonly beforeChunkId?: string;
        readonly layoutId?: string;
        readonly name?: string;
    } = {}): Promise<string> {
        return this.edit(async (tx) => { const slides = this.getSlides(), index = options.beforeChunkId ? slides.findIndex(s => s.chunkId === options.beforeChunkId) : slides.length; if (index < 0)
            fail("Unknown slide insertion target."); const layoutId = options.layoutId ?? this.styles.presentation.metadata.presentation.layouts[0]?.layoutId ?? fail("A slide layout is required."); if (!this.styles.presentation.metadata.presentation.layouts.some(l => l.layoutId === layoutId))
            fail("Unknown slide layout."); const id = this.id("slide"), chunkId = `slide.${id}`, rootNodeId = this.id("slide-root"), descriptor: SlideChunkDescriptor = { chunkId, commentCount: 0, slideId: id, rootNodeId, position: presentationPositionBetween(slides[index - 1]?.position, slides[index]?.position), ...(this.branch() !== "main" ? { deleted: true } : {}), slide: { slideId: id, rootNodeId, layoutId, ...(options.name ? { name: options.name } : {}) } }; await this.register(descriptor); tx.create(chunkId, rootNodeId, null, presentationPositionBetween(), "section"); tx.set(chunkId, rootNodeId, "attr:data-office-kind", "slide"); tx.set(chunkId, rootNodeId, "attr:data-office-story", "slide"); tx.set(chunkId, rootNodeId, "slide", presentationValue(descriptor)); tx.set(chunkId, rootNodeId, "slidePosition", descriptor.position); return chunkId; });
    }
    deleteSlide(chunkId: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId); if (this.getSlides().length <= 1)
        fail("The last slide cannot be deleted."); tx.deleted(chunkId, view.descriptor.rootNodeId, true); for (const root of view.roots)
        if (root.nodeId !== view.descriptor.rootNodeId)
            tx.deleted(chunkId, root.nodeId, true); }, options); }
    reorderSlide(chunkId: string, beforeChunkId?: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId), slides = this.getSlides().filter(s => s.chunkId !== chunkId), index = beforeChunkId ? slides.findIndex(s => s.chunkId === beforeChunkId) : slides.length; if (index < 0)
        fail("Unknown slide reorder target."); tx.set(chunkId, view.descriptor.rootNodeId, "slidePosition", presentationPositionBetween(slides[index - 1]?.position, slides[index]?.position)); }, options); }
    /** Clones current loaded subtrees, including pending CAS references, in one history entry. */
    cloneObjects(sourceChunkId: string, nodeIds: readonly string[], targetChunkId: string, offset: { readonly x: number; readonly y: number }, options: { readonly removeSources?: boolean } = {}): Promise<string[]> {
        return this.edit(async tx => {
            if (!Array.isArray(nodeIds) || nodeIds.length === 0 || nodeIds.length > 10000 || !offset || !Number.isFinite(offset.x) || !Number.isFinite(offset.y)) fail("Invalid object clone request.");
            const source = await this.ensure(sourceChunkId), target = await this.ensure(targetChunkId), selected = new Set(nodeIds);
            const roots = [...selected].map(id => source.nodes.get(id) ?? fail("Unknown clone object."));
            for (const root of roots) {
                if (!root.properties.object || root.parentId !== source.descriptor.rootNodeId) fail("Only top-level slide objects can be cloned.");
            }
            const remap = new Map<string, string>();
            const collect = (node: SlideNodeView): void => { remap.set(node.nodeId, this.id("copy")); for (const child of node.children) collect(child); };
            roots.forEach(collect);
            const charts = ((source.records.charts ?? []) as unknown as PresentationMetadata["charts"]).filter(c => remap.has(c.nodeId));
            for (const chart of charts) { remap.set(chart.chartId, this.id("chart")); remap.set(chart.dataSetId, this.id("chart-data")); }
            const positions = new Map(source.projection.nodes.map(node => [node.nodeId, node.position]));
            const copy = (node: SlideNodeView, parentId: string, position: string): void => {
                const id = remap.get(node.nodeId)!;
                tx.create(targetChunkId, id, parentId, position, node.tagName);
                for (const [field, value] of Object.entries(node.properties)) {
                    if (["tagName", "sourceIdentity", "textStart", "textEnd", "attr:data-node-id", "slide", "slidePosition"].includes(field) || field.startsWith("record:") || field.startsWith("annotation:") || field.startsWith("nativeAnnotation:")) continue;
                    if (field === "object") {
                        const object = value as unknown as PresentationObject;
                        const copied = { ...object, nodeId: id };
                        if (copied.kind === "chart") copied.chartId = remap.get(copied.chartId)!;
                        if (copied.kind === "connector") {
                            for (const key of ["startNodeId", "endNodeId"] as const) {
                                const bound = copied[key];
                                if (bound && remap.has(bound)) copied[key] = remap.get(bound)!;
                                else if (sourceChunkId !== targetChunkId) delete copied[key];
                            }
                        }
                        tx.set(targetChunkId, id, field, presentationValue(copied));
                    } else tx.set(targetChunkId, id, field, value);
                }
                if (node.tagName === "#text") {
                    const text = PRESENTATION_TEXT_START + (node.text ?? "") + PRESENTATION_TEXT_END, op = tx.insert(targetChunkId, 0, text);
                    tx.set(targetChunkId, id, "textStart", presentationValue(op.opId));
                    tx.set(targetChunkId, id, "textEnd", presentationValue(presentationItem(op.opId, text.length - 1)));
                    for (const mark of source.projection.marks) {
                        const from = Math.max(node.from ?? 0, mark.from), to = Math.min(node.to ?? 0, mark.to);
                        if (to > from) tx.op(targetChunkId, { kind: "mark", start: presentationItem(op.opId, from - node.from! + 1), end: presentationItem(op.opId, to - node.from!), key: mark.key, value: mark.value, expand: "after" });
                    }
                }
                for (const child of node.children) copy(child, id, positions.get(child.nodeId)!);
            };
            let position = target.projection.nodes.filter(n => n.parentId === target.descriptor.rootNodeId && !n.deleted).slice(-1)[0]?.position;
            const transforms = this.transforms(sourceChunkId);
            for (const root of roots) {
                position = presentationPositionBetween(position);
                copy(root, target.descriptor.rootNodeId, position);
                const geometry = transforms.geometry(root.nodeId), id = remap.get(root.nodeId)!;
                for (const [field, value] of Object.entries({ ...geometry, x: geometry.x + offset.x, y: geometry.y + offset.y })) tx.set(targetChunkId, id, field, value);
            }
            const record = (field: string, values: unknown[]): void => { if (values.length) tx.set(targetChunkId, target.descriptor.rootNodeId, "record:" + field, presentationValue([...(target.records[field] as unknown as unknown[] ?? []), ...values])); };
            record("charts", charts.map(c => ({ ...c, nodeId: remap.get(c.nodeId)!, chartId: remap.get(c.chartId)!, dataSetId: remap.get(c.dataSetId)!, ...(c.titleNodeId ? { titleNodeId: remap.get(c.titleNodeId) } : {}) })));
            const dataIds = new Set(charts.map(c => c.dataSetId));
            record("dataSets", ((source.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"]).filter(d => dataIds.has(d.dataSetId)).map(d => ({ ...d, dataSetId: remap.get(d.dataSetId)! })));
            record("hyperlinks", ((source.records.hyperlinks ?? []) as unknown as PresentationMetadata["hyperlinks"]).filter(l => remap.has(l.nodeId)).map(l => ({ ...l, nodeId: remap.get(l.nodeId)! })));
            if (options.removeSources) for (const root of roots) tx.deleted(sourceChunkId, root.nodeId, true);
            return roots.map(root => remap.get(root.nodeId)!);
        });
    }
    duplicateSlide(chunkId: string): Promise<string> {
        return this.edit(async (tx) => {
            const source = await this.ensure(chunkId), id = this.id("slide"), nextId = `slide.${id}`, rootId = this.id("slide-root"), slides = this.getSlides(), at = slides.findIndex(s => s.chunkId === chunkId), descriptor: SlideChunkDescriptor = { ...source.descriptor, commentCount: 0, ...(this.branch() !== "main" ? { deleted: true } : {}), chunkId: nextId, slideId: id, rootNodeId: rootId, position: presentationPositionBetween(source.descriptor.position, slides[at + 1]?.position), slide: { ...source.descriptor.slide, slideId: id, rootNodeId: rootId } };
            await this.register(descriptor);
            const remap = new Map([...source.nodes.keys()].map(nodeId => [nodeId, nodeId === source.descriptor.rootNodeId ? rootId : this.id("copy")]));
            for (const record of (source.records.charts ?? []) as unknown as PresentationMetadata["charts"]) {
                remap.set(record.chartId, this.id("chart"));
                remap.set(record.dataSetId, this.id("chart-data"));
            }
            for (const story of (source.records.stories ?? []) as unknown as PresentationMetadata["stories"])
                remap.set(story.storyId, this.id("story"));
            const rewrite = (field: string, value: KernelValue): KernelValue => {
                if (field === "record:charts")
                    return presentationValue((value as unknown as PresentationMetadata["charts"]).map(chart => ({ ...chart, nodeId: remap.get(chart.nodeId)!, chartId: remap.get(chart.chartId)!, dataSetId: remap.get(chart.dataSetId)!, ...(chart.titleNodeId ? { titleNodeId: remap.get(chart.titleNodeId)! } : {}) })));
                if (field === "record:dataSets")
                    return presentationValue((value as unknown as PresentationMetadata["dataSets"]).map(data => ({ ...data, dataSetId: remap.get(data.dataSetId) ?? data.dataSetId })));
                if (field === "record:stories")
                    return presentationValue((value as unknown as PresentationMetadata["stories"]).filter(story => story.kind !== "comment").map(story => ({ ...story, storyId: remap.get(story.storyId)!, rootNodeId: remap.get(story.rootNodeId)!, slideId: id, ...(story.kind === "notes" && story.bodyNodeId ? { bodyNodeId: remap.get(story.bodyNodeId)! } : {}) })));
                if (field === "record:comments")
                    return [];
                if (field === "record:hyperlinks")
                    return presentationValue((value as unknown as PresentationMetadata["hyperlinks"]).map(link => ({ ...link, nodeId: remap.get(link.nodeId)!, ...(link.slideId === source.descriptor.slideId ? { slideId: id } : {}) })));
                if (field === "record:nativePreview") return presentationValue((value as unknown as NonNullable<PresentationMetadata["nativePreview"]>).map(ref => ({ ...ref, ownerId: remap.get(ref.ownerId) ?? (ref.ownerId === source.descriptor.slideId ? id : ref.ownerId) })));
                if (field === "record:nativeResiduals")
                    return presentationValue((value as unknown as import("./types.js").PresentationNativeResidual[]).map(ref => ({ ...ref, ownerId: remap.get(ref.ownerId) ?? (ref.ownerId === source.descriptor.slideId ? id : ref.ownerId) })));
                return value;
            };
            const copy = (node: SlideNodeView, parentId: string | null): void => { const nodeId = remap.get(node.nodeId)!; tx.create(nextId, nodeId, parentId, source.projection.nodes.find(n => n.nodeId === node.nodeId)!.position, node.tagName); for (const [field, value] of Object.entries(node.properties)) {
                if (["tagName", "sourceIdentity", "textStart", "textEnd", "slide", "slidePosition"].includes(field) || field.startsWith("annotation:") || field.startsWith("nativeAnnotation:"))
                    continue;
                if (field === "attr:data-node-id")
                    tx.set(nextId, nodeId, field, nodeId);
                else if (field === "object") {
                    const object = value as unknown as PresentationObject;
                    tx.set(nextId, nodeId, field, presentationValue({ ...object, nodeId, ...(object.kind === "chart" ? { chartId: remap.get(object.chartId)! } : {}), ...(object.kind === "connector" ? { ...(object.startNodeId ? { startNodeId: remap.get(object.startNodeId) ?? object.startNodeId } : {}), ...(object.endNodeId ? { endNodeId: remap.get(object.endNodeId) ?? object.endNodeId } : {}) } : {}) }));
                }
                else if (field.startsWith("record:"))
                    tx.set(nextId, nodeId, field, rewrite(field, value));
                else
                    tx.set(nextId, nodeId, field, value);
            } if (node.tagName === "#text") {
                const text = PRESENTATION_TEXT_START + (node.text ?? "") + PRESENTATION_TEXT_END, op = tx.insert(nextId, 0, text);
                tx.set(nextId, nodeId, "textStart", presentationValue(op.opId));
                tx.set(nextId, nodeId, "textEnd", presentationValue(presentationItem(op.opId, text.length - 1)));
                for (const mark of source.projection.marks) { const from = Math.max(node.from ?? 0, mark.from), to = Math.min(node.to ?? 0, mark.to); if (to > from) tx.op(nextId, { kind: "mark", start: presentationItem(op.opId, from - node.from! + 1), end: presentationItem(op.opId, to - node.from!), key: mark.key, value: mark.value, expand: "after" }); }
            } for (const child of node.children)
                copy(child, nodeId); };
            for (const root of source.roots)
                if (!((source.records.stories ?? []) as unknown as PresentationMetadata["stories"]).some(story => story.kind === "comment" && story.rootNodeId === root.nodeId))
                    copy(root, null);
            tx.set(nextId, rootId, "slide", presentationValue(descriptor));
            tx.set(nextId, rootId, "slidePosition", descriptor.position);
            return nextId;
        });
    }
    private compensate(source: History[], destination: History[]): Promise<boolean> { return this.enqueue(async () => { const entry = source.pop(); if (!entry)
        return false; await this.ensureChunksLoaded(entry.chunks); const tx = new SlideTransaction(this, { branchId: entry.branch }); for (const { chunkId, payload } of entry.inverse) {
        if (payload.kind === "map-set")
            tx.set(chunkId, payload.nodeId, payload.key, payload.value);
        else if (payload.kind === "map-delete")
            tx.remove(chunkId, payload.nodeId, payload.key);
        else if (payload.kind === "tree-delete")
            tx.deleted(chunkId, payload.nodeId, payload.deleted);
        else if (payload.kind === "tree-move")
            tx.move(chunkId, payload.nodeId, payload.parentId, payload.position);
        else if (payload.kind === "text-delete")
            tx.delete(chunkId, payload.spans);
        else if (payload.kind === "text-restore")
            tx.op(chunkId, payload, { kind: "text-delete", spans: payload.spans });
        else if (payload.kind === "mark") {
            const index = this.loadedChunk(chunkId).index, from = index.locate(payload.start), to = index.locate(payload.end);
            if (from && to && to.offset >= from.offset)
                tx.mark(chunkId, from.offset, to.offset + 1, payload.key, payload.value);
        }
    } await this.finish(await this.client.applyLocalOps(tx.operations)); destination.push({ chunks: entry.chunks, branch: entry.branch, inverse: tx.inverse }); return true; }); }
    undo(): Promise<boolean> { return this.compensate(this.undoStack, this.redoStack); }
    redo(): Promise<boolean> { return this.compensate(this.redoStack, this.undoStack); }
    private manage(kind: "acceptBranch" | "rejectBranch" | "acceptHunk" | "rejectHunk", branchId: `sug:${string}`, hunkId?: string): Promise<void> {
        return this.enqueue(async () => {
            await this.ensureChunksLoaded([...(this.branches.get(branchId) ?? [])]);
            const hunks = [...this.loaded.values()].flatMap(c => c.projection.suggestions), accept = kind === "acceptBranch" || kind === "acceptHunk";
            const group = hunkId ? hunks.find(h => h.branchId === branchId && h.operation.payload.kind === "map-set" && h.operation.payload.key.startsWith("presentation-command:") && Array.isArray(h.operation.payload.value) && h.operation.payload.value.includes(hunkId)) : undefined;
            let result: KernelApplyResult;
            if (group && group.operation.payload.kind === "map-set" && Array.isArray(group.operation.payload.value)) {
                const selected = new Set([...group.operation.payload.value as string[], group.hunkId]), byId = new Map(hunks.map(h => [h.hunkId, h])), candidate = createDocumentKernel({ actorId: this.options.actorId, actorKind: this.options.actorKind ?? "human", allowDirectCommit: this.options.allowDirectCommit ?? false, initialSequence: this.sequence, initialClock: this.clock });
                for (const chunkId of new Set(hunks.filter(h => selected.has(h.hunkId)).map(h => h.chunkId))) {
                    const snapshot = decodeChunkSnapshot(await this.client.exportChunkSnapshot(chunkId));
                    candidate.loadChunk({ ...snapshot, operations: snapshot.operations.filter(op => op.branchId !== branchId || selected.has(key(op.opId)) || byId.get(key(op.opId))?.status !== "pending") });
                }
                result = await this.client.applyLocalOps(candidate.manageSuggestionBranch({ kind: accept ? "acceptBranch" : "rejectBranch", branchId }).operations);
            }
            else
                result = await this.client.manageSuggestionBranch(hunkId ? { kind: kind as "acceptHunk" | "rejectHunk", branchId, hunkId } : { kind: kind as "acceptBranch" | "rejectBranch", branchId });
            this.observe(result.operations);
            const aliases: OpEnvelope[] = [];
            for (const op of result.operations)
                if (op.payload.kind === "suggestion-status" && op.payload.status === "accepted") {
                    const maps = (op.payload.acceptedOps ?? []).flatMap(a => { const original = hunks.find(h => h.hunkId === a.hunkId)?.operation; return original?.payload.kind === "text-insert" ? [{ hunkId: a.hunkId, source: original.opId, target: a.opId, length: original.payload.text.length, clock: op.clock, decision: op.opId }] : []; });
                    if (maps.length)
                        aliases.push(this.allocate(op.chunkId, { kind: "map-set", nodeId: this.loadedChunk(op.chunkId).view.descriptor.rootNodeId, key: `presentation-item-alias:${key(op.opId)}`, value: presentationValue(maps) }, { branchId: "main" }));
                }
            if (aliases.length) {
                const extra = await this.client.applyLocalOps(aliases);
                await this.finish({ applied: result.applied + extra.applied, changedChunkIds: [...new Set([...result.changedChunkIds, ...extra.changedChunkIds])], operations: [...result.operations, ...extra.operations], versionVector: extra.versionVector });
            }
            else
                await this.finish(result);
        });
    }
    acceptBranch(branchId: `sug:${string}`): Promise<void> { return this.manage("acceptBranch", branchId); }
    rejectBranch(branchId: `sug:${string}`): Promise<void> { return this.manage("rejectBranch", branchId); }
    acceptHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.manage("acceptHunk", branchId, hunkId); }
    rejectHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.manage("rejectHunk", branchId, hunkId); }
    revertAgentRun(agentRunId: string): Promise<void> { return this.enqueue(async () => { await this.ensureChunksLoaded([...(this.runs.get(agentRunId) ?? [])]); await this.finish(await this.client.revertAgentRun(agentRunId)); }); }
    async connect(): Promise<void> { this.ready(); if (!this.options.transport || this.connected)
        return; await this.options.transport.connect(this.manifest.documentId); this.connected = true; this.options.transport.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: this.history.vector() })); }
    disconnect(): void { this.connected = false; this.options.transport?.disconnect(); }
    sendPresence(presence: Omit<ActorPresence, "actorId" | "actorKind">): void { this.ready(); this.options.transport?.sendPresence({ ...presence, actorId: this.options.actorId, actorKind: this.options.actorKind ?? "human" }); }
    getPresence(): readonly ActorPresence[] { return [...this.peers.values()]; }
    private async receive(bytes: Uint8Array): Promise<void> {
        const frame = decodeSyncFrame(bytes);
        if (frame.kind === "stateVector") {
            if (!this.connected)
                return;
            const missing = new Map(this.history.missing(frame.versionVector).map(op => [key(op.opId), op]));
            if (this.history.needsStore(frame.versionVector, this.manifest.allocationHighWater?.actors ?? this.manifest.versionVector))
                for (const id of Object.keys(this.manifest.chunkIndex)) {
                    const stored = await this.store.readChunk(id), snapshot = stored.snapshot ? decodeChunkSnapshot(stored.snapshot) : undefined;
                    for (const op of [...snapshot?.operations ?? [], ...stored.opLog?.length ? decodeOpLogFrame(stored.opLog) : []]) {
                        this.history.observe(op);
                        this.observe([op]);
                        if (!imported(op) && opEnd(op) > vectorSeq(frame.versionVector, op.opId.actor))
                            missing.set(key(op.opId), op);
                    }
                }
            const delta = [...missing.values()];
            this.broadcast(delta);
            const local = this.history.vector();
            if (Object.entries(frame.versionVector).some(([actor, seq]) => seq > vectorSeq(local, actor)))
                this.options.transport?.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: local }));
            return;
        }
        if (frame.kind === "presence") {
            this.peers.set(frame.presence.actorId, frame.presence);
            return;
        }
        if (frame.kind !== "opBatch")
            return;
        const operations = frame.operations.filter(op => !this.history.contains(op));
        const unknown = [...new Set(operations.filter(op => !Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, op.chunkId)).map(op => op.chunkId))];
        for (const op of operations) {
            const p = op.payload;
            if ((p.kind === "tree-create" || p.kind === "tree-move") && !presentationPositionValid(p.position))
                fail("Invalid remote fractional order.");
            if (p.kind === "mark")
                normalizeCss(slideMarkStyle(p.key, p.value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
            if (p.kind === "map-set" && p.key.startsWith("attr:")) {
                const field = p.key.slice(5);
                if (field === "style")
                    normalizeCss(String(p.value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
                if (/^on/i.test(field) || ["href", "srcdoc"].includes(field) || field === "src" && (typeof p.value !== "string" || !p.value.startsWith("assets/") || p.value.includes("..")))
                    fail("Unsafe remote source attribute.");
            }
            if (p.kind === "map-set" && p.key === "tagName" && (typeof p.value !== "string" || !["div", "p", "span", "section", "table", "tbody", "thead", "tfoot", "tr", "td", "th", "img", "br", "col", "colgroup", "#text"].includes(p.value)))
                fail("Unsafe remote element name.");
            if (p.kind === "map-set" && p.key === "slidePosition" && !presentationPositionValid(p.value))
                fail("Invalid remote slide order.");
        }
        for (const id of unknown) {
            const value = operations.find(op => op.chunkId === id && op.payload.kind === "map-set" && op.payload.key === "slide"), descriptor = value?.payload.kind === "map-set" ? value.payload.value as unknown as SlideChunkDescriptor : fail("A new remote slide needs a descriptor.");
            if (descriptor.chunkId !== id)
                fail("Remote slide descriptor identity mismatch.");
            validatePresentationSharedData({ ...this.styles.presentation, slides: [...this.styles.presentation.slides, descriptor] });
            const candidate = createDocumentKernel({ actorId: "presentation-validation", allowDirectCommit: this.options.allowDirectCommit ?? false });
            candidate.applyRemoteOps(operations.filter(op => op.chunkId === id));
            const projected = candidate.projectChunk(id, value!.branchId);
            if (!projected.nodes.some(n => n.nodeId === descriptor.rootNodeId && n.parentId === null) || projected.properties[descriptor.rootNodeId]?.["attr:data-office-kind"] !== "slide")
                fail("A remote slide needs a valid root.");
        }
        this.observe(operations);
        for (const id of new Set(operations.filter(op => !this.manifest.chunkIndex[op.chunkId]).map(op => op.chunkId))) {
            const descriptor = operations.find(op => op.chunkId === id && op.payload.kind === "map-set" && op.payload.key === "slide");
            if (!descriptor || descriptor.payload.kind !== "map-set")
                fail("A new remote slide needs its descriptor in the same batch.");
            await this.register(((descriptor ?? fail("Missing slide descriptor.")).payload as {
                value: KernelValue;
            }).value as unknown as SlideChunkDescriptor, false);
        }
        for (const id of new Set(operations.map(op => op.chunkId)))
            if (this.pending.has(id))
                await this.pending.get(id);
        const hot = operations.filter(op => this.loaded.has(op.chunkId)), cold = operations.filter(op => !this.loaded.has(op.chunkId));
        if (cold.length)
            await this.persist(cold);
        if (hot.length)
            await this.finish(await this.client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: hot })), false);
    }
    async idle(): Promise<void> { await this.queue; if (this.syncError !== undefined)
        throw this.syncError; }
    flush(): Promise<void> {
        return this.enqueue(async () => {
            this.ready();
            for (const id of this.loaded.keys()) {
                const bytes = await this.client.exportChunkSnapshot(id);
                await this.store.commitChunkSnapshot(id, bytes, this.clock);
            }
            const slides = this.styles.presentation.slides.map(s => this.loaded.get(s.chunkId)?.view.descriptor ?? s), assets = { ...this.styles.presentation.assets };
            for (const { view } of this.loaded.values())
                for (const node of view.nodes.values())
                    if (node.properties.asset) {
                        const ref = node.properties.asset as unknown as PresentationCasReference;
                        assets[ref.path] = ref;
                    }
            this.styles = setPresentationStyles(this.styles.tokens, this.styles.themeCss, { ...this.styles.presentation, slides, assets, collaboration: { branchChunks: Object.fromEntries([...this.branches].map(([id, chunks]) => [id, [...chunks]])), agentRunChunks: Object.fromEntries([...this.runs].map(([id, chunks]) => [id, [...chunks]])) } });
            await this.store.writeStyles(this.styles.tokens, this.styles.themeCss);
            this.collaborationDirty = false;
            const latest = decodeChunkManifest(await this.store.readManifest());
            await this.store.writeManifest(encodeChunkManifest({ ...latest, outline: this.getSlides().map((s, i) => ({ nodeId: s.rootNodeId, chunkId: s.chunkId, title: s.slide.name ?? `Slide ${i + 1}`, level: 0 })) }));
            this.manifest = decodeChunkManifest(await this.store.readManifest());
        });
    }
    async dispose(): Promise<void> { if (this.disposed)
        return; let failure: unknown; try {
        await this.idle();
    }
    catch (error) {
        failure = error;
    } try {
        this.disconnect();
    }
    catch (error) {
        failure ??= error;
    } for (const unsubscribe of this.unsubs)
        try {
            unsubscribe();
        }
        catch (error) {
            failure ??= error;
        } try {
        await this.client.dispose();
    }
    catch (error) {
        failure ??= error;
    } try {
        this.assetCache.dispose();
    }
    catch (error) {
        failure ??= error;
    } this.loaded.clear(); this.pending.clear(); this.history.clear(); this.branches.clear(); this.runs.clear(); this.peers.clear(); this.catalogClocks.clear(); this.listeners.clear(); this.undoStack.length = 0; this.redoStack.length = 0; this.unsubs.length = 0; this.disposed = true; if (failure !== undefined)
        throw failure; }
}
/** Validate containers before CAS upload, without hash calls or browser codecs. */
export function validatePresentationMedia(bytes: Uint8Array, mimeType: string): void {
    if (!(bytes instanceof Uint8Array) || !bytes.length)
        fail("Media bytes are empty.");
    if (["image/png", "image/jpeg", "image/webp"].includes(mimeType)) {
        validateAssetFormat({ path: "assets/upload", mimeType, sha256: "0".repeat(64) }, bytes);
        return;
    }
    const signature = (offset: number, values: readonly number[]): boolean => values.every((value, i) => bytes[offset + i] === value), view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if ((mimeType === "video/mp4" || mimeType === "audio/mp4") && bytes.length >= 16 && signature(4, [102, 116, 121, 112]) && view.getUint32(0) >= 16 && view.getUint32(0) <= bytes.length)
        return;
    if ((mimeType === "video/webm" || mimeType === "audio/webm") && bytes.length >= 8 && signature(0, [26, 69, 223, 163]))
        return;
    if (mimeType === "audio/wav" && bytes.length >= 44 && signature(0, [82, 73, 70, 70]) && signature(8, [87, 65, 86, 69]) && view.getUint32(4, true) === bytes.length - 8) {
        let offset = 12, format = false, data = false;
        while (offset + 8 <= bytes.length) {
            const length = view.getUint32(offset + 4, true), end = offset + 8 + length;
            if (end > bytes.length)
                fail("A WAV chunk exceeds its container.");
            if (signature(offset, [102, 109, 116, 32])) {
                if (length < 16 || !view.getUint16(offset + 10, true) || !view.getUint32(offset + 12, true) || !view.getUint16(offset + 20, true))
                    fail("Invalid WAV format parameters.");
                format = true;
            }
            if (signature(offset, [100, 97, 116, 97]))
                data = true;
            offset = end + (length & 1);
        }
        if (format && data && offset === bytes.length)
            return;
    }
    if (mimeType === "audio/mpeg" && bytes.length >= 10 && (signature(0, [73, 68, 51]) || bytes[0] === 255 && ((bytes[1] ?? 0) & 224) === 224))
        return;
    throw new DocumentError("UnsupportedFeature", "The media container is invalid or unsupported.");
}
export function createPresentationKernelSession(options: PresentationKernelSessionOptions): PresentationKernelSession { return new PresentationKernelSession(options); }
