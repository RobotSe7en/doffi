import { parseSlideTransition, type PresentationSlideTransition } from "./schema.js";
import { objectCaptures, prepareObjectTransfer } from "./object-transfer.js";
import type { PresentationTextRun } from "./clipboard.js";
import * as paint from "./object-editing.js";
import { checkDefinitionVersion, definitionKey, presentationDefinitionVersion, applyDefinition, definitionAffects, definitionPrefix, parseDefinition, projectDefinitions } from "./definitions.js";
import type { PresentationDefinitionEdit } from "./definitions.js";
import { ReviewIndex } from "../kernel/review-index.js";
import { compareOperations, itemKey } from "../kernel/fugue-text.js";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import { inverse, multiply, point, presentationTransforms } from "./geometry-transforms.js";
import type { PresentationGeometry } from "../contracts/presentation.js";
import type { DocumentNode } from "../runtime.js";
import { isValidCssPropertyValue, normalizeCss, removeInlineStyle, setInlineStyles } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { SourceStyleResolver } from "../document/source-css.js";
import type { SourceStyleNode } from "../document/source-css.js";
import { isTextBoundary } from "../document/text.js";
import { validateAssetFormat } from "../document/assets.js";
import { AssetCacheManager } from "../chunk-package/asset-cache.js";
import type { CachedAsset } from "../chunk-package/asset-cache.js";
import { inspectSlideSnapshot, projectedSlideIdentity, validateSlidePayload } from "./remote-slide.js";
import { observeSnapshot, respondToStateVector } from "../chunk-package/snapshot-sync.js";
import { readIndexedChunk } from "../chunk-package/memory-store.js";
import { BoundedSyncHistory, opEnd, vectorSeq } from "../chunk-package/sync-history.js";
import { decodeChunkManifest, decodeOpLogFrame, encodeChunkManifest, encodeChunkSnapshot, encodeOpLogFrame } from "../chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../chunk-package/sync-codec.js";
import type { ChunkManifest } from "../chunk-package/schema.js";
import { createKernelClient } from "../worker/kernel-worker-client.js";
import type { KernelClient, KernelClientOptions } from "../worker/kernel-worker-client.js";
import type { ActorPresence, BranchId, CompactionStats, KernelChunkSnapshot, VersionVector, ChunkProjectionSnapshot, ItemId, ItemRangeAnchor, ItemSpan, KernelActorOptions, KernelApplyResult, KernelMarkKey, KernelOpOptions, KernelOpPayload, KernelValue, OpEnvelope, SyncTransport, SuggestionHunk } from "../kernel/types.js";
import type { PresentationMetadata, PresentationObject } from "../contracts/presentation.js";
import { presentationPositionBetween, validatePresentationSharedData } from "./schema.js";
import { presentationStore, readPresentationBase, setPresentationStyles } from "./storage.js";
import { projectSlideChunk, SlideTextIndex, slideMarkStyle, slideMarksStyle } from "./slide-projection.js";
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
    readonly allowDefinitionEdits?: boolean;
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
    | { readonly kind: "replaceText"; readonly target: PresentationNodeTarget; readonly from: number; readonly to: number; readonly text: string; readonly format?: PresentationTextFormat; readonly paragraphNodeId?: string; readonly runs?: readonly PresentationTextRun[] }
    | { readonly kind: "clearTextFormat"; readonly target: PresentationNodeTarget; readonly from: number; readonly to: number }
    | { readonly kind: "splitParagraph"; readonly target: PresentationNodeTarget; readonly offset: number; readonly paragraphIndex?: number; readonly to?: number }
    | { readonly kind: "mergeParagraphs"; readonly target: PresentationNodeTarget; readonly paragraphIndex: number }
    | { readonly kind: "setParagraphProperties"; readonly target: PresentationNodeTarget; readonly paragraphIndices: readonly number[] | "all"; readonly properties: PresentationParagraphProperties }
    | { readonly kind: "setParagraphList"; readonly target: PresentationNodeTarget; readonly paragraphIndices: readonly number[] | "all"; readonly listKind: "none" | "bullet" | "number"; readonly level?: number; readonly listOptions?: paint.PresentationListOptions }
    | { readonly kind: "setTextBoxProperties"; readonly target: PresentationNodeTarget; readonly changes: PresentationTextBoxProperties }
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
    readonly strike?: boolean | null;
    readonly underlineStyle?: "none" | "solid" | "double" | "dotted" | "dashed" | null;
    readonly verticalAlign?: "baseline" | "super" | "sub" | null;
    readonly fontVariant?: "normal" | "small-caps" | null;
    readonly textTransform?: "none" | "uppercase" | null;
    readonly letterSpacing?: number | null;
    readonly color?: string | null;
    readonly fontSize?: number | string | null;
    readonly ascii?: string | null;
    readonly hAnsi?: string | null;
    readonly eastAsia?: string | null;
    readonly cs?: string | null;
}
export interface PresentationParagraphProperties {
    readonly textAlign?: "left" | "center" | "right" | "justify" | null;
    readonly lineHeight?: number | null;
    readonly marginTop?: number | null;
    readonly marginBottom?: number | null;
    readonly marginLeft?: number | null;
    readonly textIndent?: number | null;
}
export interface PresentationTextBoxProperties {
    readonly autoFit?: "none" | "normal" | "shape" | null;
    readonly wrap?: boolean | null;
    readonly direction?: "horizontal" | "vertical" | "vertical270" | null;
    readonly columns?: number | null;
    readonly columnSpacing?: number | null;
    readonly anchor?: "t" | "ctr" | "b" | null;
}
interface Loaded {
    /** Stays unchanged for plain native typing. */
    formatRevision: number;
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
function validatePresentationTextFormat(format: PresentationTextFormat): void {
    if (!format || typeof format !== "object" || Array.isArray(format)) fail("Invalid text format.");
    for (const [field, value] of Object.entries(format)) {
            if (value === undefined || !["bold", "italic", "underline", "strike", "underlineStyle", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs"].includes(field)) fail("Unknown or missing text format.");
            if (value !== null) {
                if (["bold", "italic", "underline", "strike"].includes(field) && typeof value !== "boolean") fail("Invalid text format flag.");
                if (field === "underlineStyle" && !["none", "solid", "double", "dotted", "dashed"].includes(String(value)) || field === "verticalAlign" && !["baseline", "super", "sub"].includes(String(value)) || field === "fontVariant" && !["normal", "small-caps"].includes(String(value)) || field === "textTransform" && !["none", "uppercase"].includes(String(value))) fail("Invalid text format value.");
                if (field === "letterSpacing" && (typeof value !== "number" || !Number.isFinite(value) || Math.abs(value) > 1000 || Math.abs(value * 10 - Math.round(value * 10)) > 1e-8)) fail("Character spacing must be -1000..1000 pt in 0.1 pt steps.");
                if (field === "fontSize") { const size = typeof value === "string" && /^(?:\d+(?:\.\d*)?|\.\d+)(?:pt)?$/.test(value) ? parseFloat(value) : value; if (typeof size !== "number" || !Number.isFinite(size) || size < 1 || size > 4000 || Math.abs(size * 10 - Math.round(size * 10)) > 1e-8) fail("Font size must be 1..4000 pt in 0.1 pt steps."); }
                if (["ascii", "hAnsi", "eastAsia", "cs", "color"].includes(field) && (typeof value !== "string" || !value.trim() || /[;{}!]|url\(/i.test(value))) fail("Invalid text font or color.");
            }
            normalizeCss(slideMarkStyle(field, value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
    }
}
const imported = (op: OpEnvelope): boolean => op.actorKind === "system" && op.opId.actor.startsWith("presentation-import:");
const key = itemKey;
function nodeKey(chunkId: string, nodeId: string): string {
    return chunkId.length + ":" + chunkId + nodeId.length + ":" + nodeId;
}
// A new page owns its entire chunk, including any copied notes roots.
// Definitions affect other pages even when their owner is tombstoned.
function needsInverse(newSlides: ReadonlySet<string>, chunkId: string, p: KernelOpPayload): boolean {
    return !newSlides.has(chunkId) || (p.kind === "tree-create" && p.parentId === null) ||
        ((p.kind === "map-set" || p.kind === "map-delete") && p.key.startsWith(definitionPrefix));
}
class SlideTransaction {
    readonly newSlides = new Set<string>();
    readonly operations: OpEnvelope[] = [];
    readonly inverse: Inverse[] = [];
    private readonly registers = new Map<string, KernelValue | undefined>();
    private readonly insertions = new Map<string, OpEnvelope>();
    private readonly locations = new Map<string, { parentId: string | null; position: string }>();
    constructor(readonly session: PresentationKernelSession, readonly options: KernelOpOptions = {}) { }
    op(chunkId: string, payload: KernelOpPayload, inverse?: KernelOpPayload): OpEnvelope { const op = this.session.allocate(chunkId, payload, this.options); this.operations.push(op); if (inverse)
        this.inverse.unshift({ chunkId, payload: inverse }); return op; }
    set(chunkId: string, nodeId: string, field: string, value: KernelValue): void {
        const payload = { kind: "map-set", nodeId, key: field, value } as const;
        if (!needsInverse(this.newSlides, chunkId, payload)) {
            this.op(chunkId, payload);
            return;
        }
        const id = nodeKey(chunkId, nodeId) + field;
        const previous = this.registers.has(id) ? this.registers.get(id) : this.session.loadedChunk(chunkId).projection.properties[nodeId]?.[field];
        this.registers.set(id, value);
        this.op(chunkId, payload, previous === undefined ? { kind: "map-delete", nodeId, key: field } : { ...payload, value: previous });
    }
    remove(chunkId: string, nodeId: string, field: string): void {
        const id = nodeKey(chunkId, nodeId) + field, previous = this.registers.has(id) ? this.registers.get(id) : this.session.loadedChunk(chunkId).projection.properties[nodeId]?.[field];
        this.registers.set(id, undefined);
        if (previous !== undefined) this.op(chunkId, { kind: "map-delete", nodeId, key: field }, { kind: "map-set", nodeId, key: field, value: previous });
    }
    create(chunkId: string, nodeId: string, parentId: string | null, position: string, tagName: string): void {
        this.locations.set(nodeKey(chunkId, nodeId), { parentId, position });
        const payload = { kind: "tree-create", nodeId, parentId, position, nodeKind: tagName === "#text" ? "text" : "element" } as const;
        this.op(chunkId, payload, needsInverse(this.newSlides, chunkId, payload) ? { kind: "tree-delete", nodeId, deleted: true } : undefined);
        this.set(chunkId, nodeId, "tagName", tagName);
        this.set(chunkId, nodeId, "sourceIdentity", tagName !== "#text");
        if (tagName !== "#text") this.set(chunkId, nodeId, "attr:data-node-id", nodeId);
    }
    deleted(chunkId: string, nodeId: string, deleted: boolean): void { const old = this.session.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === nodeId)?.deleted ?? false; this.op(chunkId, { kind: "tree-delete", nodeId, deleted }, { kind: "tree-delete", nodeId, deleted: old }); }
    move(chunkId: string, nodeId: string, parentId: string | null, position: string): void { const id = nodeKey(chunkId, nodeId), old = this.locations.get(id) ?? this.session.loadedChunk(chunkId).projection.nodes.find(n => n.nodeId === nodeId) ?? fail("Unknown object."); this.locations.set(id, { parentId, position }); this.op(chunkId, { kind: "tree-move", nodeId, parentId, position }, { kind: "tree-move", nodeId, parentId: old.parentId, position: old.position }); }
    insert(chunkId: string, from: number, text: string): OpEnvelope {
        const index = this.session.loadedChunk(chunkId).index, previous = this.insertions.get(`${chunkId}:${from}`);
        const op = this.op(chunkId, { kind: "text-insert", left: previous ? presentationItem(previous.opId, (previous.payload as { text: string }).text.length - 1) : from > 0 ? index.itemAt(from - 1) : null, right: from < index.length ? index.itemAt(from) : null, text });
        this.insertions.set(`${chunkId}:${from}`, op);
        if (needsInverse(this.newSlides, chunkId, op.payload))
            this.inverse.unshift({ chunkId, payload: { kind: "text-delete", spans: [{ start: op.opId, length: text.length }] } });
        return op;
    }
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
    private baseStyles!: PresentationStyles;
    private readonly definitionListeners = new Set<(affects: (chunkId: string) => boolean) => void>();
    private readonly loaded = new Map<string, Loaded>();
    private readonly pending = new Map<string, Promise<SlideChunkView>>();
    private readonly compactedChunks = new Set<string>();
    private readonly syncing = new Map<string, Promise<void>>();
    private readonly dirtySnapshotChunks = new Set<string>();
    private stylesDirty = false;
    private outlineDirty = false;
    private readonly readPins = new Map<() => ReadonlySet<string>, (id: string) => boolean>();
    private readonly releasing = new Map<string, Promise<boolean>>();
    private releaseCandidates: Set<string> | undefined;
    private readonly pendingDefinitions = new Map<string, Map<string, OpEnvelope>>();
    private readonly catalogClocks = new Map<string, OpEnvelope>();
    private readonly history = new BoundedSyncHistory(imported);
    get canUndo(): boolean { return this.undoStack.length > 0; }
    get canRedo(): boolean { return this.redoStack.length > 0; }
    private readonly undoStack: History[] = [];
    private readonly redoStack: History[] = [];
    private readonly reviews = new ReviewIndex("presentation-command:");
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
    private applyLocalOperations(operations: readonly OpEnvelope[]): Promise<KernelApplyResult> {
        for (const op of operations) if (op.payload.kind === "mark") slideMarkStyle(op.payload.key, op.payload.value);
        return this.client.applyLocalOps(operations);
    }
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
        this.baseStyles = readPresentationBase(shared.tokens, shared.themeCss);
        this.styles = projectDefinitions(this.baseStyles);
        for (const descriptor of this.styles.presentation.slides)
            if (!this.manifest.chunkIndex[descriptor.chunkId])
                fail("The slide index references a missing chunk.");
        for (const [id, op] of Object.entries(this.styles.presentation.catalogOperations ?? {}))
            this.catalogClocks.set(id, op);
        this.history.seed(this.manifest.versionVector, this.styles.presentation.slides.map(s => `presentation-import:${s.chunkId}`));
        this.sequence = Math.max(this.options.initialSequence ?? 0, this.manifest.versionVector[this.options.actorId] ?? 0, this.manifest.allocationHighWater?.actors[this.options.actorId] ?? 0);
        this.clock = Math.max(this.options.initialClock ?? 0, this.manifest.allocationHighWater?.clock ?? 0, ...Object.values(this.manifest.chunkIndex).map(c => c.compactedClock ?? 0));
        this.reviews.seed(this.styles.presentation.collaboration?.pendingHunks);
        for (const [id, chunks] of Object.entries(this.styles.presentation.collaboration?.branchChunks ?? {}))
            this.branches.set(id, new Set(chunks));
        for (const [id, chunks] of Object.entries(this.styles.presentation.collaboration?.agentRunChunks ?? {}))
            this.runs.set(id, new Set(chunks));
        await this.client.openPackage(bytes);
        this.opened = true;
        const first = options.initialChunkIds ? undefined : this.getSlides()[0], views = await this.ensureChunksLoaded(options.initialChunkIds ?? (first ? [first.chunkId] : []));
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
    loadedChunk(chunkId: string): Loaded { this.releaseCandidates?.delete(chunkId); return this.loaded.get(chunkId) ?? fail("The slide has not been loaded."); }
    onChange(listener: (chunkIds: readonly string[]) => void): () => void { this.listeners.add(listener); return () => { this.listeners.delete(listener); }; }
    allocate(chunkId: string, payload: KernelOpPayload, options: KernelOpOptions = {}): OpEnvelope { const run = options.agentRunId ?? this.options.agentRunId ?? (this.options.actorKind === "agent" ? this.options.actorId : undefined); const op: OpEnvelope = { opId: { actor: this.options.actorId, seq: ++this.sequence }, clock: ++this.clock, chunkId, branchId: options.branchId ?? this.branch(), actorKind: this.options.actorKind ?? "human", ...(run ? { agentRunId: run } : {}), payload }; this.sequence += (payload.kind === "text-insert" ? payload.text.length : 1) - 1; return op; }
    private observe(operations: readonly OpEnvelope[]): void { for (const op of operations) {
        const { payload } = op;
        if (payload.kind === "suggestion-status" || op.branchId !== "main" && !this.reviews.has(itemKey(op.opId)))
            this.stylesDirty = true;
        if (payload.kind === "map-set" || payload.kind === "map-delete") {
            if (payload.key.startsWith(definitionPrefix)) this.stylesDirty = true;
            if (payload.key === "slide" || payload.key === "slidePosition") this.stylesDirty = this.outlineDirty = true;
        } else if ((payload.kind === "tree-create" || payload.kind === "tree-delete") &&
            this.styles.presentation.slides.some(s => s.chunkId === op.chunkId && s.rootNodeId === payload.nodeId))
            this.stylesDirty = this.outlineDirty = true;
        this.reviews.observe(op);
        this.observeDefinition(op);
        if (payload.kind === "mark" || payload.kind === "tree-delete" || payload.kind === "tree-move" ||
            ((payload.kind === "map-set" || payload.kind === "map-delete") &&
                (payload.key === "attr:class" || payload.key === "attr:style" || payload.key === "tagName"))) {
            const active = this.loaded.get(op.chunkId);
            if (active) active.formatRevision++;
        }
        this.clock = Math.max(this.clock, op.clock);
        if (op.opId.actor === this.options.actorId)
            this.sequence = Math.max(this.sequence, opEnd(op));
        if (op.branchId !== "main") {
            const chunks = this.branches.get(op.branchId) ?? new Set<string>();
            if (!chunks.has(op.chunkId)) { chunks.add(op.chunkId); this.collaborationDirty = this.stylesDirty = true; }
            this.branches.set(op.branchId, chunks);
        }
        if (op.branchId === "main" && op.actorKind === "agent" && op.agentRunId) {
            const chunks = this.runs.get(op.agentRunId) ?? new Set<string>();
            if (!chunks.has(op.chunkId)) { chunks.add(op.chunkId); this.collaborationDirty = this.stylesDirty = true; }
            this.runs.set(op.agentRunId, chunks);
        }
    } }
    private cache(projection: ChunkProjectionSnapshot): Loaded {
        for (const mark of projection.marks) slideMarkStyle(mark.key, mark.value);
        for (const hunk of projection.suggestions) if (hunk.operation.payload.kind === "mark") slideMarkStyle(hunk.operation.payload.key, hunk.operation.payload.value);
        const index = new SlideTextIndex(projection), projected = projectSlideChunk(projection, this.styles, index);
        const value = { projection, index, formatRevision: this.loaded.get(projection.chunkId)?.formatRevision ?? 0,
            view: { ...projected, descriptor: { ...projected.descriptor, commentCount: projected.annotations.length } } };
        const shared = this.baseStyles.presentation;
        if (shared.slides.find(s => s.chunkId === projection.chunkId)?.commentCount !== projected.annotations.length) this.stylesDirty = true;
        if (!this.stylesDirty) for (const node of projected.nodes.values()) {
            const ref = node.properties.asset as unknown as PresentationCasReference | undefined;
            if (ref && !shared.assets[ref.path]) { this.stylesDirty = true; break; }
        }
        this.loaded.set(projection.chunkId, value);
        return value;
    }
    protectReadChunks(collect: () => ReadonlySet<string>, isPinned = (id: string) => collect().has(id)): () => void {
        this.readPins.set(collect, isPinned);
        return () => { this.readPins.delete(collect); };
    }
    /** Only evict clean pages. A live owner can reclaim its lease while the
     * Worker acknowledgement is in flight, without an empty interim view. */
    releaseReadChunks(ids: readonly string[]): Promise<readonly string[]> {
        return this.enqueue(async () => {
            if (this.disposed || !this.client.releaseChunk || !ids.length) return [];
            const released: string[] = [], held = Array.from(this.readPins.keys(), collect => collect());
            const pinned = new Set(this.reviews.directory().map(entry => entry[2]));
            for (const [branch, chunks] of this.branches) for (const id of this.reviews.chunks(branch, chunks)) pinned.add(id);
            for (const group of this.pendingDefinitions.values()) for (const op of group.values()) pinned.add(op.chunkId);
            const reclaimed = (id: string) => {
                for (const isPinned of this.readPins.values()) if (isPinned(id)) return true;
                return false;
            };
            const candidates = this.releaseCandidates = new Set(ids);
            try {
                for (const id of candidates) {
                    if (!this.loaded.has(id) || this.pending.has(id) || this.dirtySnapshotChunks.has(id) || pinned.has(id) ||
                        held.some(set => set.has(id))) continue;
                    const release = this.client.releaseChunk(id).then(async dropped => {
                        if (!dropped) return false;
                        if (!candidates.has(id) || reclaimed(id)) {
                            await this.hydrate(id);
                            return false;
                        }
                        this.loaded.delete(id);
                        return true;
                    });
                    this.releasing.set(id, release);
                    try { if (await release) released.push(id); }
                    finally { this.releasing.delete(id); }
                }
            } finally { this.releaseCandidates = undefined; }
            return released;
        });
    }
    private async ensure(chunkId: string): Promise<SlideChunkView> {
        this.ready();
        this.releaseCandidates?.delete(chunkId);
        const syncing = this.syncing.get(chunkId);
        if (syncing) await syncing;
        const releasing = this.releasing.get(chunkId);
        if (releasing) await releasing;
        const loaded = this.loaded.get(chunkId);
        if (loaded)
            return loaded.view;
        const existing = this.pending.get(chunkId);
        if (existing)
            return existing;
        if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, chunkId))
            fail("The slide is not indexed.");
        return this.hydrate(chunkId);
    }
    private async hydrate(chunkId: string): Promise<SlideChunkView> {
        const promise = (async () => {
            const stored = await this.store.readChunk(chunkId), tail = stored.opLog?.length ? decodeOpLogFrame(stored.opLog) : [];
            if (tail.some(op => op.chunkId !== chunkId)) fail("The slide delta has another chunk identity.");
            for (const op of tail) if (op.payload.kind === "mark") slideMarkStyle(op.payload.key, op.payload.value);
            const projection = await this.client.loadChunk(chunkId, stored.snapshot ?? encodeChunkSnapshot({ formatVersion: 3, chunkId, operations: [], versionVector: {} }));
            for (const hunk of projection.suggestions) if (hunk.status === "pending") { this.reviews.observe(hunk.operation); this.observeDefinition(hunk.operation); }
            this.observe(tail);
            for (const op of tail) this.history.observe(op);
            if (tail.length) await this.client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: tail }));
            const current = tail.length || this.branch() !== "main" ? (await this.client.querySemanticSlice({ chunkIds: [chunkId], branchId: this.branch() })).chunks[0]! : projection;
            if (!stored.snapshot || tail.length) {
                this.dirtySnapshotChunks.add(chunkId);
                this.stylesDirty = this.outlineDirty = true;
            }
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
    onDefinitionsChange(listener: (affects: (chunkId: string) => boolean) => void): () => void {
        this.definitionListeners.add(listener);
        return () => { this.definitionListeners.delete(listener); };
    }
    definitionImpact(change: PresentationDefinitionEdit): readonly string[] {
        const edit = parseDefinition(change);
        return this.getSlides().filter(s => definitionAffects(edit, this.styles, s)).map(s => s.chunkId);
    }
    async setSlideImageBackground(chunkId: string, bytes: Uint8Array, mimeType: string, all = false, options: KernelOpOptions = {}): Promise<void> {
        this.assertDefinitionsAllowed();
        if (!mimeType.startsWith("image/")) fail("A background requires an image.");
        validatePresentationMedia(bytes, mimeType);
        const stored = await this.store.putAsset(bytes, mimeType);
        const path = "assets/" + stored.sha256 + "." + (mimeType === "image/jpeg" ? "jpg" : mimeType.slice(6));
        await this.edit(async tx => {
            const view = await this.ensure(chunkId), shared = this.baseStyles.presentation;
            this.stylesDirty = true;
            this.baseStyles = { ...this.baseStyles, presentation: { ...shared, assets: { ...shared.assets, [path]: { ...stored, path, mimeType } } } };
            const edit = parseDefinition({ kind: "background", ...(!all ? { chunkId } : {}), background: { kind: "image", path } });
            tx.set(chunkId, view.descriptor.rootNodeId, definitionKey(this.styles, edit, this.id("def")), presentationValue(edit));
        }, options);
    }
    setNotesPlacement(chunkId: string, changes: { readonly notesMasterId?: string | null; readonly geometry?: Pick<PresentationGeometry, "x" | "y" | "width" | "height"> }, options: KernelOpOptions = {}): Promise<void> {
        return this.edit(async tx => {
            const view = await this.ensure(chunkId), stories = (view.records.stories ?? []) as unknown as PresentationMetadata["stories"];
            const notes = stories.find(s => s.kind === "notes");
            if (!notes || notes.kind !== "notes" || !notes.bodyNodeId) throw new DocumentError("InvalidOperation", "Add notes before changing their placement.");
            if (changes.notesMasterId !== undefined) {
                const next = { ...notes };
                if (changes.notesMasterId === null) delete next.notesMasterId;
                else {
                    if (!this.styles.presentation.metadata.presentation.notesMasters.some(n => n.notesMasterId === changes.notesMasterId)) fail("Unknown notes master.");
                    next.notesMasterId = changes.notesMasterId;
                }
                tx.set(chunkId, view.descriptor.rootNodeId, "record:stories", presentationValue(stories.map(story => story === notes ? next : story)));
                const descriptor = { ...view.descriptor };
                if (changes.notesMasterId === null) delete descriptor.notesMasterId;
                else descriptor.notesMasterId = changes.notesMasterId;
                tx.set(chunkId, descriptor.rootNodeId, "slide", presentationValue(descriptor));
            }
            for (const [key, value] of Object.entries(changes.geometry ?? {})) {
                if (!["x", "y", "width", "height"].includes(key) || !Number.isFinite(value) || (["width", "height"].includes(key) && value <= 0)) fail("Invalid notes placement.");
                tx.set(chunkId, notes.bodyNodeId, key, value);
            }
        }, options);
    }
    setSlideTransition(target: string | readonly string[], transition: PresentationSlideTransition, options: KernelOpOptions = {}): Promise<void> {
        return this.edit(async tx => {
            const value = presentationValue(parseSlideTransition(transition));
            const ids = typeof target === "string" ? [target] : target;
            if (!Array.isArray(ids) || !ids.length || ids.length > 10000) fail("Invalid slide transition targets.");
            // One transaction for Apply to All. Validate the full selection
            // before allocating operations, including slides outside the viewport.
            const views = await this.ensureChunksLoaded([...new Set(ids)]);
            for (const { chunkId, descriptor } of views) {
                if (descriptor.deleted) fail("Cannot change the transition of a deleted slide.");
                // Keep direction, speed and click behavior in one register.
                tx.set(chunkId, descriptor.rootNodeId, "slideTransition", value);
            }
        }, options);
    }
    setSlideOptions(chunkId: string, changes: Pick<Partial<SlideChunkDescriptor["slide"]>, "layoutId" | "hidden" | "showMasterShapes" | "name">, options: KernelOpOptions = {}): Promise<void> {
        return this.edit(async tx => {
            if (!changes || !Object.keys(changes).length) fail("Missing slide settings.");
            for (const [key, value] of Object.entries(changes)) {
                if (key === "layoutId") {
                    if (!this.styles.presentation.metadata.presentation.layouts.some(l => l.layoutId === value)) fail("Unknown slide layout.");
                } else if (key === "name" && typeof value === "string") validText(value);
                else if (!["hidden", "showMasterShapes"].includes(key) || typeof value !== "boolean") fail("Invalid slide setting.");
            }
            const { descriptor } = await this.ensure(chunkId);
            tx.set(chunkId, descriptor.rootNodeId, "slide", presentationValue({ ...descriptor, slide: { ...descriptor.slide, ...changes } }));
        }, options);
    }
    editDefinition(chunkId: string, change: PresentationDefinitionEdit, options: KernelOpOptions & { readonly expectedDefinitionVersion?: string | null } = {}): Promise<void> {
        return this.edit(async tx => {
            this.assertDefinitionsAllowed();
            const edit = parseDefinition(change);
            if (options.expectedDefinitionVersion !== undefined && options.expectedDefinitionVersion !== presentationDefinitionVersion(this.styles, edit))
                throw new DocumentError("RevisionConflict", "The presentation definition has changed.");
            applyDefinition(this.styles, edit);
            const view = await this.ensure(chunkId);
            tx.set(chunkId, view.descriptor.rootNodeId, definitionKey(this.styles, edit, this.id("def")), presentationValue(edit));
        }, options);
    }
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
        await this.updateCatalog(operations, chunks);
    }
    private async updateCatalog(operations: readonly OpEnvelope[], chunks: ReadonlyMap<string, readonly OpEnvelope[]>): Promise<void> {
        let changed = false;
        const definitions: PresentationDefinitionEdit[] = [];
        for (const op of operations) {
            const p = op.payload;
            if (op.branchId !== "main" || (p.kind !== "map-set" && p.kind !== "map-delete") || !p.key.startsWith(definitionPrefix)) continue;
            const id = op.chunkId + ":" + p.key, prior = this.catalogClocks.get(id);
            if (prior && compareOperations(prior, op) >= 0) continue;
            if (prior?.payload.kind === "map-set") definitions.push(parseDefinition(prior.payload.value));
            if (p.kind === "map-set") definitions.push(parseDefinition(p.value));
            this.catalogClocks.set(id, op);
            changed = true;
        }
        const changesCatalog = operations.some(({ branchId, payload: p }) => branchId === "main"
            && (p.kind === "tree-delete" || p.kind === "tree-create" || p.kind === "map-set" && (p.key === "slidePosition" || p.key === "slide")));
        const slides = !changesCatalog ? this.styles.presentation.slides : this.styles.presentation.slides.map(slide => {
            let next = slide;
            for (const op of chunks.get(slide.chunkId) ?? [])
                if (op.branchId === "main") {
                    const p = op.payload, field = p.kind === "map-set" && p.nodeId === slide.rootNodeId && p.key === "slide" ? "slide" : p.kind === "map-set" && p.nodeId === slide.rootNodeId && p.key === "slidePosition" ? "position" : (p.kind === "tree-delete" || p.kind === "tree-create") && p.nodeId === slide.rootNodeId ? "deleted" : undefined;
                    if (!field)
                        continue;
                    const id = `${slide.chunkId}:${field}`, prior = this.catalogClocks.get(id);
                    if (prior && compareOperations(prior, op) >= 0)
                        continue;
                    this.catalogClocks.set(id, op);
                    next = field === "slide" && p.kind === "map-set" ? { ...next, ...(p.value as unknown as SlideChunkDescriptor), position: next.position, ...(next.deleted !== undefined ? { deleted: next.deleted } : {}), ...(next.commentCount !== undefined ? { commentCount: next.commentCount } : {}) } : field === "position" ? { ...next, position: String((p as {
                            value: KernelValue;
                        }).value) } : { ...next, deleted: p.kind === "tree-create" ? false : (p as {
                            deleted: boolean;
                        }).deleted };
                    changed = true;
                }
            return next;
        });
        if (changed || this.collaborationDirty) {
            const collaboration = { ...this.styles.presentation.collaboration, branchChunks: Object.fromEntries([...this.branches].map(([id, ids]) => [id, [...ids]])), agentRunChunks: Object.fromEntries([...this.runs].map(([id, ids]) => [id, [...ids]])) };
            this.baseStyles = setPresentationStyles(this.baseStyles.tokens, this.baseStyles.themeCss, { ...this.baseStyles.presentation, slides, collaboration, catalogOperations: Object.fromEntries(this.catalogClocks) });
            this.styles = projectDefinitions(this.baseStyles);
            await this.store.writeStyles(this.baseStyles.tokens, this.baseStyles.themeCss);
            this.collaborationDirty = false;
            if (definitions.length) {
                const affects = (id: string): boolean => {
                    const slide = this.loaded.get(id)?.view.descriptor ?? slides.find(s => s.chunkId === id);
                    return !!slide && definitions.some(edit => definitionAffects(edit, this.styles, slide));
                };
                for (const listener of this.definitionListeners) listener(affects);
            }
        }
    }
    private async finish(result: KernelApplyResult, broadcast = true): Promise<void> {
        for (const id of result.changedChunkIds) if (this.loaded.has(id)) this.dirtySnapshotChunks.add(id);
        this.observe(result.operations);
        await this.persist(result.operations);
        await this.refresh(result.changedChunkIds);
        if (broadcast && this.connected) this.broadcast(result.operations);
        for (const listener of this.listeners) listener(result.changedChunkIds);
    }
    private broadcast(operations: readonly OpEnvelope[]): void {
        const chunks = new Map<string, OpEnvelope[]>();
        for (const op of operations) {
            const group = chunks.get(op.chunkId) ?? [];
            group.push(op);
            chunks.set(op.chunkId, group);
        }
        for (const ops of chunks.values()) {
            // Bootstrap the winning root registers before a large page is split.
            // Keep every older write in the tail so receipt vectors stay contiguous.
            const roots = new Set<string>();
            for (const { payload: p } of ops)
                if (p.kind === "map-set" && p.key === "slide") roots.add(p.nodeId);
            const header = new Map<string, OpEnvelope>();
            if (roots.size) for (const op of ops) {
                const p = op.payload;
                if (!("nodeId" in p) || !roots.has(p.nodeId)) continue;
                const field = p.kind === "tree-create" || p.kind === "tree-delete" ? p.kind :
                    (p.kind === "map-set" || p.kind === "map-delete") &&
                    (p.key === "slide" || p.key === "attr:data-office-kind" || p.key === "slidePosition") ? p.key : undefined;
                if (!field) continue;
                const id = nodeKey(op.branchId, p.nodeId) + field, prior = header.get(id);
                if (!prior || (p.kind === "tree-create" ? compareOperations(op, prior) < 0 : compareOperations(op, prior) > 0))
                    header.set(id, op);
            }
            const first = new Set(header.values());
            const ordered = first.size ? [...first, ...ops.filter(op => !first.has(op))] : ops;
            for (let i = 0; i < ordered.length; i += 256)
                this.options.transport?.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: ordered.slice(i, i + 256) }));
        }
    }
    private edit<T>(work: (tx: SlideTransaction) => Promise<T>, options: KernelOpOptions = {}): Promise<T> { return this.enqueue(async () => { this.ready(); const tx = new SlideTransaction(this, options), value = await work(tx); if (tx.operations.length) {
        if (tx.operations[0]!.branchId !== "main" && tx.operations.length > 1) {
            const chunkId = tx.operations[0]!.chunkId, root = this.styles.presentation.slides.find(slide => slide.chunkId === chunkId)!.rootNodeId;
            tx.op(chunkId, { kind: "map-set", nodeId: root, key: `presentation-command:${key(tx.operations[0]!.opId)}`, value: tx.operations.map(op => key(op.opId)) });
        }
        await this.finish(await this.applyLocalOperations(tx.operations));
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
                    const id = nodeKey(command.target.chunkId, command.target.nodeId), ranges = replaced.get(id) ?? [];
                    if (ranges.some(range => command.from < range.to && command.to > range.from)) fail("Atomic text replacements must not overlap.");
                    ranges.push({ from: command.from, to: command.to }); replaced.set(id, ranges);
                    await this.writeText(tx, command.target, command.from, command.to, command.text, command.format, command.paragraphNodeId, command.runs);
                } else if (command.kind === "formatText") await this.writeTextFormat(tx, command.target, command.from, command.to, command.format);
                else if (command.kind === "clearTextFormat") await this.writeClearTextFormat(tx, command.target, command.from, command.to);
                else if (command.kind === "splitParagraph") await this.writeSplitParagraph(tx, command.target, command.offset, command.paragraphIndex, command.to);
                else if (command.kind === "mergeParagraphs") await this.writeMergeParagraphs(tx, command.target, command.paragraphIndex);
                else if (command.kind === "setParagraphProperties") await this.writeParagraphProperties(tx, command.target, command.paragraphIndices, command.properties);
                else if (command.kind === "setParagraphList") await this.writeParagraphList(tx, command.target, command.paragraphIndices, command.listKind, command.level, command.listOptions);
                else if (command.kind === "setTextBoxProperties") await this.writeTextBoxProperties(tx, command.target, command.changes);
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
            } else if (field === "crop") {
                const crop = paint.command(paint.appearance, { crop: value }).crop;
                if (!crop || (node.properties.object as unknown as PresentationObject)?.kind !== "image" ||
                    crop.left + crop.right >= 1 || crop.top + crop.bottom >= 1) fail("Invalid image crop.");
                for (const [key, side] of Object.entries(crop!)) tx.set(target.chunkId, target.nodeId, "attr:data-office-crop-" + key, String(side));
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
    /** Derived inverse of the object's parent space; callers retain no source mutation. */
    slideToObjectParentTransform(target: PresentationNodeTarget): readonly [number, number, number, number, number, number] {
        const view = this.loadedChunk(target.chunkId).view;
        if (!view.objects.some(object => object.nodeId === target.nodeId)) fail("The geometry target is not an object.");
        return inverse(this.transforms(target.chunkId).parent(target.nodeId));
    }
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
        // The active chunk owns its notes placeholders and their story roots.
        // Geometry resolution indexes every placeholder, even on a body drag.
        const stories = (view.records.stories ?? []) as unknown as PresentationMetadata["stories"];
        return presentationTransforms({ ...p, slides: this.getSlides().map(s => s.slide), stories: [...p.stories, ...stories], objects: [...p.objects, ...view.objects.map(object => { const edits = changes.filter(op => op.payload.kind === "map-set" && op.payload.nodeId === object.nodeId && op.payload.key === "object"); const last = edits[edits.length - 1]; return last?.payload.kind === "map-set" ? last.payload.value as unknown as typeof object : object; })] }, { peekNode: id => nodes.get(id) });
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
            if (!isTextBoundary(text, offset))
                fail("Text range splits a UTF-16 surrogate pair.");
        let offset = 0;
        return this.leaves(node).flatMap(leaf => { const length = leaf.text?.length ?? 0, a = Math.max(from, offset), b = Math.min(to, offset + length), include = b > a || from === to && from >= offset && from <= offset + length; const result = include ? [{ leaf, from: leaf.from! + a - offset, to: leaf.from! + b - offset }] : []; offset += length; return result; });
    }
    replaceText(target: PresentationNodeTarget, from: number, to: number, text: string, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "replaceText", target, from, to, text }], options); }
    private markRuns(tx: SlideTransaction, chunkId: string, first: ItemId, length: number, runs: readonly PresentationTextRun[]): void {
        let offset = 0;
        for (const run of runs) {
            for (const [key, value] of Object.entries(run.format)) {
                tx.op(chunkId, { kind: "mark", key: key as KernelMarkKey, value: value as KernelValue, expand: "after",
                    context: [{ start: first, length }],
                    start: presentationItem(first, offset), end: presentationItem(first, offset + run.text.length - 1) });
            }
            offset += run.text.length;
        }
    }
    insertRichTextBox(chunkId: string, runs: readonly PresentationTextRun[], geometry: NonNullable<PresentationV3ObjectInput["geometry"]>): Promise<string> {
        return this.edit(async tx => {
            if (!Array.isArray(runs) || !runs.length || runs.length > 4096) fail("Invalid clipboard content.");
            let length = 0;
            for (const run of runs) {
                validText(run.text);
                if (!run.text.length || (length += run.text.length) > 1_000_000) fail("Invalid clipboard text length.");
                validatePresentationTextFormat(run.format);
            }
            await this.ensure(chunkId);
            const id = this.insert(tx, chunkId, { object: { kind: "text", nodeId: this.id("textbox") }, text: runs.map(run => run.text).join(""), geometry });
            const first = tx.operations.find(op => op.payload.kind === "text-insert")!.opId;
            // Include the text end sentinel in causal context so it cannot inherit the last mark.
            this.markRuns(tx, chunkId, presentationItem(first, 1), length + 1, runs);
            return id;
        });
    }
    private async writeText(tx: SlideTransaction, target: PresentationNodeTarget, from: number, to: number, text: string, format?: PresentationTextFormat, paragraphNodeId?: string, runs?: readonly PresentationTextRun[]): Promise<void> {
        if (runs) {
            if (!Array.isArray(runs) || !runs.length || runs.length > 4096 || runs.map(r => r.text).join("") !== text) fail("Invalid rich text ranges.");
            for (const run of runs) {
                validText(run.text);
                if (!run.text.length) fail("Empty clipboard run.");
                validatePresentationTextFormat(run.format);
            }
        }
        validText(text); const node = await this.target(target); let ranges = this.ranges(node, from, to);
        if (from === to && paragraphNodeId) { let offset = 0, found = false; for (const paragraph of this.paragraphs(node)) { if (paragraph.nodeId === paragraphNodeId) { ranges = this.ranges(paragraph, from - offset, to - offset); found = true; break; } offset += paragraph.text?.length ?? 0; } if (!found) fail("The insertion paragraph no longer exists."); }
        if (format && Object.keys(format).length) validatePresentationTextFormat(format);
        else format = undefined;
        let inserted: OpEnvelope | undefined;
        if (!ranges.length) { if (from || to) fail("No editable text exists."); this.createText(tx, target.chunkId, target.nodeId, text); const op = [...tx.operations].reverse().find(op => op.payload.kind === "text-insert"); if (op) inserted = { ...op, opId: presentationItem(op.opId, 1) }; }
        else {
            for (const range of ranges) tx.delete(target.chunkId, this.loadedChunk(target.chunkId).index.spans(range.from, range.to));
            if (text) {
                const clear: ("underline" | "line-through")[] = [];
                if (format?.underline === false || format?.underlineStyle === "none") clear.push("underline");
                if (format?.strike === false) clear.push("line-through");
                if (clear.length) inserted = await this.writeClearTextFormat(tx, target, from, from, clear, { leafId: ranges[0]!.leaf.nodeId, text });
                inserted ??= tx.insert(target.chunkId, ranges[0]!.from, text);
            }
        }
        if (inserted && runs) {
            this.markRuns(tx,target.chunkId,inserted.opId,text.length + (ranges.length ? 0 : 1),runs);
            return;
        }
        if (inserted && text && format) for (const [field, value] of Object.entries({ ...format, ...(format.ascii !== undefined ? { hAnsi: format.ascii } : {}), ...(format.underline !== undefined && format.underlineStyle === undefined ? { underlineStyle: format.underline ? "solid" : "none" } : {}), ...(format.underlineStyle !== undefined ? { underline: format.underlineStyle !== null && format.underlineStyle !== "none" } : {}) })) {
            const payload = { kind: "mark" as const, start: inserted.opId, end: presentationItem(inserted.opId, text.length - 1), key: field as KernelMarkKey, value: field === "fontSize" && typeof value === "string" ? parseFloat(value) : value!, expand: "after" as const };
            // These marks belong exclusively to newly allocated characters.
            // Deleting/restoring those items already undoes/redoes their format;
            // a separate inverse mark would address deleted tail items on redo.
            tx.op(target.chunkId, payload);
        }
    }
    insertText(target: PresentationNodeTarget, at: number, text: string, options?: KernelOpOptions): Promise<void> { return this.replaceText(target, at, at, text, options); }
    deleteText(target: PresentationNodeTarget, from: number, to: number, options?: KernelOpOptions): Promise<void> { return this.replaceText(target, from, to, "", options); }
    formatText(target: PresentationNodeTarget, from: number, to: number, format: PresentationTextFormat, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "formatText", target, from, to, format }], options); }
    private async writeTextFormat(tx: SlideTransaction, target: PresentationNodeTarget, from: number, to: number, format: PresentationTextFormat): Promise<void> {
        validatePresentationTextFormat(format);
        const node = await this.target(target), ranges = this.ranges(node, from, to), normalized = { ...format, ...(format.ascii !== undefined ? { hAnsi: format.ascii } : {}), ...(format.underline !== undefined && format.underlineStyle === undefined ? { underlineStyle: format.underline ? "solid" : "none" } : {}) };
        for (const [field, value] of Object.entries(normalized)) for (const range of ranges) tx.mark(target.chunkId, range.from, range.to, field as KernelMarkKey, field === "fontSize" && typeof value === "string" ? parseFloat(value) : value!);
        if (!(node.text?.length) && Object.keys(normalized).length) {
            const css = this.css(tx, target.chunkId, node), resolver = new SourceStyleResolver([], DEFAULT_DOCUMENT_READ_LIMITS), source: SourceStyleNode = { tag: node.tagName, attrs: { ...node.attributes, style: css }, parent: undefined }, prior = resolver.get(source), lines = prior["text-decoration-line"] ?? "none";
            const baseline = [{ key: "underline", value: lines.split(" ").includes("underline") }, { key: "strike", value: lines.split(" ").includes("line-through") }, { key: "underlineStyle", value: lines.includes("underline") ? prior["text-decoration-style"] ?? "solid" : "none" }];
            const declarations = resolver.specified({ tag: "span", attrs: { style: slideMarksStyle([...baseline, ...Object.entries(normalized).map(([key, value]) => ({ key, value: value ?? null }))]) }, parent: undefined });
            tx.set(target.chunkId, node.nodeId, "attr:style", setInlineStyles(css, Object.entries(declarations), DEFAULT_DOCUMENT_READ_LIMITS));
        }
        const decorationGroups: ("underline" | "line-through")[] = [];
        if (format.underline !== undefined || format.underlineStyle !== undefined) decorationGroups.push("underline");
        if (format.strike !== undefined) decorationGroups.push("line-through");
        if (decorationGroups.length) await this.writeClearTextFormat(tx, target, from, to, decorationGroups);
        if (format.underlineStyle !== undefined) for (const range of ranges) tx.mark(target.chunkId, range.from, range.to, "underline", format.underlineStyle !== null && format.underlineStyle !== "none");
    }
    private paragraphs(node: SlideNodeView): SlideNodeView[] { return ["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(node.tagName) ? [node] : node.children.flatMap(child => this.paragraphs(child)); }
    private chosenParagraphs(node: SlideNodeView, indices: readonly number[] | "all"): SlideNodeView[] {
        const paragraphs = this.paragraphs(node);
        if (indices === "all") return paragraphs;
        if (!Array.isArray(indices) || indices.some(index => !Number.isSafeInteger(index) || index < 0 || index >= paragraphs.length)) fail("Invalid paragraph indices.");
        return [...new Set(indices)].map(index => paragraphs[index]!);
    }
    private css(tx: SlideTransaction, chunkId: string, node: SlideNodeView): string {
        const prior = [...tx.operations].reverse().find(op => op.chunkId === chunkId && op.payload.kind === "map-set" && op.payload.nodeId === node.nodeId && op.payload.key === "attr:style");
        return prior?.payload.kind === "map-set" ? String(prior.payload.value) : node.attributes.style ?? "";
    }
    private cloneShell(tx: SlideTransaction, chunkId: string, node: SlideNodeView, parentId: string | null, position: string): string {
        const id = this.id(node.tagName === "#text" ? "text" : "text-shell"); tx.create(chunkId, id, parentId, position, node.tagName);
        for (const [key, value] of Object.entries(node.attributes)) if (key !== "data-node-id" && key !== "id") tx.set(chunkId, id, "attr:" + key, value);
        for (const [key, value] of Object.entries(node.properties)) if (!["tagName", "sourceIdentity", "object", "textStart", "textEnd"].includes(key) && !key.startsWith("attr:")) tx.set(chunkId, id, key, value);
        const loaded = this.loadedChunk(chunkId), links = loaded.view.records.hyperlinks as unknown as PresentationMetadata["hyperlinks"] | undefined, link = links?.find(link => link.nodeId === node.nodeId);
        if (link) { const rootId = loaded.view.descriptor.rootNodeId, prior = [...tx.operations].reverse().find(op => op.chunkId === chunkId && op.payload.kind === "map-set" && op.payload.nodeId === rootId && op.payload.key === "record:hyperlinks"), current = prior?.payload.kind === "map-set" ? prior.payload.value as unknown as PresentationMetadata["hyperlinks"] : links!; tx.set(chunkId, rootId, "record:hyperlinks", presentationValue([...current, { ...link, nodeId: id }])); }
        return id;
    }
    /** Split only tree shells and their boundary references. All visible text
     * ItemIds, marks and range anchors retain their permanent identities. */
    private splitTextNode(tx: SlideTransaction, chunkId: string, node: SlideNodeView, at: number, parentId: string | null, position: string): string {
        const id = this.cloneShell(tx, chunkId, node, parentId, position), loaded = this.loadedChunk(chunkId);
        if (node.from !== undefined && node.to !== undefined) {
            const boundary = tx.insert(chunkId, node.from + at, PRESENTATION_TEXT_END + PRESENTATION_TEXT_START);
            tx.set(chunkId, id, "textStart", presentationValue(presentationItem(boundary.opId, 1)));
            tx.set(chunkId, id, "textEnd", node.properties.textEnd!);
            tx.set(chunkId, node.nodeId, "textEnd", presentationValue(boundary.opId));
            return id;
        }
        let offset = 0, leftChildren = 0, rightChildren = 0;
        for (const child of node.children) {
            const length = child.text?.length ?? 0, pos = loaded.projection.nodes.find(n => n.nodeId === child.nodeId)!.position;
            if (offset >= at) { tx.move(chunkId, child.nodeId, id, pos); rightChildren++; }
            else if (offset + length > at) { this.splitTextNode(tx, chunkId, child, at - offset, id, pos); leftChildren++; rightChildren++; }
            else leftChildren++;
            offset += length;
        }
        if (["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(node.tagName)) {
            if (!leftChildren) this.createText(tx, chunkId, node.nodeId, "");
            if (!rightChildren) this.createText(tx, chunkId, id, "");
        }
        return id;
    }
    splitParagraph(target: PresentationNodeTarget, offset: number, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "splitParagraph", target, offset }], options); }
    private async writeSplitParagraph(tx: SlideTransaction, target: PresentationNodeTarget, offset: number, paragraphIndex?: number, to = offset): Promise<void> {
        const node = await this.target(target); const selected = this.ranges(node, offset, to); for (const range of selected) tx.delete(target.chunkId, this.loadedChunk(target.chunkId).index.spans(range.from, range.to));
        let paragraphs = this.paragraphs(node), cursor = 0, paragraph: SlideNodeView | undefined;
        if (!paragraphs.length) {
            const first = this.id("paragraph"), position = presentationPositionBetween(); tx.create(target.chunkId, first, node.nodeId, position, "p");
            for (const child of node.children) tx.move(target.chunkId, child.nodeId, first, this.loadedChunk(target.chunkId).projection.nodes.find(n => n.nodeId === child.nodeId)!.position);
            const shell: SlideNodeView = { nodeId: first, tagName: "p", attributes: {}, properties: {}, sourceIdentity: true, parentId: node.nodeId, children: node.children, text: node.text ?? "" };
            this.splitTextNode(tx, target.chunkId, shell, offset, node.nodeId, presentationPositionBetween(position)); return;
        }
        for (const [index, candidate] of paragraphs.entries()) { if (paragraphIndex === index || paragraphIndex === undefined && offset <= cursor + (candidate.text?.length ?? 0)) { paragraph = candidate; break; } cursor += candidate.text?.length ?? 0; }
        if (!paragraph || offset < cursor || offset > cursor + (paragraph.text?.length ?? 0)) fail("Invalid paragraph split offset.");
        if (to > offset) {
            let start = 0;
            const firstIndex = paragraphs.indexOf(paragraph!), lastIndex = paragraphs.findIndex(candidate => { start += candidate.text?.length ?? 0; return to <= start; });
            if (lastIndex > firstIndex) {
                for (const middle of paragraphs.slice(firstIndex + 1, lastIndex)) tx.deleted(target.chunkId, middle.nodeId, true);
                return;
            }
        }
        const loaded = this.loadedChunk(target.chunkId), source = loaded.projection.nodes.find(n => n.nodeId === paragraph!.nodeId)!, siblings = loaded.projection.nodes.filter(n => n.parentId === source.parentId && !n.deleted), next = siblings[siblings.findIndex(n => n.nodeId === source.nodeId) + 1];
        const currentParagraph = paragraph ?? fail("Missing paragraph."); this.splitTextNode(tx, target.chunkId, currentParagraph, offset - cursor, currentParagraph.parentId, presentationPositionBetween(source.position, next?.position));
    }
    mergeParagraphs(target: PresentationNodeTarget, paragraphIndex: number, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "mergeParagraphs", target, paragraphIndex }], options); }
    private async writeMergeParagraphs(tx: SlideTransaction, target: PresentationNodeTarget, paragraphIndex: number): Promise<void> {
        const node = await this.target(target), paragraphs = this.paragraphs(node);
        if (!Number.isSafeInteger(paragraphIndex) || paragraphIndex < 1 || paragraphIndex >= paragraphs.length) fail("Invalid paragraph merge index.");
        const previous = paragraphs[paragraphIndex - 1]!, current = paragraphs[paragraphIndex]!, loaded = this.loadedChunk(target.chunkId);
        const cell = (node: SlideNodeView): string | undefined => { let source: SlideNodeView | undefined = node; while (source) { if (["td", "th"].includes(source.tagName)) return source.nodeId; source = source.parentId ? loaded.view.nodes.get(source.parentId) : undefined; } return undefined; };
        if (cell(previous) !== cell(current)) fail("Paragraphs in different table cells cannot be merged.");
        let position = loaded.projection.nodes.filter(n => n.parentId === previous.nodeId && !n.deleted).slice(-1)[0]?.position;
        for (const child of current.children) { position = presentationPositionBetween(position); tx.move(target.chunkId, child.nodeId, previous.nodeId, position); }
        tx.deleted(target.chunkId, current.nodeId, true);
        const parent = current.parentId ? loaded.view.nodes.get(current.parentId) : undefined;
        if (parent && ["ul", "ol"].includes(parent.tagName) && parent.children.length === 1) tx.deleted(target.chunkId, parent.nodeId, true);
    }
    setParagraphProperties(target: PresentationNodeTarget, paragraphIndices: readonly number[] | "all", properties: PresentationParagraphProperties, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "setParagraphProperties", target, paragraphIndices, properties }], options); }
    private async writeParagraphProperties(tx: SlideTransaction, target: PresentationNodeTarget, paragraphIndices: readonly number[] | "all", properties: PresentationParagraphProperties): Promise<void> {
        const node = await this.target(target), paragraphs = this.chosenParagraphs(node, paragraphIndices), entries: [string, string][] = [];
        if (!properties || typeof properties !== "object" || Array.isArray(properties)) fail("Invalid paragraph properties.");
        const names: Record<string, string> = { textAlign: "text-align", lineHeight: "line-height", marginTop: "margin-top", marginBottom: "margin-bottom", marginLeft: "margin-left", textIndent: "text-indent" };
        for (const [key, value] of Object.entries(properties)) {
            if (!names[key] || value === undefined) fail("Unknown paragraph property.");
            if (value !== null && (key === "textAlign" ? !["left", "center", "right", "justify"].includes(String(value)) : typeof value !== "number" || !Number.isFinite(value) || (key === "lineHeight" ? value < .1 || value > 20 : Math.abs(value) > 10000 || ["marginTop", "marginBottom"].includes(key) && value < 0))) fail("Invalid paragraph property value.");
            if (value !== null) entries.push([names[key]!, String(value) + (key === "textAlign" || key === "lineHeight" ? "" : "pt")]);
        }
        for (const paragraph of paragraphs) {
            let css = this.css(tx, target.chunkId, paragraph);
            for (const [key, value] of Object.entries(properties)) if (value === null) css = removeInlineStyle(css, names[key]!, DEFAULT_DOCUMENT_READ_LIMITS);
            tx.set(target.chunkId, paragraph.nodeId, "attr:style", normalizeCss(setInlineStyles(css, entries, DEFAULT_DOCUMENT_READ_LIMITS), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 }));
        }
    }
    setParagraphList(target: PresentationNodeTarget, paragraphIndices: readonly number[] | "all", kind: "none" | "bullet" | "number", level = 0, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "setParagraphList", target, paragraphIndices, listKind: kind, level }], options); }
    private async writeParagraphList(tx: SlideTransaction, target: PresentationNodeTarget, paragraphIndices: readonly number[] | "all", kind: "none" | "bullet" | "number", level = 0, listOptions: paint.PresentationListOptions = {}): Promise<void> {
        const properties = paint.command(paint.list, listOptions);
        if (!["none", "bullet", "number"].includes(kind) || !Number.isSafeInteger(level) || level < 0 || level > 8) fail("Invalid paragraph list kind or level.");
        const root = await this.target(target), chosen = new Set(this.chosenParagraphs(root, paragraphIndices).map(p => p.nodeId)), loaded = this.loadedChunk(target.chunkId), handled = new Set<string>();
        const native = (node: SlideNodeView): { position: string } => loaded.projection.nodes.find(n => n.nodeId === node.nodeId)!;
        const format = (paragraph: SlideNodeView): void => {
            tx.set(target.chunkId, paragraph.nodeId, "tagName", kind === "none" ? "p" : "li"); tx.set(target.chunkId, paragraph.nodeId, "attr:data-office-level", String(level));
            for (const key of ["data-office-bullet", "data-office-numbering", "data-office-numbering-start", "data-office-list-none"]) tx.remove(target.chunkId, paragraph.nodeId, "attr:" + key);
            tx.set(target.chunkId, paragraph.nodeId, "attr:" + (kind === "none" ? "data-office-list-none" : kind === "bullet" ? "data-office-bullet" : "data-office-numbering"), kind === "none" ? "true" : kind === "bullet" ? properties.bullet ?? "•" : properties.numbering ?? "arabicPeriod");
            if (kind === "number" && properties.start !== undefined && paragraph.nodeId === chosen.values().next().value)
                tx.set(target.chunkId, paragraph.nodeId, "attr:data-office-numbering-start", String(properties.start));
            tx.set(target.chunkId, paragraph.nodeId, "attr:style", setInlineStyles(this.css(tx, target.chunkId, paragraph), [["margin-left", kind === "none" ? "0pt" : (properties.indent ?? (level + 1) * 18) + "pt"], ["text-indent", kind === "none" ? "0pt" : -(properties.hanging ?? 12) + "pt"]], DEFAULT_DOCUMENT_READ_LIMITS));
        };
        for (const paragraph of this.chosenParagraphs(root, paragraphIndices)) {
            if (handled.has(paragraph.nodeId)) continue;
            const parent = (paragraph.parentId ? loaded.view.nodes.get(paragraph.parentId) : undefined) ?? fail("Paragraph has no source parent.");
            if (["ul", "ol"].includes(parent.tagName)) {
                const outer = (parent.parentId ? loaded.view.nodes.get(parent.parentId) : undefined) ?? fail("List has no source parent.");
                const siblings = outer.children, before = siblings[siblings.indexOf(parent) - 1], after = siblings[siblings.indexOf(parent) + 1]; let position = before ? native(before).position : undefined, group: string | undefined, prior = "", usedOriginal = false;
                for (const child of parent.children) {
                    const selected = chosen.has(child.nodeId), tag = selected ? kind === "none" ? "p" : kind === "bullet" ? "ul" : "ol" : parent.tagName;
                    if (selected) { format(child); handled.add(child.nodeId); }
                    if (tag === "p") { position = presentationPositionBetween(position, after ? native(after).position : undefined); tx.move(target.chunkId, child.nodeId, outer.nodeId, position); group = undefined; }
                    else {
                        if (!group || prior !== tag) { position = presentationPositionBetween(position, after ? native(after).position : undefined); group = this.id("list"); tx.create(target.chunkId, group, outer.nodeId, position, tag); tx.set(target.chunkId, group, "attr:style", "list-style-type:none;margin:0;padding:0"); }
                        tx.move(target.chunkId, child.nodeId, group, native(child).position); usedOriginal = true;
                    }
                    prior = tag;
                }
                tx.deleted(target.chunkId, parent.nodeId, true); void usedOriginal;
            } else {
                if (kind === "none") { format(paragraph); handled.add(paragraph.nodeId); continue; }
                const siblings = parent.children, start = siblings.indexOf(paragraph), run: SlideNodeView[] = [];
                for (let i = start; i < siblings.length && chosen.has(siblings[i]!.nodeId); i++) run.push(siblings[i]!);
                const first = native(paragraph), previous = siblings[start - 1], position = presentationPositionBetween(previous ? native(previous).position : undefined, first.position), list = this.id("list");
                tx.create(target.chunkId, list, parent.nodeId, position, kind === "bullet" ? "ul" : "ol"); tx.set(target.chunkId, list, "attr:style", "list-style-type:none;margin:0;padding:0");
                for (const child of run) { format(child); handled.add(child.nodeId); tx.move(target.chunkId, child.nodeId, list, native(child).position); }
            }
        }
    }
    setTextBoxProperties(target: PresentationNodeTarget, changes: PresentationTextBoxProperties, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "setTextBoxProperties", target, changes }], options); }
    private async writeTextBoxProperties(tx: SlideTransaction, target: PresentationNodeTarget, changes: PresentationTextBoxProperties): Promise<void> {
        const node = await this.target(target), object = node.properties.object as unknown as PresentationObject | undefined;
        if (!object || object.kind !== "text" && object.kind !== "geometry") return fail("Text layout requires a text box or shape.");
        if (!changes || typeof changes !== "object" || Array.isArray(changes)) fail("Invalid text box properties.");
        const text = { ...object.text };
        for (const [key, value] of Object.entries(changes)) {
            if (key === "columns" || key === "direction" || key === "columnSpacing") {
                if (value === undefined) fail("Missing layout value.");
                if (value === null) delete text[key]; else Object.assign(text, paint.command(paint.layout, { [key]: value }));
                continue;
            }
            if (!["autoFit", "wrap", "anchor"].includes(key) || value === undefined || value !== null && (key === "autoFit" ? !["none", "normal", "shape"].includes(String(value)) : key === "wrap" ? typeof value !== "boolean" : !["t", "ctr", "b"].includes(String(value)))) fail("Invalid text box property.");
            if (key === "autoFit") { if (value === null) delete text.autoFit; else text.autoFit = value as "none" | "normal" | "shape"; if (value !== "normal") { delete text.fontScale; delete text.lineSpacingReduction; } }
            if (key === "wrap") { if (value === null) delete text.wrap; else text.wrap = value as boolean; }
        }
        tx.set(target.chunkId, target.nodeId, "object", presentationValue({ ...object, text }));
        let css = this.css(tx, target.chunkId, node);
        if (changes.direction !== undefined) css = changes.direction === null ? removeInlineStyle(css, "--office-text-direction", DEFAULT_DOCUMENT_READ_LIMITS) : setInlineStyles(css, [["--office-text-direction", paint.nativeDirection[changes.direction]]], DEFAULT_DOCUMENT_READ_LIMITS);
        if (changes.anchor !== undefined) css = changes.anchor === null ? removeInlineStyle(css, "--office-text-anchor", DEFAULT_DOCUMENT_READ_LIMITS) : setInlineStyles(css, [["--office-text-anchor", changes.anchor]], DEFAULT_DOCUMENT_READ_LIMITS);
        if (changes.wrap !== undefined) css = changes.wrap === null ? removeInlineStyle(css, "white-space", DEFAULT_DOCUMENT_READ_LIMITS) : setInlineStyles(css, [["white-space", changes.wrap ? "pre-wrap" : "nowrap"]], DEFAULT_DOCUMENT_READ_LIMITS);
        tx.set(target.chunkId, target.nodeId, "attr:style", css);
    }
    clearTextFormat(target: PresentationNodeTarget, from: number, to: number, options?: KernelOpOptions): Promise<void> { return this.applyAtomicEdits([{ kind: "clearTextFormat", target, from, to }], options); }
    private async writeClearTextFormat(tx: SlideTransaction, target: PresentationNodeTarget, from: number, to: number, decorationGroups?: readonly ("underline" | "line-through")[], insertion?: { readonly leafId: string; readonly text: string }): Promise<OpEnvelope | undefined> {
        const root = await this.target(target), ranges = this.ranges(root, from, to);
        const fields: KernelMarkKey[] = ["bold", "italic", "underline", "strike", "underlineStyle", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs"];
        const view = this.loadedChunk(target.chunkId).view, resolver = new SourceStyleResolver([this.styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS), sources = new Map<string, SourceStyleNode>();
        const source = (node: SlideNodeView): SourceStyleNode => { const prior = sources.get(node.nodeId); if (prior) return prior; const parent = node.parentId ? view.nodes.get(node.parentId) : undefined, value: SourceStyleNode = { tag: node.tagName, attrs: node.attributes, parent: parent ? source(parent) : undefined }; sources.set(node.nodeId, value); return value; };
        if (decorationGroups && !ranges.some(range => decorationGroups.some(line => (resolver.get(source(range.leaf))["text-decoration-line"] ?? "").split(" ").includes(line)))) return;
        if (!decorationGroups) for (const range of ranges) for (const field of fields) tx.mark(target.chunkId, range.from, range.to, field, null);
        const strip = (id: string, node: SlideNodeView): void => {
            let css = node.attributes.style ?? "";
            if (decorationGroups) {
                const effective = resolver.get(source(node)), lines = (effective["text-decoration-line"] ?? "none").split(" ").filter(line => line !== "none" && !decorationGroups.includes(line as "underline" | "line-through"));
                css = setInlineStyles(css, [["text-decoration-line", lines.join(" ") || "none"], ["--office-font-decoration-reset", decorationGroups.join(" ")], ...(decorationGroups.includes("underline") ? [["--office-underline", "none"] as [string, string]] : []), ...(decorationGroups.includes("line-through") ? [["--office-strike", "none"] as [string, string]] : [])], DEFAULT_DOCUMENT_READ_LIMITS);
                tx.set(target.chunkId, id, "attr:style", css);
                if (decorationGroups.includes("underline") && node.tagName === "u" || decorationGroups.includes("line-through") && ["s", "del"].includes(node.tagName)) tx.set(target.chunkId, id, "tagName", "span");
                return;
            }
            const keys = css.split(";").map(part => part.slice(0, part.indexOf(":" )).trim()).filter(key => /^(?:font(?:-|$)|text-decoration(?:-|$)|letter-spacing$|vertical-align$|text-transform$|color$|--office-(?:font-|text-(?:color|source|reference-prefix|alpha|lum-mod|lum-off|tint|shade)|underline$|strike$))/.test(key));
            for (const key of keys) css = removeInlineStyle(css, key, DEFAULT_DOCUMENT_READ_LIMITS);
            tx.set(target.chunkId, id, "attr:style", css);
            if (node.tagName === "span" || ["b", "strong", "em", "i", "u", "s", "del", "sup", "sub"].includes(node.tagName)) { tx.remove(target.chunkId, id, "attr:class"); tx.set(target.chunkId, id, "tagName", "span"); }
        };
        // Partition imported inline ancestors around selected fragments, then
        // strip only the selected shells. No characters are deleted/reinserted.
        type Piece = { id: string; selected: boolean };
        let offset = 0, inserted: OpEnvelope | undefined;
        const partition = (node: SlideNodeView): Piece[] => {
            const length = node.text?.length ?? 0, start = offset;
            if (node.from !== undefined && node.to !== undefined) {
                offset += length;
                const cuts = [...new Set([0, length, Math.max(0, Math.min(length, from - start)), Math.max(0, Math.min(length, to - start))])].sort((a, b) => a - b);
                const insertHere = insertion?.leafId === node.nodeId;
                const newPiece = (): Piece => {
                    const id = this.createText(tx, target.chunkId, node.parentId ?? root.nodeId, insertion!.text);
                    const op = [...tx.operations].reverse().find(op => op.payload.kind === "text-insert")!;
                    inserted = { ...op, opId: presentationItem(op.opId, 1) }; return { id, selected: true };
                };
                if (cuts.length < 2) return insertHere ? [newPiece(), { id: node.nodeId, selected: false }] : [{ id: node.nodeId, selected: from <= start && to >= start }];
                const boundaries = new Map<number, ItemId>();
                for (const cut of cuts.slice(1, -1)) boundaries.set(cut, tx.insert(target.chunkId, node.from + cut, PRESENTATION_TEXT_END + PRESENTATION_TEXT_START).opId);
                const pieces = cuts.slice(0, -1).flatMap((at, index): Piece[] => {
                    const end = cuts[index + 1]!, id = index === 0 ? node.nodeId : this.cloneShell(tx, target.chunkId, node, node.parentId, presentationPositionBetween());
                    tx.set(target.chunkId, id, "textStart", boundaries.has(at) ? presentationValue(presentationItem(boundaries.get(at)!, 1)) : node.properties.textStart!); tx.set(target.chunkId, id, "textEnd", boundaries.has(end) ? presentationValue(boundaries.get(end)!) : node.properties.textEnd!);
                    return [...(insertHere && start + at === from ? [newPiece()] : []), { id, selected: start + at >= from && start + end <= to }];
                });
                if (insertHere && start + length === from) pieces.push(newPiece());
                return pieces;
            }
            const children = node.children.flatMap(partition);
            if (["p", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(node.tagName) || node.nodeId === root.nodeId || ["ul", "ol", "table", "tr", "td", "th", "tbody"].includes(node.tagName)) {
                let position: string | undefined; for (const child of children) { position = presentationPositionBetween(position); tx.move(target.chunkId, child.id, node.nodeId, position); }
                if (start >= from && start + length <= to) strip(node.nodeId, node);
                return [{ id: node.nodeId, selected: false }];
            }
            const groups: { selected: boolean; children: string[] }[] = [];
            for (const child of children) { const last = groups[groups.length - 1]; if (last && last.selected === child.selected) last.children.push(child.id); else groups.push({ selected: child.selected, children: [child.id] }); }
            if (!groups.length) return [{ id: node.nodeId, selected: false }];
            return groups.map((group, index) => {
                const id = index === 0 ? node.nodeId : this.cloneShell(tx, target.chunkId, node, node.parentId, presentationPositionBetween());
                let position: string | undefined; for (const child of group.children) { position = presentationPositionBetween(position); tx.move(target.chunkId, child, id, position); }
                if (group.selected) strip(id, node);
                return { id, selected: group.selected };
            });
        };
        partition(root);
        return inserted;
    }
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
        tx.set(chunkId, body, "object", presentationValue({ kind: "text", nodeId: body, placeholder: { type: "body", index: 1 } }));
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
    private tableRowHeights(table: SlideNodeView, rows: readonly SlideNodeView[]): number[] {
        const fallback = Number(table.properties.height ?? table.attributes["data-office-height"]) / rows.length;
        return rows.map(row => Number(/(?:^|;)\s*height:\s*([\d.]+)pt/.exec(row.attributes.style ?? "")?.[1] ?? fallback));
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
                tx.set(chunkId, row, "attr:style", "height:" + geometry.height / rows + "pt");
                let columnPosition: string | undefined;
                for (let x = 0; x < columns; x++) {
                    columnPosition = presentationPositionBetween(columnPosition);
                    this.createTableCell(tx, chunkId, row, columnPosition);
                }
            }
            return id;
        }, options);
    }
    setTableColumnWidths(target: PresentationNodeTarget, widths: readonly number[], options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const table = await this.target(target), object = table.properties.object as unknown as PresentationObject;
            if (object?.kind !== "table" || widths.length !== object.grid.length || widths.some(n => !Number.isFinite(n) || n <= 0))
                fail("Invalid table column widths.");
            tx.set(target.chunkId, target.nodeId, "object", presentationValue({ ...object, grid: widths }));
            tx.set(target.chunkId, target.nodeId, "width", widths.reduce((sum, width) => sum + width, 0));
        }, options);
    }
    setTableRowHeight(target: PresentationNodeTarget, row: number, height: number, options?: KernelOpOptions): Promise<void> {
        if (!Number.isFinite(height) || height <= 0) return Promise.reject(new DocumentError("InvalidOperation", "Invalid table row height."));
        return this.setTableCellProperties(target, row, 0, { height }, options);
    }
    insertTableRow(target: PresentationNodeTarget, at: number, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const table = await this.target(target), layout = this.tableGrid(table);
            if (!Number.isSafeInteger(at) || at < 0 || at > layout.rows.length)
                fail("Unknown table row insertion boundary.");
            const parent = layout.rows[0]?.parentId ?? fail("A table row parent is absent."), projection = this.loadedChunk(target.chunkId).projection, position = (id?: string): string | undefined => projection.nodes.find(n => n.nodeId === id)?.position;
            const row = this.id("row");
            tx.create(target.chunkId, row, parent, presentationPositionBetween(position(layout.rows[at - 1]?.nodeId), position(layout.rows[at]?.nodeId)), "tr");
            // Explicit native row heights consume the whole frame. Giving
            // the inserted row a real height avoids a zero-height hit target.
            const heights = this.tableRowHeights(table, layout.rows), size = heights[Math.max(0, at - 1)]!;
            tx.set(target.chunkId, row, "attr:style", "height:" + size + "pt");
            tx.set(target.chunkId, table.nodeId, "height", heights.reduce((sum, value) => sum + value, size));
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
            const heights = this.tableRowHeights(table, layout.rows);
            tx.set(target.chunkId, table.nodeId, "height", heights.reduce((sum, h, i) => i === at ? sum : sum + h, 0));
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
            tx.set(target.chunkId, table.nodeId, "width", widths.reduce((sum, value) => sum + value, 0));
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
        fail("Invalid table column deletion."); const widths = [...object.grid]; widths.splice(at, 1); tx.set(target.chunkId, table.nodeId, "object", presentationValue({ ...object, grid: widths }));
            tx.set(target.chunkId, table.nodeId, "width", widths.reduce((sum, value) => sum + value, 0)); const origins = new Set(layout.grid.map(row => row[at]!)); for (const origin of origins)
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
            fail("Invalid chart constants."); const chartId = this.id("chart"), dataSetId = this.id("chart-data"), nodeId = this.insert(tx, chunkId, { object: { kind: "chart", nodeId: this.id("chart-object"), chartId }, geometry }); tx.set(chunkId, view.descriptor.rootNodeId, "record:charts", presentationValue([...(view.records.charts ?? []) as unknown as PresentationMetadata["charts"], { chartId, nodeId, dataSetId, kind, legend: "right", showLabels: false }])); tx.set(chunkId, view.descriptor.rootNodeId, "record:dataSets", presentationValue([...(view.projection.properties[view.descriptor.rootNodeId]?.["record:dataSets"] ?? []) as unknown as PresentationMetadata["dataSets"], { ...data, dataSetId }])); return chartId; }, options);
    }
    unbindConnector(target: PresentationNodeTarget, endpoint: "start" | "end" | "both", options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const node = await this.target(target), object = node.properties.object as unknown as PresentationObject;
            if (object?.kind !== "connector" || !["start", "end", "both"].includes(endpoint)) return fail("Unknown connector endpoint.");
            const next = { ...object };
            if (endpoint !== "end") { delete next.startNodeId; delete next.startSite; }
            if (endpoint !== "start") { delete next.endNodeId; delete next.endSite; }
            tx.set(target.chunkId, target.nodeId, "object", presentationValue(next));
        }, options);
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
    private paint(tx: SlideTransaction, chunkId: string, node: SlideNodeView, prefixes: string[], entries: paint.Entries): void {
        if (!entries.length) return;
        let style = this.css(tx, chunkId, node);
        for (const key of style.matchAll(/(?:^|;)\s*(--office-[\w-]+)\s*:/g))
            if (prefixes.some(p => key[1]!.startsWith(p + "-"))) style = removeInlineStyle(style, key[1]!, DEFAULT_DOCUMENT_READ_LIMITS);
        tx.set(chunkId, node.nodeId, "attr:style", setInlineStyles(style, entries, DEFAULT_DOCUMENT_READ_LIMITS));
    }
    setAppearance(target: PresentationNodeTarget, changes: paint.PresentationAppearance, options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const node = await this.target(target), { chunkId, nodeId } = target, object = node.properties.object as unknown as PresentationObject;
            if (!object) fail("Select an object.");
            const edit = paint.command(paint.appearance, changes), prefixes: string[] = [], styles: paint.Entries = [];
            if (edit.fill) { prefixes.push("--office-fill"); styles.push(...paint.fillStyles("--office-fill", edit.fill)); }
            if (edit.stroke !== undefined) { prefixes.push("--office-line"); styles.push(...paint.lineStyles("--office-line", edit.stroke)); }
            if (edit.shadow !== undefined) {
                prefixes.push("--office-shadow");
                const sh = edit.shadow;
                styles.push(["--office-shadow-kind", sh ? "outer" : "none"]);
                if (sh) styles.push(["--office-shadow-color", paint.color(sh.color)], ["--office-shadow-alpha", String(sh.opacity)],
                    ["--office-shadow-distance", sh.distance + "pt"], ["--office-shadow-direction", String(sh.direction)], ["--office-shadow-blur", sh.blur + "pt"]);
            }
            if (edit.crop) await this.writeObjectProperties(tx, target, { crop: edit.crop });
            if (edit.scale) {
                const { width, height } = this.transforms(chunkId, tx.operations).geometry(nodeId);
                await this.writeObjectProperties(tx, target, { width: width * edit.scale.x, height: height * edit.scale.y });
            }
            this.paint(tx, chunkId, node, prefixes, styles);
        }, options);
    }
    setTableCellProperties(target: PresentationNodeTarget, row: number, column: number, changes: paint.PresentationTableCellEdit, options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const { chunkId, nodeId } = target, table = await this.target(target), grid = this.tableGrid(table);
            const cell = grid.grid[row]?.[column]?.node ?? fail("Unknown table cell.");
            const edit = paint.command(paint.tableCell, changes);
            const styles: paint.Entries = [], prefixes: string[] = [];
            if (edit.tableFill) this.paint(tx, chunkId, table.children.find(n => n.tagName === "table") ?? table, ["--office-table-fill"], paint.fillStyles("--office-table-fill", edit.tableFill));
            if (edit.fill) {
                prefixes.push("--office-cell-fill"); styles.push(...paint.fillStyles("--office-cell-fill", edit.fill));
                styles.push(["background-color", edit.fill.kind === "solid" ? paint.color(edit.fill.color) : "transparent"]);
            }
            for (const [key, stroke] of Object.entries(edit.borders ?? {})) {
                const prefix = "--office-cell-border-" + key;
                prefixes.push(prefix); styles.push(...paint.lineStyles(prefix, stroke));
                if (["top", "right", "bottom", "left"].includes(key)) styles.push(["border-" + key, !stroke ? "none" :
                    stroke.width + "pt " + (stroke.dash === "dot" ? "dotted" : !stroke.dash || stroke.dash === "solid" ? "solid" : "dashed") + " " + paint.color(stroke.color)]);
            }
            if (edit.vertical) styles.push(["vertical-align", edit.vertical]);
            if (edit.direction) styles.push(["--office-text-direction", paint.nativeDirection[edit.direction]]);
            if (edit.align) {
                styles.push(["text-align", edit.align]);
                for (const paragraph of this.chosenParagraphs(cell, "all")) this.paint(tx, chunkId, paragraph, [], [["text-align", edit.align]]);
            }
            if (edit.width) {
                const object = table.properties.object as unknown as Extract<PresentationObject, { kind: "table" }>;
                const next = object.grid.map((w, i) => i === column ? edit.width! : w);
                tx.set(chunkId, nodeId, "object", presentationValue({ ...object, grid: next }));
                tx.set(chunkId, nodeId, "width", next.reduce((a,b) => a + b, 0));
            }
            if (edit.height) {
                const source = grid.rows[row]!;
                this.paint(tx, chunkId, source, [], [["height", edit.height + "pt"]]);
                const heights = this.tableRowHeights(table, grid.rows);
                heights[row] = edit.height;
                tx.set(chunkId, nodeId, "height", heights.reduce((sum, value) => sum + value, 0));
            }
            for (const [key, value] of Object.entries(edit.options ?? {})) tx.set(chunkId, nodeId, "attr:data-office-table-" + key.toLowerCase(), String(value));
            this.paint(tx, chunkId, cell, prefixes, styles);
        }, options);
    }
    setChartAppearance(chunkId: string, chartId: string, changes: paint.PresentationChartEdit, options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const view = await this.ensure(chunkId), charts = (view.records.charts ?? []) as unknown as PresentationMetadata["charts"];
            const current = charts.find(c => c.chartId === chartId) ?? fail("Unknown chart.");
            const edit = paint.command(paint.chart, changes);
            const next = { ...current, ...edit };
            if (next.minimum !== undefined && next.maximum !== undefined && next.minimum >= next.maximum) fail("Invalid chart bounds.");
            if (next.kind === "pie") {
                const data = ((view.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"]).find(d => d.dataSetId === next.dataSetId);
                if (data?.series.length !== 1 || data.series[0]!.values.some(n => n !== null && n < 0)) fail("A pie chart requires one nonnegative series.");
            }
            if (edit.numberFormat !== undefined && edit.numberFormat !== "General" && !edit.numberFormat.split(";").every(section => !section || /^\(?[#,0]+(?:\.[0#]{1,20})?%?\)?$/.test(section))) fail("Unsupported chart number format.");
            if (edit.title !== undefined) {
                validText(edit.title);
                if (current.titleNodeId) tx.deleted(chunkId, current.titleNodeId, true);
                delete next.title;
                delete next.titleNodeId;
                if (edit.title.length) {
                    const title = this.id("title");
                    tx.create(chunkId, title, current.nodeId, presentationPositionBetween(), "p");
                    this.createText(tx, chunkId, title, edit.title);
                    next.titleNodeId = title;
                }
                next.titleVisible = edit.titleVisible ?? !!edit.title;
            }
            tx.set(chunkId, view.descriptor.rootNodeId, "record:charts", presentationValue(charts.map(c => c === current ? next : c)));
        }, options);
    }
    setChartData(chunkId: string, chartId: string, data: Omit<PresentationMetadata["dataSets"][number], "dataSetId">,
        options?: KernelOpOptions & { readonly expectedDataVersion?: string | null }): Promise<void> {
        return this.edit(async tx => {
            const view = await this.ensure(chunkId);
            const charts = (view.records.charts ?? []) as unknown as PresentationMetadata["charts"];
            const chart = charts.find(c => c.chartId === chartId) ?? fail("Unknown slide chart.");
            if (!view.nodes.has(chart.nodeId)) fail("The chart has been removed.");
            const { dataSetId } = chart;
            if (options?.expectedDataVersion !== undefined && options.expectedDataVersion !== (view.chartDataVersions?.get(dataSetId) ?? null))
                throw new DocumentError("RevisionConflict", "图表数据已更新，请先载入最新数据。");
            if (!data.series.length || (chart.kind === "pie" && data.series.length !== 1) ||
                data.series.some(s => s.values.length !== data.categories.length || s.values.some(v => v !== null && (!Number.isFinite(v) || chart.kind === "pie" && v < 0))))
                fail("Invalid chart constants.");
            // One CRDT register per dataset. Its revision is the writing operation
            // identity, stable through Worker projection, approval and undo/redo.
            const version = itemKey({ actor: this.options.actorId, seq: this.sequence + 1 });
            tx.set(chunkId, view.descriptor.rootNodeId, "chart-data:" + dataSetId, presentationValue({ version, data: { ...data, dataSetId } }));
        }, options);
    }
    createTextAnchor(target: PresentationNodeTarget, from: number, to: number): Promise<ItemRangeAnchor> { return this.enqueue(async () => { const node = await this.target(target), ranges = this.ranges(node, from, to); if (!ranges.length || to <= from)
        fail("A text anchor requires a nonempty range."); const index = this.loadedChunk(target.chunkId).index, a = ranges[0]!.from, b = ranges[ranges.length - 1]!.to; return { kind: "item-range", chunkId: target.chunkId, start: index.itemAt(a), end: index.itemAt(b - 1), bias: "after", quoteFallback: (node.text ?? "").slice(from, to), originalSpans: ranges.flatMap(r => index.spans(r.from, r.to)) }; }); }
    addAnnotation(chunkId: string, anchor: SlideAnnotation["anchor"], body: string, format: "classic" | "modern" = "modern", options?: KernelOpOptions): Promise<string> { return this.edit(async (tx) => { const view = await this.ensure(chunkId); if (!body || anchor.kind === "item-range" && anchor.chunkId !== chunkId || anchor.kind === "node-item" && !view.nodes.has(anchor.nodeId))
        fail("Invalid annotation target or body."); const id = this.id("comment"); tx.set(chunkId, view.descriptor.rootNodeId, `annotation:${id}`, presentationValue({ annotationId: id, anchor, body, status: "open", format })); return id; }, options); }
    replyToAnnotation(chunkId: string, annotationId: string, body: string, options?: KernelOpOptions): Promise<string> {
        return this.edit(async tx => {
            validText(body);
            if (!body.trim() || body.length > 32767) fail("Invalid reply.");
            const view = await this.ensure(chunkId), annotation = view.annotations.find(a => a.annotationId === annotationId) ?? fail("Unknown annotation.");
            const id = this.id("reply");
            tx.set(chunkId, view.descriptor.rootNodeId, "reply:" + id, presentationValue({ annotationId: annotation.annotationId, replyId: id, instruction: body }));
            return id;
        }, options);
    }
    reviewDefinition(hunk: SuggestionHunk): { readonly edit: PresentationDefinitionEdit; readonly affectedPages: readonly number[]; readonly allowed: boolean; readonly stale: boolean } | undefined {
        const p = hunk.operation.payload;
        if (p.kind !== "map-set" || !p.key.startsWith(definitionPrefix)) return;
        const edit = parseDefinition(p.value);
        return { edit, affectedPages: this.getSlides().flatMap((slide, i) => definitionAffects(edit, this.styles, slide) ? [i + 1] : []), allowed: this.canEditDefinitions, stale: !checkDefinitionVersion(this.styles, p.key, edit) };
    }
    get canEditDefinitions(): boolean { return this.options.allowDefinitionEdits ?? this.options.actorKind !== "agent"; }
    private assertDefinitionsAllowed(): void {
        if (!this.canEditDefinitions) fail("Presentation definition edits require explicit host permission.");
    }
    updateAnnotation(chunkId: string, annotationId: string, changes: Partial<Pick<SlideAnnotation, "body" | "status"> & {
        readonly anchor: SlideAnnotation["anchor"];
    }>, options?: KernelOpOptions): Promise<void> {
        return this.edit(async (tx) => {
            const view = await this.ensure(chunkId), annotation = view.annotations.find(a => a.annotationId === annotationId) ?? fail("Unknown annotation.");
            if (changes.anchor && (changes.anchor.kind === "item-range" ? changes.anchor.chunkId !== chunkId : !view.nodes.has(changes.anchor.nodeId))) fail("Invalid reanchor target.");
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
    /** Update a picture in place so that grouping, crop, layering, geometry,
     * selection and annotations keep the owning object identity. */
    replaceImage(target: PresentationNodeTarget, bytes: Uint8Array, mimeType: string, options?: KernelOpOptions): Promise<void> {
        return this.edit(async tx => {
            const { chunkId, nodeId } = target;
            const frame = await this.target(target), image = frame.children.find(child => child.tagName === "img");
            const object = frame.properties.object as unknown as PresentationObject;
            if (object?.kind !== "image" || !image || frame.properties.media || !mimeType.startsWith("image/"))
                return fail("Select a picture to replace.");
            validatePresentationMedia(bytes, mimeType);
            const stored = await this.store.putAsset(bytes, mimeType);
            const extension = mimeType === "image/jpeg" ? "jpg" : mimeType.split("/")[1]!;
            const path = "assets/" + stored.sha256 + "." + extension;
            const ref = presentationValue({ ...stored, path, mimeType });
            const view = this.loadedChunk(chunkId).view;
            const preview = view.records.nativePreview as unknown as PresentationMetadata["nativePreview"];
            let source = image.nodeId;
            if (preview?.some(entry => entry.feature === "emf-image" && entry.ownerId === nodeId)) {
                // This preview points at the old EMF. Keep both the original
                // image and its source relationship recoverable in one Undo.
                tx.set(chunkId, view.descriptor.rootNodeId, "record:nativePreview",
                    presentationValue(preview.filter(entry => entry.feature !== "emf-image" || entry.ownerId !== nodeId)));
                tx.deleted(chunkId, image.nodeId, true);
                source = this.id("image-source");
                tx.create(chunkId, source, nodeId, presentationPositionBetween(), "img");
                tx.set(chunkId, source, "attr:alt", image.attributes.alt ?? "");
            }
            tx.set(chunkId, source, "attr:src", path);
            tx.set(chunkId, source, "asset", ref);
            if (frame.properties.asset) tx.set(chunkId, nodeId, "asset", ref);
        }, options);
    }
    async loadAsset(ref: PresentationCasReference): Promise<CachedAsset> { this.ready(); return this.assetCache.load(ref.sha256, ref.mimeType, ref.byteLength, this.store); }
    async readMediaRange(ref: PresentationCasReference, offset: number, length: number): Promise<Uint8Array> { this.ready(); if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > ref.byteLength)
        fail("Media range is outside the resource."); return this.store.readRange(ref.sha256, offset, length); }
    async resolvePlayableUrl(ref: PresentationCasReference): Promise<string | undefined> { this.ready(); return this.store.resolvePlayableUrl?.(ref.sha256, ref.mimeType); }
    private async register(descriptor: SlideChunkDescriptor, load = true): Promise<void> {
        this.stylesDirty = this.outlineDirty = true;
        if (load) this.dirtySnapshotChunks.add(descriptor.chunkId);
        this.baseStyles = setPresentationStyles(this.baseStyles.tokens, this.baseStyles.themeCss, { ...this.baseStyles.presentation, slides: [...this.styles.presentation.slides.filter(s => s.chunkId !== descriptor.chunkId), descriptor] });
        const latest = decodeChunkManifest(await this.store.readManifest());
        this.manifest = { ...latest, chunkIndex: { ...latest.chunkIndex, [descriptor.chunkId]: { snapshotPath: `chunks/${descriptor.chunkId}.snap.bin`, opLogPath: `chunks/${descriptor.chunkId}.oplog.bin` } }, allocationHighWater: { actors: { ...latest.allocationHighWater?.actors, [this.options.actorId]: this.sequence }, clock: this.clock } };
        await this.store.writeManifest(encodeChunkManifest(this.manifest));
        this.styles = projectDefinitions(this.baseStyles);
        await this.store.writeStyles(this.baseStyles.tokens, this.baseStyles.themeCss);
        await this.client.registerChunk(descriptor.chunkId);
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
            fail("Unknown slide layout."); const id = this.id("slide"), chunkId = `slide.${id}`, rootNodeId = this.id("slide-root"), descriptor: SlideChunkDescriptor = { chunkId, commentCount: 0, slideId: id, rootNodeId, position: presentationPositionBetween(slides[index - 1]?.position, slides[index]?.position), ...(this.branch() !== "main" ? { deleted: true } : {}), slide: { slideId: id, rootNodeId, layoutId, ...(options.name ? { name: options.name } : {}) } };
            await this.register(descriptor);
            tx.newSlides.add(chunkId);
            tx.create(chunkId, rootNodeId, null, presentationPositionBetween(), "section");
            tx.set(chunkId, rootNodeId, "attr:data-office-kind", "slide");
            tx.set(chunkId, rootNodeId, "attr:data-office-story", "slide");
            tx.set(chunkId, rootNodeId, "slide", presentationValue(descriptor));
            tx.set(chunkId, rootNodeId, "slidePosition", descriptor.position);
            return chunkId;
        });
    }
    deleteSlide(chunkId: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId); if (this.getSlides().length <= 1)
        fail("The last slide cannot be deleted."); tx.deleted(chunkId, view.descriptor.rootNodeId, true); for (const root of view.roots)
        if (root.nodeId !== view.descriptor.rootNodeId)
            tx.deleted(chunkId, root.nodeId, true); }, options); }
    reorderSlide(chunkId: string, beforeChunkId?: string, options?: KernelOpOptions): Promise<void> { return this.edit(async (tx) => { const view = await this.ensure(chunkId), slides = this.getSlides().filter(s => s.chunkId !== chunkId), index = beforeChunkId ? slides.findIndex(s => s.chunkId === beforeChunkId) : slides.length; if (index < 0)
        fail("Unknown slide reorder target."); tx.set(chunkId, view.descriptor.rootNodeId, "slidePosition", presentationPositionBetween(slides[index - 1]?.position, slides[index]?.position)); }, options); }
    private readonly clipboardOwner = Symbol();
    captureObjects(sourceChunkId: string, nodeIds: readonly string[]): object {
        const view = this.loadedChunk(sourceChunkId).view, transforms = this.transforms(sourceChunkId), token = {};
        if (!nodeIds.length || nodeIds.length > 10000 || nodeIds.some(id => view.nodes.get(id)?.parentId !== view.descriptor.rootNodeId || !view.nodes.get(id)?.properties.object)) fail("Invalid slide object capture.");
        const p = this.styles.presentation.metadata.presentation;
        const layout = p.layouts.find(l => l.layoutId === view.descriptor.slide.layoutId);
        const master = p.masters.find(m => m.masterId === layout?.masterId);
        const themeClass = p.themes.find(t => t.themeId === master?.themeId)?.cssClass ?? "";
        objectCaptures.set(token, { owner: this.clipboardOwner, source: this.store, view, themeClass, themeCss: this.styles.themeCss, geometries: new Map(nodeIds.map(id => [id, transforms.geometry(id)])) });
        return token;
    }
    /** Clones current loaded subtrees, including pending CAS references, in one history entry. */
    cloneObjects(sourceChunkId: string, nodeIds: readonly string[], targetChunkId: string, offset: { readonly x: number; readonly y: number }, options: { readonly removeSources?: boolean; readonly snapshot?: object } = {}): Promise<string[]> {
        return this.edit(async tx => {
            if (!Array.isArray(nodeIds) || nodeIds.length === 0 || nodeIds.length > 10000 || !offset || !Number.isFinite(offset.x) || !Number.isFinite(offset.y)) fail("Invalid object clone request.");
            const snapshot = options.snapshot ? objectCaptures.get(options.snapshot) ?? fail("Unknown clipboard source.") : undefined;
            const external = !!snapshot && snapshot.owner !== this.clipboardOwner;
            if (external && options.removeSources) fail("A different document cannot delete the source objects.");
            const target = await this.ensure(targetChunkId), selected = new Set(nodeIds);
            if (snapshot && (snapshot.view.chunkId !== sourceChunkId || nodeIds.some(id => !snapshot.geometries.has(id)))) fail("Clipboard selection changed.");
            if (snapshot && options.removeSources && (await this.ensure(sourceChunkId)).projection !== snapshot.view.projection)
                throw new DocumentError("RevisionConflict", "The source slide changed after cut.");
            const source = snapshot?.view ?? await this.ensure(sourceChunkId);
            const roots = [...selected].map(id => source.nodes.get(id) ?? fail("Unknown clone object."));
            for (const root of roots) {
                if (!root.properties.object || root.parentId !== source.descriptor.rootNodeId) fail("Only top-level slide objects can be cloned.");
            }
            const transferred = external && snapshot ? await prepareObjectTransfer(snapshot, roots, this.store, validatePresentationMedia, () => this.id("pptclip")) : undefined;
            const remap = new Map<string, string>();
            const collect = (node: SlideNodeView): void => { remap.set(node.nodeId, this.id("copy")); for (const child of node.children) collect(child); };
            roots.forEach(collect);
            const charts = ((source.records.charts ?? []) as unknown as PresentationMetadata["charts"]).filter(c => remap.has(c.nodeId)).map(c => transferred?.charts.get(c.chartId) ?? c);
            for (const chart of charts) { remap.set(chart.chartId, this.id("chart")); remap.set(chart.dataSetId, this.id("chart-data")); }
            const positions = new Map(source.projection.nodes.map(node => [node.nodeId, node.position]));
            const copy = (node: SlideNodeView, parentId: string, position: string): void => {
                const id = remap.get(node.nodeId)!;
                tx.create(targetChunkId, id, parentId, position, node.tagName);
                for (const [field, value] of Object.entries(transferred?.properties.get(node.nodeId) ?? node.properties)) {
                    if (["tagName", "sourceIdentity", "textStart", "textEnd", "attr:data-node-id", "slide", "slidePosition"].includes(field) || field.startsWith("record:") || field.startsWith("annotation:") || field.startsWith("nativeAnnotation:") || field.startsWith(definitionPrefix) || field.startsWith("chart-data:") || field.startsWith("reply:")) continue;
                    if (field === "object") {
                        const object = value as unknown as PresentationObject;
                        const copied = { ...object, nodeId: id };
                        if (copied.kind === "chart") copied.chartId = remap.get(copied.chartId)!;
                        if (copied.kind === "connector") {
                            for (const key of ["startNodeId", "endNodeId"] as const) {
                                const bound = copied[key];
                                if (bound && remap.has(bound)) copied[key] = remap.get(bound)!;
                                else if (external || sourceChunkId !== targetChunkId) {
                                    delete copied[key];
                                    delete copied[key === "startNodeId" ? "startSite" : "endSite"];
                                }
                            }
                        }
                        tx.set(targetChunkId, id, field, presentationValue(copied));
                    } else tx.set(targetChunkId, id, field, value);
                }
                if (node.tagName === "#text" || node.tagName === "br") {
                    const text = PRESENTATION_TEXT_START + (node.text ?? "") + PRESENTATION_TEXT_END, op = tx.insert(targetChunkId, 0, text);
                    tx.set(targetChunkId, id, "textStart", presentationValue(op.opId));
                    tx.set(targetChunkId, id, "textEnd", presentationValue(presentationItem(op.opId, text.length - 1)));
                    for (const mark of source.projection.marks) {
                        const from = Math.max(node.from ?? 0, mark.from), to = Math.min(node.to ?? 0, mark.to);
                        if (to > from) tx.op(targetChunkId, { kind: "mark", context: [{ start: op.opId, length: text.length }], start: presentationItem(op.opId, from - node.from! + 1), end: presentationItem(op.opId, to - node.from!), key: mark.key, value: mark.value, expand: "after" });
                    }
                }
                for (const child of node.children) copy(child, id, positions.get(child.nodeId)!);
            };
            let position = target.projection.nodes.filter(n => n.parentId === target.descriptor.rootNodeId && !n.deleted).slice(-1)[0]?.position;
            const transforms = snapshot ? undefined : this.transforms(sourceChunkId);
            for (const root of roots) {
                position = presentationPositionBetween(position);
                copy(root, target.descriptor.rootNodeId, position);
                const geometry = snapshot?.geometries.get(root.nodeId) ?? transforms!.geometry(root.nodeId), id = remap.get(root.nodeId)!;
                for (const [field, value] of Object.entries({ ...geometry, x: geometry.x + offset.x, y: geometry.y + offset.y })) tx.set(targetChunkId, id, field, value);
            }
            const record = (field: string, values: unknown[]): void => { if (values.length) tx.set(targetChunkId, target.descriptor.rootNodeId, "record:" + field, presentationValue([...(target.projection.properties[target.descriptor.rootNodeId]?.["record:" + field] as unknown as unknown[] ?? []), ...values])); };
            record("charts", charts.map(c => ({ ...c, nodeId: remap.get(c.nodeId)!, chartId: remap.get(c.chartId)!, dataSetId: remap.get(c.dataSetId)!, ...(c.titleNodeId ? { titleNodeId: remap.get(c.titleNodeId) } : {}) })));
            const dataIds = new Set(charts.map(c => c.dataSetId));
            record("dataSets", ((source.records.dataSets ?? []) as unknown as PresentationMetadata["dataSets"]).filter(d => dataIds.has(d.dataSetId)).map(d => ({ ...d, dataSetId: remap.get(d.dataSetId)! })));
            record("hyperlinks", ((source.records.hyperlinks ?? []) as unknown as PresentationMetadata["hyperlinks"]).filter(l => remap.has(l.nodeId) && (!external || !l.slideId && !!l.target && /^(?:https?:\/\/|mailto:)/i.test(l.target))).map(l => ({ ...l, nodeId: remap.get(l.nodeId)! })));
            if (options.removeSources) for (const root of roots) tx.deleted(sourceChunkId, root.nodeId, true);
            return roots.map(root => remap.get(root.nodeId)!);
        });
    }
    duplicateSlide(chunkId: string): Promise<string> {
        return this.edit(async (tx) => {
            const source = await this.ensure(chunkId), id = this.id("slide"), nextId = `slide.${id}`, rootId = this.id("slide-root"), slides = this.getSlides(), at = slides.findIndex(s => s.chunkId === chunkId), descriptor: SlideChunkDescriptor = { ...source.descriptor, commentCount: 0, ...(this.branch() !== "main" ? { deleted: true } : {}), chunkId: nextId, slideId: id, rootNodeId: rootId, position: presentationPositionBetween(source.descriptor.position, slides[at + 1]?.position), slide: { ...source.descriptor.slide, slideId: id, rootNodeId: rootId } };
            await this.register(descriptor);
            tx.newSlides.add(nextId);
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
                    return presentationValue((source.records.dataSets as unknown as PresentationMetadata["dataSets"]).map(data => ({ ...data, dataSetId: remap.get(data.dataSetId) ?? data.dataSetId })));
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
                if (["tagName", "sourceIdentity", "textStart", "textEnd", "slide", "slidePosition"].includes(field) || field.startsWith("annotation:") || field.startsWith("nativeAnnotation:") || field.startsWith(definitionPrefix) || field.startsWith("chart-data:") || field.startsWith("reply:"))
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
    } await this.finish(await this.applyLocalOperations(tx.operations)); destination.push({ chunks: entry.chunks, branch: entry.branch, inverse: tx.inverse }); return true; }); }
    undo(): Promise<boolean> { return this.compensate(this.undoStack, this.redoStack); }
    redo(): Promise<boolean> { return this.compensate(this.redoStack, this.undoStack); }
    private observeDefinition(op: OpEnvelope): void {
        const p = op.payload;
        if (p.kind === "suggestion-status") {
            const group = this.pendingDefinitions.get(p.branchId);
            if (group) {
                for (const id of p.hunkIds) group.delete(id);
                if (!group.size) this.pendingDefinitions.delete(p.branchId);
            }
        } else if (op.branchId !== "main" && (p.kind === "map-set" || p.kind === "map-delete") && p.key.startsWith(definitionPrefix)) {
            const group = this.pendingDefinitions.get(op.branchId) ?? new Map<string, OpEnvelope>();
            group.set(itemKey(op.opId), op);
            this.pendingDefinitions.set(op.branchId, group);
        }
    }
    /** Capture main-branch values before the accepted projection replaces them.
     * Review metadata and item aliases remain monotonic across undo and redo. */
    private acceptedHistory(result: KernelApplyResult): History | undefined {
        const accepted = new Set(result.operations.flatMap(op => op.payload.kind === "suggestion-status" ?
            op.payload.acceptedOps?.map(entry => itemKey(entry.opId)) ?? [] : []));
        const newSlides = new Set<string>();
        for (const { opId, chunkId, payload: p } of result.operations) {
            if (p.kind === "tree-create" && p.parentId === null && accepted.has(itemKey(opId)) &&
                p.nodeId === this.loadedChunk(chunkId).view.descriptor.rootNodeId) newSlides.add(chunkId);
        }
        const inverse: Inverse[] = [];
        for (const { opId, chunkId, payload: p } of result.operations) {
            if (!accepted.has(itemKey(opId)) || !needsInverse(newSlides, chunkId, p)) continue;
            const { projection, index } = this.loadedChunk(chunkId);
            const append = (payload: KernelOpPayload): void => { inverse.push({ chunkId, payload }); };
            if (p.kind === "map-set" || p.kind === "map-delete") {
                const value = projection.properties[p.nodeId]?.[p.key];
                append(value === undefined ? { kind:"map-delete", nodeId:p.nodeId, key:p.key } : { kind:"map-set", nodeId:p.nodeId, key:p.key, value });
            } else if (p.kind === "tree-create") append({ kind:"tree-delete", nodeId:p.nodeId, deleted:true });
            else if (p.kind === "tree-delete" || p.kind === "tree-move") {
                const original = projection.nodes.find(n=>n.nodeId===p.nodeId);
                if (original) append(p.kind === "tree-delete" ? {kind:p.kind,nodeId:p.nodeId,deleted:original.deleted} :
                    {kind:p.kind,nodeId:p.nodeId,parentId:original.parentId,position:original.position});
            } else if (p.kind === "text-insert") append({ kind:"text-delete",spans:[{start:opId,length:p.text.length}] });
            else if (p.kind === "text-delete") append({ kind:"text-restore",spans:p.spans,deletion:opId });
            else if (p.kind === "text-restore") append({ kind:"text-delete",spans:p.spans });
            else if (p.kind === "mark") {
                const a = index.locate(p.start), b = index.locate(p.end);
                if (!a || !b) continue; // newly inserted text carries its own marks
                const from = a.offset, to = b.offset + 1;
                const marks = projection.marks.filter(m => m.key === p.key && m.from < to && m.to > from);
                const points = [...new Set([from,to,...marks.flatMap(m=>[Math.max(from,m.from),Math.min(to,m.to)])])].sort((a,b)=>a-b);
                for (let i=1;i<points.length;i++) {
                    const left = points[i-1]!, right = points[i]!;
                    append({ ...p, start:index.itemAt(left), end:index.itemAt(right-1), value:marks.find(m=>m.from<=left&&m.to>=right)?.value ?? null });
                }
            }
        }
        return inverse.length ? {branch:"main",chunks:result.changedChunkIds,inverse:inverse.reverse()} : undefined;
    }
    private manage(kind: "acceptHunk" | "rejectHunk" | "acceptBranch" | "rejectBranch", branchId: `sug:${string}`, hunkId?: string): Promise<void> {
        return this.reviewSuggestions(branchId, kind === "acceptHunk" || kind === "acceptBranch", hunkId === undefined ? undefined : [hunkId]);
    }
    reviewSuggestions(branchId: `sug:${string}`, accept: boolean, ids?: readonly string[]): Promise<void> {
        return this.enqueue(async () => {
            const known = this.branches.get(branchId);
            // Old single-owner directories can be upgraded without a branch scan.
            if (ids && known?.size === 1 && ids.some(id => !this.reviews.has(id))) await this.ensureChunksLoaded([...known]);
            const selection = ids ? this.reviews.select(branchId, ids) : undefined;
            const chunks = selection?.chunkIds ?? (this.styles.presentation.collaboration?.pendingHunks === undefined && known
              ? [...known] : this.reviews.chunks(branchId, known));
            if (!chunks.length) return;
            await this.ensureChunksLoaded(chunks);
            const pending = this.pendingDefinitions.get(branchId);
            if (accept && pending) for (const id of selection?.hunkIds ?? pending.keys()) {
                const op = pending.get(id);
                if (!op) continue;
                const payload = op.payload;
                if ((payload.kind === "map-set" || payload.kind === "map-delete") && payload.key.startsWith(definitionPrefix)) {
                    this.assertDefinitionsAllowed();
                    if (payload.kind === "map-set") {
                        const edit = parseDefinition(payload.value);
                        if (!checkDefinitionVersion(this.styles, payload.key, edit)) throw new DocumentError("RevisionConflict", "The presentation definition changed after the suggestion was created.");
                        applyDefinition(this.styles, edit);
                    }
                }
            }
            const itemAliases = { prefix: "presentation" as const, roots: Object.fromEntries(chunks.map(id => [id, this.loadedChunk(id).view.descriptor.rootNodeId])) };
            const result = await this.client.manageSuggestionBranch(selection
                ? { kind: accept ? "acceptHunk" : "rejectHunk", branchId, hunkIds: selection.hunkIds, itemAliases }
                : { kind: accept ? "acceptBranch" : "rejectBranch", branchId, itemAliases });
            const history = accept ? this.acceptedHistory(result) : undefined;
            await this.finish(result);
            if (history) { this.undoStack.push(history); this.redoStack.length = 0; }
        });
    }
    acceptBranch(branchId: `sug:${string}`): Promise<void> { return this.manage("acceptBranch", branchId); }
    rejectBranch(branchId: `sug:${string}`): Promise<void> { return this.manage("rejectBranch", branchId); }
    acceptHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.manage("acceptHunk", branchId, hunkId); }
    rejectHunk(branchId: `sug:${string}`, hunkId: string): Promise<void> { return this.manage("rejectHunk", branchId, hunkId); }
    runAffectsDefinitions(agentRunId: string): boolean {
        return Object.values(this.styles.presentation.catalogOperations ?? {}).some(op => op.agentRunId === agentRunId &&
            (op.payload.kind === "map-set" || op.payload.kind === "map-delete") && op.payload.key.startsWith(definitionPrefix));
    }
    revertAgentRun(agentRunId: string): Promise<void> {
        return this.enqueue(async () => {
            if (this.runAffectsDefinitions(agentRunId)) this.assertDefinitionsAllowed();
            await this.ensureChunksLoaded([...(this.runs.get(agentRunId) ?? [])]);
            await this.finish(await this.client.revertAgentRun(agentRunId));
        });
    }
    async connect(): Promise<void> { this.ready(); if (!this.options.transport || this.connected)
        return; await this.options.transport.connect(this.manifest.documentId); this.connected = true; this.options.transport.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: this.history.vector() })); }
    disconnect(): void { this.connected = false; this.options.transport?.disconnect(); }
    sendPresence(presence: Omit<ActorPresence, "actorId" | "actorKind">): void { this.ready(); this.options.transport?.sendPresence({ ...presence, actorId: this.options.actorId, actorKind: this.options.actorKind ?? "human" }); }
    getPresence(): readonly ActorPresence[] { return [...this.peers.values()]; }
    private async receiveSnapshot(snapshot: KernelChunkSnapshot, bytes: Uint8Array): Promise<void> {
        const id = snapshot.chunkId;
        await this.pending.get(id);
        const loaded = this.loaded.has(id), known = Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, id);
        const candidate = createDocumentKernel({ actorId: this.options.actorId, allowDirectCommit: this.options.allowDirectCommit ?? false });
        if (!loaded && known) {
            candidate.loadDecodedChunk(await readIndexedChunk(this.store, this.manifest, id));
            candidate.rehydrateDecodedCompactedChunk(snapshot);
        } else candidate.loadDecodedChunk(snapshot);
        const { view, catalog, assets } = inspectSlideSnapshot(snapshot, candidate.projectChunk(id), this.baseStyles);
        // Registration, client state, persistent bytes and receipt history stay
        // untouched until validation of the entire incoming page succeeds.
        if (!known) await this.register(view.descriptor, false);
        const latest = decodeChunkManifest(await this.store.readManifest());
        let received = snapshot, operations: readonly OpEnvelope[], data: Uint8Array;
        if (loaded) {
            const result = await this.client.applyRemoteFrame(bytes);
            operations = result.operations;
            this.dirtySnapshotChunks.add(id);
            data = await this.client.exportChunkSnapshot(id);
        } else {
            received = candidate.exportChunkForCodec(id);
            operations = received.operations;
            data = encodeChunkSnapshot(received);
        }
        let clock = Math.max(this.clock, latest.chunkIndex[id]?.compactedClock ?? 0, snapshot.stateCheckpoint?.clock ?? 0);
        for (const op of operations) clock = Math.max(clock, op.clock);
        await this.store.commitChunkSnapshot(id, data, clock);
        this.dirtySnapshotChunks.delete(id);
        this.compactedChunks.delete(id);
        this.manifest = decodeChunkManifest(await this.store.readManifest());
        this.clock = Math.max(clock, this.manifest.allocationHighWater?.clock ?? 0);
        this.sequence = Math.max(this.sequence, vectorSeq(received.versionVector, this.options.actorId),
            vectorSeq(this.manifest.allocationHighWater?.actors ?? {}, this.options.actorId));
        observeSnapshot(this.history, received);
        // Compacted slide order, deletion and definition registers also drive
        // directory queries even while a page remains cold.
        const observed = [...catalog, ...operations];
        this.observe(observed);
        if (!loaded) {
            const shared = this.baseStyles.presentation;
            const slides = shared.slides.map(slide => slide.chunkId !== id ? slide : { ...view.descriptor, commentCount: view.annotations.length });
            this.baseStyles = setPresentationStyles(this.baseStyles.tokens, this.baseStyles.themeCss, { ...shared, slides, assets });
            this.styles = projectDefinitions(this.baseStyles);
            this.stylesDirty = true;
        }
        await this.updateCatalog(observed, new Map([[id, observed]]));
        if (loaded) {
            this.loadedChunk(id).formatRevision++;
            await this.refresh([id]);
        }
        for (const listener of this.listeners) listener([id]);
    }
    private async receive(bytes: Uint8Array): Promise<void> {
        const frame = decodeSyncFrame(bytes);
        if (frame.kind === "stateVector") {
            if (!this.connected)
                return;
            const reply = {
                store: this.store, history: this.history, peer: frame.versionVector, importPrefix: "presentation-import:",
                unflushed: this.compactedChunks,
                loadedSnapshot: (id: string) => this.loaded.has(id) ? this.client.exportChunkSnapshot(id) : undefined,
                send: (data: Uint8Array) => this.options.transport?.sendSyncFrame(data),
                sendDelta: (ops: readonly OpEnvelope[]) => this.broadcast(ops),
            };
            await respondToStateVector(reply);
            return;
        }
        if (frame.kind === "resyncRequired") fail("Presentation snapshot exceeds the sync budget. Resync required for " + frame.chunkIds.join(", "));
        if (frame.kind === "chunkSnapshot") {
            const id = frame.snapshot.chunkId;
            const sync = this.receiveSnapshot(frame.snapshot, bytes);
            this.syncing.set(id, sync);
            try { await sync; } finally { this.syncing.delete(id); }
            return;
        }
        if (frame.kind === "presence") {
            this.peers.set(frame.presence.actorId, frame.presence);
            return;
        }
        if (frame.kind !== "opBatch")
            return;
        const operations = frame.operations.filter(op => !this.history.contains(op));
        const unknown = new Map<string, OpEnvelope[]>();
        for (const op of operations) if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, op.chunkId)) {
            const batch = unknown.get(op.chunkId) ?? [];
            batch.push(op);
            unknown.set(op.chunkId, batch);
        }
        const additions = new Map<string, SlideChunkDescriptor>();
        for (const [id, batch] of unknown) {
            const candidate = createDocumentKernel({ actorId: "presentation-validation", allowDirectCommit: this.options.allowDirectCommit ?? false });
            candidate.applyRemoteOps(batch);
            // An accepted suggestion can arrive alongside its original overlay.
            const descriptors = batch.filter(op => op.payload.kind === "map-set" && op.payload.key === "slide");
            const branch = descriptors.find(op => op.branchId === "main")?.branchId ?? descriptors[0]?.branchId;
            const { root, descriptor } = projectedSlideIdentity(candidate.projectChunk(id, branch));
            additions.set(id, root.deleted || branch !== "main" ? { ...descriptor, deleted: true } : descriptor);
        }
        if (additions.size) validatePresentationSharedData({ ...this.styles.presentation, slides: [...this.styles.presentation.slides, ...additions.values()] });
        for (const { payload, chunkId } of operations) {
            const root = (payload.kind === "map-set" || payload.kind === "map-delete") && payload.key.startsWith(definitionPrefix)
                ? (this.styles.presentation.slides.find(s => s.chunkId === chunkId) ?? additions.get(chunkId))?.rootNodeId : undefined;
            validateSlidePayload(payload, root);
        }
        this.observe(operations);
        for (const descriptor of additions.values()) await this.register(descriptor, false);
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
    compact(confirmedVector: VersionVector): Promise<CompactionStats> {
        return this.enqueue(async () => {
            this.ready();
            const activeAnchors: ItemRangeAnchor[] = [], protectedSpans: ItemSpan[] = [];
            for (const { view } of this.loaded.values()) for (const annotation of view.annotations) {
                if (annotation.anchor.kind === "item-range") activeAnchors.push(...annotation.anchors ?? [annotation.anchor]);
            }
            for (const stack of [this.undoStack, this.redoStack]) for (const entry of stack) for (const { payload } of entry.inverse) {
                if (payload.kind === "text-delete" || payload.kind === "text-restore") {
                    for (const span of payload.spans) protectedSpans.push(span);
                } else if (payload.kind === "mark") {
                    protectedSpans.push({ start: payload.start, length: 1 }, { start: payload.end, length: 1 });
                }
            }
            const stats = await this.client.compact({ confirmedVector, activeAnchors, protectedSpans });
            for (const id of this.loaded.keys()) {
                this.compactedChunks.add(id);
                this.dirtySnapshotChunks.add(id);
            }
            return stats;
        });
    }
    flush(): Promise<void> {
        return this.enqueue(async () => {
            this.ready();
            if (!this.dirtySnapshotChunks.size && !this.stylesDirty && !this.outlineDirty) return;
            for (const id of this.dirtySnapshotChunks) {
                const bytes = await this.client.exportChunkSnapshot(id);
                await this.store.commitChunkSnapshot(id, bytes, this.clock);
                this.dirtySnapshotChunks.delete(id);
                this.compactedChunks.delete(id);
            }
            if (this.stylesDirty) {
                const slides = this.styles.presentation.slides.map(s => this.loaded.get(s.chunkId)?.view.descriptor ?? s), assets = { ...this.baseStyles.presentation.assets };
                for (const { view } of this.loaded.values())
                    for (const node of view.nodes.values())
                        if (node.properties.asset) {
                            const ref = node.properties.asset as unknown as PresentationCasReference;
                            assets[ref.path] = ref;
                        }
                this.baseStyles = setPresentationStyles(this.baseStyles.tokens, this.baseStyles.themeCss, { ...this.baseStyles.presentation, slides, assets, collaboration: { pendingHunks: this.reviews.directory(), branchChunks: Object.fromEntries([...this.branches].map(([id, chunks]) => [id, [...chunks]])), agentRunChunks: Object.fromEntries([...this.runs].map(([id, chunks]) => [id, [...chunks]])) } });
                this.styles = projectDefinitions(this.baseStyles);
                await this.store.writeStyles(this.baseStyles.tokens, this.baseStyles.themeCss);
                this.collaborationDirty = false;
                this.stylesDirty = false;
            }
            if (this.outlineDirty) {
                const latest = decodeChunkManifest(await this.store.readManifest());
                const outline = this.getSlides().map((s, i) => ({ nodeId: s.rootNodeId, chunkId: s.chunkId, title: s.slide.name ?? `Slide ${i + 1}`, level: 0 }));
                const manifest = { ...latest, outline };
                await this.store.writeManifest(encodeChunkManifest(manifest));
                this.manifest = manifest;
                this.outlineDirty = false;
            }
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
    } this.readPins.clear(); this.dirtySnapshotChunks.clear(); this.compactedChunks.clear(); this.loaded.clear(); this.pending.clear(); this.history.clear(); this.branches.clear(); this.runs.clear(); this.reviews.clear(); this.peers.clear(); this.pendingDefinitions.clear(); this.definitionListeners.clear(); this.catalogClocks.clear(); this.listeners.clear(); this.undoStack.length = 0; this.redoStack.length = 0; this.unsubs.length = 0; this.disposed = true; if (failure !== undefined)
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
