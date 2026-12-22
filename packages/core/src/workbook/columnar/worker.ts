import { DEFAULT_LOCAL_MESSAGE_BYTES, PERSISTED_DATA_LIMITS } from "../../chunk-package/limits.js";
import { markTransferredWorkbookSnapshot } from "./snapshot-ownership.js";
declare const URL: new (url: string, base: string) => {
    readonly href: string;
};
import { WorkbookKernelSession } from "./workbook-session.js";
import type { WorkbookKernelSessionOptions } from "./workbook-session.js";
import { DocumentError } from "../../errors.js";
import type { KernelAbortSignal, KernelMessageEndpoint } from "../../worker/protocol.js";
import type { ActorPresence, OpEnvelope } from "../../kernel/types.js";
declare const AbortController: new () => { readonly signal: KernelAbortSignal; abort(): void };
const PROTOCOL = "doffi-workbook-kernel-v3";
const SYNC_MESSAGE_BYTES = 32 * 1024 * 1024;
const methods = ["transferDrawing", "editDrawing", "editTable", "editHyperlink", "editRule", "validateCellInput", "setPrintSettings", "editDefinedName", "recalculate", "editComment", "open", "ensureChunksLoaded", "ensureViewport", "projectViewport", "querySemanticSlice", "setLayoutMetrics", "querySheetAxisMetrics", "resolveAxisWindow", "queryAxisPosition", "queryDrawingPositions", "readPreviewAsset", "readChartData", "getCell", "setCell", "setCells", "formatRanges", "applyNamedCellStyle", "defineNamedCellStyle", "setNamedCellStyleName", "removeNamedCellStyleName", "adjustDecimals", "moveSheet", "copySheet", "updateSheet", "setSheetVisibility", "setAxisHidden", "clearRanges", "fillRange", "setAxisSize", "setAxisSizes", "insertRows", "deleteRows", "insertColumns", "deleteColumns", "mergeCells", "unmergeCells", "setFreeze", "addSheet", "deleteSheet", "renameSheet", "findCellEdge", "sortRows", "findCells", "replaceAll", "filterRows", "applyFilter", "reapplyFilter", "clearFilter", "readFilterState", "readConditionalRules", "readVisualRules", "readCalculatedCells", "sortRange", "copyRangeCells", "pasteRange", "pasteGrid", "cutRange", "applyRemoteOps", "undo", "redo", "proposeStructure", "readSuggestionAnchor", "reviewSuggestions", "acceptBranch", "rejectBranch", "acceptHunk", "rejectHunk", "revertAgentRun", "flush", "dispose"] as const;
const signalAt = new Map<string, number>([["recalculate", 1], ["readChartData", 1], ["readPreviewAsset", 2], ["fillRange", 4],
    ["projectViewport", 1], ["filterRows", 3], ["applyFilter", 3], ["reapplyFilter", 1], ["readConditionalRules", 2], ["readVisualRules", 2],
    ["sortRows", 5], ["sortRange", 3], ["findCells", 3], ["replaceAll", 3]]);
const background = new Set(["copyRangeCells", "recalculate", "readPreviewAsset", "filterRows", "applyFilter", "reapplyFilter", "readConditionalRules", "readVisualRules", "fillRange", "sortRows", "sortRange", "findCells", "replaceAll"]);
const storageMethods = ["readManifest", "writeManifest", "readStyles", "writeStyles", "readChunk", "writeChunkDelta", "commitChunkSnapshot", "readRange", "putAsset", "listOverlays", "readOverlay", "writeOverlay"] as const;
export const DEFAULT_WORKBOOK_WORKER_URL = "./workbook-worker.js";
export function resolveDefaultWorkbookWorkerUrl(): string { return new URL("./workbook-worker.js?no-inline", import.meta.url).href; }
export interface WorkbookWorkerClientOptions {
    readonly createWorker?: () => KernelMessageEndpoint;
    readonly workerUrl?: string;
    readonly inlineFallback?: boolean;
    readonly maxPendingRequests?: number;
    readonly requestTimeoutMs?: number;
    readonly maxMessageBytes?: number;
}
type Message = {
    protocol: string;
    kind: string;
    id?: number;
    method?: string;
    args?: unknown[];
    value?: unknown;
    error?: string;
    documentError?: import("../../contracts/events.js").DocumentErrorData;
    event?: string;
};
const platform = globalThis as unknown as {
    Worker?: new (url: string) => KernelMessageEndpoint;
    setTimeout(callback: () => void, ms: number): unknown;
    clearTimeout(timer: unknown): void;
};
function buffers(value: unknown, result: ArrayBuffer[] = []): ArrayBuffer[] {
    if (ArrayBuffer.isView(value)) {
        if (value.buffer instanceof ArrayBuffer && !result.includes(value.buffer))
            result.push(value.buffer);
    }
    else if (value && typeof value === "object")
        for (const item of Object.values(value))
            buffers(item, result);
    return result;
}
function checkMessage(value: unknown, maxBytes: number = DEFAULT_LOCAL_MESSAGE_BYTES, maxValues: number = PERSISTED_DATA_LIMITS.maxValues): void {
    let bytes = 0, count = 0;
    const seen = new Set<object>();
    // Traverse at bounded depth without queuing millions of sibling records.
    function visit(item: unknown, depth: number): void {
        if (++count > maxValues || depth > 64)
            throw new Error("Workbook RPC depth/value budget exceeded.");
        if (item === null || item === undefined || typeof item === "boolean")
            bytes += 8;
        else if (typeof item === "number") {
            if (!Number.isFinite(item))
                throw new Error("Nonfinite Workbook RPC scalar.");
            bytes += 8;
        }
        else if (typeof item === "string")
            bytes += item.length * 3;
        else if (item instanceof ArrayBuffer)
            bytes += item.byteLength;
        else if (ArrayBuffer.isView(item)) {
            if (!(item.buffer instanceof ArrayBuffer))
                throw new Error("Workbook RPC requires owned binary buffers.");
            bytes += item.byteLength;
        }
        else if (typeof item === "object") {
            if (seen.has(item))
                return;
            seen.add(item);
            if (!Array.isArray(item) && Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null)
                throw new Error("Workbook RPC requires plain data.");
            if (Array.isArray(item) && item.length > maxValues - count)
                throw new Error("Workbook RPC depth/value budget exceeded.");
            for (const key in item)
                if (Object.prototype.hasOwnProperty.call(item, key))
                    visit((item as Record<string, unknown>)[key], depth + 1);
        }
        else
            throw new Error("Unsupported Workbook RPC value.");
        if (bytes > maxBytes)
            throw new Error("Workbook RPC byte budget exceeded.");
    }
    visit(value, 0);
}
function validId(id: unknown): id is number { return typeof id === "number" && Number.isSafeInteger(id) && id > 0; }
function valid(message: unknown): message is Message { return !!message && typeof message === "object" && (message as Message).protocol === PROTOCOL; }
/** Whole-session ownership stays in the Worker. Storage and optional transport remain
 * host capabilities, reached through bounded reverse RPC; viewport buffers transfer. */
export function createWorkbookWorkerSession(options: WorkbookKernelSessionOptions, config: WorkbookWorkerClientOptions): WorkbookKernelSession {
    for (const value of [config.maxPendingRequests ?? 64, config.requestTimeoutMs ?? 30000, config.maxMessageBytes ?? DEFAULT_LOCAL_MESSAGE_BYTES])
        if (!Number.isSafeInteger(value) || value < 1)
            throw new Error("Invalid Workbook Worker budget.");
    const endpoint = config.createWorker?.() ?? (platform.Worker ? new platform.Worker(config.workerUrl ?? resolveDefaultWorkbookWorkerUrl()) : undefined);
    if (!endpoint)
        throw new Error("Workbook Worker requires a host URL/factory or explicit inlineFallback.");
    const pending = new Map<number, {
        resolve(value: unknown): void;
        reject(error: Error): void;
        cleanup(): void;
    }>(), change = new Set<(ids: readonly string[]) => void>(), presence = new Set<(p: ActorPresence) => void>();
    let next = 0, disposed = false;
    const summary: WorkbookWorkerSummary = {};
    const proposals = new Map<string, Map<string, OpEnvelope>>();
    let suggestionVersion = 0;
    const project = (changes: readonly OpEnvelope[]): void => {
        if (changes.length) suggestionVersion++;
        for (const op of changes) {
            const p = op.payload;
            if (p.kind === "suggestion-status") {
                const group = proposals.get(p.branchId);
                for (const id of p.hunkIds) if (group?.get(id)?.chunkId === op.chunkId) group.delete(id);
                if (!group?.size) proposals.delete(p.branchId);
            } else {
                let group = proposals.get(op.branchId);
                if (!group) proposals.set(op.branchId, group = new Map());
                group.set(op.opId.actor + ":" + op.opId.seq, op);
            }
        }
    };
    const request = (method: string, args: unknown[], signal?: KernelAbortSignal): Promise<unknown> => {
        if (signal?.aborted) return Promise.reject(new DocumentError("OperationCancelled", "Workbook request was cancelled."));
        if (disposed)
            return Promise.reject(new Error("Workbook Worker disposed."));
        if (pending.size >= (config.maxPendingRequests ?? 64))
            return Promise.reject(new Error("Workbook Worker pending request budget exceeded."));
        const id = ++next;
        return new Promise((resolve, reject) => {
            const cancel = (): void => { const task = pending.get(id); if (!task) return; pending.delete(id); task.cleanup(); endpoint.postMessage({ protocol: PROTOCOL, kind: "cancel", id }); reject(new DocumentError("OperationCancelled", "Workbook request was cancelled or timed out.")); };
            const timer = platform.setTimeout(cancel, config.requestTimeoutMs ?? 30000);
            const cleanup = (): void => { platform.clearTimeout(timer); signal?.removeEventListener("abort", cancel); };
            pending.set(id, { resolve, reject, cleanup }); signal?.addEventListener("abort", cancel, { once: true });
            try { endpoint.postMessage({ protocol: PROTOCOL, kind: "call", id, method, args }); } catch (error) { pending.delete(id); cleanup(); reject(error); }
        });
    };
    const onMessage = (event: {
        readonly data: unknown;
    }): void => {
        if (!valid(event.data))
            return;
        const message = event.data;
        // Response data and events come from our own Worker. In particular,
        // never walk the styles/manifest tree again on the UI thread.
        if (message.kind === "response" && validId(message.id)) {
            const task = pending.get(message.id);
            if (!task) return;
            pending.delete(message.id);
            try {
                task.cleanup();
                if (message.error !== undefined)
                    throw message.documentError ? new DocumentError(message.documentError.code, message.documentError.message, message.documentError.details) : new Error(message.error);
                const result = message.value as { result: unknown; summary?: WorkbookWorkerSummary };
                if (!result || typeof result !== "object" || !("result" in result))
                    throw new Error("Malformed Workbook Worker response.");
                if (result.summary) {
                    if (result.summary.suggestions) project(result.summary.suggestions);
                    Object.assign(summary, result.summary);
                }
                task.resolve(result.result);
            } catch (error) { task.reject(error instanceof Error ? error : new Error(String(error))); }
        }
        else if (message.kind === "store" && validId(message.id)) {
            void Promise.resolve().then(() => {
                checkMessage(message, config.maxMessageBytes);
                if (!storageMethods.includes(message.method as typeof storageMethods[number]))
                    throw new Error("Unsupported Workbook storage method.");
                const method = options.store[message.method as typeof storageMethods[number]] as ((...args: unknown[]) => Promise<unknown>) | undefined;
                return method?.apply(options.store, message.args ?? []);
            }).then(value => endpoint.postMessage({ protocol: PROTOCOL, kind: "storeResponse", id: message.id, value }, buffers(value)))
                .catch(error => endpoint.postMessage({ protocol: PROTOCOL, kind: "storeResponse", id: message.id, error: String(error) }));
        }
        else if (message.kind === "event") {
            if (message.event === "operations") options.onLocalOperations?.(message.value as readonly OpEnvelope[]);
            else if (message.event === "suggestions") project(message.value as readonly OpEnvelope[]);
            else if (message.event === "previewRevision") summary.previewRevision = message.value as number;
            else if (message.event === "styles") Object.assign(summary, { styles: message.value });
            else if (message.event === "change")
                change.forEach(listener => listener(message.value as string[]));
            else if (message.event === "presence")
                presence.forEach(listener => listener(message.value as ActorPresence));
            else if (message.event === "sync")
                options.transport?.sendSyncFrame(message.value as Uint8Array);
            else if (message.event === "sendPresence")
                options.transport?.sendPresence(message.value as ActorPresence);
        }
    };
    endpoint.addEventListener("message", onMessage);
    const offSync = options.transport?.onSyncFrame(frame => endpoint.postMessage({ protocol: PROTOCOL, kind: "sync", value: frame })), offPresence = options.transport?.onPresence(value => endpoint.postMessage({ protocol: PROTOCOL, kind: "presence", value }));
    const initialized = request("initialize", [{ actorId: options.actorId, maxMessageBytes: config.maxMessageBytes, maxResidentTiles: options.maxResidentTiles, actorKind: options.actorKind, allowDirectCommit: options.allowDirectCommit, hostLocale: options.hostLocale, transport: !!options.transport, capture: !!options.onLocalOperations, managesAssetIndex: options.store.managesAssetIndex }]);
    void initialized.catch(() => { });
    const proxy = new Proxy({}, { get(_target, key) {
            if (key === "options")
                return options;
            if (key === "store")
                throw new Error("Worker-owned tiles are available through binary projectViewport/getCell.");
            if (key === "previewRevision") return summary.previewRevision ?? 0;
            if (key === "canUndo" || key === "canRedo") return summary[key] ?? false;
            if (key === "loadedChunkIds")
                return summary?.loaded ?? [];
            if (key === "getStyles")
                return () => summary?.styles;
            if (key === "getManifest")
                return () => summary?.manifest;
            if (key === "suggestionVersion") return suggestionVersion;
            if (key === "suggestions")
                return (branchId?: string) => branchId ? [...proposals.get(branchId)?.values() ?? []] : [...proposals.values()].flatMap(group => [...group.values()]);
            if (key === "onChange")
                return (listener: (ids: readonly string[]) => void) => { change.add(listener); return () => change.delete(listener); };
            if (key === "onPresence")
                return (listener: (p: ActorPresence) => void) => { presence.add(listener); return () => presence.delete(listener); };
            if (key === "sendPresence")
                return (value: unknown) => endpoint.postMessage({ protocol: PROTOCOL, kind: "sendPresence", value });
            if (methods.includes(key as typeof methods[number]))
                return async (...args: unknown[]) => {
                    try {
                        await initialized;
                        if (key === "open" && options.transport)
                            await options.transport.connect(decodeChunkManifest(await options.store.readManifest()).documentId);
                        const signalIndex = signalAt.get(String(key));
                        return await request(String(key), signalIndex === undefined ? args : args.slice(0, signalIndex), signalIndex === undefined ? undefined : args[signalIndex] as KernelAbortSignal | undefined);
                    }
                    finally {
                        if (key === "dispose") {
                            disposed = true;
                            offSync?.();
                            offPresence?.();
                            options.transport?.disconnect();
                            endpoint.removeEventListener("message", onMessage);
                            endpoint.terminate?.();
                            change.clear();
                            presence.clear();
                            for (const task of pending.values()) {
                                task.cleanup();
                                task.reject(new Error("Workbook Worker disposed."));
                            }
                            pending.clear();
                        }
                    }
                };
            return undefined;
        } });
    return proxy as WorkbookKernelSession;
}
// Manifest decoding is the shared compact codec, supplied below without DOM globals.
import { decodeChunkManifest } from "../../chunk-package/codec.js";
interface WorkbookWorkerSummary {
    previewRevision?: number;
    canUndo?: boolean;
    canRedo?: boolean;
    manifest?: ReturnType<WorkbookKernelSession["getManifest"]>;
    styles?: ReturnType<WorkbookKernelSession["getStyles"]>;
    loaded?: readonly string[];
    suggestions?: ReturnType<WorkbookKernelSession["suggestions"]>;
}
export function createWorkbookSessionWorkerServer(endpoint: KernelMessageEndpoint): () => void {
    let session: WorkbookKernelSession | undefined, nextStore = 0, maxMessageBytes = DEFAULT_LOCAL_MESSAGE_BYTES;
    let sentUndo: boolean | undefined, sentRedo: boolean | undefined;
    let sentLoadedCatalog: ReturnType<WorkbookKernelSession["getStyles"]>["workbook"]["catalogStamp"] | undefined;
    let sentThemeCss: string | undefined;
    let sentShared: ReturnType<WorkbookKernelSession["getStyles"]>["workbook"] | undefined;
    let sentManifest: ReturnType<WorkbookKernelSession["getManifest"]> | undefined, sentLoaded = -1, sentEvictions = -1, sentSuggestions = -1;
    const deltas: OpEnvelope[] = [];
    const stores = new Map<number, {
        method: string;
        resolve(value: unknown): void;
        reject(error: Error): void;
    }>(), sync = new Set<(frame: Uint8Array) => void>(), presences = new Set<(presence: ActorPresence) => void>();
    const store = new Proxy({}, { get(_target, method) {
            if (method === "managesAssetIndex")
                return true;
            if (storageMethods.includes(method as typeof storageMethods[number]))
                return (...args: unknown[]) => {
                    if (stores.size >= 64)
                        return Promise.reject(new Error("Storage RPC budget exceeded."));
                    const id = ++nextStore;
                    return new Promise((resolve, reject) => {
                        stores.set(id, { method: String(method), resolve, reject });
                        try { endpoint.postMessage({ protocol: PROTOCOL, kind: "store", id, method, args }, buffers(args)); }
                        catch (error) { stores.delete(id); reject(error); }
                    });
                };
            return undefined;
        } });
    const sendEvent = (event: string, value: unknown): void => endpoint.postMessage({ protocol: PROTOCOL, kind: "event", event, value }, buffers(value));
    let queue = Promise.resolve();
    const controllers = new Map<number, InstanceType<typeof AbortController>>();
    const onMessage = (event: {
        readonly data: unknown;
    }): void => {
        if (!valid(event.data))
            return;
        const message = event.data;
        // IDs in the two RPC directions are independent and may coincide.
        if (message.kind === "storeResponse" && validId(message.id)) {
            const task = stores.get(message.id);
            if (!task) return;
            stores.delete(message.id);
            try {
                checkMessage(message);
                if (message.error !== undefined) throw new Error(message.error);
                if (task.method === "readChunk" && message.value && typeof message.value === "object")
                    markTransferredWorkbookSnapshot((message.value as { snapshot?: unknown }).snapshot);
                task.resolve(message.value);
            } catch (error) { task.reject(error instanceof Error ? error : new Error(String(error))); }
            return;
        }
        try {
            // Check each request once, on the receiving side.
            if (message.kind === "call") checkMessage(message, maxMessageBytes);
            else checkMessage(message, SYNC_MESSAGE_BYTES, 1_000_000);
        } catch (error) {
            if (message.kind === "call" && validId(message.id))
                endpoint.postMessage({ protocol: PROTOCOL, kind: "response", id: message.id, error: String(error) });
            return;
        }
        if (message.kind === "sync") {
            sync.forEach(listener => listener(message.value as Uint8Array));
            return;
        }
        if (message.kind === "presence") {
            presences.forEach(listener => listener(message.value as ActorPresence));
            return;
        }
        if (message.kind === "sendPresence") {
            session?.sendPresence(message.value as Omit<ActorPresence, "actorId" | "actorKind">);
            return;
        }
        if (message.kind === "cancel" && message.id !== undefined) { controllers.get(message.id)?.abort(); return; }
        if (message.kind !== "call" || !validId(message.id))
            return;
        const signalIndex = signalAt.get(message.method ?? "");
        const controller = signalIndex !== undefined ? new AbortController() : undefined;
        if (controller) controllers.set(message.id, controller);
        const execute = async (): Promise<void> => {
            try {
                let result: unknown;
                if (message.method === "initialize") {
                    const input = message.args?.[0] as {
                        actorId: string;
                        maxResidentTiles?: number;
                        maxMessageBytes?: number;
                        actorKind?: "human" | "agent" | "system";
                        allowDirectCommit?: boolean;
                        hostLocale?: string;
                        transport: boolean;
                        capture: boolean;
                    };
                    if (input.maxMessageBytes !== undefined && Number.isSafeInteger(input.maxMessageBytes))
                        maxMessageBytes = Math.min(maxMessageBytes, input.maxMessageBytes);
                    session = new WorkbookKernelSession({ actorId: input.actorId, ...(input.maxResidentTiles === undefined ? {} : { maxResidentTiles: input.maxResidentTiles }), ...(input.actorKind ? { actorKind: input.actorKind } : {}), ...(input.allowDirectCommit === undefined ? {} : { allowDirectCommit: input.allowDirectCommit }), ...(input.hostLocale ? { hostLocale: input.hostLocale } : {}), store: store as WorkbookKernelSessionOptions["store"], ...(input.capture ? { onLocalOperations: ops => sendEvent("operations", ops) } : {}), ...(input.transport ? { transport: { connect: async () => { }, disconnect() { }, sendSyncFrame: frame => sendEvent("sync", frame), sendPresence: value => sendEvent("sendPresence", value), onSyncFrame: listener => { sync.add(listener); return () => { sync.delete(listener); }; }, onPresence: listener => { presences.add(listener); return () => { presences.delete(listener); }; } } } : {}) });
                    session.onSuggestionDelta(op => deltas.push(op));
                    session.onChange(ids => {
                        if (deltas.length) sendEvent("suggestions", deltas.splice(0));
                        sendEvent("previewRevision", session!.previewRevision); const styles = session!.getStyles(); if (styles.workbook !== sentShared || styles.themeCss !== sentThemeCss) { sentShared = styles.workbook; sentThemeCss = styles.themeCss; sendEvent("styles", styles); } sendEvent("change", ids); });
                    session.onPresence(value => sendEvent("presence", value));
                }
                else {
                    if (!session || !methods.includes(message.method as typeof methods[number]))
                        throw new Error("Unsupported Workbook Worker method.");
                    const callable = session[message.method as typeof methods[number]] as (...args: unknown[]) => Promise<unknown>;
                    const args = [...message.args ?? []];
                    if (controller && signalIndex !== undefined) args[signalIndex] = controller.signal;
                    result = await callable.apply(session, args);
                }
                const summary: WorkbookWorkerSummary = {};
                if (message.method !== "initialize" && message.method !== "dispose") {
                    const current = session!, manifest = current.getManifest(), force = message.method === "open";
                    // Stable package metadata is projected once, then only when it
                    // changes. Hot responses must not clone the whole chunk index.
                    if (force || sentManifest !== manifest) {
                        summary.manifest = manifest;
                        sentManifest = manifest;
                    }
                    if (force || message.method === "flush" || sentShared !== current.getStyles().workbook || sentThemeCss !== current.getStyles().themeCss) { summary.styles = current.getStyles(); sentShared = current.getStyles().workbook; sentThemeCss = current.getStyles().themeCss; }
                    if (force || sentUndo !== current.canUndo) summary.canUndo = sentUndo = current.canUndo;
                    if (force || sentRedo !== current.canRedo) summary.canRedo = sentRedo = current.canRedo;
                    if (force || sentLoaded !== current.store.tiles.size || sentEvictions !== current.store.evictionVersion || sentLoadedCatalog !== current.getStyles().workbook.catalogStamp) {
                        summary.loaded = current.loadedChunkIds;
                        sentLoaded = current.store.tiles.size;
                        sentEvictions = current.store.evictionVersion;
                        sentLoadedCatalog = current.getStyles().workbook.catalogStamp;
                    }
                    if (force || sentSuggestions !== current.suggestionVersion) {
                        summary.suggestions = deltas.splice(0);
                        sentSuggestions = current.suggestionVersion;
                    }
                }
                endpoint.postMessage({ protocol: PROTOCOL, kind: "response", id: message.id, value: { result, ...(Object.keys(summary).length ? { summary } : {}) } }, buffers(result));
            }
            catch (error) {
                endpoint.postMessage({ protocol: PROTOCOL, kind: "response", id: message.id, error: String(error), ...(error instanceof DocumentError ? { documentError: error.toJSON() } : {}) });
            } finally { if (controller) controllers.delete(message.id!); }
        };
        // Computation yields between tile batches. The session serializes
        // only final publication, so viewport and input calls can overtake it.
        if (background.has(message.method ?? "")) void queue.catch(() => {}).then(execute);
        else queue = queue.catch(() => {}).then(execute);
    };
    endpoint.addEventListener("message", onMessage);
    return () => {
        endpoint.removeEventListener("message", onMessage);
        for (const task of stores.values())
            task.reject(new Error("Worker server disposed."));
        stores.clear();
        for (const controller of controllers.values()) controller.abort();
        controllers.clear();
        void session?.dispose();
    };
}
