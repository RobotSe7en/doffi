import { normalizeCss } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { OpEnvelopeSchema } from "../chunk-package/schema.js";
import { ReviewDirectorySchema } from "../kernel/review-index.js";
import { z } from "zod";
import { DocumentError } from "../errors.js";
import { PERSISTED_DATA_LIMITS } from "../chunk-package/limits.js";
import { validateKernelValue } from "../chunk-package/kernel-value.js";
import { ChunkIdSchema } from "../chunk-package/schema.js";
import type { PresentationSharedData } from "./types.js";
const directions = ["l", "r", "u", "d"] as const;
const effectSchema = z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.enum(["fade", "cut"]), thruBlk: z.boolean() }),
    z.strictObject({ kind: z.literal("push"), dir: z.enum(directions) }),
    z.strictObject({ kind: z.enum(["cover", "pull"]), dir: z.enum([...directions, "lu", "ru", "ld", "rd"]) }),
    z.strictObject({ kind: z.literal("split"), orient: z.enum(["horz", "vert"]), dir: z.enum(["in", "out"]) }),
    z.strictObject({ kind: z.enum(["blinds", "checker", "randomBar", "comb"]), dir: z.enum(["horz", "vert"]) }),
    z.strictObject({ kind: z.literal("zoom"), dir: z.enum(["in", "out"]) }),
    z.strictObject({ kind: z.enum(["circle", "diamond", "plus", "wedge"]) }),
]);
const transitionSchema = z.strictObject({
    // Retain the existing wipe API. Only one native transition may be active.
    wipe: z.enum(["none", ...directions]),
    effect: effectSchema.optional(),
    speed: z.enum(["fast", "med", "slow"]),
    advanceOnClick: z.boolean(),
    advanceAfterMs: z.number().int().min(0).max(4294967295).optional(),
    durationMs: z.number().int().min(0).max(4294967295).optional(),
}).refine(t => !t.effect || t.wipe === "none");
export type PresentationSlideTransition = z.infer<typeof transitionSchema>;
export function parseSlideTransition(value: unknown): PresentationSlideTransition {
    const result = transitionSchema.safeParse(value);
    if (!result.success) throw new DocumentError("InvalidOperation", "Invalid slide transition.");
    const { effect, advanceAfterMs, durationMs, ...base } = result.data;
    return { ...base, ...(effect ? { effect } : {}), ...(advanceAfterMs !== undefined ? { advanceAfterMs } : {}),
        ...(durationMs !== undefined ? { durationMs } : {}) };
}

/** The absence of data-office-wipe inherits a layout. An explicit none suppresses it.
 * Clear every previous optional attribute when replacing the atomic register. */
export function projectSlideTransition(attrs: Record<string, string>, value: PresentationSlideTransition): void {
    const { wipe, effect, speed, advanceOnClick, advanceAfterMs, durationMs } = value;
    attrs["data-office-wipe"] = wipe;
    attrs["data-office-transition-speed"] = speed;
    attrs["data-office-advance-click"] = String(advanceOnClick);
    const extra = {
        effect: effect?.kind, dir: effect && "dir" in effect ? effect.dir : undefined,
        orient: effect && "orient" in effect ? effect.orient : undefined,
        black: effect && "thruBlk" in effect ? effect.thruBlk : undefined,
        after: advanceAfterMs, duration: durationMs,
    };
    for (const [key, v] of Object.entries(extra)) {
        const name = "data-office-transition-" + key;
        if (v === undefined) delete attrs[name];
        else attrs[name] = String(v);
    }
}

export function readSlideTransition(attrs: Readonly<Record<string, string>> = {}): PresentationSlideTransition {
    const extra = (key: string) => attrs["data-office-transition-" + key];
    const kind = extra("effect"), dir = extra("dir"), orient = extra("orient"), black = extra("black");
    const ms = (key: string) => {
        const text = extra(key);
        return text === undefined ? undefined : /^\d+$/.test(text) ? Number(text) : NaN;
    };
    return parseSlideTransition({
        wipe: attrs["data-office-wipe"] ?? "none", speed: extra("speed") ?? "fast",
        advanceOnClick: attrs["data-office-advance-click"] !== "false",
        advanceAfterMs: ms("after"), durationMs: ms("duration"),
        effect: kind === undefined ? undefined : { kind, ...(dir === undefined ? {} : { dir }),
            ...(orient === undefined ? {} : { orient }),
            ...(black === undefined ? {} : { thruBlk: black === "true" ? true : black === "false" ? false : black }) },
    });
}
const own = (value: object, key: string): boolean => Object.prototype.hasOwnProperty.call(value, key);
const plain = (value: unknown): value is Record<string, unknown> => !!value && typeof value === "object" && !Array.isArray(value) && (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
const id = (value: unknown): value is string => typeof value === "string" && value.length > 0 && value.length <= 1024;
/** Single traversal; z.custom retains the already bounded opaque data identity. */
export function validatePresentationSharedData(value: unknown): asserts value is PresentationSharedData {
    validateKernelValue(value, PERSISTED_DATA_LIMITS);
    if (!plain(value) || Object.keys(value).some(k => !["metadata", "shell", "slides", "stylePaths", "assets", "collaboration", "catalogOperations", "nativeResiduals"].includes(k)) || !plain(value.metadata) || !plain(value.metadata.presentation) || !Array.isArray(value.slides) || !value.slides.length || !Array.isArray(value.stylePaths) || !value.stylePaths.every(id) || !plain(value.assets))
        throw new DocumentError("InvalidDocument", "Invalid presentation shared semantics.");
    const chunks = new Set<string>(), slides = new Set<string>();
    for (const entry of value.slides) {
        if (!plain(entry) || Object.keys(entry).some(k => !["chunkId", "slideId", "rootNodeId", "position", "slide", "deleted", "commentCount", "notesMasterId"].includes(k)) || !ChunkIdSchema.safeParse(entry.chunkId).success || !id(entry.slideId) || !id(entry.rootNodeId) || !presentationPositionValid(entry.position) || !plain(entry.slide) || entry.slide.slideId !== entry.slideId || entry.slide.rootNodeId !== entry.rootNodeId || entry.deleted !== undefined && typeof entry.deleted !== "boolean" || entry.notesMasterId !== undefined && !id(entry.notesMasterId) || entry.commentCount !== undefined && (!Number.isSafeInteger(entry.commentCount) || Number(entry.commentCount) < 0) || chunks.has(String(entry.chunkId)) || slides.has(entry.slideId))
            throw new DocumentError("InvalidDocument", "Invalid slide index.");
        chunks.add(String(entry.chunkId));
        slides.add(entry.slideId);
    }
    for (const [path, ref] of Object.entries(value.assets))
        if (!plain(ref) || ref.path !== path || !/^[a-f0-9]{64}$/.test(String(ref.sha256)) || !id(ref.mimeType) || !Number.isSafeInteger(ref.byteLength) || Number(ref.byteLength) < 0 || !path || path.includes("..") || path.startsWith("/") || ref.posterSha256 !== undefined && !/^[a-f0-9]{64}$/.test(String(ref.posterSha256)))
            throw new DocumentError("InvalidDocument", "Invalid presentation CAS pointer.");
    const source = (node: unknown): void => {
        if (!plain(node))
            throw new DocumentError("InvalidDocument", "Invalid presentation source node.");
        if (node.kind === "text" && typeof node.text === "string" && Object.keys(node).every(k => k === "kind" || k === "text"))
            return;
        if (node.kind === "slide-slot" && chunks.has(String(node.chunkId)) && Object.keys(node).every(k => k === "kind" || k === "chunkId"))
            return;
        if (node.kind !== "element" || !/^[a-z][a-z0-9:-]*$/.test(String(node.tagName)) || !plain(node.attributes) || !Object.values(node.attributes).every(v => typeof v === "string") || !Array.isArray(node.children) || Object.keys(node).some(k => !["kind", "tagName", "attributes", "children"].includes(k)))
            throw new DocumentError("InvalidDocument", "Invalid presentation source element.");
        if (["script", "iframe", "object", "embed", "video", "audio"].includes(String(node.tagName)))
            throw new DocumentError("InvalidDocument", "Executable presentation source is forbidden.");
        for (const [key, value] of Object.entries(node.attributes)) {
            if (/^on/i.test(key) || key === "srcdoc" || key === "href" && (node.tagName !== "link" || !value || String(value).includes(":") || String(value).includes("..")))
                throw new DocumentError("InvalidDocument", "Unsafe presentation source attributes.");
            if (key === "style")
                normalizeCss(String(value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
        }
        for (const child of node.children)
            source(child);
    };
    source(value.shell);
    if (value.nativeResiduals !== undefined) {
        if (!Array.isArray(value.nativeResiduals))
            throw new DocumentError("InvalidDocument", "Invalid native residual index.");
        for (const ref of value.nativeResiduals)
            if (!plain(ref) || Object.keys(ref).some(k => !["feature", "ownerId", "part", "sha256", "mimeType", "byteLength"].includes(k)) || !["theme-defaults", "theme-format", "animation", "transition", "tags", "handout-master", "handout-theme", "table-style"].includes(String(ref.feature)) || !id(ref.ownerId) || !id(ref.part) || !/^[a-f0-9]{64}$/.test(String(ref.sha256)) || ref.mimeType !== "application/vnd.doffi.pptx-fragment+xml" || !Number.isSafeInteger(ref.byteLength) || Number(ref.byteLength) < 1)
                throw new DocumentError("InvalidDocument", "Invalid native residual pointer.");
    }
    if (value.catalogOperations !== undefined) {
        if (!plain(value.catalogOperations))
            throw new DocumentError("InvalidDocument", "Invalid slide register index.");
        for (const [key, operation] of Object.entries(value.catalogOperations)) {
            const result = OpEnvelopeSchema.safeParse(operation);
            if (!result.success || !chunks.has(result.data.chunkId) || result.data.branchId !== "main" || !key.startsWith(result.data.chunkId + ":"))
                throw new DocumentError("InvalidDocument", "Invalid slide register operation.");
        }
    }
    if (value.collaboration !== undefined) {
        if (!plain(value.collaboration))
            throw new DocumentError("InvalidDocument", "Invalid collaboration index.");
        for (const key of ["branchChunks", "agentRunChunks"]) {
            const map = value.collaboration[key];
            if (!plain(map) || Object.values(map).some(ids => !Array.isArray(ids) || !ids.every(chunk => typeof chunk === "string" && chunks.has(chunk))))
                throw new DocumentError("InvalidDocument", "Invalid collaboration chunk index.");
        }
        if (value.collaboration.pendingHunks !== undefined && ReviewDirectorySchema.parse(value.collaboration.pendingHunks).some(entry => !chunks.has(entry[2])))
            throw new DocumentError("InvalidDocument", "Invalid hunk routing index.");
        if (Object.keys(value.collaboration).some(k => !own({ pendingHunks: true, branchChunks: true, agentRunChunks: true }, k)))
            throw new DocumentError("InvalidDocument", "Unknown collaboration field.");
    }
}
export const PresentationSharedDataSchema = z.custom<PresentationSharedData>(value => { try {
    validatePresentationSharedData(value);
    return true;
}
catch {
    return false;
} });
export function presentationPositionValid(value: unknown): value is string { return typeof value === "string" && value.length > 0 && value.length <= 4096 && /^[!-~]+$/.test(value) && !value.endsWith("!"); }
/** Dense ASCII 33..126 lexicographic keys. The minimal digit is never terminal. */
export function presentationPositionBetween(lower?: string, upper?: string): string {
    if (lower !== undefined && !presentationPositionValid(lower) || upper !== undefined && !presentationPositionValid(upper) || lower !== undefined && upper !== undefined && lower >= upper)
        throw new DocumentError("InvalidOperation", "Invalid fractional-order bounds.");
    let prefix = "", a = lower ?? "", b = upper;
    for (let i = 0; i < 4096; i++) {
        const lo = a.length ? a.charCodeAt(0) : 33, hi = b === undefined ? 127 : b.length ? b.charCodeAt(0) : 33;
        if (lo === hi) {
            prefix += String.fromCharCode(lo);
            a = a.slice(1);
            b = b?.slice(1);
            continue;
        }
        if (hi - lo > 1)
            return prefix + String.fromCharCode(Math.floor((lo + hi) / 2));
        prefix += String.fromCharCode(lo);
        a = a.slice(1);
        b = undefined;
    }
    throw new DocumentError("ResourceLimitExceeded", "Fractional-order key exceeds its bound.");
}
