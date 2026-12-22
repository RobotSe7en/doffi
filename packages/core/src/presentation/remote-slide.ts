import { PresentationChartSchema, PresentationDataSetSchema, type PresentationMetadata } from "../contracts/presentation.js";
import { normalizeCss } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import type { ChunkProjectionSnapshot, KernelChunkSnapshot, KernelOpPayload, OpEnvelope } from "../kernel/types.js";
import { definitionPrefix, parseDefinition } from "./definitions.js";
import { parseSlideTransition, presentationPositionValid, validatePresentationSharedData } from "./schema.js";
import { projectSlideChunk, slideChunkAssetReferences, slideMarkStyle } from "./slide-projection.js";
import type { PresentationStyles, SlideChunkDescriptor } from "./types.js";

function fail(message: string): never { throw new DocumentError("InvalidOperation", message); }
function validDataSet(value: unknown): boolean {
    const data = PresentationDataSetSchema.safeParse(value);
    return data.success && data.data.series.every(series => series.values.length === data.data.categories.length);
}

/** Apply the same safety policy to op batches and compacted registers, including
 * shadowed values which may become visible after a review or compensation. */
export function validateSlidePayload(p: KernelOpPayload, rootNodeId?: string): void {
    if ((p.kind === "tree-create" || p.kind === "tree-move") && !presentationPositionValid(p.position))
        fail("Invalid remote fractional order.");
    if (p.kind === "mark")
        normalizeCss(slideMarkStyle(p.key, p.value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
    if ((p.kind === "map-set" || p.kind === "map-delete") && p.key.startsWith(definitionPrefix)) {
        if (p.nodeId !== rootNodeId) fail("Invalid definition owner.");
        if (p.kind === "map-set") parseDefinition(p.value);
    }
    if (p.kind === "map-set" && p.key.startsWith("attr:")) {
        const field = p.key.slice(5);
        if (field === "style")
            normalizeCss(String(p.value), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
        if (/^on/i.test(field) || ["href", "srcdoc"].includes(field) || field === "src" && (typeof p.value !== "string" || !p.value.startsWith("assets/") || p.value.includes("..")))
            fail("Unsafe remote source attribute.");
    }
    if (p.kind === "map-set" && p.key === "tagName" && (typeof p.value !== "string" || !["div", "p", "li", "ul", "ol", "h1", "h2", "h3", "h4", "h5", "h6", "span", "section", "table", "tbody", "thead", "tfoot", "tr", "td", "th", "img", "br", "col", "colgroup", "#text"].includes(p.value)))
        fail("Unsafe remote element name.");
    if (p.kind === "map-set" && p.key.startsWith("chart-data:")) {
        const value = p.value as unknown as { version: string; data: PresentationMetadata["dataSets"][number] };
        if (!value || typeof value.version !== "string" || !value.version || value.data?.dataSetId !== p.key.slice("chart-data:".length) ||
            !validDataSet(value.data))
            fail("Invalid remote chart data.");
    }
    if (p.kind === "map-set" && p.key === "slideTransition") parseSlideTransition(p.value);
    if (p.kind === "map-set" && p.key === "slidePosition" && !presentationPositionValid(p.value))
        fail("Invalid remote slide order.");
    if (p.kind === "map-set" && p.key === "record:dataSets" && (!Array.isArray(p.value) || !p.value.every(validDataSet)))
        fail("Invalid remote chart data sets.");
    if (p.kind === "map-set" && p.key === "record:charts" && (!Array.isArray(p.value) || !p.value.every(v => PresentationChartSchema.safeParse(v).success)))
        fail("Invalid remote charts.");
}

export function projectedSlideIdentity(projection: ChunkProjectionSnapshot, prior?: SlideChunkDescriptor) {
    const { chunkId } = projection;
    const root = projection.nodes.find(n => n.parentId === null && projection.properties[n.nodeId]?.["attr:data-office-kind"] === "slide");
    const descriptor = root && projection.properties[root.nodeId]?.slide as unknown as SlideChunkDescriptor | undefined;
    if (!root || !descriptor || descriptor.chunkId !== chunkId || descriptor.rootNodeId !== root.nodeId ||
        prior && (prior.rootNodeId !== root.nodeId || prior.slideId !== descriptor.slideId)) fail("Invalid remote slide identity or root.");
    return { root, descriptor };
}

/** Reconstruct only the catalog's LWW stamps. Other registers remain in the
 * snapshot and are never expanded into a second operation log. */
export function inspectSlideSnapshot(snapshot: KernelChunkSnapshot, projection: ChunkProjectionSnapshot, styles: PresentationStyles) {
    const { chunkId, stateCheckpoint: base } = snapshot, shared = styles.presentation;
    const prior = shared.slides.find(s => s.chunkId === chunkId);
    const { root, descriptor } = projectedSlideIdentity(projection, prior);
    const catalog: OpEnvelope[] = [];
    if (base) {
        const record = (i: number, seq: number, clock: number, payload: KernelOpPayload) => {
            const actor = base.actors[i]!;
            if (!actor.startsWith("presentation-import:"))
                catalog.push({ chunkId, opId: { actor, seq }, actorKind: "system", branchId: "main", payload, clock });
        };
        for (const [nodeId, , position, , deleted, , , , , deletion] of base.tree ?? []) {
            if (!presentationPositionValid(position)) fail("Invalid remote fractional order.");
            if (nodeId === root.nodeId && deletion) record(...deletion, { kind: "tree-delete", nodeId, deleted: !!deleted });
        }
        for (const [nodeId, registers] of base.map ?? []) for (const r of registers) {
            const key = r[0], p: KernelOpPayload = r[4] ? { kind: "map-set", nodeId, key, value: r[5] } : { kind: "map-delete", nodeId, key };
            validateSlidePayload(p, root.nodeId);
            if (nodeId === root.nodeId && (key === "slide" || key === "slidePosition" || key.startsWith(definitionPrefix)))
                record(r[1], r[2], r[3], p);
        }
        for (const m of base.marks ?? []) normalizeCss(slideMarkStyle(m[7], m[8]), "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
    }
    for (const op of snapshot.operations) validateSlidePayload(op.payload, root.nodeId);
    const slides = prior ? shared.slides.map(s => s === prior ? descriptor : s) : [...shared.slides, descriptor];
    const view = projectSlideChunk(projection, { ...styles, presentation: { ...shared, slides } });
    const assets = { ...shared.assets };
    for (const ref of slideChunkAssetReferences(view)) assets[ref.path] = ref;
    validatePresentationSharedData({ ...shared, slides, assets });
    return { view, catalog, assets };
}
