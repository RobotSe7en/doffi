import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { contentSource } from "../document/model-source.js";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import type { ContentDocumentModel, DeepReadonly } from "../runtime.js";
import type { PresentationDocumentMetadata } from "../contracts/presentation.js";
import type { KernelOpPayload, ItemId } from "../kernel/types.js";
import { DocumentError } from "../errors.js";
import { setPresentationStyles } from "./storage.js";
import { projectSlideChunk, SlideTextIndex } from "./slide-projection.js";
import type { SlideAnnotation, SlideNodeView } from "./types.js";
import { PRESENTATION_TEXT_START, PRESENTATION_TEXT_END, presentationItem, presentationValue } from "./types.js";
import type { PresentationCasReference, PresentationChunkPlan, PresentationSourceNode, SlideChunkDescriptor } from "./types.js";
const element = (node: Tree.Node): node is Tree.Element => "tagName" in node;
const attrs = (node: Tree.Element): Record<string, string> => Object.fromEntries(node.attrs.map(a => [a.prefix ? `${a.prefix}:${a.name}` : a.name, a.value]));
const nodeId = (node: Tree.Element): string | undefined => node.attrs.find(a => a.name === "data-node-id")?.value;
// Initial siblings are known together. Repeated append-between would grow a
// 6,000-run paragraph's keys quadratically and exceed the unchanged RPC budget.
// A fixed-width ordinal leaves the same dense key space for later live edits.
const importPosition = (index: number): string => index.toString(36).padStart(8, "0") + "P";
/** Partition a validated native model once. No media bytes enter a slide snapshot. */
type SlidePlanOptions = {
    readonly assets?: Readonly<Record<string, PresentationCasReference>>;
    readonly media?: ReadonlyMap<string, PresentationCasReference>;
    readonly nativeResiduals?: readonly import("./types.js").PresentationNativeResidual[];
};
type SlideStream = Omit<PresentationChunkPlan, "snapshots"> & { readonly snapshots: Iterable<PresentationChunkPlan["snapshots"][number]> };
/** In streaming mode consume snapshots before persisting the final comment counts. */
export function createPresentationChunkPlan(model: ContentDocumentModel, options: SlidePlanOptions, stream: true): SlideStream;
export function createPresentationChunkPlan(model: ContentDocumentModel, options?: SlidePlanOptions): PresentationChunkPlan;
export function createPresentationChunkPlan(model: ContentDocumentModel, options: SlidePlanOptions = {}, stream = false): SlideStream {
    const source = model.snapshot();
    if (source.manifest.kind !== "presentation" || !source.metadata.presentation)
        throw new DocumentError("UnsupportedFormat", "Slide chunks require a presentation model.");
    const metadata = source.metadata as DeepReadonly<PresentationDocumentMetadata>, p = metadata.presentation;
    for (const fragment of p.nativePreview ?? [])
        if (fragment.feature !== "emf-image" && !options.nativeResiduals?.some(ref => ref.feature === fragment.feature && ref.ownerId === fragment.ownerId && ref.part === fragment.part))
            throw new DocumentError("UnsupportedFeature", "Native XML must be externalized to CAS before slide planning; use the v3 native codec.");
    const tree = contentSource(model)?.html.cloneTree?.() ?? parse(source.html), nodes = new Map<string, Tree.Element>();
    if (stream) contentSource(model)?.html.releaseTree?.();
    const visit = (node: Tree.Node): void => { if (element(node) && nodeId(node))
        nodes.set(nodeId(node)!, node); if ("childNodes" in node)
        for (const child of node.childNodes)
            visit(child); };
    visit(tree);
    const notesMasters = new Map(p.stories.flatMap(s => s.kind === "notes" && s.notesMasterId ? [[s.slideId, s.notesMasterId] as const] : []));
    const slides: SlideChunkDescriptor[] = p.slides.map((slide, i) => ({ chunkId: `slide.${i}`, slideId: slide.slideId, rootNodeId: slide.rootNodeId, slide, ...(notesMasters.has(slide.slideId) ? { notesMasterId: notesMasters.get(slide.slideId)! } : {}), position: importPosition(i) }));
    const owners = new Map<string, string>(), work = new Map<string, Tree.Element[]>(), scoped = new Set<string>(), allPageNodes = new Set<string>();
    const collect = (node: Tree.Node, ids: Set<string>): void => { if (element(node) && nodeId(node))
        ids.add(nodeId(node)!); if ("childNodes" in node)
        for (const child of node.childNodes)
            collect(child, ids); };
    for (const descriptor of slides) {
        const slide = nodes.get(descriptor.rootNodeId);
        if (!slide)
            throw new DocumentError("InvalidDocument", "A presentation slide root is missing.");
        const roots = [slide];
        for (const story of p.stories)
            if (story.slideId === descriptor.slideId && nodes.has(story.rootNodeId))
                roots.push(nodes.get(story.rootNodeId)!);
        work.set(descriptor.chunkId, roots);
        for (const root of roots) {
            owners.set(nodeId(root)!, descriptor.chunkId);
            scoped.add(nodeId(root)!);
            collect(root, allPageNodes);
        }
    }
    const sourceNode = (node: Tree.Node): PresentationSourceNode => element(node) ? owners.has(nodeId(node) ?? "") ? { kind: "slide-slot", chunkId: owners.get(nodeId(node)!)! } : { kind: "element", tagName: node.tagName, attributes: attrs(node), children: node.childNodes.map(sourceNode) } : { kind: "text", text: "value" in node ? String(node.value) : "" };
    const html = tree.childNodes.find(n => element(n) && n.tagName === "html")!;
    // Multiple story roots share one slide slot; assembly inserts its slide and
    // stories together at the slide's position rather than replaying the slots.
    const shell = sourceNode(html);
    const sharedPresentation = { ...p, slides: [], objects: p.objects.filter(o => !allPageNodes.has(o.nodeId)), stories: p.stories.filter(s => !scoped.has(s.rootNodeId)), charts: p.charts.filter(c => !allPageNodes.has(c.nodeId)), dataSets: p.dataSets.filter(d => p.charts.some(c => c.dataSetId === d.dataSetId && !allPageNodes.has(c.nodeId))), comments: [], hyperlinks: p.hyperlinks.filter(h => !allPageNodes.has(h.nodeId)), ...(p.nativePreview ? { nativePreview: p.nativePreview.filter(n => (n.feature === "emf-image" || !options.nativeResiduals) && !slides.some(s => s.slideId === n.ownerId) && !allPageNodes.has(n.ownerId)) } : {}) };
    const assets = options.assets ?? Object.fromEntries(source.manifest.assets.map(a => [a.path, { ...a, byteLength: model.getAsset?.(a.path)?.length ?? 0 }]));
    const styles = setPresentationStyles({ colors: {}, fonts: {}, styles: {}, numbering: {} }, source.styles.map((s, i) => `/*doffi-presentation-style:${i}*/\n${s.css}`).join("\n"), { metadata: { ...metadata, presentation: sharedPresentation }, shell, slides, stylePaths: source.manifest.styles, assets, ...(options.nativeResiduals ? { nativeResiduals: options.nativeResiduals.filter(n => !slides.some(s => s.slideId === n.ownerId || s.rootNodeId === n.ownerId) && !allPageNodes.has(n.ownerId)) } : {}) });
    const directory = slides.map(slide => ({ ...slide, commentCount: 0 }));
    const makeSnapshot = (descriptor: SlideChunkDescriptor, index: number): PresentationChunkPlan["snapshots"][number] => {
        const kernel = createDocumentKernel({ actorId: `presentation-import:${descriptor.chunkId}`, actorKind: "system" }), operations = [] as ReturnType<typeof kernel.createLocalOp>[], ids = new Set<string>(), roots = work.get(descriptor.chunkId)!;
        let serial = 0, tail: ItemId | null = null;
        const op = (payload: KernelOpPayload): ReturnType<typeof kernel.createLocalOp> => { const result = kernel.createLocalOp(descriptor.chunkId, payload); operations.push(result); return result; };
        const set = (id: string, key: string, value: unknown): void => { op({ kind: "map-set", nodeId: id, key, value: presentationValue(value) }); };
        const encode = (node: Tree.Node, parentId: string | null, pos: string): void => {
            if (!element(node) && !("value" in node))
                return;
            const sourceId = element(node) ? nodeId(node) : undefined, id = sourceId ?? `pv3-${descriptor.chunkId}-${serial++}`;
            if (sourceId)
                ids.add(sourceId);
            op({ kind: "tree-create", nodeId: id, parentId, position: pos, nodeKind: element(node) ? "element" : "text" });
            set(id, "tagName", element(node) ? node.tagName : "#text");
            set(id, "sourceIdentity", !!sourceId);
            if (element(node)) {
                for (const [key, value] of Object.entries(attrs(node)))
                    set(id, `attr:${key}`, value);
                if (node.tagName === "img" && assets[attrs(node).src ?? ""])
                    set(id, "asset", assets[attrs(node).src!]!);
                node.childNodes.forEach((child, index) => encode(child, id, importPosition(index)));
                if (node.tagName === "br") {
                    const inserted = op({ kind: "text-insert", left: tail, right: null, text: PRESENTATION_TEXT_START + "\n" + PRESENTATION_TEXT_END });
                    set(id, "textStart", inserted.opId);
                    tail = presentationItem(inserted.opId, 2);
                    set(id, "textEnd", tail);
                }
            }
            else {
                const text = PRESENTATION_TEXT_START + String(node.value) + PRESENTATION_TEXT_END, inserted = op({ kind: "text-insert", left: tail, right: null, text });
                set(id, "textStart", inserted.opId);
                tail = presentationItem(inserted.opId, text.length - 1);
                set(id, "textEnd", tail);
            }
        };
        roots.forEach((root, index) => encode(root, null, importPosition(index)));
        set(descriptor.rootNodeId, "slide", descriptor);
        set(descriptor.rootNodeId, "slidePosition", descriptor.position);
        const objects = p.objects.filter(o => ids.has(o.nodeId));
        for (const object of objects)
            set(object.nodeId, "object", object);
        const charts = p.charts.filter(c => ids.has(c.nodeId));
        const annotations = source.annotations.filter(a => {
            const anchor = a.anchor;
            return anchor.kind === "text" || anchor.kind === "node" ? ids.has(anchor.nodeId) : anchor.kind === "text-set" ? anchor.ranges.some(r => ids.has(r.nodeId)) : anchor.kind === "node-set" ? anchor.nodeIds.some(id => ids.has(id)) : anchor.kind === "region" ? (anchor.surfaceId === descriptor.slideId || anchor.surfaceId === descriptor.rootNodeId) : false;
        });
        directory[index]!.commentCount = annotations.length;
        const fields = { stories: p.stories.filter(s => s.slideId === descriptor.slideId), charts, dataSets: p.dataSets.filter(d => charts.some(c => c.dataSetId === d.dataSetId)), comments: p.comments.filter(c => annotations.some(a => a.annotationId === c.annotationId)), hyperlinks: p.hyperlinks.filter(h => ids.has(h.nodeId)), nativePreview: (p.nativePreview ?? []).filter(n => (n.feature === "emf-image" || !options.nativeResiduals) && (n.ownerId === descriptor.slideId || ids.has(n.ownerId))), nativeResiduals: (options.nativeResiduals ?? []).filter(n => n.ownerId === descriptor.slideId || ids.has(n.ownerId)) };
        for (const [key, value] of Object.entries(fields))
            set(descriptor.rootNodeId, `record:${key}`, value);
        for (const annotation of annotations)
            set(descriptor.rootNodeId, `nativeAnnotation:${annotation.annotationId}`, annotation);
        // Attach playback references while the owner kernel is live.
        if (options.media?.size) for (const owner of ids) {
            const media = options.media.get(owner);
            if (!media) continue;
            set(owner, "asset", media);
            set(owner, "media", media);
            set(owner, "attr:data-office-media-src", media.path);
        }
        kernel.applyLocalOps(operations);
        if (!annotations.length) return kernel.exportChunk(descriptor.chunkId);
        const view = projectSlideChunk(kernel.projectChunk(descriptor.chunkId), styles), textIndex = new SlideTextIndex(view.projection), annotationOps = [] as typeof operations;
        const leaves = (node: SlideNodeView): SlideNodeView[] => node.from !== undefined ? [node] : node.children.flatMap(leaves);
        for (const original of annotations) {
            let anchor: SlideAnnotation["anchor"] = { kind: "node-item", nodeId: original.anchor.kind === "node" ? original.anchor.nodeId : descriptor.rootNodeId };
            const anchors: import("../kernel/types.js").ItemRangeAnchor[] = [];
            const nativeRanges = original.anchor.kind === "text" ? [original.anchor] : original.anchor.kind === "text-set" ? original.anchor.ranges : [];
            for (const native of nativeRanges) {
                const target = view.nodes.get(native.nodeId), ranges: {
                    from: number;
                    to: number;
                }[] = [];
                let cursor = 0;
                for (const leaf of target ? leaves(target) : []) {
                    const a = Math.max(native.from, cursor), b = Math.min(native.to, cursor + (leaf.text?.length ?? 0));
                    if (b > a)
                        ranges.push({ from: leaf.from! + a - cursor, to: leaf.from! + b - cursor });
                    cursor += leaf.text?.length ?? 0;
                }
                if (ranges.length) {
                    const from = ranges[0]!.from, to = ranges[ranges.length - 1]!.to;
                    anchors.push({ kind: "item-range", chunkId: descriptor.chunkId, start: textIndex.itemAt(from), end: textIndex.itemAt(to - 1), bias: "after", quoteFallback: native.quote, originalSpans: ranges.flatMap(r => textIndex.spans(r.from, r.to)) });
                }
            }
            if (anchors.length)
                anchor = anchors[0]!;
            const annotation: SlideAnnotation = { annotationId: original.annotationId, anchor, ...(anchors.length ? { anchors } : {}), body: original.instruction ?? (original.bodyNodeId ? view.nodes.get(original.bodyNodeId)?.text ?? "" : ""), status: original.status, format: p.comments.find(c => c.annotationId === original.annotationId)?.format ?? p.commentFormat, original };
            annotationOps.push(kernel.createLocalOp(descriptor.chunkId, { kind: "map-set", nodeId: descriptor.rootNodeId, key: `annotation:${original.annotationId}`, value: presentationValue(annotation) }));
        }
        if (annotationOps.length)
            kernel.applyLocalOps(annotationOps);
        return kernel.exportChunk(descriptor.chunkId);
    };
    const vector: Record<string, number> = Object.create(null) as Record<string, number>;
    function* generateSnapshots(): Generator<PresentationChunkPlan["snapshots"][number]> {
        nodes.clear();
        for (const [index, descriptor] of slides.entries()) {
            const snapshot = makeSnapshot(descriptor, index);
            for (const root of work.get(descriptor.chunkId)!) root.childNodes.length = 0;
            work.delete(descriptor.chunkId);
            for (const [actor, seq] of Object.entries(snapshot.versionVector))
                vector[actor] = Math.max(vector[actor] ?? 0, seq);
            yield snapshot;
        }
    }
    const snapshots = stream ? generateSnapshots() : [...generateSnapshots()];
    return { styles: setPresentationStyles(styles.tokens, styles.themeCss, { ...styles.presentation, slides: directory }), snapshots, manifest: { formatVersion: 2, documentId: source.manifest.documentId, kind: "presentation", outline: slides.map((s, i) => ({ nodeId: s.rootNodeId, chunkId: s.chunkId, title: s.slide.name ?? `Slide ${i + 1}`, level: 0 })), chunkIndex: Object.fromEntries(slides.map(s => [s.chunkId, { snapshotPath: `chunks/${s.chunkId}.snap.bin`, opLogPath: `chunks/${s.chunkId}.oplog.bin` }])), assetIndex: Object.fromEntries(Object.values(assets).map(a => [a.sha256, { mimeType: a.mimeType, byteLength: a.byteLength }])), versionVector: vector } };
}
