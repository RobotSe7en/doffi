import { presentationSlideSurface } from "./definitions.js";
import { DocumentError } from "../errors.js";
import { encode } from "../document/package.js";
import { escapeHtmlWithCr as escapeHtml } from "../internal/html-utils.js";
import type { Annotation } from "../contracts/annotations.js";
import type { PresentationDocumentMetadata, PresentationMetadata } from "../contracts/presentation.js";
import type { DeepReadonly, DocumentPackage } from "../runtime.js";
import { slideChunkAssetReferences, slideNodeHtml } from "./slide-projection.js";
import type { PresentationCasReference, PresentationSourceNode, PresentationStyles, SlideChunkView } from "./types.js";
/** Whole-document assembly is an explicit native-output boundary only. */
export function assemblePresentationPackage(documentId: string, styles: PresentationStyles, views: readonly SlideChunkView[], assets: ReadonlyMap<string, Uint8Array> = new Map(),
    detachedPreview?: NonNullable<DeepReadonly<PresentationMetadata>["nativePreview"]>[number][]): DocumentPackage {
    const ordered = views.filter(v => !v.descriptor.deleted).sort((a, b) => a.descriptor.position < b.descriptor.position ? -1 : a.descriptor.position > b.descriptor.position ? 1 : a.chunkId < b.chunkId ? -1 : 1);
    if (!ordered.length)
        throw new DocumentError("InvalidOperation", "A presentation must retain a live slide.");
    const shared = styles.presentation.metadata, p = shared.presentation, ids = new Set(ordered.flatMap(v => [...v.nodes.keys()]));
    const array = <T>(key: string): T[] => ordered.flatMap(v => (v.records[key] ?? []) as unknown as T[]);
    const annotations: Annotation[] = [];
    for (const view of ordered) {
        const props = view.projection.properties[view.descriptor.rootNodeId] ?? {};
        const replaced = new Set(view.annotations.map(a => a.annotationId));
        for (const [key, value] of Object.entries(props))
            if (key.startsWith("nativeAnnotation:") && value && !replaced.has(key.slice(17)) && props[`annotation:${key.slice(17)}`] !== null)
                annotations.push(value as unknown as Annotation);
        for (const annotation of view.annotations) {
            const original = annotation.original, range = annotation.range, node = range ? view.nodes.get(range.nodeId) : undefined;
            let parent = node;
            while (parent && !parent.sourceIdentity && parent.parentId)
                parent = view.nodes.get(parent.parentId);
            const anchor: DeepReadonly<Annotation["anchor"]> = annotation.ranges && annotation.ranges.length > 1 ? { kind: "text-set", ranges: annotation.ranges.map(r => ({ ...r, quote: view.nodes.get(r.nodeId)?.text?.slice(r.from, r.to) ?? "" })) } : annotation.anchor.kind === "node-item" ? (!annotation.reanchored ? original?.anchor : undefined) ?? { kind: "node", nodeId: annotation.anchor.nodeId } : range && parent ? { kind: "text", nodeId: parent.nodeId, from: range.from, to: range.to, quote: parent.text?.slice(range.from, range.to) ?? annotation.anchor.quoteFallback } : original?.anchor ?? { kind: "node", nodeId: view.descriptor.rootNodeId };
            annotations.push({ ...original, ...(annotation.replies ? { replies: annotation.replies } : {}), annotationId: annotation.annotationId, documentId, baseRevision: 0, status: annotation.status, anchor, ...(original?.bodyNodeId ? {} : { instruction: annotation.body || "Comment" }) } as Annotation);
        }
    }
    const comments = [...array<PresentationMetadata["comments"][number]>("comments"), ...ordered.flatMap(v => v.annotations.filter(a => !array<PresentationMetadata["comments"][number]>("comments").some(c => c.annotationId === a.annotationId)).map(a => ({ annotationId: a.annotationId, format: a.format })))].filter(c => annotations.some(a => a.annotationId === c.annotationId));
    const metadata: DeepReadonly<PresentationDocumentMetadata> = { ...shared, presentation: { ...p, slides: ordered.map(v => ({ ...v.descriptor.slide, slideId: v.descriptor.slideId, rootNodeId: v.descriptor.rootNodeId })), objects: [...p.objects, ...ordered.flatMap(v => v.objects)], stories: [...p.stories, ...array<PresentationMetadata["stories"][number]>("stories")].filter(s => !s.slideId || ordered.some(v => v.descriptor.slideId === s.slideId)), charts: [...p.charts, ...array<PresentationMetadata["charts"][number]>("charts")].filter(c => ids.has(c.nodeId) || p.charts.some(x => x.nodeId === c.nodeId)), dataSets: [...p.dataSets, ...array<PresentationMetadata["dataSets"][number]>("dataSets")], comments, hyperlinks: [...p.hyperlinks, ...array<PresentationMetadata["hyperlinks"][number]>("hyperlinks")].filter(h => ids.has(h.nodeId) || p.hyperlinks.some(x => x.nodeId === h.nodeId)), ...(p.nativePreview || ordered.some(v => (v.records.nativePreview as unknown[] | undefined)?.length) ? { nativePreview: [...p.nativePreview ?? [], ...array<NonNullable<PresentationMetadata["nativePreview"]>[number]>("nativePreview")] } : {}) } };
    let inserted = false;
    const source = (node: PresentationSourceNode): string => {
        if (node.kind === "text")
            return escapeHtml(node.text);
        if (node.kind === "slide-slot") {
            if (inserted)
                return "";
            inserted = true;
            return ordered.flatMap(v => v.roots.map(n => slideNodeHtml(presentationSlideSurface(styles, v.chunkId, n), v.projection))).join("");
        }
        const attributes = Object.entries(node.attributes).map(([k, v]) => ` ${k}="${escapeHtml(v)}"`).join("");
        return `<${node.tagName}${attributes}>` + (["br", "img", "hr", "meta", "link", "wbr"].includes(node.tagName) ? "" : node.children.map(source).join("") + `</${node.tagName}>`);
    };
    const html = "<!doctype html>" + source(styles.presentation.shell), refs: Record<string, PresentationCasReference> = { ...styles.presentation.assets, ...Object.fromEntries(ordered.flatMap(slideChunkAssetReferences).map(ref => [ref.path, ref])) }, required = new Set<string>();
    for (const path of Object.keys(refs))
        if (html.includes(`="${escapeHtml(path)}"`) || metadata.presentation.nativePreview?.some(n => n.feature === "emf-image" && n.assetPath === path))
            required.add(path);
    const files = new Map<string, Uint8Array>([...assets].filter(([path]) => required.has(path))), paths = styles.presentation.stylePaths.length ? styles.presentation.stylePaths : ["styles.css"];
    const parts = styles.themeCss.split(/\/\*doffi-presentation-style:[^*]+\*\/\n/).slice(1);
    for (const [index, path] of paths.entries())
        files.set(path, encode((parts[index] ?? (index === 0 ? styles.themeCss : "")) + (index === 0 ? ordered.map(view=>view.chartCss??"").join("") : "")));
    files.set("content.html", encode(html));
    // Native output replays these fragments separately. Keep them available
    // for EMF asset discovery above, then serialize the export metadata once.
    if (detachedPreview) {
        for (const item of metadata.presentation.nativePreview ?? []) detachedPreview.push(item);
    }
    files.set("metadata.json", encode(JSON.stringify(detachedPreview
        ? { ...metadata, presentation: { ...metadata.presentation, nativePreview: [] } }
        : metadata)));
    files.set("annotations.json", encode(JSON.stringify(annotations)));
    files.set("manifest.json", encode(JSON.stringify({ format: "doffi", formatVersion: 1, kind: "presentation", documentId, revision: 0, entrypoint: "content.html", styles: paths, metadata: "metadata.json", annotations: "annotations.json", assets: [...required].map(path => ({ path, sha256: refs[path]!.sha256, mimeType: refs[path]!.mimeType })) })));
    return files;
}
