import { createOpaqueId, DocumentError } from "@doffi/core";
import type { DeepReadonly, DocumentPackage, DocumentReadLimits, PresentationMetadata, PresentationObject } from "@doffi/core";
import type { ContentDocumentModel, ContentDocumentSnapshot } from "@doffi/core/internal";
import { OutputOpc } from "../export/opc.js";
import { children, sourceAssets, sourceTreeFromModel } from "../export/source.js";
import type { SourceElement, SourceTree } from "../export/source.js";
import { XmlParts } from "../export/xml.js";
import type { XmlPartBudget } from "../export/xml.js";
import { relativePart, resolveResourcePath as resourcePath } from "../ooxml/opc-paths.js";
import { measureXmlChunk } from "../ooxml/xml-escape.js";
import type { XmlBudget } from "../ooxml/xml.js";
import { PresentationExportStyles } from "./styles.js";
import type { PresentationStyleSurface } from "./styles.js";
import type { PptxAnnotationLoss, PptxExportOptions, UnexportedPptxAnnotation } from "./types.js";

export { relativePart, resourcePath };

export interface NativeSurface extends PresentationStyleSurface {
    readonly kind: "slide" | "master" | "layout" | "notes-master" | "notes";
    readonly definitionId: string;
    readonly part: string;
    readonly node: SourceElement;
    readonly nativeSlideId?: number;
}
export const mainPart = "ppt/presentation.xml";
export const pmlType = (kind: string): string => "application/vnd.openxmlformats-officedocument.presentationml." + kind + "+xml";
export const nativeNamespaces = ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
type FormatKind = "fill" | "line" | "effect" | "background";
export class PresentationExportContext {
    readonly snapshot: ContentDocumentSnapshot;
    readonly p: DeepReadonly<PresentationMetadata>;
    readonly files: Pick<DocumentPackage, "get">;
    readonly tree: SourceTree;
    readonly styles: PresentationExportStyles;
    readonly budget: XmlPartBudget = { bytes: 0, nodes: 0, files: 0 };
    readonly xmlBudget: XmlBudget = { nodes: 0 };
    readonly opc: OutputOpc;
    readonly surfaces: readonly NativeSurface[];
    readonly surfaceByRootId: ReadonlyMap<string, NativeSurface>;
    readonly slideSurfaceById: ReadonlyMap<string, NativeSurface>;
    readonly hyperlinksByNodeId: ReadonlyMap<string, DeepReadonly<PresentationMetadata["hyperlinks"][number]>>;
    readonly objects: ReadonlyMap<string, DeepReadonly<PresentationObject>>;
    readonly nativeIds: Map<string, number> = new Map();
    readonly creationIds: Map<string, string> = new Map();
    readonly exportedAnnotationIds: string[] = [];
    readonly unexportedAnnotations: UnexportedPptxAnnotation[] = [];
    readonly annotationLosses: PptxAnnotationLoss[] = [];
    private readonly guids = new Set<string>();
    private readonly media = new Map<string, string>();
    private readonly formats = new Map<string, Map<FormatKind, { values: string[]; indexByValue: Map<string, number> }>>();
    private readonly themePartById: ReadonlyMap<string, string>;
    private readonly assetsByPath: ReadonlyMap<string, ContentDocumentSnapshot["manifest"]["assets"][number]>;
    private generatedBytes = 0;
    private generatedNodes = 0;
    private readonly nextIds = new Map<string, number>();
    constructor(model: ContentDocumentModel, readonly limits: DocumentReadLimits, readonly options: PptxExportOptions, files?: DocumentPackage) {
        this.snapshot = model.snapshot();
        const p = this.snapshot.metadata.presentation;
        if (!p)
            throw new DocumentError("UnsupportedFormat", "PPTX export requires a presentation package.");
        this.p = p;
        this.files = files ?? sourceAssets(model);
        this.tree = sourceTreeFromModel(model, limits, "presentation");
        this.styles = new PresentationExportStyles(p, this.tree, this.snapshot.styles.map(style => style.css), limits);
        this.objects = new Map(p.objects.map(object => [object.nodeId, object]));
        this.hyperlinksByNodeId = new Map(p.hyperlinks.map(link => [link.nodeId, link]));
        this.themePartById = new Map(p.themes.map((theme, index) => [theme.themeId, "ppt/theme/theme" + (index + 1) + ".xml"]));
        this.assetsByPath = new Map(this.snapshot.manifest.assets.map(asset => [asset.path, asset]));
        this.opc = new OutputOpc(new XmlParts(limits, this.budget));
        const mastersById = new Map(p.masters.map(master => [master.masterId, master]));
        const layoutsById = new Map(p.layouts.map(layout => [layout.layoutId, layout]));
        const notesMastersById = new Map(p.notesMasters.map(master => [master.notesMasterId, master]));
        const slidesByRootId = new Map(p.slides.map(slide => [slide.rootNodeId, slide]));
        const surfaces: NativeSurface[] = [];
        const surfaceByRootId = new Map<string, NativeSurface>();
        const slideSurfaceById = new Map<string, NativeSurface>();
        const append = (kind: NativeSurface["kind"], rootNodeId: string, definitionId: string, themeId: string, part: string, extra: Partial<PresentationStyleSurface> = {}, nativeSlideId?: number): void => {
            const surface: NativeSurface = { kind, rootNodeId, definitionId, themeId, part, node: this.tree.byId.get(rootNodeId)!, ...extra, ...(nativeSlideId === undefined ? {} : { nativeSlideId }) };
            surfaces.push(surface);
            surfaceByRootId.set(rootNodeId, surface);
            if (kind === "slide") slideSurfaceById.set(definitionId, surface);
        };
        for (const [index, master] of p.masters.entries())
            append("master", master.rootNodeId, master.masterId, master.themeId, "ppt/slideMasters/slideMaster" + (index + 1) + ".xml", { master });
        for (const [index, layout] of p.layouts.entries()) {
            const master = mastersById.get(layout.masterId)!;
            append("layout", layout.rootNodeId, layout.layoutId, master.themeId, "ppt/slideLayouts/slideLayout" + (index + 1) + ".xml", { master, layout });
        }
        for (const [index, master] of p.notesMasters.entries())
            append("notes-master", master.rootNodeId, master.notesMasterId, master.themeId, "ppt/notesMasters/notesMaster" + (index + 1) + ".xml", { notesMaster: master });
        let slideIndex = 0;
        for (const node of children(this.tree.root)) {
            const slide = slidesByRootId.get(node.attrs["data-node-id"] ?? "");
            if (!slide) continue;
            const layout = layoutsById.get(slide.layoutId)!, master = mastersById.get(layout.masterId)!;
            append("slide", slide.rootNodeId, slide.slideId, master.themeId, "ppt/slides/slide" + (slideIndex + 1) + ".xml", { master, layout }, 256 + slideIndex);
            slideIndex++;
        }
        let notesIndex = 0;
        for (const story of p.stories)
            if (story.kind === "notes") {
                const master = story.notesMasterId ? notesMastersById.get(story.notesMasterId) : undefined;
                append("notes", story.rootNodeId, story.storyId, master?.themeId ?? slideSurfaceById.get(story.slideId)!.themeId, "ppt/notesSlides/notesSlide" + (++notesIndex) + ".xml", master ? { notesMaster: master } : {});
            }
        this.surfaces = surfaces;
        this.surfaceByRootId = surfaceByRootId;
        this.slideSurfaceById = slideSurfaceById;
        for (const surface of surfaces) {
            let id = 1;
            const visit = (node: SourceElement): void => {
                const source = node.attrs["data-node-id"];
                if (source) {
                    const obj = this.objects.get(source);
                    if (obj) {
                        this.nativeIds.set(source, ++id);
                        this.creationIds.set(source, this.guid(obj.creationId));
                    }
                }
                for (const child of children(node))
                    visit(child);
            };
            visit(surface.node);
            this.nextIds.set(surface.rootNodeId, id + 1);
        }
    }
    guid(preferred?: string): string {
        let id = preferred?.toUpperCase();
        if (!id || !/^\{[\dA-F]{8}-(?:[\dA-F]{4}-){3}[\dA-F]{12}\}$/.test(id) || this.guids.has(id))
            do {
                id = "{" + createOpaqueId().toUpperCase() + "}";
            } while (this.guids.has(id));
        this.guids.add(id);
        return id;
    }
    surfaceFor(node: SourceElement): NativeSurface | undefined {
        for (let current: SourceElement | undefined = node; current; current = current.parent) {
            const id = current.attrs["data-node-id"];
            if (id) {
                const surface = this.surfaceByRootId.get(id);
                if (surface) return surface;
            }
        }
        return;
    }
    extraId(surface: NativeSurface): number { const value = this.nextIds.get(surface.rootNodeId)!; this.nextIds.set(surface.rootNodeId, value + 1); return value; }
    themePart(themeId: string): string {
        const part = this.themePartById.get(themeId);
        if (!part)
            throw new DocumentError("InvalidDocument", "An exported theme is missing.");
        return part;
    }
    /** Reserve retained drawing and unique theme fragments before composing
     * complete parts. Final XmlParts checks still count the exact full package. */
    checkGenerated(source: string): void {
        if (source) {
            const measured = measureXmlChunk(source);
            this.generatedBytes += measured.bytes;
            this.generatedNodes += measured.nodes;
        }
        if (this.generatedBytes + this.budget.bytes > this.limits.maxPackageBytes || this.generatedNodes + this.budget.nodes > this.limits.maxNodes)
            throw new DocumentError("ResourceLimitExceeded", "Generated PPTX fragments exceed the shared output budget.");
    }
    format(themeId: string, kind: FormatKind, source: string): number {
        let kinds = this.formats.get(themeId);
        if (!kinds) {
            kinds = new Map();
            this.formats.set(themeId, kinds);
        }
        let bucket = kinds.get(kind);
        if (!bucket) {
            bucket = { values: [], indexByValue: new Map() };
            kinds.set(kind, bucket);
        }
        let index = bucket.indexByValue.get(source);
        if (index === undefined) {
            if (kind === "fill" && bucket.values.length >= 999)
                throw new DocumentError("ResourceLimitExceeded", "The native fill style index range is exhausted.");
            this.checkGenerated(source);
            index = bucket.values.length;
            bucket.values.push(source);
            bucket.indexByValue.set(source, index);
        }
        return index + 1 + (kind === "background" ? 1000 : 0);
    }
    formatValues(themeId: string, kind: FormatKind): readonly string[] { return this.formats.get(themeId)?.get(kind)?.values ?? []; }
    image(node: SourceElement, part: string): string {
        const source = resourcePath(node.attrs.src!, this.snapshot.manifest.entrypoint), descriptor = this.assetsByPath.get(source);
        if (!descriptor)
            throw new DocumentError("AssetUnavailable", "An exported presentation image is missing.");
        let target = this.media.get(source);
        if (!target) {
            const extension = ({ "image/png": "png", "image/jpeg": "jpeg", "image/webp": "webp" } as Readonly<Record<string, string>>)[descriptor.mimeType];
            if (!extension)
                throw new DocumentError("UnsupportedFeature", "This image container is outside the PPTX export profile.");
            const bytes = this.files.get(source);
            if (!bytes)
                throw new DocumentError("AssetUnavailable", "An exported presentation image is missing.");
            target = "ppt/media/image" + (this.media.size + 1) + "." + extension;
            this.media.set(source, target);
            this.opc.binary(target, descriptor.mimeType, bytes);
        }
        return this.opc.relate(part, "image", relativePart(part, target));
    }
}
