import { readSlideTransition, DEFAULT_DOCUMENT_READ_LIMITS, DocumentError } from "@doffi/core";
import { captureContentModel } from "@doffi/core/internal";
import type { ContentDocumentModel } from "@doffi/core/internal";
import { writeOpcZip } from "./document-zip.js";
import { attributes, declaration, empty, escapeXml } from "./export/xml.js";
import { validateXml } from "./ooxml/xml.js";
import { PresentationChartWriter } from "./pptx-export/chart.js";
import { PresentationCommentWriter } from "./pptx-export/comments.js";
import { mainPart, nativeNamespaces, pmlType, PresentationExportContext, relativePart } from "./pptx-export/context.js";
import type { NativeSurface } from "./pptx-export/context.js";
import { PresentationDrawingWriter } from "./pptx-export/drawing.js";
import { PresentationTextWriter } from "./pptx-export/text.js";
import { background, colorMap, masterThemeCopies, textStyle, writeThemes } from "./pptx-export/themes.js";
import type { PptxExportOptions, PptxExportResult } from "./pptx-export/types.js";
import { emu } from "./pptx-export/values.js";
export type { PptxExportOptions, PptxExportReport, PptxExportResult, PptxAnnotationLoss, UnexportedPptxAnnotation } from "./pptx-export/types.js";
/** Compile the current validated HTML/CSS package into native editable OOXML.
 * Original Office bytes, browser DOM, network and file system are never read. */
export function exportPptx(document: ContentDocumentModel, options: PptxExportOptions = {}): PptxExportResult {
    const { files, report } = exportPptxParts(document, options);
    return Object.freeze({ bytes: writeOpcZip(files, options), report });
}

export function exportPptxParts(document: ContentDocumentModel, options: PptxExportOptions): { files: Map<string, Uint8Array>; report: PptxExportResult["report"] } {
    if (options.commentFormat !== undefined && !["preserve", "modern", "classic"].includes(options.commentFormat))
        throw new DocumentError("InvalidOperation", "Unknown native PPTX comment format.");
    const model = captureContentModel(document, "presentation", options.limits);
    const limits = { ...DEFAULT_DOCUMENT_READ_LIMITS, ...options.limits };
    const snapshot = model.snapshot();
    if (snapshot.manifest.kind !== "presentation")
        throw new DocumentError("UnsupportedFormat", "PPTX export requires a presentation package.");
    const retained = snapshot.metadata.presentation?.nativePreview;
    if (retained?.length)
        throw new DocumentError("UnsupportedFeature", "Native PPTX export would lose preserved preview-only definitions.", retained.map(({ part, feature }) => ({ code: "UnsupportedFeature", path: [part, feature], message: "This native fragment is retained in the document package." })));
    const ctx = new PresentationExportContext(model, limits, options), text = new PresentationTextWriter(ctx), charts = new PresentationChartWriter(ctx, text), drawings = new PresentationDrawingWriter(ctx, text, (object, node, surface) => charts.write(object, node, surface)), comments = new PresentationCommentWriter(ctx, text);
    const content = new Map(ctx.surfaces.map(surface => { const fill = background(ctx, surface); ctx.checkGenerated(fill); return [surface.part, fill + drawings.tree(surface)] as const; }));
    comments.write();
    ctx.checkGenerated("");
    const slides: NativeSurface[] = [], masters: NativeSurface[] = [], notesMasters: NativeSurface[] = [];
    const masterSurfaceById = new Map<string, NativeSurface>();
    const layoutSurfaceById = new Map<string, NativeSurface>();
    const slideSurfaceById = new Map<string, NativeSurface>();
    const notesMasterSurfaceById = new Map<string, NativeSurface>();
    const layoutsByMasterId = new Map<string, NativeSurface[]>();
    const notesSurfaceByStoryId = new Map<string, NativeSurface>();
    for (const surface of ctx.surfaces) {
        if (surface.kind === "slide") {
            slides.push(surface);
            slideSurfaceById.set(surface.definitionId, surface);
        } else if (surface.kind === "master") {
            masters.push(surface);
            masterSurfaceById.set(surface.definitionId, surface);
        } else if (surface.kind === "notes-master") {
            notesMasters.push(surface);
            notesMasterSurfaceById.set(surface.definitionId, surface);
        } else if (surface.kind === "layout") {
            layoutSurfaceById.set(surface.definitionId, surface);
            const masterId = surface.master?.masterId;
            if (masterId) {
                let list = layoutsByMasterId.get(masterId);
                if (!list) { list = []; layoutsByMasterId.set(masterId, list); }
                list.push(surface);
            }
        } else if (surface.kind === "notes") {
            notesSurfaceByStoryId.set(surface.definitionId, surface);
        }
    }
    // Hand-authored notes may have no explicit master. PowerPoint still
    // expects a presentation-owned master and a relationship from each page.
    const implicitNotes = !notesMasters.length ? ctx.surfaces.find(surface => surface.kind === "notes") : undefined;
    const notesMasterParts = notesMasters.map(master => master.part);
    const { byMaster, copies } = masterThemeCopies(ctx.p, implicitNotes?.themeId);
    const relateTheme = (part: string, themeId: string): void => {
        ctx.opc.relate(part, "theme", relativePart(part, byMaster.get(part) ?? ctx.themePart(themeId)));
    };
    if (implicitNotes) {
        const path = "ppt/notesMasters/notesMaster1.xml";
        const master = ctx.opc.part(path, pmlType("notesMaster"));
        master.add(declaration + "<p:notesMaster" + nativeNamespaces + "><p:cSld>" + drawings.notesMasterTree() +
            "</p:cSld>" + colorMap(ctx, implicitNotes, true) + "</p:notesMaster>");
        master.finish();
        relateTheme(path, implicitNotes.themeId);
        notesMasterParts.push(path);
    }
    const slidesById = new Map(ctx.p.slides.map(slide => [slide.slideId, slide]));
    const storiesById = new Map(ctx.p.stories.map(story => [story.storyId, story]));
    const layoutIndexById = new Map(ctx.p.layouts.map((layout, idx) => [layout.layoutId, idx]));
    const notesSurfaceBySlideId = new Map<string, NativeSurface>();
    for (const story of ctx.p.stories) {
        if (story.kind === "notes" && story.slideId && !notesSurfaceBySlideId.has(story.slideId)) {
            const surface = notesSurfaceByStoryId.get(story.storyId);
            if (surface) notesSurfaceBySlideId.set(story.slideId, surface);
        }
    }
    for (const surface of ctx.surfaces) {
        const slide = surface.kind === "slide" ? slidesById.get(surface.definitionId) : undefined;
        const layout = surface.kind === "layout" ? surface.layout : undefined;
        const story = surface.kind === "notes" ? storiesById.get(surface.definitionId) : undefined;
        const tag = ({ slide: "sld", master: "sldMaster", layout: "sldLayout", "notes-master": "notesMaster", notes: "notes" }[surface.kind]);
        const attrs: Record<string, string | number | undefined> = {};
        if (slide) {
            attrs.show = slide.hidden ? 0 : 1;
            attrs.showMasterSp = slide.showMasterShapes === false ? 0 : 1;
        }
        if (layout) {
            attrs.showMasterSp = layout.showMasterShapes === false ? 0 : 1;
            attrs.type = surface.node.attrs["data-office-layout-type"] ?? "cust";
            attrs.preserve = 1;
        }
        if (surface.kind === "notes")
            attrs.showMasterSp = surface.node.attrs["data-office-show-master-shapes"] === "false" ? 0 : 1;
        const part = ctx.opc.part(surface.part, pmlType(({ slide: "slide", master: "slideMaster", layout: "slideLayout", "notes-master": "notesMaster", notes: "notesSlide" }[surface.kind])));
        part.add(declaration + "<p:" + tag + nativeNamespaces + attributes(attrs) + "><p:cSld" + attributes({ name: slide?.name ?? layout?.name ?? surface.node.attrs["data-office-name"] }) + ">" + content.get(surface.part)! + "</p:cSld>" + colorMap(ctx, surface, surface.kind === "master" || surface.kind === "notes-master"));
        if (surface.kind === "master") {
            relateTheme(surface.part, surface.themeId);
            part.add("<p:sldLayoutIdLst>");
            for (const child of layoutsByMasterId.get(surface.definitionId) ?? [])
                part.add(empty("p:sldLayoutId", { id: 2147483648 + masters.length + layoutIndexById.get(child.definitionId)!, "r:id": ctx.opc.relate(surface.part, "slideLayout", relativePart(surface.part, child.part)) }));
            part.add("</p:sldLayoutIdLst>");
        }
        else if (surface.kind === "layout")
            ctx.opc.relate(surface.part, "slideMaster", relativePart(surface.part, masterSurfaceById.get(surface.master!.masterId)!.part));
        else if (surface.kind === "slide") {
            ctx.opc.relate(surface.part, "slideLayout", relativePart(surface.part, layoutSurfaceById.get(slide!.layoutId)!.part));
            const notes = notesSurfaceBySlideId.get(slide!.slideId);
            if (notes)
                ctx.opc.relate(surface.part, "notesSlide", relativePart(surface.part, notes.part));
        }
        else if (surface.kind === "notes-master")
            relateTheme(surface.part, surface.themeId);
        else if (story?.kind === "notes") {
            const owner = slideSurfaceById.get(story.slideId)!;
            ctx.opc.relate(surface.part, "slide", relativePart(surface.part, owner.part));
            const master = story.notesMasterId ? notesMasterSurfaceById.get(story.notesMasterId)!.part : notesMasterParts[0]!;
            ctx.opc.relate(surface.part, "notesMaster", relativePart(surface.part, master));
        }
        const wipe = surface.node.attrs["data-office-wipe"];
        if ((slide || layout || surface.kind === "master") && wipe !== undefined) {
            const { effect, speed, advanceOnClick, advanceAfterMs, durationMs } = readSlideTransition(surface.node.attrs);
            const timing = attributes({ spd: speed, advClick: advanceOnClick ? 1 : 0,
                ...(advanceAfterMs === undefined ? {} : { advTm: advanceAfterMs }),
                ...(durationMs === undefined ? {} : {
                    "xmlns:p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
                    "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
                    "mc:Ignorable": "p14", "p14:dur": durationMs,
                }) });
            let content = wipe === "none" ? "" : empty("p:wipe", { dir: wipe });
            if (effect) {
                const { kind, ...params } = effect;
                content = empty("p:" + kind, "thruBlk" in params ? { thruBlk: params.thruBlk ? 1 : 0 } : params);
            }
            part.add("<p:transition" + timing + ">" + content + "</p:transition>");
        }
        if (surface.kind === "master" || surface.kind === "layout" || surface.kind === "notes-master") {
            const hf: Record<string, number> = {};
            let hasHf = false;
            for (const [key, name] of [["hdr", "header"], ["ftr", "footer"], ["dt", "date"], ["sldNum", "slide-number"]] as const)
                if (surface.node.attrs["data-office-show-" + name] !== undefined) {
                    hf[key] = surface.node.attrs["data-office-show-" + name] === "true" ? 1 : 0;
                    hasHf = true;
                }
            if (hasHf)
                part.add(empty("p:hf", hf));
        }
        if (surface.kind === "master")
            part.add("<p:txStyles>" + textStyle(ctx, surface, surface.master!.titleStyle, "p:titleStyle") + textStyle(ctx, surface, surface.master!.bodyStyle, "p:bodyStyle") + textStyle(ctx, surface, surface.master!.otherStyle, "p:otherStyle") + "</p:txStyles>");
        if (surface.kind === "notes-master")
            part.add(textStyle(ctx, surface, surface.notesMaster!.textStyle, "p:notesStyle"));
        part.add((comments.extensions.get(surface.part) ?? "") + "</p:" + tag + ">");
        part.finish();
    }
    const main = ctx.opc.part(mainPart, pmlType("presentation.main"));
    main.add(declaration + "<p:presentation" + nativeNamespaces + attributes({ firstSlideNum: ctx.p.firstSlideNumber }) + "><p:sldMasterIdLst>");
    for (const [index, master] of masters.entries())
        main.add(empty("p:sldMasterId", { id: 2147483648 + index, "r:id": ctx.opc.relate(mainPart, "slideMaster", relativePart(mainPart, master.part)) }));
    main.add("</p:sldMasterIdLst>");
    if (notesMasterParts.length) {
        main.add("<p:notesMasterIdLst>");
        for (const path of notesMasterParts)
            main.add(empty("p:notesMasterId", { "r:id": ctx.opc.relate(mainPart, "notesMaster", relativePart(mainPart, path)) }));
        main.add("</p:notesMasterIdLst>");
    }
    main.add("<p:sldIdLst>");
    for (const slide of slides)
        main.add(empty("p:sldId", { id: slide.nativeSlideId!, "r:id": ctx.opc.relate(mainPart, "slide", relativePart(mainPart, slide.part)) }));
    main.add("</p:sldIdLst>" + empty("p:sldSz", { cx: emu(ctx.p.size.width, 914400, 51206400), cy: emu(ctx.p.size.height, 914400, 51206400) }) + empty("p:notesSz", { cx: emu((ctx.p.notesSize ?? ctx.p.size).width, 1), cy: emu((ctx.p.notesSize ?? ctx.p.size).height, 1) }));
    // Free text boxes use the deck defaults, not a master's otherStyle.
    // Preserve the imported level definitions without baking fonts into runs.
    const defaultStyle = "presentation-default";
    if ([defaultStyle, ...Array.from({ length: 9 }, (_, level) => defaultStyle + "-level-" + level)]
        .some(name => ctx.styles.css.classKeys(name).length))
        main.add(textStyle(ctx, masters[0]!, defaultStyle, "p:defaultTextStyle"));
    main.add("</p:presentation>");
    main.finish();
    writeThemes(ctx, copies);
    const core = ctx.opc.part("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml");
    core.add(declaration + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>' + escapeXml(ctx.snapshot.metadata.title ?? "") + "</dc:title><dc:language>" + escapeXml(ctx.snapshot.metadata.locale ?? "") + "</dc:language></cp:coreProperties>");
    core.finish();
    ctx.opc.relate("", "officeDocument", mainPart);
    ctx.opc.relate("", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml");
    ctx.opc.finish();
    for (const [path, bytes] of ctx.opc.parts.files)
        if (path.endsWith(".xml") || path.endsWith(".rels"))
            validateXml(bytes, path, limits, ctx.xmlBudget);
    return Object.freeze({ files: ctx.opc.parts.files, report: Object.freeze({ documentId: ctx.snapshot.manifest.documentId, revision: ctx.snapshot.manifest.revision, exportedAnnotationIds: Object.freeze(ctx.exportedAnnotationIds), unexportedAnnotations: Object.freeze(ctx.unexportedAnnotations.map(item => Object.freeze(item))), annotationLosses: Object.freeze(ctx.annotationLosses.map(item => Object.freeze(item))) }) });
}
