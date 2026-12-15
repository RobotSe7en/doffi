import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError, validatePresentationMedia } from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";
import { pptxMain } from "../pptx-import.js";
import { openOpc, type OpcPackage } from "../ooxml/package.js";
import { A, P, R, PKG, attr, child, elements, xml } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { serializeXml } from "../ooxml/serialize.js";
import { encodeUtf8 } from "../ooxml/codecs.js";
import { readDocumentZip, writeOpcZip } from "../document-zip.js";
import type { PptxImportOptions } from "../pptx-import.js";
import type { PptxExportOptions } from "../pptx-export.js";
const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main", MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media", CT = "http://schemas.openxmlformats.org/package/2006/content-types";
export interface PptxNativeMedia {
    readonly slideIndex: number;
    readonly nativeId: string;
    readonly bytes: Uint8Array;
    readonly mimeType: string;
}
/** Narrow OPC container extension: preserve the poster and let the existing
 * mapper handle every drawing/text/style; only detach native playback links. */
export function detachPptxMedia(bytes: Uint8Array, options: PptxImportOptions): {
    readonly bytes: Uint8Array;
    readonly media: readonly PptxNativeMedia[];
} {
    const opc = openOpc(bytes, options), files = new Map(opc.files);
    const media = detachPptxMediaFromOpc(opc, options, files);
    return { bytes: media.length ? writeOpcZip(files, options) : bytes, media };
}
export function detachPptxMediaFromOpc(opc: OpcPackage, options: PptxImportOptions, files?: Map<string, Uint8Array>): PptxNativeMedia[] {
    const main = pptxMain(opc, options), media: PptxNativeMedia[] = [];
    const slides = elements(child(opc.read(main), "sldIdLst", P), "sldId", P);
    for (const [slideIndex, slide] of slides.entries()) {
        const relation = opc.relationships(main).get(attr(slide, "id", R) ?? "");
        if (!relation || relation.external)
            throw new DocumentError("InvalidDocument", "A media slide relationship is invalid.");
        const part = relation.target, root = opc.read(part), relationships = opc.relationships(part);
        let changed = false;
        const visit = (node: XmlNode): void => {
            if (node.name === "pic" && node.uri === P) {
                const nv = child(node, "nvPicPr", P), properties = child(nv, "nvPr", P), identity = child(nv, "cNvPr", P), nativeId = attr(identity, "id", ""), file = elements(properties, undefined, A).find(n => n.name === "videoFile" || n.name === "audioFile");
                if (file) {
                    const linked = relationships.get(attr(file, "link", R) ?? ""), kind = file.name === "videoFile" ? "video" : "audio";
                    if (!properties || !nativeId || !linked || linked.external || linked.type !== `${R}/${kind}`)
                        throw new DocumentError("UnsupportedFeature", "Only embedded native audio/video with a poster is supported.");
                    const data = opc.files.get(linked.target)!, mimeType = opc.contentType(linked.target) ?? "";
                    if (!mimeType.startsWith(kind + "/"))
                        throw new DocumentError("InvalidDocument", "Native media MIME does not match its playback kind.");
                    validatePresentationMedia(data, mimeType);
                    media.push({ slideIndex, nativeId, bytes: data, mimeType });
                    properties.content.splice(properties.content.indexOf(file), 1);
                    const extensionList = child(properties, "extLst", P);
                    if (extensionList) {
                        for (const extension of elements(extensionList, "ext", P)) {
                            const embedded = child(extension, "media", P14);
                            if (!embedded)
                                continue;
                            const value = relationships.get(attr(embedded, "embed", R) ?? "");
                            if (!value || value.external || value.type !== MEDIA || value.target !== linked.target)
                                throw new DocumentError("InvalidDocument", "Native media playback links disagree.");
                            extension.content.splice(extension.content.indexOf(embedded), 1);
                            if (!extension.content.some(c => typeof c !== "string" || c.trim()))
                                extensionList.content.splice(extensionList.content.indexOf(extension), 1);
                        }
                        if (!extensionList.content.some(c => typeof c !== "string" || c.trim()))
                            properties.content.splice(properties.content.indexOf(extensionList), 1);
                    }
                    changed = true;
                }
            }
            for (const item of node.content)
                if (typeof item !== "string")
                    visit(item);
        };
        visit(root);
        if (changed && files)
            files.set(part, encodeUtf8(serializeXml(root)));
    }
    return media;
}
export function mediaOwner(model: ContentDocumentModel, item: PptxNativeMedia): string {
    const p = model.snapshot().metadata.presentation!, root = p.slides[item.slideIndex]?.rootNodeId;
    const owner = p.objects.find(object => { if (object.nativeId !== item.nativeId || object.kind !== "image")
        return false; let node = model.getNode(object.nodeId); while (node?.parentNodeId)
        node = model.getNode(node.parentNodeId); return node?.nodeId === root || (() => { let n = model.getNode(object.nodeId); while (n) {
        if (n.nodeId === root)
            return true;
        n = n.parentNodeId ? model.getNode(n.parentNodeId) : undefined;
    } return false; })(); });
    if (!owner)
        throw new DocumentError("InvalidDocument", "Native media has no imported picture owner.");
    return owner.nodeId;
}
/** Reattach playback data to the current editable picture, using current IDs. */
export function attachPptxMedia(bytes: Uint8Array, model: ContentDocumentModel, options: PptxExportOptions): Uint8Array {
    if (!model.snapshot().metadata.presentation!.objects.some(o => model.getNode(o.nodeId)?.attributes["data-office-media-src"])) return bytes;
    const files = new Map(readDocumentZip(bytes, options));
    attachPptxMediaInParts(files, model, options);
    return writeOpcZip(files, options);
}
export function attachPptxMediaInParts(files: Map<string, Uint8Array>, model: ContentDocumentModel, options: PptxExportOptions): void {
    const p = model.snapshot().metadata.presentation!, sources = p.objects.filter(o => model.getNode(o.nodeId)?.attributes["data-office-media-src"]);
    if (!sources.length)
        return;
    const objectIds = new Set(p.objects.map(o => o.nodeId));
    const limits = { ...DEFAULT_DOCUMENT_READ_LIMITS, ...options.limits }, budget = { nodes: 0 }, parsed = new Map<string, XmlNode>();
    let serial = 0;
    const read = (part: string): XmlNode => { let root = parsed.get(part); if (!root) {
        root = xml(files.get(part)!, part, limits, budget);
        parsed.set(part, root);
    } return root; };
    const parse = (value: string): XmlNode => xml(encodeUtf8(value), "v3-media.xml", limits, budget);
    const find = (root: XmlNode, predicate: (n: XmlNode) => boolean): XmlNode | undefined => { if (predicate(root))
        return root; for (const c of root.content)
        if (typeof c !== "string") {
            const found = find(c, predicate);
            if (found)
                return found;
        } return undefined; };
    for (const [slideIndex, slide] of p.slides.entries()) {
        const part = `ppt/slides/slide${slideIndex + 1}.xml`, ids = new Map<string, number>();
        let next = 1;
        const visit = (id: string): void => { const node = model.getNode(id); if (!node)
            return; if (objectIds.has(id))
            ids.set(id, ++next); for (const child of node.childNodeIds)
            visit(child); };
        visit(slide.rootNodeId);
        for (const source of sources) {
            const nativeId = ids.get(source.nodeId);
            if (!nativeId)
                continue;
            const node = model.getNode(source.nodeId)!, path = node.attributes["data-office-media-src"]!, asset = model.snapshot().manifest.assets.find(a => a.path === path), data = model.getAsset?.(path);
            if (!asset || !data)
                throw new DocumentError("AssetUnavailable", "Native playback media is unavailable.");
            validatePresentationMedia(data, asset.mimeType);
            const kind = asset.mimeType.startsWith("video/") ? "video" : "audio", suffix = asset.mimeType.split("/")[1]!, target = `ppt/media/playbackV3${++serial}.${suffix}`, id = `v3-playback-${serial}`, mediaId = `v3-embedded-${serial}`, root = read(part), picture = find(root, n => n.name === "pic" && !!find(n, c => c.name === "cNvPr" && attr(c, "id", "") === String(nativeId))), properties = child(child(picture, "nvPicPr", P), "nvPr", P);
            if (!properties)
                throw new DocumentError("InvalidDocument", "A native media poster is missing.");
            properties.content.push(parse(`<a:${kind}File xmlns:a="${A}" xmlns:r="${R}" r:link="${id}"/>`));
            properties.content.push(parse(`<p:extLst xmlns:p="${P}" xmlns:p14="${P14}" xmlns:r="${R}"><p:ext uri="{DAA4B4D4-7286-4B61-9EBA-AE541C545DA7}"><p14:media r:embed="${mediaId}"/></p:ext></p:extLst>`));
            const relPath = `ppt/slides/_rels/slide${slideIndex + 1}.xml.rels`, rels = read(relPath);
            for (const [rid, type] of [[id, `${R}/${kind}`], [mediaId, MEDIA]])
                rels.content.push(parse(`<Relationship xmlns="${PKG}" Id="${rid}" Type="${type}" Target="../media/${target.slice(target.lastIndexOf("/") + 1)}"/>`));
            files.set(target, data);
            read("[Content_Types].xml").content.push(parse(`<Override xmlns="${CT}" PartName="/${target}" ContentType="${asset.mimeType}"/>`));
        }
    }
    for (const [part, root] of parsed)
        files.set(part, encodeUtf8(serializeXml(root)));
}
