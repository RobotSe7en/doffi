import { encodeUtf8 } from "../ooxml/codecs.js";
import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError } from "@doffi/core";
import type { ContentDocumentModel, DeepReadonly, PresentationMetadata } from "@doffi/core";
import { readDocumentZip, writeOpcZip } from "../document-zip.js";
import type { PptxExportOptions } from "../pptx-export.js";
import { A, P, R, PKG, attr, child, elements, setXmlAttr, xml } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { masterThemeCopies } from "../pptx-export/themes.js";
import { serializeXml } from "../ooxml/serialize.js";
import { escapeXmlAttr } from "../ooxml/xml-escape.js";
const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const encoder = { encode: encodeUtf8 };
type Fragment = NonNullable<DeepReadonly<PresentationMetadata>["nativePreview"]>[number];
interface Surface {
    readonly rootId: string;
    readonly part: string;
    readonly themeId: string;
    readonly native: ReadonlyMap<string, number>;
    readonly objects: ReadonlyMap<string, number>;
}
const unsupported = (message: string): never => { throw new DocumentError("UnsupportedFeature", message); };
function cloneXmlNode(node: XmlNode): XmlNode {
    return {
        ...node, attrs: new Map(node.attrs), namespaces: { ...node.namespaces },
        content: node.content.map(item => typeof item === "string" ? item : cloneXmlNode(item)),
    };
}
/** Replays validated, relationship-free native fragments after the single native
 * mapper. The temporary export model omits those fragments, never their bytes. */
export function replayPptxNativeResiduals(bytes: Uint8Array, model: ContentDocumentModel, fragments: readonly Fragment[], options: PptxExportOptions): Uint8Array {
    if (!fragments.length)
        return bytes;
    const files = new Map(readDocumentZip(bytes, options));
    replayPptxNativeResidualsInParts(files, model, fragments, options);
    return writeOpcZip(files, options);
}
export function replayPptxNativeResidualsInParts(files: Map<string, Uint8Array>, model: ContentDocumentModel, fragments: readonly Fragment[], options: PptxExportOptions): void {
    if (!fragments.length) return;
    const p = model.snapshot().metadata.presentation!, limits = { ...DEFAULT_DOCUMENT_READ_LIMITS, ...options.limits }, budget = { nodes: 0 }, parsed = new Map<string, XmlNode>(), owners = new Map<string, Surface>(), definitions = new Map<string, Surface>();
    const read = (part: string): XmlNode => { let node = parsed.get(part); if (!node) {
        const bytes = files.get(part);
        if (!bytes)
            return unsupported("A residual owner part no longer exists.");
        node = xml(bytes, part, limits, budget);
        parsed.set(part, node);
    } return node; };
    const node = (source: string): XmlNode => xml(encoder.encode(source), "v3-fragment.xml", limits, budget);
    const byId = new Map(p.objects.map(o => [o.nodeId, o]));
    const surface = (rootId: string, definitionId: string, part: string, themeId: string): void => {
        let next = 1;
        const native = new Map<string, number>(), objects = new Map<string, number>();
        const ids: string[] = [];
        const visit = (id: string): void => { const source = model.getNode(id); if (!source)
            return; ids.push(id); const object = byId.get(id); if (object) {
            objects.set(id, ++next);
            if (object.nativeId)
                native.set(object.nativeId, next);
        } for (const child of source.childNodeIds)
            visit(child); };
        visit(rootId);
        const value = { rootId, part, themeId, native, objects };
        definitions.set(definitionId, value);
        for (const id of ids)
            owners.set(id, value);
    };
    for (const [i, master] of p.masters.entries())
        surface(master.rootNodeId, master.masterId, `ppt/slideMasters/slideMaster${i + 1}.xml`, master.themeId);
    for (const [i, layout] of p.layouts.entries())
        surface(layout.rootNodeId, layout.layoutId, `ppt/slideLayouts/slideLayout${i + 1}.xml`, p.masters.find(m => m.masterId === layout.masterId)!.themeId);
    for (const [i, master] of p.notesMasters.entries())
        surface(master.rootNodeId, master.notesMasterId, `ppt/notesMasters/notesMaster${i + 1}.xml`, master.themeId);
    for (const [i, slide] of p.slides.entries()) {
        const layout = p.layouts.find(l => l.layoutId === slide.layoutId)!, master = p.masters.find(m => m.masterId === layout.masterId)!;
        surface(slide.rootNodeId, slide.slideId, `ppt/slides/slide${i + 1}.xml`, master.themeId);
    }
    let notes = 0;
    for (const story of p.stories)
        if (story.kind === "notes")
            surface(story.rootNodeId, story.storyId, `ppt/notesSlides/notesSlide${++notes}.xml`, p.notesMasters.find(m => story.kind === "notes" && m.notesMasterId === story.notesMasterId)?.themeId ?? definitions.get(story.slideId)!.themeId);
    const implicitNotes = !p.notesMasters.length ? p.stories.find(story => story.kind === "notes") : undefined;
    const { copies } = masterThemeCopies(p, implicitNotes && definitions.get(implicitNotes.storyId)!.themeId);
    const find = (root: XmlNode, predicate: (n: XmlNode) => boolean): XmlNode | undefined => { if (predicate(root))
        return root; for (const item of root.content)
        if (typeof item !== "string") {
            const found = find(item, predicate);
            if (found)
                return found;
        } return undefined; };
    const replace = (parent: XmlNode, fragment: XmlNode): void => { const at = parent.content.findIndex(c => typeof c !== "string" && c.uri === fragment.uri && c.name === fragment.name); if (at >= 0)
        parent.content.splice(at, 1, fragment);
    else {
        const extension = parent.content.findIndex(c => typeof c !== "string" && c.name === "extLst");
        if (extension >= 0)
            parent.content.splice(extension, 0, fragment);
        else
            parent.content.push(fragment);
    } };
    let serial = 0;
    const relation = (part: string, kind: string, target: string): string => {
        const slash = part.lastIndexOf("/"), relPath = part.slice(0, slash + 1) + "_rels/" + part.slice(slash + 1) + ".rels";
        if (!files.has(relPath) && !parsed.has(relPath)) {
            files.set(relPath, encoder.encode(`<Relationships xmlns="${PKG}"/>`));
        }
        const rels = read(relPath), id = `v3-residual-${++serial}`;
        const from = part.split("/").slice(0, -1), to = target.split("/");
        let common = 0;
        while (common < from.length && from[common] === to[common])
            common++;
        rels.content.push(node(`<Relationship xmlns="${PKG}" Id="${id}" Type="${R}/${kind}" Target="${escapeXmlAttr("../".repeat(from.length - common) + to.slice(common).join("/"))}"/>`));
        return id;
    };
    const contentType = (part: string, type: string): void => { const root = read("[Content_Types].xml"); root.content.push(node(`<Override xmlns="${CT}" PartName="/${escapeXmlAttr(part)}" ContentType="${escapeXmlAttr(type)}"/>`)); };
    for (const fragment of fragments) {
        if (fragment.feature === "emf-image") {
            const owner = owners.get(fragment.ownerId), objectId = owner?.objects.get(fragment.ownerId);
            if (!owner || !objectId)
                continue;
            const root = read(owner.part), identity = find(root, n => n.name === "cNvPr" && attr(n, "id", "") === String(objectId)), picture = identity ? find(root, n => n.name === "pic" && !!find(n, c => c === identity)) : undefined, blip = picture ? find(picture, n => n.name === "blip" && n.uri === A) : undefined;
            const id = attr(blip, "embed", R);
            if (!id)
                return unsupported("An EMF residual owner has no current picture.");
            const slash = owner.part.lastIndexOf("/"), relPath = owner.part.slice(0, slash + 1) + "_rels/" + owner.part.slice(slash + 1) + ".rels", rels = read(relPath), rel = elements(rels, "Relationship", PKG).find(n => attr(n, "Id", "") === id);
            if (!rel)
                return unsupported("An EMF picture relationship is missing.");
            const path = `ppt/media/nativeResidual${++serial}.emf`, data = model.getAsset?.(fragment.assetPath);
            if (!data)
                return unsupported("The original EMF CAS resource is unavailable.");
            files.set(path, data);
            contentType(path, "image/x-emf");
            setXmlAttr(rel, " Target", "../media/" + path.slice(path.lastIndexOf("/") + 1));
            continue;
        }
        const detached = xml(encoder.encode(fragment.xml), fragment.part, limits, budget);
        const validate = (root: XmlNode): void => { for (const key of root.attrs.keys())
            if (key.startsWith(R + " "))
                unsupported("A native residual cannot introduce package relationships."); for (const item of root.content)
            if (typeof item !== "string")
                validate(item); };
        validate(detached);
        if (fragment.feature === "theme-defaults" || fragment.feature === "theme-format") {
            const index = p.themes.findIndex(t => t.themeId === fragment.ownerId);
            if (index < 0)
                return unsupported("A residual theme no longer exists.");
            const parts = new Set([`ppt/theme/theme${index + 1}.xml`]);
            for (const [themeId, part] of copies)
                if (themeId === fragment.ownerId)
                    parts.add(part);
            const offsets = new Map<string, number>();
            for (const part of parts) {
                // Parse and charge the native fragment once. Each exported part
                // appends its own generated lists to a fresh copy.
                const root = read(part), copy = cloneXmlNode(detached);
                if (fragment.feature === "theme-defaults") {
                    replace(root, copy);
                    continue;
                }
                const theme = child(root, "themeElements", A), current = child(theme, "fmtScheme", A);
                if (!theme || !current || copy.name !== "fmtScheme")
                    return unsupported("A theme format residual has an invalid root.");
                for (const [kind, listName] of [["fillRef", "fillStyleLst"], ["lnRef", "lnStyleLst"], ["effectRef", "effectStyleLst"], ["background", "bgFillStyleLst"]] as const) {
                    const native = child(copy, listName, A), generated = child(current, listName, A);
                    if (!native || !generated)
                        return unsupported("A theme format list is incomplete.");
                    offsets.set(kind, elements(native, undefined, A).length);
                    native.content.push(...generated.content);
                }
                replace(theme, copy);
            }
            if (fragment.feature === "theme-defaults") continue;
            // Each surface references one logical theme even when PowerPoint
            // requires that theme to be serialized into multiple independent parts.
            const rewrite = (n: XmlNode): void => {
                const background = n.uri === P && n.name === "bgRef";
                if (background || n.uri === A && offsets.has(n.name)) {
                    const value = Number(attr(n, "idx", ""));
                    const fill = background || n.name === "fillRef";
                    if (Number.isFinite(value) && value > 0 && !(fill && value === 1000)) {
                        const kind = fill && value > 1000 ? "background" : background ? "fillRef" : n.name;
                        setXmlAttr(n, " idx", String(value + offsets.get(kind)!));
                    }
                }
                for (const c of n.content) if (typeof c !== "string") rewrite(c);
            };
            for (const surface of new Set(owners.values()))
                if (surface.themeId === fragment.ownerId) rewrite(read(surface.part));
            continue;
        }
        if (fragment.feature === "handout-master" || fragment.feature === "handout-theme") {
            if (fragment.feature === "handout-theme")
                continue;
            const path = `ppt/handoutMasters/handoutMasterV3${++serial}.xml`;
            files.set(path, encoder.encode(serializeXml(detached)));
            contentType(path, "application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml");
            const id = relation("ppt/presentation.xml", "handoutMaster", path), main = read("ppt/presentation.xml"), list = node(`<p:handoutMasterIdLst xmlns:p="${P}" xmlns:r="${R}"><p:handoutMasterId r:id="${id}"/></p:handoutMasterIdLst>`), at = main.content.findIndex(n => typeof n !== "string" && n.name === "sldIdLst");
            main.content.splice(at < 0 ? main.content.length : at, 0, list);
            const theme = fragments.find(f => f.feature === "handout-theme" && f.ownerId === fragment.ownerId);
            if (theme && theme.feature !== "emf-image") {
                const themePath = `ppt/theme/handoutThemeV3${serial}.xml`, themeRoot = xml(encoder.encode(theme.xml), theme.part, limits, budget);
                validate(themeRoot);
                files.set(themePath, encoder.encode(serializeXml(themeRoot)));
                contentType(themePath, "application/vnd.openxmlformats-officedocument.theme+xml");
                relation(path, "theme", themePath);
            }
            continue;
        }
        const owner = definitions.get(fragment.ownerId) ?? owners.get(fragment.ownerId);
        if (!owner)
            continue;
        const root = read(owner.part);
        if (fragment.feature === "animation" || fragment.feature === "transition") {
            // A slide-level edit overrides only its original transition.
            // The retained source remains available if the user undoes it.
            if (fragment.feature === "transition" && model.getNode(owner.rootId)?.attributes["data-office-transition-edited"] === "true")
                continue;
            const expected = fragment.feature === "animation" ? "timing" : "transition";
            if (detached.uri !== P || detached.name !== expected)
                return unsupported("A slide residual has an invalid root.");
            const rewrite = (n: XmlNode): void => { const old = attr(n, "spid", ""); if (old !== undefined) {
                const next = owner.native.get(old);
                if (!next)
                    return unsupported("An animation target was deleted; review the residual before exporting.");
                setXmlAttr(n, " spid", String(next));
            } for (const item of n.content)
                if (typeof item !== "string")
                    rewrite(item); };
            rewrite(detached);
            replace(root, detached);
            continue;
        }
        const objectId = owner.objects.get(fragment.ownerId), object = objectId ? find(root, n => n.name === "cNvPr" && attr(n, "id", "") === String(objectId)) : undefined;
        const container = object ? find(root, n => ["nvSpPr", "nvPicPr", "nvCxnSpPr", "nvGrpSpPr", "nvGraphicFramePr"].includes(n.name) && !!find(n, c => c === object)) : undefined;
        if (fragment.feature === "tags") {
            const path = `ppt/tags/tagV3${++serial}.xml`;
            files.set(path, encoder.encode(serializeXml(detached)));
            contentType(path, "application/vnd.openxmlformats-officedocument.presentationml.tags+xml");
            const id = relation(owner.part, "tags", path), target = container ? child(container, "nvPr", P) : child(root, "cSld", P);
            if (!target)
                return unsupported("A tags owner has no current application properties.");
            replace(target, node(`<p:custDataLst xmlns:p="${P}" xmlns:r="${R}"><p:tags r:id="${id}"/></p:custDataLst>`));
            continue;
        }
        if (fragment.feature === "table-style") {
            const frame = object ? find(root, n => n.name === "graphicFrame" && !!find(n, c => c === object)) : undefined, properties = frame ? find(frame, n => n.uri === A && n.name === "tblPr") : undefined;
            if (!properties || detached.name !== "tblPr")
                return unsupported("A table-style residual has no current table.");
            for (const [key, value] of detached.attrs)
                if (!key.startsWith("http://www.w3.org/2000/xmlns/ "))
                    setXmlAttr(properties, key, value);
            for (const item of detached.content)
                if (typeof item !== "string")
                    replace(properties, item);
            continue;
        }
        return unsupported("This native residual has no safe v3 replay rule.");
    }
    for (const [part, root] of parsed)
        files.set(part, encoder.encode(serializeXml(root)));
}
