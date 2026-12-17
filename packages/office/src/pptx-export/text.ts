import type { DeepReadonly, PresentationObject } from "@doffi/core";
import type { Css } from "../export/css.js";
import { paragraphProperties, runProperties } from "../drawingml/text-export.js";
import { children, element, sourceText } from "../export/source.js";
import type { SourceElement, SourceNode } from "../export/source.js";
import { attributes, empty, escapeXml } from "../export/xml.js";
import type { NativeSurface, PresentationExportContext } from "./context.js";
import { relativePart } from "./context.js";
import { emu, integer, points, unsupported } from "./values.js";
export { paragraphProperties, runProperties } from "../drawingml/text-export.js";
const blocks = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6", "li"]);
function assertTextLayout(node: SourceElement, css: Css, body = false, cell = false): void {
    for (const key of ["min-width", "max-width", "min-height", "max-height"])
        if (css[key] !== undefined && !["none", "auto", "initial", ...(key.startsWith("min-") ? ["0", "0pt", "0px"] : [])].includes(css[key]!))
            unsupported("Minimum and maximum text box dimensions are outside the native PPTX text profile.");
    if (!body)
        for (const key of ["width", "height"])
            if (css[key] !== undefined && !["auto", "initial"].includes(css[key]!))
                unsupported("Nested text box dimensions are outside the native PPTX text profile.");
    for (const side of ["top", "right", "bottom", "left"]) {
        const border = css["border-" + side + "-style"], width = css["border-" + side + "-width"];
        if (!cell && border && !["none", "hidden"].includes(border) && !["0", "0pt", "0px"].includes(width ?? "medium"))
            unsupported("Text box borders are outside the native PPTX text profile.");
        if (!body && css["padding-" + side] !== undefined && points(css["padding-" + side], css) !== 0)
            unsupported("Nested text padding is outside the native PPTX text profile.");
        if (!body && !blocks.has(node.tag) && css["margin-" + side] !== undefined && points(css["margin-" + side], css) !== 0)
            unsupported("Inline text margins are outside the native PPTX text profile.");
    }
}
export interface NativeTextBody {
    readonly node: SourceElement;
    readonly paragraphs: readonly {
        node: SourceElement;
        start: number;
        text: string;
    }[];
    readonly text: string;
}
export function hyperlink(ctx: PresentationExportContext, node: SourceElement, part: string): string {
    const nodeId = node.attrs["data-node-id"];
    const link = nodeId ? ctx.hyperlinksByNodeId.get(nodeId) : undefined, href = node.tag === "a" ? node.attrs.href : undefined;
    if (!link && !href)
        return "";
    if (link?.slideId) {
        const target = ctx.slideSurfaceById.get(link.slideId)!;
        return empty("a:hlinkClick", { "r:id": ctx.opc.relate(part, "slide", relativePart(part, target.part)), action: "ppaction://hlinksldjump" });
    }
    const target = link?.target ?? href!;
    if (!/^(https?:\/\/|mailto:)/i.test(target) || /[\u0000-\u0020\u007f]/.test(target))
        unsupported("This hyperlink target has no supported native PPTX representation.");
    return empty("a:hlinkClick", { "r:id": ctx.opc.relate(part, "hyperlink", target, true) });
}
export class PresentationTextWriter {
    readonly bodies: Map<string, NativeTextBody> = new Map<string, NativeTextBody>();
    constructor(private readonly ctx: PresentationExportContext) { }
    body(node: SourceElement, surface: NativeSurface, tag: string = "p:txBody", part: string = surface.part, object?: DeepReadonly<Extract<PresentationObject, {
        kind: "text" | "geometry";
    }>>, cellRoot: boolean = false): string {
        const css = this.ctx.styles.get(node, surface), own = this.ctx.styles.own(node, surface), raw = this.ctx.styles.raw(node, surface), attrs: Record<string, string | number | undefined> = { wrap: object?.text?.wrap === false || css["white-space"] === "nowrap" ? "none" : "square" };
        assertTextLayout(node, css, true, cellRoot);
        for (const [side, key] of [["left", "lIns"], ["right", "rIns"], ["top", "tIns"], ["bottom", "bIns"]])
            if (cellRoot)
                attrs[key!] = 0;
            else if (css["padding-" + side] !== undefined)
                attrs[key!] = emu(points(css["padding-" + side], css), 0, 2147483647);
        if (own["--office-text-anchor"] !== undefined)
            attrs.anchor = css["--office-text-anchor"];
        if (own["--office-text-anchor-center"] !== undefined)
            attrs.anchorCtr = css["--office-text-anchor-center"] === "true" ? 1 : 0;
        if (own["--office-text-direction"] === "eaVert" || own["--office-text-direction"] === "horz")
            attrs.vert = own["--office-text-direction"];
        if (object?.text?.columns !== undefined) attrs.numCol = object.text.columns;
        if (object?.text?.columnSpacing !== undefined) attrs.spcCol = emu(object.text.columnSpacing, 0);
        if (object?.text?.direction) attrs.vert = own["--office-text-direction"] ?? ({ horizontal: "horz", vertical: "eaVert", vertical270: "vert270" })[object.text.direction];
        let result = "<" + tag + "><a:bodyPr" + attributes(attrs) + ">", fit = object?.text?.autoFit;
        result += fit === "normal" ? empty("a:normAutofit", { fontScale: integer(object?.text?.fontScale ?? 1, 100000, 1, 100000), lnSpcReduction: integer(object?.text?.lineSpacingReduction ?? 0, 100000, 0, 100000) }) : fit === "shape" ? "<a:spAutoFit/>" : "<a:noAutofit/>";
        result += "</a:bodyPr><a:lstStyle><a:defPPr" + paragraphProperties("pptx", css, ["td", "th"].includes(node.tag) ? Object.fromEntries(Object.entries(own).filter(([key]) => key !== "vertical-align")) : own, raw) + "</a:defPPr></a:lstStyle>";
        const paragraphs: {
            node: SourceElement;
            start: number;
            text: string;
        }[] = [], strings: string[] = [];
        let offset = 0;
        const write = (p: SourceElement, nodes: readonly SourceNode[] = p.children, level = Number(p.attrs["data-office-level"] ?? 0)): void => {
            const computed = this.ctx.styles.get(p, surface), authored = { ...this.ctx.styles.own(p, surface) }, refs = this.ctx.styles.raw(p, surface);
            assertTextLayout(p, computed, p === node, cellRoot && p === node);
            if (cellRoot && p === node)
                delete authored["vertical-align"]; // Cell alignment belongs to tcPr, never a run baseline.
            if (/^h[1-6]$/.test(p.tag) && authored["font-size"] === undefined)
                authored["font-size"] = computed["font-size"]!;
            if (blocks.has(p.tag))
                for (const side of ["top", "right", "bottom", "left"])
                    if (authored["padding-" + side] !== undefined && points(computed["padding-" + side], computed) !== 0)
                        unsupported("Paragraph padding is outside the native PPTX text profile.");
            if (blocks.has(p.tag) && authored["background-color"] !== undefined && computed["background-color"] !== "transparent")
                unsupported("Paragraph shading has no supported native PPTX representation.");
            result += "<a:p><a:pPr" + paragraphProperties("pptx", computed, authored, refs, p, level) + "</a:pPr>";
            let plain = "";
            const visit = (child: SourceNode, overrides: Css = {}, link = ""): void => {
                if (!element(child)) {
                    if (!child.text)
                        return;
                    const parent = child.parent, style = this.ctx.styles.get(parent, surface), rawStyle = this.ctx.styles.raw(parent, surface);
                    result += "<a:r><a:rPr" + runProperties(style, overrides, rawStyle, { lang: parent.attrs.lang, hyperlink: link }) + '</a:rPr><a:t>' + escapeXml(child.text) + "</a:t></a:r>";
                    plain += child.text;
                    return;
                }
                if (child.tag === "br") {
                    result += "<a:br/>";
                    plain += "\v";
                    return;
                }
                if (child.tag === "img" || blocks.has(child.tag) || ["table", "ul", "ol"].includes(child.tag))
                    unsupported("Nested block content cannot be placed in a native DrawingML run.");
                const style = this.ctx.styles.get(child, surface), local = { ...overrides, ...this.ctx.styles.own(child, surface) }, semantic: Record<string, string> = {};
                assertTextLayout(child, style);
                if (["strong", "b"].includes(child.tag))
                    semantic["font-weight"] = style["font-weight"]!;
                if (["em", "i"].includes(child.tag))
                    semantic["font-style"] = style["font-style"]!;
                if (["u", "s", "del", "ins"].includes(child.tag))
                    semantic["text-decoration-line"] = style["text-decoration-line"]!;
                if (["sub", "sup"].includes(child.tag))
                    semantic["vertical-align"] = style["vertical-align"]!;
                if (local["background-color"] !== undefined && style["background-color"] !== "transparent")
                    unsupported("Text shading has no supported native PPTX representation.");
                Object.assign(local, semantic);
                const nextLink = hyperlink(this.ctx, child, part) || link;
                const field = child.attrs["data-office-field"];
                if (field) {
                    const text = sourceText(child);
                    result += "<a:fld" + attributes({ id: this.ctx.guid(child.attrs["data-office-field-id"]), type: field }) + "><a:rPr" + runProperties(style, local, this.ctx.styles.raw(child, surface), { lang: child.attrs.lang, hyperlink: nextLink }) + '</a:rPr><a:t>' + escapeXml(text) + "</a:t></a:fld>";
                    plain += text;
                    return;
                }
                for (const nested of child.children)
                    visit(nested, local, nextLink);
            };
            nodes.forEach(child => visit(child));
            // Even an empty endParaRPr changes PowerPoint's line-box metrics.
            // Keep an authored paragraph mark, never synthesize one.
            const end = p.attrs["data-office-end-style"];
            if (end) {
                const endOwn = this.ctx.styles.css.specifiedClass(end);
                const endCss = this.ctx.styles.css.classStyle(end, computed);
                result += "<a:endParaRPr" + runProperties(endCss, endOwn, endOwn) + "</a:endParaRPr>";
            }
            result += "</a:p>";
            paragraphs.push({ node: p, start: offset, text: plain });
            strings.push(plain);
            offset += plain.length + 1;
        };
        const walk = (parent: SourceElement, level = 0): void => {
            if (parent !== node)
                assertTextLayout(parent, this.ctx.styles.get(parent, surface));
            let loose: SourceNode[] = [];
            const flush = (): void => {
                if (loose.some(n => element(n) || n.text.trim().length)) {
                    write(parent, loose, level);
                    loose = [];
                }
            };
            for (const child of parent.children) {
                if (element(child) && blocks.has(child.tag)) {
                    flush();
                    if (child.tag === "li") {
                        const inline = child.children.filter(n => !element(n) || !["ul", "ol"].includes(n.tag));
                        const childLevel = Number(child.attrs["data-office-level"] ?? level);
                        write(child, inline, childLevel);
                        for (const list of children(child).filter(n => ["ul", "ol"].includes(n.tag)))
                            walk(list, Math.min(8, childLevel + 1));
                    }
                    else
                        write(child);
                }
                else if (element(child) && ["div", "section", "article", "ul", "ol"].includes(child.tag)) {
                    flush();
                    walk(child, level);
                }
                else
                    loose.push(child);
            }
            flush();
        };
        walk(node);
        if (!paragraphs.length)
            write(node, []);
        this.bodies.set(node.attrs["data-node-id"]!, { node, paragraphs, text: strings.join("\r") });
        return result + "</" + tag + ">";
    }
    plain(value: string, tag = "p188:txBody"): string { return "<" + tag + "><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t >" + escapeXml(value) + "</a:t></a:r></a:p></" + tag + ">"; }
}
