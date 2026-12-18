import { parseSlideTransition, projectSlideTransition } from "./schema.js";
import { normalizeCss } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { escapeHtmlWithCr as escapeHtml } from "../internal/html-utils.js";
import type { ChunkProjectionSnapshot, ItemId, ItemSpan, KernelTextRun, KernelValue } from "../kernel/types.js";
import type { PresentationStyles, SlideAnnotation, SlideChunkDescriptor, SlideChunkView, SlideNodeView } from "./types.js";
interface Run {
    readonly run: KernelTextRun;
    readonly offset: number;
}
export class SlideTextIndex {
    readonly visible: Run[] = [];
    readonly all: Run[] = [];
    readonly length: number;
    private readonly aliases: {
        source: ItemId;
        target: ItemId;
        length: number;
    }[] = [];
    constructor(readonly projection: ChunkProjectionSnapshot) {
        let offset = 0;
        for (const run of projection.runs) {
            const entry = { run, offset };
            this.all.push(entry);
            if (!run.deleted) {
                this.visible.push(entry);
                offset += run.text.length;
            }
        }
        this.length = offset;
        const statuses = new Map(projection.suggestions.map(h => [h.hunkId, h.status])), chosen = new Map<string, {
            source: ItemId;
            target: ItemId;
            length: number;
            clock: number;
            decision: ItemId;
            hunkId: string;
        }>();
        for (const properties of Object.values(projection.properties))
            for (const [key, value] of Object.entries(properties))
                if (key.startsWith("presentation-item-alias:"))
                    for (const alias of value as unknown as {
                        source: ItemId;
                        target: ItemId;
                        length: number;
                        clock: number;
                        decision: ItemId;
                        hunkId: string;
                    }[]) {
                        if (statuses.get(alias.hunkId) !== "accepted")
                            continue;
                        const prior = chosen.get(alias.hunkId);
                        if (!prior || prior.clock < alias.clock || prior.clock === alias.clock && (prior.decision.actor < alias.decision.actor || prior.decision.actor === alias.decision.actor && prior.decision.seq < alias.decision.seq))
                            chosen.set(alias.hunkId, alias);
                    }
        this.aliases.push(...chosen.values());
    }
    locate(item: ItemId): {
        readonly offset: number;
        readonly deleted: boolean;
    } | undefined {
        const alias = this.aliases.find(a => a.source.actor === item.actor && item.seq >= a.source.seq && item.seq < a.source.seq + a.length);
        if (alias)
            item = { actor: alias.target.actor, seq: alias.target.seq + item.seq - alias.source.seq };
        const entry = this.all.find(({ run }) => run.start.actor === item.actor && item.seq >= run.start.seq && item.seq < run.start.seq + (run.length ?? run.text.length));
        return entry ? { offset: entry.offset + (entry.run.deleted ? 0 : item.seq - entry.run.start.seq), deleted: entry.run.deleted } : undefined;
    }
    itemAt(at: number): ItemId {
        const entry = this.visible.find(({ run, offset }) => offset <= at && offset + run.text.length > at);
        if (!Number.isSafeInteger(at) || !entry)
            throw new DocumentError("InvalidOperation", "Text offset is outside its slide.");
        return { actor: entry.run.start.actor, seq: entry.run.start.seq + at - entry.offset };
    }
    spans(from: number, to: number): ItemSpan[] { return this.visible.flatMap(({ run, offset }) => { const a = Math.max(from, offset), b = Math.min(to, offset + run.text.length); return b > a ? [{ start: { actor: run.start.actor, seq: run.start.seq + a - offset }, length: b - a }] : []; }); }
}
export function projectSlideChunk(projection: ChunkProjectionSnapshot, styles: PresentationStyles, index = new SlideTextIndex(projection)): SlideChunkView {
    const descriptor = styles.presentation.slides.find(s => s.chunkId === projection.chunkId);
    if (!descriptor)
        throw new DocumentError("InvalidDocument", "Slide projection is not indexed.");
    const live = projection.nodes.filter(n => !n.deleted), nodes = new Map<string, SlideNodeView>(), properties = projection.properties;
    const byParent = new Map<string | null, typeof live>();
    for (const node of live) { const siblings = byParent.get(node.parentId) ?? []; siblings.push(node); byParent.set(node.parentId, siblings); }
    let chartCss = "";
    const budget = { nodes: 0 };
    const build = (node: typeof live[number]): SlideNodeView => {
        const props = properties[node.nodeId] ?? {}, attributes = Object.fromEntries(Object.entries(props).filter(([k]) => k.startsWith("attr:")).map(([k, v]) => [k.slice(5), String(v)])), children = (byParent.get(node.nodeId) ?? []).map(build);
        if (props.slideTransition !== undefined) {
            if (attributes["data-office-kind"] !== "slide" || node.parentId !== null)
                throw new DocumentError("InvalidOperation", "A transition must belong to a slide root.");
            projectSlideTransition(attributes, parseSlideTransition(props.slideTransition));
            attributes["data-office-transition-edited"] = "true";
        }
        for (const key of ["x", "y", "width", "height", "rotation", "flipH", "flipV"])
            if (props[key] !== undefined)
                attributes[`data-office-${key === "flipH" ? "flip-h" : key === "flipV" ? "flip-v" : key}`] = String(props[key]);
        const start = props.textStart ? index.locate(props.textStart as unknown as ItemId) : undefined, end = props.textEnd ? index.locate(props.textEnd as unknown as ItemId) : undefined;
        const from = start && !start.deleted ? start.offset + 1 : undefined, to = end && !end.deleted ? end.offset : undefined;
        const text = from !== undefined && to !== undefined ? projection.text.slice(from, to) : children.map(c => c.text ?? (c.tagName === "br" ? "\n" : c.tagName === "img" ? "\ufffc" : "")).join("");
        const view: SlideNodeView = { nodeId: node.nodeId, sourceIdentity: props.sourceIdentity === true, tagName: String(props.tagName ?? "div"), parentId: node.parentId, attributes, properties: props, children, text, ...(from === undefined ? {} : { from }), ...(to === undefined ? {} : { to }) };
        // Compile local chart styles during the existing tree walk. Validate
        // synchronized declarations before they reach preview or native output.
        const rules = props.chartStyles;
        if (rules !== undefined) {
            if (!rules || typeof rules !== "object" || Array.isArray(rules))
                throw new DocumentError("InvalidDocument", "Malformed slide chart styles.");
            for (const [name, value] of Object.entries(rules)) {
                if (!/^pptclip-[a-zA-Z0-9_-]{1,128}$/.test(name) || typeof value !== "string" || chartCss.length + value.length > 4_000_000)
                    throw new DocumentError("InvalidDocument", "Malformed slide chart rule.");
                const css = value ? normalizeCss(value, "declarationList", DEFAULT_DOCUMENT_READ_LIMITS, budget) : "";
                chartCss += "." + name + "{" + css + "}";
            }
        }
        nodes.set(node.nodeId, view);
        return view;
    };
    const roots = (byParent.get(null) ?? []).map(build), records: Record<string, KernelValue> = Object.create(null) as Record<string, KernelValue>, rootProps = properties[descriptor.rootNodeId] ?? {};
    let hasChartUpdates = false;
    for (const [key, value] of Object.entries(rootProps)) {
        if (key.startsWith("record:")) records[key.slice(7)] = value;
        else if (key.startsWith("chart-data:")) hasChartUpdates = true;
    }
    let chartDataVersions: Map<string, string> | undefined;
    if (hasChartUpdates && Array.isArray(records.dataSets)) {
        let projected: KernelValue[] | undefined;
        const sets = records.dataSets as readonly { readonly dataSetId: string }[];
        for (let i = 0; i < sets.length; i++) {
            const id = sets[i]!.dataSetId;
            const update = rootProps["chart-data:" + id] as { readonly version: string; readonly data: KernelValue & { readonly dataSetId: string } } | undefined;
            if (!update) continue;
            if (typeof update.version !== "string" || update.data?.dataSetId !== id)
                throw new DocumentError("InvalidDocument", "Invalid slide chart data revision.");
            (chartDataVersions ??= new Map()).set(id, update.version);
            (projected ??= records.dataSets.slice())[i] = update.data;
        }
        if (projected) records.dataSets = projected;
    }
    const annotations: SlideAnnotation[] = [];
    const textLeaves = (node: SlideNodeView): SlideNodeView[] => node.from !== undefined ? [node] : node.children.flatMap(textLeaves);
    const locateAnchor = (anchor: import("../kernel/types.js").ItemRangeAnchor, preferred?: string): SlideAnnotation["range"] => {
        let from = index.locate(anchor.start), to = index.locate(anchor.end);
        if (!from || !to || from.deleted || to.deleted) {
            const survivors = index.visible.flatMap(({ run, offset }) => (anchor.originalSpans ?? []).flatMap(span => {
                if (span.start.actor !== run.start.actor)
                    return [];
                const a = Math.max(run.start.seq, span.start.seq), b = Math.min(run.start.seq + run.text.length, span.start.seq + span.length);
                return b > a ? [{ from: offset + a - run.start.seq, to: offset + b - run.start.seq }] : [];
            }));
            if (!survivors.length)
                return undefined;
            from = { offset: Math.min(...survivors.map(s => s.from)), deleted: false };
            to = { offset: Math.max(...survivors.map(s => s.to)) - 1, deleted: false };
        }
        const start = from.offset, end = to.offset + 1;
        const contains = (node: SlideNodeView): boolean => { const leaves = textLeaves(node); return leaves.some(n => n.from! <= start && n.to! > start) && leaves.some(n => n.from! < end && n.to! >= end); };
        const owner = preferred && nodes.has(preferred) && contains(nodes.get(preferred)!) ? nodes.get(preferred)! : [...nodes.values()].filter(n => n.sourceIdentity && contains(n)).sort((a, b) => (a.text?.length ?? 0) - (b.text?.length ?? 0))[0];
        if (!owner)
            return undefined;
        let cursor = 0, logicalStart = 0, logicalEnd = 0;
        for (const leaf of textLeaves(owner)) {
            if (leaf.from! <= start && leaf.to! > start)
                logicalStart = cursor + start - leaf.from!;
            if (leaf.from! < end && leaf.to! >= end)
                logicalEnd = cursor + end - leaf.from!;
            cursor += leaf.text?.length ?? 0;
        }
        return { nodeId: owner.nodeId, from: logicalStart, to: logicalEnd };
    };
    const replies = new Map<string, { replyId: string; instruction: string }[]>();
    for (const [key, value] of Object.entries(rootProps)) {
        if (key.startsWith("reply:") && value !== null) {
            const { annotationId, replyId, instruction } = value as unknown as { annotationId: string; replyId: string; instruction: string };
            const thread = replies.get(annotationId) ?? [];
            thread.push({ replyId, instruction });
            replies.set(annotationId, thread);
        }
    }
    for (const [key, value] of Object.entries(rootProps))
        if (key.startsWith("annotation:") && value !== null) {
            const base = value as unknown as SlideAnnotation;
            const thread = [...base.original?.replies ?? [], ...replies.get(base.annotationId) ?? []];
            const annotation = thread.length ? { ...base, replies: thread } : base;
            if (annotation.anchor.kind === "item-range") {
                const original = annotation.original?.anchor, preferred = original?.kind === "text" ? [original.nodeId] : original?.kind === "text-set" ? original.ranges.map(r => r.nodeId) : [];
                const anchors = annotation.anchors ?? [annotation.anchor], ranges = anchors.flatMap((a, i) => { const range = locateAnchor(a, preferred[i]); return range ? [range] : []; });
                annotations.push({ ...annotation, ...(ranges.length ? { range: ranges[0]!, ranges, ...(ranges.length < anchors.length ? { status: "needs_reanchor" } : {}) } : { status: "needs_reanchor" }) });
            }
            else
                annotations.push({ ...annotation, ...(!nodes.has(annotation.anchor.nodeId) ? { status: "needs_reanchor" } : {}) });
        }
    const slide = rootProps.slide as unknown as SlideChunkDescriptor | undefined;
    return { ...(chartCss ? { chartCss } : {}), ...(chartDataVersions ? { chartDataVersions } : {}), chunkId: projection.chunkId, descriptor: { ...descriptor, ...slide, position: String(rootProps.slidePosition ?? descriptor.position), deleted: projection.nodes.find(n => n.nodeId === descriptor.rootNodeId)?.deleted ?? true }, roots, nodes, records, objects: [...nodes.values()].flatMap(n => n.properties.object ? [n.properties.object as unknown as SlideChunkView["objects"][number]] : []), annotations, suggestions: projection.suggestions, projection };
}
const presentationEnumMarks: Readonly<Record<string, readonly string[]>> = {
    underlineStyle: ["none", "solid", "double", "dotted", "dashed", "wavy"], verticalAlign: ["baseline", "super", "sub"], fontVariant: ["normal", "small-caps"], textTransform: ["none", "uppercase"],
};
/** The same declarations feed live canvases and native-output projection. */
export function slideMarkStyle(key: string, value: KernelValue): string {
    if (value === null) return "";
    // A synchronized raw Kernel mark can bypass the format-command builder.
    // Guard CSS emission without allocating a parser or hashing document data.
    const choices = presentationEnumMarks[key];
    if (choices && (typeof value !== "string" || !choices.includes(value))
        || ["bold", "italic", "underline", "strike"].includes(key) && typeof value !== "boolean"
        || key === "letterSpacing" && (typeof value !== "number" || !Number.isFinite(value) || Math.abs(value) > 1000)
        || ["color", "ascii", "hAnsi", "eastAsia", "cs"].includes(key) && (typeof value !== "string" || !value.trim() || /[;{}!\u0000-\u001f\u007f]|url\s*\(/i.test(value))) throw new DocumentError("InvalidDocument", "Invalid presentation text mark: " + key);
    if (key === "fontSize") {
        const size = typeof value === "number" ? value : typeof value === "string" && /^(?:\d+(?:\.\d*)?|\.\d+)(?:pt|px)?$/.test(value) ? parseFloat(value) * (/px$/.test(value) ? .75 : 1) : NaN;
        if (!Number.isFinite(size) || size < 1 || size > 4000) throw new DocumentError("InvalidDocument", "Invalid presentation font-size mark.");
    }
    if (key === "bold" || key === "italic") return `${key === "bold" ? "font-weight" : "font-style"}:${value === true ? key === "bold" ? "bold" : "italic" : "normal"}`;
    if (key === "underline") return `text-decoration-line:${value === true ? "underline" : "none"};--office-underline:${value === true ? "single" : "none"}`;
    if (key === "strike") return `text-decoration-line:${value === true ? "line-through" : "none"};--office-strike:${value === true ? "single" : "none"}`;
    if (key === "underlineStyle") return `text-decoration-style:${value && value !== "none" ? value : "solid"};--office-underline:${value === "solid" ? "single" : value ?? "none"}`;
    if (key === "fontSize") return `font-size:${String(value) + (typeof value === "number" ? "pt" : "")}`;
    if (key === "color") return `color:${value};--office-text-color:${value};--office-text-source:direct;--office-text-color-transforms:none;--office-text-alpha:1;--office-text-lum-mod:1;--office-text-lum-off:0;--office-text-tint:0;--office-text-shade:1`;
    if (["ascii", "hAnsi", "eastAsia", "cs"].includes(key)) return `--office-font-${key === "eastAsia" ? "east-asia" : key === "hAnsi" ? "h-ansi" : key === "cs" ? "complex-script" : key}:${value}`;
    const property = ({ verticalAlign: "vertical-align", fontVariant: "font-variant", textTransform: "text-transform", letterSpacing: "letter-spacing" } as Record<string, string>)[key];
    if (property) return `${property}:${String(value) + (key === "letterSpacing" && typeof value === "number" ? "pt" : "")}`;
    return "";
}
export function slideMarksStyle(marks: readonly { readonly key: string; readonly value: KernelValue }[]): string {
    const values = Object.fromEntries(marks.map(mark => [mark.key, mark.value]));
    const decorations = marks.some(mark => mark.value !== null && ["underline", "strike", "underlineStyle"].includes(mark.key));
    const under = values.underlineStyle !== undefined ? values.underlineStyle !== null && values.underlineStyle !== "none" : values.underline === true;
    // Validate every synchronized mark even when another declaration overrides it.
    const declarations = marks.map(mark => ({ key: mark.key, css: slideMarkStyle(mark.key, mark.value) })).filter(mark => !["underline", "underlineStyle", "strike"].includes(mark.key)).map(mark => mark.css).filter(Boolean);
    if (decorations) {
        if (values.underlineStyle !== undefined && values.underlineStyle !== null) declarations.push(slideMarkStyle("underlineStyle", values.underlineStyle));
        else if (values.underline !== undefined && values.underline !== null) declarations.push(slideMarkStyle("underline", values.underline));
        if (values.strike !== undefined && values.strike !== null) declarations.push(slideMarkStyle("strike", values.strike));
        declarations.push(`text-decoration-line:${[under ? "underline" : "", values.strike === true ? "line-through" : ""].filter(Boolean).join(" ") || "none"}`);
    }
    return declarations.join(";");
}
export function slideNodeHtml(node: SlideNodeView, projection: ChunkProjectionSnapshot, used = new Set(projection.nodes.map(n => n.nodeId))): string {
    if (node.tagName === "#text") {
        const from = node.from ?? 0, to = node.to ?? from, marks = projection.marks.filter(m => m.from < to && m.to > from), boundaries = [...new Set([from, to, ...marks.flatMap(m => [Math.max(m.from, from), Math.min(m.to, to)])])].sort((a, b) => a - b);
        return boundaries.slice(0, -1).map((start, i) => { const end = boundaries[i + 1]!, text = escapeHtml(projection.text.slice(start, end)), active = marks.filter(m => m.from <= start && m.to >= end), style = slideMarksStyle(active); if (!style)
            return text; let id = `pv3-mark-${node.nodeId}-${start}-${end}`, serial = 0; while (used.has(id))
            id = `pv3-mark-${node.nodeId}-${start}-${end}-${++serial}`; used.add(id); return `<span data-node-id="${escapeHtml(id)}" style="${escapeHtml(style)}">${text}</span>`; }).join("");
    }
    const attributes = Object.entries(node.attributes).map(([key, value]) => ` ${key}="${escapeHtml(value)}"`).join("");
    if (node.tagName === "br" && node.text === "")
        return "";
    if (["br", "img", "hr", "meta", "link", "wbr", "source"].includes(node.tagName))
        return `<${node.tagName}${attributes}>`;
    return `<${node.tagName}${attributes}>${node.children.map(child => slideNodeHtml(child, projection, used)).join("")}</${node.tagName}>`;
}
export function slideChunkAssetReferences(view: SlideChunkView): readonly import("./types.js").PresentationCasReference[] {
    return [...view.nodes.values()].flatMap(n => n.properties.asset ? [n.properties.asset as unknown as import("./types.js").PresentationCasReference] : []);
}
