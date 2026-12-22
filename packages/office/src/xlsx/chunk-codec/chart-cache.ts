import { DocumentError } from "@doffi/core";
import { WorkbookFormulaBridge } from "@doffi/core/internal";
import type { ColumnarWorkbookStore, WorkbookSharedData, WorkbookFilterState, WorkbookReferenceLocation, WorkbookChartReference } from "@doffi/core";
import { SaxesParser } from "saxes";
import { openOpcFiles } from "../../ooxml/package.js";
import { C, R, normalizeXmlNamespace } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { readChartReference } from "../chart-data.js";
import type { ChartDataBudget } from "../chart-data.js";
import { empty } from "../../export/xml.js";
import { element, textElement, xstring } from "../../xlsx-export/xml.js";
import { decodeXmlBytes, encodeUtf8, utf8ByteLength } from "../../ooxml/codecs.js";
import type { xlsxLimits } from "../options.js";
type Limits = ReturnType<typeof xlsxLimits>;
interface CacheSlot {
    readonly prefix: string;
    readonly numeric: boolean;
    readonly start: number;
    readonly end: number;
}
interface ChartSource {
    readonly part: string;
    readonly sheetId: string;
    readonly source: string;
    readonly references: readonly WorkbookChartReference[];
    readonly slots: readonly CacheSlot[];
    readonly encoding: "utf-8" | "utf-16le" | "utf-16be";
    readonly utf8Bom: boolean;
}
export interface WorkbookChartCacheUpdate {
    readonly references: number;
    readonly points: number;
    readonly calculatedCells: readonly WorkbookReferenceLocation[];
}
function unavailable(part: string, message: string): never { throw new DocumentError("UnsupportedFeature", message, [{ code: "UnsupportedFeature", path: [part], message }]); }
function limited(): never { throw new DocumentError("ResourceLimitExceeded", "Current chart caches exceed the configured source budget."); }
/** Locate only derived reference caches. No reserialization of chart appearance,
 * unknown fragments, reference formulas, numLit or strLit ever occurs. */
function cacheSlots(source: string, part: string, limits: Limits): CacheSlot[] {
    const parser = new SaxesParser({ xmlns: true, position: true }), slots: CacheSlot[] = [];
    let depth = 0, nodes = 0, current: {
        depth: number;
        prefix: string;
        numeric: boolean;
        cacheStart?: number;
        cacheEnd?: number;
        cacheDepth?: number;
    } | undefined;
    parser.on("doctype", () => unavailable(part, "DTD is not permitted in a native chart."));
    parser.on("processinginstruction", () => unavailable(part, "Chart processing instructions cannot be preserved safely."));
    parser.on("error", () => unavailable(part, "A native chart is malformed."));
    parser.on("opentag", tag => {
        if (++nodes > limits.native.maxXmlNodes || ++depth > limits.native.maxXmlDepth)
            limited();
        if (normalizeXmlNamespace(tag.uri) !== C)
            return;
        if (tag.local === "numRef" || tag.local === "strRef") {
            if (current)
                unavailable(part, "Nested chart references cannot be updated.");
            current = { depth, prefix: tag.prefix ? tag.prefix + ":" : "", numeric: tag.local === "numRef" };
        }
        else if (current && depth === current.depth + 1 && tag.local === (current.numeric ? "numCache" : "strCache")) {
            if (current.cacheStart !== undefined)
                unavailable(part, "A chart reference has duplicate caches.");
            current.cacheStart = source.lastIndexOf("<", parser.position - 1);
            current.cacheDepth = depth;
        }
    });
    parser.on("closetag", tag => {
        if (current && depth === current.cacheDepth)
            current.cacheEnd = parser.position;
        if (current && depth === current.depth) {
            const insertion = source.lastIndexOf("</", parser.position - 1);
            slots.push({ prefix: current.prefix, numeric: current.numeric, start: current.cacheStart ?? insertion, end: current.cacheEnd ?? insertion });
            current = undefined;
        }
        depth--;
        void tag;
    });
    parser.write(source).close();
    return slots;
}
function references(root: XmlNode, budget: ChartDataBudget): WorkbookChartReference[] {
    const pending = [root], result: WorkbookChartReference[] = [];
    while (pending.length) {
        const node = pending.pop()!;
        if (node.uri === C && (node.name === "numRef" || node.name === "strRef"))
            result.push(readChartReference(node, budget));
        // Literal vectors remain opaque and byte-preserved, even in mixed charts.
        if (node.uri === C && (node.name === "numLit" || node.name === "strLit"))
            continue;
        for (let i = node.content.length - 1; i >= 0; i--) {
            const child = node.content[i]!;
            if (typeof child !== "string")
                pending.push(child);
        }
    }
    return result;
}
const locationKey = (at: WorkbookReferenceLocation): string => JSON.stringify([at.sheetId, at.row, at.column]);
/** Reuse the existing first-party reference and topological calculation model,
 * then replace only numRef/strRef caches against current columnar values. */
function readChartSources(files: Map<string, Uint8Array>, shared: WorkbookSharedData, limits: Limits): ChartSource[] {
    const metadataLimits = { ...limits.xml, maxFileBytes: limits.native.maxMetadataBytes };
    const opc = openOpcFiles(files, { limits: metadataLimits }, { nodes: 0 }, limits.native.maxRetainedNodes), owners = new Map<string, string>();
    for (const sheet of shared.sheets) {
        if (!sheet.nativePart)
            continue;
        const drawing = opc.related(sheet.nativePart, "drawing");
        if (!drawing)
            continue;
        for (const relation of opc.relationships(drawing).values())
            if (relation.type === R + "/chart") {
                if (relation.external)
                    unavailable(drawing, "An external chart cannot be updated.");
                const previous = owners.get(relation.target);
                if (previous && previous !== sheet.sheetId)
                    unavailable(relation.target, "A chart with multiple worksheet contexts is ambiguous.");
                owners.set(relation.target, sheet.sheetId);
            }
    }
    const budget: ChartDataBudget = { items: 0, bytes: 0, maxItems: limits.source.maxNodes, maxBytes: limits.source.maxFileBytes }, sources: ChartSource[] = [];
    for (const [part, sheetId] of owners) {
        const bytes = files.get(part);
        if (!bytes)
            unavailable(part, "A chart part is missing.");
        if (bytes.length > limits.native.maxMetadataBytes)
            limited();
        const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? "utf-16le" : bytes[0] === 0xfe && bytes[1] === 0xff ? "utf-16be" : "utf-8", utf8Bom = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf;
        const source = decodeXmlBytes(bytes, encoding);
        const refs = references(opc.read(part), budget), slots = cacheSlots(source, part, limits);
        if (refs.length !== slots.length || refs.some((ref, index) => (ref.valueType === "number") !== slots[index]!.numeric))
            unavailable(part, "Chart reference source projections disagree.");
        if (refs.length)
            sources.push({ part, sheetId, source, references: refs, slots, encoding, utf8Bom });
    }
    return sources;
}

export async function refreshNativeChartCaches(files: Map<string, Uint8Array>, shared: WorkbookSharedData, session: import("@doffi/core").WorkbookKernelSession, filters: ReadonlyMap<string, WorkbookFilterState>, limits: Limits): Promise<WorkbookChartCacheUpdate> {
    const sources = readChartSources(files, shared, limits);
    if (!sources.length) return {references:0,points:0,calculatedCells:[]};
    // A chart may name a distant, otherwise cold sheet. Resolve only its data
    // dependencies before the synchronous native cache writer projects cells.
    const bridge = new WorkbookFormulaBridge(session.store);
    try {
        const areas = sources.flatMap(chart => chart.references.flatMap(source => {
            const resolved = bridge.model.resolveReference(source.expression, {sheetId:source.originSheetId ?? chart.sheetId,row:0,column:0});
            if (resolved.kind !== "ranges") return unavailable(chart.part,"Invalid chart range.");
            return resolved.areas;
        }));
        const required = bridge.requiredAreas(bridge.formulaLocations(areas),"upstream");
        const indexed = new Set(shared.sheets.flatMap(sheet=>sheet.tileIds)), ids = new Set<string>();
        for (const area of [...areas,...required]) {
            for (let row=area.from.row>>>8;row<=area.to.row>>>8;row++)
                for (let col=area.from.column>>>5;col<=area.to.column>>>5;col++) {
                    const id = session.store.tileId(area.sheetId,row*256,col*32);
                    if (indexed.has(id)) ids.add(id);
                }
        }
        if (ids.size) await session.ensureChunksLoaded([...ids]);
        return refreshWorkbookChartCaches(files,shared,session.store,filters,limits,sources,bridge.formulaLocations([...areas,...required]));
    } finally { bridge.dispose(); }
}

export function refreshWorkbookChartCaches(files: Map<string, Uint8Array>, shared: WorkbookSharedData, store: ColumnarWorkbookStore, filters: ReadonlyMap<string, WorkbookFilterState>, limits: Limits, sources: ChartSource[] = readChartSources(files,shared,limits), locations?: readonly WorkbookReferenceLocation[]): WorkbookChartCacheUpdate {
    if (!sources.length)
        return { references: 0, points: 0, calculatedCells: [] };
    const bridge = new WorkbookFormulaBridge(store);
    try {
        for (const [sheetId, state] of filters)
            bridge.updateAutoFilter(sheetId, state.autoFilter);
        const calculatedCells = bridge.recalculate(locations ?? bridge.formulaIndex().map(({ sheetId, row, column }) => ({ sheetId, row, column }))), fresh = new Set(calculatedCells.map(locationKey));
        let pointCount = 0, referenceCount = 0;
        for (const chart of sources) {
            let projectedBytes = nativeTextLength(chart.source, chart.encoding) + (chart.encoding === "utf-8" ? (chart.utf8Bom ? 3 : 0) : 2);
            const patches: {
                slot: CacheSlot;
                text: string;
            }[] = [];
            for (let i = 0; i < chart.references.length; i++) {
                const source = chart.references[i]!, slot = chart.slots[i]!, origin = { sheetId: source.originSheetId ?? chart.sheetId, row: 0, column: 0 };
                const resolved = bridge.model.resolveReference(source.expression, origin);
                if (resolved.kind !== "ranges")
                    unavailable(chart.part, "A current chart reference cannot be resolved without guessing.");
                const count = resolved.areas.reduce((sum, area) => sum + (area.to.row - area.from.row + 1) * (area.to.column - area.from.column + 1), 0);
                if (count > limits.source.maxNodes - pointCount)
                    limited();
                pointCount += count;
                referenceCount++;
                const p = slot.prefix, format = source.valueType === "number" ? textElement(p + "formatCode", xstring(source.cache?.numberFormat ?? "General")) : "";
                const pointFormats = new Map(source.cache?.points.filter(point => point.numberFormat !== undefined).map(point => [point.index, point.numberFormat!]) ?? []);
                const points: string[] = [];
                let index = 0, cacheBytes = nativeTextLength(element(p + (slot.numeric ? "numCache" : "strCache"), format + empty(p + "ptCount", { val: count })), chart.encoding);
                for (const area of resolved.areas)
                    for (let row = area.from.row; row <= area.to.row; row++)
                        for (let column = area.from.column; column <= area.to.column; column++, index++) {
                            const at = { sheetId: area.sheetId, row, column }, cell = store.getCell(at.sheetId, row, column);
                            if (cell.formula && !fresh.has(locationKey(at)))
                                unavailable(chart.part, "A chart's formula cell cannot be recalculated by the current source model.");
                            const value = cell.value;
                            if (value === null || source.valueType === "number" && typeof value === "string" && !cell.error)
                                continue;
                            const rendered = typeof value === "boolean" ? source.valueType === "text" ? value ? "TRUE" : "FALSE" : String(Number(value)) : String(value);
                            const pointFormat = pointFormats.get(index);
                            const point = element(p + "pt", textElement(p + "v", xstring(rendered)), { idx: index, ...pointFormat !== undefined ? { formatCode: xstring(pointFormat) } : {} });
                            cacheBytes += nativeTextLength(point, chart.encoding);
                            if (cacheBytes > limits.native.maxMetadataBytes)
                                limited();
                            points.push(point);
                        }
                const cache = element(p + (slot.numeric ? "numCache" : "strCache"), format + empty(p + "ptCount", { val: count }) + points.join(""));
                if (chart.encoding === "utf-8" ? utf8ByteLength(cache) > limits.native.maxMetadataBytes : cache.length * 2 > limits.native.maxMetadataBytes)
                    limited();
                projectedBytes += nativeTextLength(cache, chart.encoding) - nativeTextLength(chart.source.slice(slot.start, slot.end), chart.encoding);
                if (projectedBytes > limits.native.maxMetadataBytes)
                    limited();
                patches.push({ slot, text: cache });
            }
            patches.sort((a, b) => b.slot.start - a.slot.start);
            let output = chart.source;
            for (const { slot, text } of patches)
                output = output.slice(0, slot.start) + text + output.slice(slot.end);
            const bytes = encodeChartSource(output, chart.encoding, chart.utf8Bom);
            if (bytes.length > limits.native.maxMetadataBytes)
                limited();
            files.set(chart.part, bytes);
        }
        return { references: referenceCount, points: pointCount, calculatedCells };
    }
    finally {
        bridge.dispose();
    }
}
function encodeChartSource(source: string, encoding: ChartSource["encoding"], utf8Bom: boolean): Uint8Array { if (encoding === "utf-8") {
    const bytes = encodeUtf8(source);
    if (!utf8Bom)
        return bytes;
    const result = new Uint8Array(bytes.length + 3);
    result.set([0xef, 0xbb, 0xbf]);
    result.set(bytes, 3);
    return result;
} const little = encoding === "utf-16le", bytes = new Uint8Array(source.length * 2 + 2), view = new DataView(bytes.buffer); view.setUint16(0, 0xfeff, little); for (let i = 0; i < source.length; i++)
    view.setUint16(i * 2 + 2, source.charCodeAt(i), little); return bytes; }
function nativeTextLength(text: string, encoding: ChartSource["encoding"]): number { return encoding === "utf-8" ? utf8ByteLength(text) : text.length * 2; }
