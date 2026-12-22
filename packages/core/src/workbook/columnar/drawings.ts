import { z } from "zod";
import { WorkbookDrawingAnchorSchema } from "../../contracts/workbook-drawing.js";
import type { WorkbookDrawingAnchor, WorkbookDrawingMarker, WorkbookMetadata, WorkbookChart } from "../../contracts/workbook.js";
import { DocumentError } from "../../errors.js";
import { WorkbookReferences } from "../reference.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookV3Catalog } from "./structure.js";

const color = z.union([z.string().regex(/^#[a-f\d]{6}$/i), z.literal("none")]);
const fraction = z.number().min(0).lt(1).transform(value => Math.round(value * 100000) / 100000);
const expression = z.string().startsWith("=").min(2).max(8192);
const text = z.string().max(32767).refine(v => !/[\0-\x08\x0b\x0c\x0e-\x1f]/.test(v));
const chartEdit = z.strictObject({
    kind: z.enum(["column", "line", "pie"]).optional(),
    title: text.optional(), legend: z.enum(["none", "top", "bottom", "left", "right"]).optional(),
    minimum: z.number().nullable().optional(), maximum: z.number().nullable().optional(),
    majorUnit: z.number().positive().nullable().optional(),
    showValueAxis: z.boolean().optional(), showCategoryAxis: z.boolean().optional(),
    showLabels: z.boolean().optional(), categories: expression.optional(),
    series: z.array(z.strictObject({ index: z.number().int().min(0), expression: expression.optional(), label: text.optional() })).max(255).optional(),
});
export type WorkbookChartEdit = z.infer<typeof chartEdit>;
const appearance = {
    nodeId: z.string().min(1), rotation: z.number().min(-360).max(360).optional(),
    crop: z.strictObject({ left: fraction, top: fraction, right: fraction, bottom: fraction })
        .refine(v => v.left + v.right < 1 && v.top + v.bottom < 1).optional(),
    fill: color.optional(), line: color.optional(), lineWidth: z.number().min(0).max(1584).optional(),
    chart: chartEdit.optional(),
};
const delta = z.number().min(-2147483648).max(2147483647).optional();
export const drawingEditSchema = z.strictObject({
    ...appearance, previous: z.string().nullable().optional(),
    motion: z.strictObject({ dxPt: delta, dyPt: delta, dwPt: delta, dhPt: delta }).optional(),
    layer: z.enum(["front", "forward", "back", "backward"]).optional(),
});
export type WorkbookDrawingEdit = z.infer<typeof drawingEditSchema>;
export const drawingChangeSchema = z.strictObject({
    ...appearance, version: z.string().min(1), axis: z.number().int().min(0),
    anchor: WorkbookDrawingAnchorSchema.optional(),
});
export type WorkbookDrawingChange = z.infer<typeof drawingChangeSchema>;

export function moveDrawingAnchor(store: ColumnarWorkbookStore, sheetId: string, anchor: WorkbookDrawingAnchor,
    { dxPt = 0, dyPt = 0, dwPt = 0, dhPt = 0 }: NonNullable<WorkbookDrawingEdit["motion"]>, preserveAspect: boolean, targetSheetId = sheetId): WorkbookDrawingAnchor {
    const positions = (at: WorkbookDrawingMarker) => {
        const cell = store.queryDrawingPositions(sheetId, [at])[0]!;
        return { x: cell.left * .75 + at.offsetXPt, y: cell.top * .75 + at.offsetYPt };
    };
    const start = anchor.kind === "absolute" ? { x: anchor.xPt, y: anchor.yPt } : positions(anchor.from);
    const end = anchor.kind === "two-cell" ? positions(anchor.to) : { x: start.x + anchor.widthPt, y: start.y + anchor.heightPt };
    const x = Math.max(0, start.x + dxPt), y = Math.max(0, start.y + dyPt);
    const width = end.x - start.x, height = end.y - start.y;
    if (preserveAspect && width > 0 && height > 0) {
        if (Math.abs(dwPt) > Math.abs(dhPt)) dhPt = dwPt * height / width;
        else dwPt = dhPt * width / height;
    }
    const widthPt = width + dwPt, heightPt = height + dhPt;
    if (widthPt < 0 || heightPt < 0 || (!widthPt && dwPt) || (!heightPt && dhPt)) throw new DocumentError("InvalidOperation", "绘图尺寸必须大于零。");
    if (anchor.kind === "absolute") return { kind: "absolute", xPt: x, yPt: y, widthPt, heightPt };
    const index = (pixels: number, row: boolean) => {
        const tree = (row ? store.rowHeights : store.columnWidths).get(targetSheetId)!;
        if (pixels < tree.prefix(tree.length)) return tree.indexAt(pixels);
        // Anchors beyond used cells still have native worksheet coordinates.
        let lo = tree.length - 1, hi = row ? 1048576 : 16384;
        while (lo + 1 < hi) {
            const mid = Math.floor((lo + hi) / 2);
            const pos = store.queryDrawingPositions(targetSheetId, [{ row: row ? mid : 0, column: row ? 0 : mid }])[0]!;
            if ((row ? pos.top : pos.left) > pixels) hi = mid;
            else lo = mid;
        }
        return Math.max(lo, 0);
    };
    const marker = (left: number, top: number) => {
        const row = index(top / .75, true), column = index(left / .75, false);
        const cell = store.queryDrawingPositions(targetSheetId, [{ row, column }])[0]!;
        return { row, column, offsetXPt: left - cell.left * .75, offsetYPt: top - cell.top * .75 };
    };
    const from = marker(x, y);
    return anchor.kind === "one-cell" ? { ...anchor, from, widthPt, heightPt } :
        { ...anchor, from, to: marker(x + widthPt, y + heightPt) };
}

export function applyChartEdit(chart: WorkbookChart, edit: WorkbookChartEdit): WorkbookChart {
    const next = { ...chart, series: [...chart.series] };
    for (const key of ["minimum", "maximum", "majorUnit"] as const) {
        if (edit[key] === null) delete next[key];
        else if (edit[key] !== undefined) next[key] = edit[key];
    }
    if (edit.showLabels !== undefined) next.showLabels = edit.showLabels;
    if (edit.showCategoryAxis !== undefined) next.showCategoryAxis = edit.showCategoryAxis;
    if (edit.showValueAxis !== undefined) next.showValueAxis = edit.showValueAxis;
    if (edit.legend) next.legend = edit.legend;
    if (edit.title !== undefined) {
        next.title = edit.title; next.titleVisible = !!edit.title;
        delete next.titleReference;
        if (edit.title) next.titleNodeId ??= chart.nodeId + "-title";
        else delete next.titleNodeId;
    }
    if (edit.kind) next.kind = edit.kind;
    if (edit.categories) next.categories = { expression: edit.categories, valueType: chart.categories?.valueType ?? "text" };
    const seen = new Set<number>();
    for (const { index, label, expression } of edit.series ?? []) {
        const current = chart.series[index];
        if (!current || seen.has(index)) throw new DocumentError("InvalidOperation", "图表系列不存在或重复。");
        seen.add(index);
        next.series[index] = { ...current, ...(label !== undefined ? { name: { kind: "text", text: label } } : {}),
            ...(expression ? { values: { expression, valueType: "number" } } : {}) };
    }
    if (next.kind === "pie" && next.series.length !== 1) throw new DocumentError("InvalidOperation", "饼图只能包含一个数据系列。");
    if (next.minimum !== undefined && next.maximum !== undefined && next.minimum >= next.maximum)
        throw new DocumentError("InvalidOperation", "纵轴最大值必须大于最小值。");
    return next;
}

export function editWorkbookDrawing(catalog: WorkbookV3Catalog, store: ColumnarWorkbookStore, workbook: WorkbookMetadata,
    sheetId: string, input: WorkbookDrawingEdit, version: string): WorkbookV3Catalog {
    const { motion: delta, layer, previous, chart, ...style } = input;
    const sheet = catalog.sheets.find(s => s.sheetId === sheetId);
    const objects = workbook.objects?.filter(o => o.sheetId === sheetId) ?? [];
    const object = objects.find(o => o.nodeId === style.nodeId);
    if (!sheet || !object) throw new DocumentError("RevisionConflict", "绘图已删除。");
    const prior = sheet.drawingChanges?.find(c => c.nodeId === object.nodeId);
    if (previous !== undefined && (prior?.version ?? null) !== previous) throw new DocumentError("RevisionConflict", "绘图已被修改。");
    const locks = object.locks;
    if (locks?.noSelect || (locks?.noMove && (delta?.dxPt || delta?.dyPt)) || (locks?.noResize && (delta?.dwPt || delta?.dhPt))
        || (locks?.noRot && style.rotation !== undefined) || (locks?.noCrop && style.crop))
        throw new DocumentError("InvalidOperation", "绘图受保护，无法执行此修改。");
    if ((style.crop && object.kind !== "image") || (chart && object.kind !== "chart")) throw new DocumentError("InvalidOperation", "绘图类型不匹配。");
    if (chart && chart.title !== undefined && locks?.noTextEdit)
        throw new DocumentError("InvalidOperation", "图表标题已锁定。");
    const change: WorkbookDrawingChange = { ...prior, ...style, version, axis: catalog.axisEdits.length };
    if (delta || prior?.anchor) change.anchor = delta ? moveDrawingAnchor(store, sheetId, object.anchor, delta, !!locks?.noChangeAspect) : object.anchor;
    if (chart && object.kind === "chart") {
        const source = workbook.charts?.find(c => c.chartId === object.chartId);
        if (!source) throw new DocumentError("RevisionConflict", "图表已删除。");
        applyChartEdit(source, chart);
        const references = new WorkbookReferences(workbook);
        for (const expression of [chart.categories, ...chart.series?.map(s => s.expression) ?? []]) if (expression) {
            const result = references.resolve(expression, { sheetId, row: 0, column: 0 });
            if (result.kind !== "ranges" || result.areas.length !== 1 ||
                (result.areas[0]!.from.column !== result.areas[0]!.to.column && result.areas[0]!.from.row !== result.areas[0]!.to.row))
                throw new DocumentError("InvalidOperation", "图表数据必须引用单行或单列区域。");
        }
        const entries = new Map(prior?.chart?.series?.map(s => [s.index, s]));
        for (const s of chart.series ?? []) entries.set(s.index, { ...entries.get(s.index), ...s });
        change.chart = { ...prior?.chart, ...chart, ...(entries.size ? { series: [...entries.values()] } : {}) };
    }
    const drawingChanges = [...(sheet.drawingChanges ?? []).filter(c => c !== prior), drawingChangeSchema.parse(change)];
    const order = [...(sheet.drawingOrder ?? objects.map(o => o.nodeId))];
    if (layer) {
        const i = order.indexOf(object.nodeId);
        order.splice(i, 1);
        order.splice(layer === "front" ? order.length : layer === "back" ? 0 :
            layer === "forward" ? i + 1 : Math.max(0, i - 1), 0, object.nodeId);
    }
    return { ...catalog, sheets: catalog.sheets.map(s => s === sheet ? { ...s, drawingChanges, ...(layer ? { drawingOrder: order } : {}) } : s) };
}

export function rewriteChartEdit(edit: WorkbookChartEdit, rewrite: (expression: string) => string): WorkbookChartEdit {
    return { ...edit, ...(edit.categories ? { categories: rewrite(edit.categories) } : {}),
        ...(edit.series ? { series: edit.series.map(s => s.expression ? { ...s, expression: rewrite(s.expression) } : s) } : {}) };
}

export function rewriteDrawingSeries(sheet: WorkbookV3Catalog["sheets"][number], rewrite: (expression: string) => string) {
    return sheet.drawingChanges ? { drawingChanges: sheet.drawingChanges.map(c =>
        c.chart ? { ...c, chart: rewriteChartEdit(c.chart, rewrite) } : c) } : {};
}

// Generated drawing roots are siblings in the auxiliary workbook story. Keep all
// unmodified rich content verbatim and escape new text before it enters HTML.
function escapeText(value: string): string {
    return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
function opening(source: string, change: WorkbookDrawingChange): string {
    function attr(key: string, value: string) {
        const pattern = new RegExp(' ' + key + '="[^"]*"');
        source = source.replace(pattern, "").slice(0, -1) + " " + key + '="' + value + '">';
    }
    if (change.rotation !== undefined) attr("data-office-rotation", String(change.rotation));
    if (change.crop) for (const [side, amount] of Object.entries(change.crop)) attr("data-office-crop-" + side, String(amount));
    let css = "";
    for (const key of ["fill", "line"] as const) {
        const color = change[key];
        if (!color) continue;
        const prefix = "--office-" + key + "-";
        css += prefix + "kind:" + (color === "none" ? "none;" : "solid;" + prefix + "color:" + color + ";" +
            prefix + "source:direct;" + prefix + "alpha:1;" + prefix + "color-transforms:none;");
    }
    if (change.lineWidth !== undefined) css += "--office-line-width:" + change.lineWidth + "pt;";
    if (css) attr("style", (source.match(/ style="([^"]*)"/)?.[1] ?? "") + ";" + css);
    return source;
}
interface Segment { start: number; end: number; open: string; id: string }
function segments(source: string): Segment[] {
    let depth = 0;
    const result: Segment[] = [];
    for (const match of source.matchAll(/<div\b[^>]*>|<\/div\s*>/g)) {
        if (match[0][1] === "/") {
            if (--depth === 0) result.at(-1)!.end = match.index + match[0].length;
        } else if (depth++ === 0) {
            const id = / data-node-id="([^"]+)"/.exec(match[0])?.[1] ?? "";
            result.push({ id, start: match.index, end: match.index, open: match[0] });
        }
    }
    return result;
}

export function projectDrawingContent(source: string | undefined, sheets: WorkbookV3Catalog["sheets"],
    changes: ReadonlyMap<string, WorkbookDrawingChange>, nativeCharts: WorkbookChart[] = [], deleted: string[] = []): string | undefined {
    if (!source || !changes.size && !deleted.length && !sheets.some(s => s.drawingOrder)) return source;
    const copies = sheets.flatMap(s => s.drawingCopies ?? []);
    if (copies.length || deleted.length || sheets.some(s => s.drawingRemovals?.length)) {
        const original = segments(source);
        const roots = new Map(original.map(s => [s.id, s]));
        const removed = new Set([...deleted, ...sheets.flatMap(s => s.drawingRemovals ?? [])]);
        const additions: string[] = [];
        for (const copy of copies) {
            const segment = roots.get(copy.sourceNodeId);
            if (!segment) throw new DocumentError("InvalidDocument", "复制的绘图缺少源节点。");
            const html = source.slice(segment.start, segment.end);
            additions.push(copy.sourceNodeId === copy.nodeId ? html :
                html.replace(/ data-node-id="([^"]+)"/g, (_, id: string) => ' data-node-id="' +
                    escapeText(copy.nodeId) + (id === copy.sourceNodeId ? "" : "-" + id) + '"'));
        }
        const parts: string[] = [];
        let start = 0;
        for (const root of original) {
            parts.push(source.slice(start, root.start));
            if (!removed.has(root.id)) parts.push(source.slice(root.start, root.end));
            start = root.end;
        }
        source = parts.join("") + additions.join("") + source.slice(start);
    }
    const roots = segments(source);
    const replacements = new Map<string, string>();
    const order = new Map<string, string>();
    for (const sheet of sheets) if (sheet.drawingOrder) {
        const ids = new Set(sheet.drawingOrder);
        const slots = roots.filter(root => ids.has(root.id));
        for (const [i, slot] of slots.entries()) order.set(slot.id, sheet.drawingOrder[i]!);
    }
    for (const root of roots) {
        const change = changes.get(root.id);
        if (!change) continue;
        let children = source.slice(root.start + root.open.length, root.end - 6);
        if (change.chart?.title !== undefined) {
            const chart = nativeCharts.find(c => c.nodeId === root.id);
            const title = segments(children).find(c => c.id === chart?.titleNodeId);
            const id = escapeText(chart?.titleNodeId ?? root.id + "-title");
            const html = change.chart.title ? '<div data-node-id="' + id + '"><p data-node-id="' + id +
                '-p" style="margin:0;white-space:pre-wrap">' + escapeText(change.chart.title) + '</p></div>' : "";
            children = title ? children.slice(0, title.start) + html + children.slice(title.end) : html + children;
        }
        replacements.set(root.id, opening(root.open, change) + children + "</div>");
    }
    const byId = new Map(roots.map(root => [root.id, root]));
    let start = 0;
    const parts: string[] = [];
    for (const root of roots) {
        const target = byId.get(order.get(root.id) ?? root.id) ?? root;
        parts.push(source.slice(start, root.start), replacements.get(target.id) ?? source.slice(target.start, target.end));
        start = root.end;
    }
    return parts.join("") + source.slice(start);
}
