import { z } from "zod";
import type { WorkbookChart, WorkbookMetadata, WorkbookObject, WorkbookObjectHyperlink } from "../../contracts/workbook.js";
import { DocumentError } from "../../errors.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookV3Catalog } from "./structure.js";
import type { WorkbookSheetRange, WorkbookSheetDescriptor } from "./types.js";
import type { WorkbookPasteTarget } from "./range-content.js";
import { moveDrawingAnchor, rewriteChartEdit, type WorkbookDrawingChange } from "./drawings.js";

export const drawingCopySchema = z.strictObject({
    nodeId: z.string().min(1), sourceNodeId: z.string().min(1),
    nativeId: z.string().regex(/^[1-9]\d{0,9}$/), chartId: z.string().min(1).optional(),
});
export type WorkbookDrawingCopy = z.infer<typeof drawingCopySchema>;

export function drawingSources(native: Partial<WorkbookMetadata> | undefined, sheets: readonly WorkbookSheetDescriptor[]) {
    const objects = native?.objects ?? [], charts = native?.charts ?? [];
    const live = new Set(sheets.map(s => s.sheetId));
    const deleted = objects.filter(o => !live.has(o.sheetId)).map(o => o.nodeId);
    if (!deleted.length && !sheets.some(s => s.drawingCopies?.length || s.drawingRemovals?.length)) return { objects, charts, deleted };
    const removed = new Set([...deleted, ...sheets.flatMap(s => s.drawingRemovals ?? [])]);
    const byId = new Map(objects.map(o => [o.nodeId, o]));
    const chartById = new Map(charts.map(c => [c.nodeId, c]));
    const retained = objects.filter(o => !removed.has(o.nodeId));
    const definitions = charts.filter(c => !removed.has(c.nodeId));
    for (const sheet of sheets) for (const copy of sheet.drawingCopies ?? []) {
        const source = byId.get(copy.sourceNodeId);
        if (!source) throw new DocumentError("InvalidDocument", "复制对象的原始绘图不存在。");
        const { nodeId, nativeId, chartId } = copy;
        const object: WorkbookObject = { ...source, nodeId, nativeId, sheetId: sheet.sheetId };
        if (object.kind === "chart") {
            const chart = chartById.get(copy.sourceNodeId);
            if (!chartId || !chart) throw new DocumentError("InvalidDocument", "缺失图表部件。");
            object.chartId = chartId;
            const result: WorkbookChart = { ...chart, chartId, nodeId };
            const storyId = (id: string) => copy.nodeId === copy.sourceNodeId ? id : nodeId + "-" + id;
            if (result.titleNodeId) result.titleNodeId = storyId(result.titleNodeId);
            for (const key of ["valueAxisTitle", "categoryAxisTitle"] as const) {
                const title = result[key];
                if (title?.nodeId) result[key] = { ...title, nodeId: storyId(title.nodeId) };
            }
            definitions.push(result);
        }
        retained.push(object);
    }
    return { objects: retained, charts: definitions, deleted };
}

function sourcePosition(store: ColumnarWorkbookStore, object: WorkbookObject) {
    const anchor = object.anchor;
    if (anchor.kind === "absolute") return { x: anchor.xPt, y: anchor.yPt };
    const at = store.queryDrawingPositions(object.sheetId, [anchor.from])[0]!;
    return { x: at.left * .75 + anchor.from.offsetXPt, y: at.top * .75 + anchor.from.offsetYPt };
}
export type DrawingTransfer = {
    source: string | WorkbookSheetRange;
    target: WorkbookPasteTarget;
    cut: boolean;
    copySheet?: boolean;
    rewrite?: (expr: string) => string;
};

/** Keep a native object reference and just the edited scalars. A copied chart
 * owns its identity and data references but image bytes share the same CAS. */
export function transferDrawings(catalog: WorkbookV3Catalog, store: ColumnarWorkbookStore,
    workbook: WorkbookMetadata, sourceId: string, command: DrawingTransfer, allocate: () => string): WorkbookV3Catalog {
    const { source, target, cut, copySheet } = command;
    const from = catalog.sheets.find(s => s.sheetId === sourceId), to = catalog.sheets.find(s => s.sheetId === target.sheetId);
    if (!from || !to) throw new DocumentError("RevisionConflict", "绘图所在工作表已删除。");
    const native = workbook.objects ?? [];
    const own = native.filter(o => o.sheetId === sourceId);
    const targets = native.filter(o => o.sheetId === target.sheetId);
    const positions = copySheet || typeof source === "string" ? undefined :
        store.queryDrawingPositions(sourceId, [source.from, source.to]);
    const matched = own.filter(object => {
        if (copySheet) return true;
        if (typeof source === "string") return object.nodeId === source;
        const point = sourcePosition(store, object);
        const [a, b] = positions!;
        return point.x >= a!.left * .75 && point.y >= a!.top * .75 &&
            point.x < (b!.left + b!.width) * .75 && point.y < (b!.top + b!.height) * .75;
    });
    if (!matched.length) {
        if (typeof source === "string" && !copySheet) throw new DocumentError("RevisionConflict", "源绘图已删除。");
        return catalog;
    }
    const same = from === to;
    if ((!cut || !same) && targets.length + matched.length > 5000)
        throw new DocumentError("ResourceLimitExceeded", "粘贴将超出单张工作表 5000 个绘图的资源预算。");
    const ids = new Set(matched.map(o => o.nodeId));
    const removed = new Set(from.drawingRemovals);
    const order = [...(to.drawingOrder ?? targets.map(o => o.nodeId))];
    const sources = new Map(from.drawingCopies?.map(copy => [copy.nodeId, copy]));
    const copies = [...(to.drawingCopies ?? [])];
    const changes = new Map(to.drawingChanges?.map(change => [change.nodeId, change]));
    const properties = new Map(from.drawingChanges?.map(change => [change.nodeId, change]));
    const links = new Map(workbook.objectHyperlinks?.map(link => [link.nodeId, link]));
    const linksFor = (objects: readonly WorkbookObject[]) => objects.flatMap(o => links.get(o.nodeId) ?? []);
    const destinations: WorkbookObjectHyperlink[] = linksFor(targets);
    const destination = copySheet ? undefined : store.queryDrawingPositions(to.sheetId, [target])[0];
    const taken = new Set(targets.map(o => o.nativeId));
    let next = 0;
    for (const object of matched) {
        if (cut && object.locks?.noMove) throw new DocumentError("InvalidOperation", "选区中有禁止移动的绘图。");
        const prior = properties.get(object.nodeId);
        const at = positions?.[0] ? { x: positions[0].left * .75, y: positions[0].top * .75 } : sourcePosition(store, object);
        const anchor = destination ? moveDrawingAnchor(store, sourceId, object.anchor, {
            dxPt: destination.left * .75 - at.x, dyPt: destination.top * .75 - at.y,
        }, false, to.sheetId) : object.anchor;
        const nodeId = cut ? object.nodeId : allocate();
        const change: WorkbookDrawingChange = { ...prior, nodeId, anchor, axis: catalog.axisEdits.length, version: allocate() };
        if (command.rewrite && object.kind === "chart") {
            const chart = workbook.charts?.find(c => c.nodeId === object.nodeId);
            if (chart) {
                const series = chart.series.flatMap((entry, index) => {
                    const previous = prior?.chart?.series?.find(item => item.index === index);
                    return "expression" in entry.values ? [{ ...previous, index, expression: entry.values.expression }] : previous ? [previous] : [];
                });
                change.chart = rewriteChartEdit({ ...prior?.chart, series, ...(chart.categories && "expression" in chart.categories ?
                    { categories: chart.categories.expression } : {}) }, command.rewrite);
            }
        }
        changes.set(nodeId, change);
        if (cut && same) continue;
        const original = sources.get(object.nodeId);
        if (cut && !original) removed.add(object.nodeId);
        do { next++; } while (taken.has(String(next)));
        copies.push({ sourceNodeId: original?.sourceNodeId ?? object.nodeId, nodeId, nativeId: String(next),
            ...(object.kind === "chart" ? { chartId: cut ? object.chartId : allocate() } : {}) });
        order.push(nodeId);
        const link = links.get(object.nodeId);
        if (link) destinations.push({ ...link, nodeId });
    }
    return { ...catalog, sheets: catalog.sheets.map(s => {
        if (s === to) return { ...s, drawingCopies: copies, drawingOrder: order, drawingChanges: [...changes.values()],
            ...(destinations.length ? { objectHyperlinks: destinations } : {}) };
        if (cut && s === from) return { ...s, drawingRemovals: [...removed],
            drawingOrder: (from.drawingOrder ?? own.map(o => o.nodeId)).filter(id => !ids.has(id)),
            drawingChanges: (from.drawingChanges ?? []).filter(c => !ids.has(c.nodeId)),
            drawingCopies: (from.drawingCopies ?? []).filter(c => !ids.has(c.nodeId)),
            objectHyperlinks: linksFor(own.filter(o => !ids.has(o.nodeId))) };
        return s;
    }) };
}
