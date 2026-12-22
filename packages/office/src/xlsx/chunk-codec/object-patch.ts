import { DocumentError } from "@doffi/core";
import type { WorkbookChartEdit, WorkbookDrawingChange, WorkbookMetadata, WorkbookSheetDescriptor, DocumentReadLimits, DeepReadonly } from "@doffi/core";
import { A, C, R, attr, child, elements, xml, setXmlAttr } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { serializeXml } from "../../ooxml/serialize.js";
import { encodeUtf8 } from "../../ooxml/codecs.js";

const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
function make(parent: XmlNode, name: string, uri: string, attrs: Record<string, string> = {}, content: (XmlNode | string)[] = []): XmlNode {
    return { ...parent, name, uri, attrs: new Map(Object.entries(attrs).map(([k, v]) => [" " + k, v])), content };
}
function clear(parent: XmlNode, names: string[], uri = C) {
    parent.content.splice(0, parent.content.length, ...parent.content.filter(n => typeof n === "string" || n.uri !== uri || !names.includes(n.name)));
}
function place(parent: XmlNode, node: XmlNode, before: string[]) {
    const old = child(parent, node.name, node.uri);
    const index = old ? parent.content.indexOf(old) : parent.content.findIndex(n => typeof n !== "string" && before.includes(n.name));
    parent.content.splice(index < 0 ? parent.content.length : index, old ? 1 : 0, node);
    return node;
}
function value(parent: XmlNode, name: string, input: string | number | boolean | null | undefined, before: string[] = []) {
    if (input === undefined) return;
    if (input === null) clear(parent, [name]);
    else place(parent, make(parent, name, C, { val: String(typeof input === "boolean" ? +input : input) }), [...before, "extLst"]);
}
function color(parent: XmlNode, input: string, before: string[]) {
    clear(parent, ["solidFill", "noFill", "pattFill", "gradFill", "grpFill", "blipFill"], A);
    place(parent, input === "none" ? make(parent, "noFill", A) :
        make(parent, "solidFill", A, {}, [make(parent, "srgbClr", A, { val: input.slice(1).toUpperCase() })]), before);
}
function style(parent: XmlNode, change: WorkbookDrawingChange) {
    if (change.fill) color(parent, change.fill, ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]);
    if (change.line || change.lineWidth !== undefined) {
        const line = child(parent, "ln", A) ?? place(parent, make(parent, "ln", A), ["effectLst", "effectDag", "scene3d", "sp3d", "extLst"]);
        if (change.lineWidth !== undefined) setXmlAttr(line, " w", String(Math.round(change.lineWidth * 12700)));
        if (change.line) color(line, change.line, ["prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"]);
    }
}

function changePlot(plot: XmlNode, source: XmlNode, kind: "column" | "line" | "pie"): XmlNode {
    const name = kind === "column" ? "barChart" : kind + "Chart";
    if (source.name === name) return source;
    const next = { ...source, name };
    plot.content.splice(plot.content.indexOf(source), 1, next);
    clear(next, ["grouping", "barDir", "gapWidth", "overlap", "firstSliceAng", "hiLowLines", "marker", "smooth", "serLines"]);
    for (const series of elements(next, "ser", C)) clear(series, ["invertIfNegative", "marker", "smooth", "explosion", "shape"]);
    if (kind === "pie") {
        clear(plot, ["catAx", "valAx"]); clear(next, ["axId"]);
    } else {
        value(next, "grouping", kind === "line" ? "standard" : "clustered", ["varyColors", "ser"]);
        if (kind === "column") value(next, "barDir", "col", ["grouping"]);
        if (!child(plot, "catAx", C)) {
            for (const [name, id, cross, pos] of [["catAx", "1", "2", "b"], ["valAx", "2", "1", "l"]] as const) {
                const axis = place(plot, make(plot, name, C), ["dTable", "spPr", "extLst"]);
                value(axis, "axId", id);
                const scaling = place(axis, make(axis, "scaling", C), []);
                value(scaling, "orientation", "minMax");
                value(axis, "axPos", pos);
                value(axis, "crossAx", cross);
                next.content.push(make(next, "axId", C, { val: id }));
            }
        }
    }
    return next;
}

function chartPart(root: XmlNode, edit: WorkbookChartEdit, numericCategories: boolean) {
    const chart = child(root, "chart", C)!, plot = child(chart, "plotArea", C)!;
    const previous = elements(plot, undefined, C).find(n => ["barChart", "lineChart", "pieChart"].includes(n.name));
    if (!previous) throw new DocumentError("InvalidDocument", "No native chart plot.");
    const native = edit.kind ? changePlot(plot, previous, edit.kind) : previous;
    if (edit.title !== undefined) {
        clear(chart, ["title"]);
        if (edit.title) {
            const text = make(root, "t", A, {}, [edit.title]);
            const para = make(root, "p", A, {}, [make(root, "r", A, {}, [text])]);
            const rich = make(root, "rich", C, {}, [make(root, "bodyPr", A), make(root, "lstStyle", A), para]);
            chart.content.unshift(make(root, "title", C, {}, [make(root, "tx", C, {}, [rich])]));
        }
        value(chart, "autoTitleDeleted", !edit.title, ["pivotFmts", "view3D", "plotArea"]);
    }
    if (edit.legend === "none") clear(chart, ["legend"]);
    else if (edit.legend) {
        const legend = child(chart, "legend", C) ?? place(chart, make(chart, "legend", C), ["plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"]);
        value(legend, "legendPos", edit.legend[0], ["legendEntry", "layout", "overlay", "spPr", "txPr"]);
    }
    if (edit.showLabels !== undefined) {
        clear(native, ["dLbls"]);
        for (const series of elements(native, "ser", C)) clear(series, ["dLbls"]);
        if (edit.showLabels) {
            const labels = place(native, make(native, "dLbls", C), ["dropLines", "hiLowLines", "marker", "smooth", "gapWidth", "overlap", "firstSliceAng", "axId", "extLst"]);
            value(labels, "showVal", true);
        }
    }
    for (const [name, shown] of [["catAx", edit.showCategoryAxis], ["valAx", edit.showValueAxis]] as const) {
        const axis = child(plot, name, C);
        if (!axis) continue;
        if (shown !== undefined) value(axis, "delete", !shown, ["axPos"]);
        if (name === "valAx") {
            const scaling = child(axis, "scaling", C)!;
            value(scaling, "max", edit.maximum, ["min"]);
            value(scaling, "min", edit.minimum);
            value(axis, "majorUnit", edit.majorUnit, ["minorUnit", "dispUnits"]);
        }
    }
    function reference(series: XmlNode, name: string, expression: string, numeric: boolean) {
        const f = make(root, "f", C, {}, [expression.slice(1)]);
        const ref = make(root, numeric ? "numRef" : "strRef", C, {}, [f]);
        place(series, make(series, name, C, {}, [ref]), ["val", "smooth", "shape", "extLst"]);
    }
    const order = (s: XmlNode) => Number(attr(child(s, "order", C)!, "val", ""));
    for (const [index, series] of elements(native, "ser", C).sort((a, b) => order(a) - order(b)).entries()) {
        const change = edit.series?.find(item => item.index === index);
        if (change?.label !== undefined) place(series, make(root, "tx", C, {}, [make(root, "v", C, {}, [change.label])]),
            ["spPr", "invertIfNegative", "marker", "explosion", "dPt", "dLbls", "cat", "val", "extLst"]);
        if (change?.expression) reference(series, "val", change.expression, true);
        if (edit.categories) reference(series, "cat", edit.categories, numericCategories);
    }
}

export function patchWorkbookObjects(files: Map<string, Uint8Array>, part: string,
    chartPath: (id: string) => string | undefined, sheet: WorkbookSheetDescriptor,
    workbook: DeepReadonly<WorkbookMetadata>, limits: DocumentReadLimits): void {
    const root = xml(files.get(part)!, part, limits, { nodes: 0 });
    const objects = new Map((workbook.objects ?? []).filter(o => o.sheetId === sheet.sheetId).map(o => [o.nativeId, o]));
    const changes = new Map(sheet.drawingChanges?.map(c => [c.nodeId, c]));
    const anchors = new Map<string, XmlNode>();
    for (const anchor of elements(root, undefined, XDR)) {
        const shape = elements(anchor, undefined, XDR).find(s => ["sp", "pic", "graphicFrame"].includes(s.name));
        if (!shape) continue;
        const nv = elements(shape, undefined, XDR).find(s => s.name.startsWith("nv"));
        const id = attr(child(nv, "cNvPr", XDR)!, "id", "");
        const object = objects.get(id);
        if (!object) continue;
        anchors.set(object.nodeId, anchor);
        const change = changes.get(object.nodeId);
        if (!change) continue;
        const geometry = object.anchor;
        if (change.anchor && geometry.kind !== "absolute") {
            for (const key of ["from", "to"] as const) {
                const marker = key === "from" ? geometry.from : geometry.kind === "two-cell" ? geometry.to : undefined;
                if (!marker) continue;
                const target = child(anchor, key, XDR)!;
                for (const [name, value] of [["row", marker.row], ["col", marker.column],
                    ["rowOff", Math.round(marker.offsetYPt * 12700)], ["colOff", Math.round(marker.offsetXPt * 12700)]] as const) {
                    const n = child(target, name, XDR)!;
                    n.content.splice(0, n.content.length, String(value));
                }
            }
        }
        if (change.anchor && geometry.kind !== "two-cell") {
            const size = child(anchor, "ext", XDR)!;
            setXmlAttr(size, " cx", String(Math.round(geometry.widthPt * 12700)));
            setXmlAttr(size, " cy", String(Math.round(geometry.heightPt * 12700)));
            if (geometry.kind === "absolute") {
                const pos = child(anchor, "pos", XDR)!;
                setXmlAttr(pos, " x", String(Math.round(geometry.xPt * 12700)));
                setXmlAttr(pos, " y", String(Math.round(geometry.yPt * 12700)));
            }
        }
        const props = child(shape, "spPr", XDR);
        if (change.rotation !== undefined) {
            const parent = props ?? shape, uri = props ? A : XDR;
            const transform = child(parent, "xfrm", uri) ?? place(parent, make(parent, "xfrm", uri), ["prstGeom", "solidFill", "noFill", "gradFill", "ln", "graphic"]);
            setXmlAttr(transform, " rot", String(Math.round(change.rotation * 60000)));
        }
        if (change.crop) {
            const fill = child(shape, "blipFill", XDR)!;
            const crop = place(fill, make(fill, "srcRect", A), ["stretch", "tile"]);
            for (const [name, side] of [["l", "left"], ["t", "top"], ["r", "right"], ["b", "bottom"]] as const)
                setXmlAttr(crop, " " + name, String(Math.round(change.crop[side] * 100000)));
        }
        if (props) style(props, change);
        if (object.kind === "chart" && (change.chart || change.fill || change.line || change.lineWidth !== undefined)) {
            const ref = child(child(child(shape, "graphic", A), "graphicData", A), "chart", C)!;
            const target = chartPath(attr(ref, "id", R)!);
            if (!target || !files.has(target)) throw new DocumentError("InvalidDocument", "Missing chart part.");
            const data = xml(files.get(target)!, target, limits, { nodes: 0 });
            if (change.chart) chartPart(data, change.chart, workbook.charts?.find(c => c.chartId === object.chartId)?.categories?.valueType === "number");
            if (change.fill || change.line || change.lineWidth !== undefined)
                style(child(data, "spPr", C) ?? place(data, make(data, "spPr", C), ["txPr", "externalData", "printSettings", "extLst"]), change);
            files.set(target, encodeUtf8(serializeXml(data)));
        }
    }
    if (sheet.drawingOrder) {
        const order = sheet.drawingOrder.map(id => anchors.get(id));
        if (order.some(n => !n) || order.length !== anchors.size) throw new DocumentError("InvalidDocument", "Incomplete drawing order.");
        const members = new Set(anchors.values());
        let index = 0;
        root.content.splice(0, root.content.length, ...root.content.map(n => typeof n !== "string" && members.has(n) ? order[index++]! : n));
    }
    files.set(part, encodeUtf8(serializeXml(root)));
}
