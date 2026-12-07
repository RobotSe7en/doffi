import { parseWorkbookFormula, validateWorkbookV3VisualRule, WORKBOOK_V3_ICON_SETS, workbookV3IconCount } from "@doffi/core";
import type { WorkbookV3NativeVisualRule, WorkbookV3VisualThreshold, WorkbookV3IconSetName, WorkbookRange, WorkbookCoordinate } from "@doffi/core";
import { S, child, elements, text, check, fail, unsupported } from "../ooxml/xml.js";
import type { XmlNode } from "../ooxml/xml.js";
import { attributes, boolean, integer, finite, range, value } from "../xlsx/values.js";
import type { XlsxStyles } from "../xlsx/styles.js";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", XM = "http://schemas.microsoft.com/office/excel/2006/main";
const iconSet = (name: string, node: XmlNode): WorkbookV3IconSetName => { if (!WORKBOOK_V3_ICON_SETS.includes(name as WorkbookV3IconSetName)) return unsupported(node, "Unknown native icon set."); return name as WorkbookV3IconSetName; };
const descendants = (root: XmlNode, local: string, uri: string): XmlNode[] => {
  const result: XmlNode[] = [], pending = [root];
  while (pending.length) { const node = pending.pop()!; if (node.name === local && node.uri === uri) result.push(node); for (let i = node.content.length - 1; i >= 0; i--) { const child = node.content[i]; if (typeof child !== "string") pending.push(child!); } }
  return result;
};
const origin = (ranges: readonly WorkbookRange[]): WorkbookCoordinate => ranges.reduce((point, range) => range.from.column < point.column || range.from.column === point.column && range.from.row < point.row ? range.from : point, ranges[0]!.from);
function ranges(source: string | undefined, node: XmlNode): WorkbookRange[] { if (!source?.trim()) return fail(node, "Visual formatting has no ranges."); const values = source.trim().split(/\s+/); if (values.length > 10000) return fail(node, "Visual formatting range budget exceeded."); return values.map(source => range(source, node)); }
function formula(source: string, point: WorkbookCoordinate, node: XmlNode): string { if (!source.trim()) return fail(node, "Visual threshold formula is empty."); const expression = source.startsWith("=") ? source : "=" + source; parseWorkbookFormula(expression, point); return expression; }
function threshold(node: XmlNode, point: WorkbookCoordinate, dialect: "legacy" | "x14", icons: boolean): WorkbookV3VisualThreshold {
  attributes(node, dialect === "legacy" ? ["type", "val", "gte"] : ["type", "gte"]);
  const type = value(node, "type"), gte = boolean(node, "gte", true);
  check(node, dialect === "legacy" ? [] : ["f"], dialect === "legacy" ? S : XM);
  if (icons && ["min", "max", "autoMin", "autoMax"].includes(type ?? "")) return fail(node, "Microsoft icon thresholds cannot use min/max.");
  if (type === "min" || type === "max" || dialect === "x14" && (type === "autoMin" || type === "autoMax")) return { type, gte };
  const source = dialect === "legacy" ? value(node, "val") : child(node, "f", XM) ? text(child(node, "f", XM)) : "0";
  if (source === undefined) return fail(node, "Visual threshold has no source value.");
  if (type === "formula") return { type, gte, expression: formula(source, point, node) };
  if (type === "num" || type === "percent" || type === "percentile") { const amount = finite(source, node); if (type !== "num" && (amount < 0 || amount > 100)) return fail(node, "Visual percentage is outside its range."); return { type, gte, value: amount }; }
  return unsupported(node, "Unknown visual threshold type.");
}
interface NativeRule { readonly rule: WorkbookV3NativeVisualRule; readonly guid?: string }
function guid(source: string | undefined, node: XmlNode): string | undefined { if (source === undefined) return undefined; if (!/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i.test(source.trim())) return fail(node, "A visual-rule GUID is invalid."); return source.trim().toUpperCase(); }
function readRule(node: XmlNode, sheetId: string, regions: WorkbookRange[], styles: XlsxStyles, dialect: "legacy" | "x14", ordinal: number, fallback?: NativeRule): NativeRule {
  attributes(node, ["type", "priority", "stopIfTrue", "id", "activePresent", "dxfId", "aboveAverage", "equalAverage", "bottom", "percent", "rank", "text", "stdDev", "timePeriod", "operator"]);
  if (dialect === "x14" && ["aboveAverage", "equalAverage", "bottom", "percent", "rank", "text", "stdDev", "timePeriod", "operator"].some(key => value(node, key) !== undefined)) return fail(node, "A visual rule contains incompatible conditional attributes.");
  if (value(node, "dxfId") !== undefined) return fail(node, "A native visual rule cannot have a differential format.");
  const uri = dialect === "legacy" ? S : X14, kind = value(node, "type") ?? (child(node, "dataBar", uri) ? "dataBar" : undefined), point = origin(regions), priority = value(node, "priority") === undefined && fallback ? fallback.rule.priority : integer(node, "priority", 1, 2147483647);
  check(node, ["dataBar", "iconSet", ...(dialect === "legacy" ? ["extLst"] : [])], uri, dialect === "x14" ? [{ uri: XM, names: ["f"] }] : []);
  if (!["dataBar", "iconSet"].includes(kind ?? "") || elements(node, "dataBar", uri).length !== (kind === "dataBar" ? 1 : 0) || elements(node, "iconSet", uri).length !== (kind === "iconSet" ? 1 : 0)) return fail(node, "A visual rule must contain exactly its declared paint kind.");
  const active = dialect === "x14" ? child(node, "f", XM) : undefined, activePresent = boolean(node, "activePresent");
  if (dialect === "x14" && activePresent !== Boolean(active)) return fail(node, "Visual activePresent and formula disagree.");
  const common = { ruleId: fallback?.rule.ruleId ?? `${sheetId}-visual-${ordinal}`, sheetId, ranges: regions, origin: point, priority, stopIfTrue: boolean(node, "stopIfTrue"), dialect, ...(active ? { activeFormula: formula(text(active), point, active) } : {}) };
  let rule: WorkbookV3NativeVisualRule;
  if (kind === "dataBar") {
    const bar = child(node, "dataBar", uri); if (!bar) return fail(node, "A dataBar rule has no dataBar.");
    attributes(bar, dialect === "legacy" ? ["minLength", "maxLength", "showValue"] : ["minLength", "maxLength", "showValue", "border", "gradient", "direction", "axisPosition", "negativeBarColorSameAsPositive", "negativeBarBorderColorSameAsPositive"]);
    check(bar, dialect === "legacy" ? ["cfvo", "color"] : ["cfvo", "fillColor", "borderColor", "negativeFillColor", "negativeBorderColor", "axisColor"], uri);
    const sources = elements(bar, "cfvo", uri); if (sources.length !== 2) return fail(bar, "A data bar requires exactly two thresholds.");
    const thresholds = sources.map(source => threshold(source, point, dialect, false)) as [WorkbookV3VisualThreshold, WorkbookV3VisualThreshold], minLength = integer(bar, "minLength", 0, 100, 10), maxLength = integer(bar, "maxLength", minLength, 100, 90), showValue = boolean(bar, "showValue", true);
    if (dialect === "legacy") {
      const color = child(bar, "color", S); if (!color) return fail(bar, "A data bar requires a color.");
      rule = { ...common, kind, thresholds, minLength, maxLength, showValue, fillClass: styles.scaleColor(color), gradient: true, border: false, direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true };
    } else {
      const color = child(bar, "fillColor", X14), negative = child(bar, "negativeFillColor", X14), borderColor = child(bar, "borderColor", X14), negativeBorder = child(bar, "negativeBorderColor", X14), axis = child(bar, "axisColor", X14), border = boolean(bar, "border"), same = boolean(bar, "negativeBarColorSameAsPositive"), sameBorder = boolean(bar, "negativeBarBorderColorSameAsPositive", true), direction = value(bar, "direction") ?? "context", axisPosition = value(bar, "axisPosition") ?? "automatic";
      if (Boolean(color) !== (value(node, "priority") !== undefined) || Boolean(borderColor) !== border || Boolean(negative) !== !same || Boolean(negativeBorder) !== (border && !sameBorder) || Boolean(axis) !== (axisPosition !== "none")) return fail(bar, "Native data-bar paint requirements disagree with their flags.");
      if (!["context", "leftToRight", "rightToLeft"].includes(direction) || !["none", "automatic", "middle"].includes(axisPosition)) return fail(bar, "Invalid data-bar axis or direction.");
      const previous = fallback?.rule.kind === "dataBar" ? fallback.rule : undefined, fillClass = color ? styles.scaleColor(color) : previous?.fillClass;
      if (!fillClass) return fail(bar, "A linked data bar has no fallback fill.");
      if (previous && (previous.minLength !== (minLength === 0 && maxLength === 100 ? 10 : minLength) || previous.maxLength !== (minLength === 0 && maxLength === 100 ? 90 : maxLength))) return fail(bar, "Legacy and extension data-bar lengths are inconsistent.");
      rule = { ...common, kind, thresholds, minLength, maxLength, showValue, fillClass, gradient: boolean(bar, "gradient", true), border, direction: direction as "context" | "leftToRight" | "rightToLeft", axisPosition: axisPosition as "none" | "automatic" | "middle", negativeBarColorSameAsPositive: same, negativeBarBorderColorSameAsPositive: sameBorder, ...(negative ? { negativeFillClass: styles.scaleColor(negative) } : {}), ...(borderColor ? { borderClass: styles.scaleColor(borderColor) } : {}), ...(negativeBorder ? { negativeBorderClass: styles.scaleColor(negativeBorder) } : {}), ...(axis ? { axisClass: styles.scaleColor(axis) } : {}) };
    }
  } else if (kind === "iconSet") {
    const icons = child(node, "iconSet", uri); if (!icons) return fail(node, "An icon rule has no icon set.");
    attributes(icons, dialect === "legacy" ? ["iconSet", "showValue", "percent", "reverse"] : ["iconSet", "showValue", "percent", "reverse", "custom"]); check(icons, dialect === "legacy" ? ["cfvo"] : ["cfvo", "cfIcon"], uri);
    const name = iconSet(value(icons, "iconSet") ?? "3TrafficLights1", icons), sources = elements(icons, "cfvo", uri), custom = boolean(icons, "custom"), selected = elements(icons, "cfIcon", uri);
    if (dialect === "legacy" && ["3Stars", "3Triangles", "5Boxes", "NoIcons"].includes(name)) return fail(icons, "An extension icon set is in the legacy namespace.");
    if (sources.length < 3 || sources.length > 5 || name !== "NoIcons" && sources.length !== workbookV3IconCount(name) || (custom ? selected.length !== sources.length : selected.length !== 0)) return fail(icons, "An icon set has inconsistent threshold/icon counts.");
    const customIcons = custom ? selected.map(source => { attributes(source, ["iconSet", "iconId"]); check(source, [], X14); const set = iconSet(value(source, "iconSet") ?? "", source), index = integer(source, "iconId", 0, workbookV3IconCount(set) - 1); return { set, index }; }) : undefined;
    rule = { ...common, kind, thresholds: sources.map(source => threshold(source, point, dialect, true)), iconSet: name, showValue: boolean(icons, "showValue", true), percent: boolean(icons, "percent", true), reverse: boolean(icons, "reverse"), ...(customIcons ? { customIcons } : {}) };
  } else return unsupported(node, "This extension conditional rule is not modeled.");
  validateWorkbookV3VisualRule(rule);
  const ids = descendants(node, "id", X14); if (ids.length > 1) return fail(node, "A visual rule has duplicate extension IDs.");
  return { rule, ...(dialect === "legacy" ? ids.length ? { guid: guid(text(ids[0]), ids[0]!)! } : {} : value(node, "id") ? { guid: guid(value(node, "id"), node)! } : {}) };
}
/** Parse only v3 visual rules before invoking the frozen scalar reader. Original
 * XmlNodes and all OPC bytes remain unchanged for native residual replay. */
export function readNativeVisualRules(root: XmlNode, sheetId: string, styles: XlsxStyles): { readonly visualRules: readonly WorkbookV3NativeVisualRule[]; readonly scalarRoot: XmlNode } {
  const parsed: NativeRule[] = [], byGuid = new Map<string, NativeRule>(), filtered = new Map<XmlNode, XmlNode | undefined>(); let ordinal = 0;
  for (const container of elements(root, "conditionalFormatting", S)) {
    attributes(container, ["sqref", "pivot"]); check(container, ["cfRule"], S); if (boolean(container, "pivot")) return unsupported(container, "Pivot visual formatting is not supported.");
    const regions = ranges(value(container, "sqref"), container), remaining: (XmlNode | string)[] = [];
    for (const item of container.content) {
      if (typeof item !== "string" && item.uri === S && item.name === "cfRule" && ["dataBar", "iconSet"].includes(value(item, "type") ?? "")) {
        const result = readRule(item, sheetId, regions, styles, "legacy", ++ordinal); parsed.push(result); if (result.guid) { if (byGuid.has(result.guid)) return fail(item, "Duplicate native visual GUID."); byGuid.set(result.guid, result); }
      } else remaining.push(item);
    }
    filtered.set(container, remaining.some(item => typeof item !== "string") ? { ...container, content: remaining } : undefined);
  }
  const replaced = new Set<NativeRule>(), extensions: NativeRule[] = [], seen = new Set<string>();
  for (const container of descendants(root, "conditionalFormatting", X14)) {
    attributes(container, []); check(container, ["cfRule"], X14, [{uri: XM, names: ["sqref"]}]); const sqref = child(container, "sqref", XM), regions = sqref ? ranges(text(sqref), sqref) : undefined;
    for (const node of elements(container, "cfRule", X14)) {
      const id = value(node, "priority") === undefined ? guid(value(node, "id"), node) : undefined, fallback = id ? byGuid.get(id) : undefined;
      if (value(node, "priority") === undefined && !fallback) continue; // Explicit CT_CfRule ignore rule.
      if (id && seen.has(id)) return fail(node, "Duplicate extension visual GUID."); if (id) seen.add(id);
      if (!regions) return fail(container, "Extension conditional formatting has no sqref.");
      const result = readRule(node, sheetId, regions, styles, "x14", ++ordinal, fallback); extensions.push(result); if (fallback) replaced.add(fallback);
    }
  }
  const visualRules = [...parsed.filter(rule => !replaced.has(rule)), ...extensions].map(result => result.rule), scalarRoot = { ...root, content: root.content.flatMap(item => typeof item === "string" || !filtered.has(item) ? [item] : filtered.get(item) ? [filtered.get(item)!] : []) };
  const priorities = new Set<number>(); for (const rule of visualRules) { if (priorities.has(rule.priority)) return fail(root, "Conditional priorities must be unique."); priorities.add(rule.priority); }
  for (const container of elements(scalarRoot, "conditionalFormatting", S)) for (const node of elements(container, "cfRule", S)) { const priority = integer(node, "priority", 1, 2147483647); if (priorities.has(priority)) return fail(node, "Conditional priorities must be unique."); priorities.add(priority); }
  return { visualRules, scalarRoot };
}
