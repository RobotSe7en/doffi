import { DocumentError, SourceStyleResolver } from "@doffi/core";
import type { DocumentReadLimits, WorkbookSharedData, WorkbookCellStyles, WorkbookStyleApplication, KernelValue, SourceStyleMap } from "@doffi/core";
import { font, fill, border, alignment, pattern, flag } from "../../xlsx-export/style-values.js";
import { empty } from "../../export/xml.js";
import { element, xstring } from "../../xlsx-export/xml.js";
import { XlsxStyles } from "../styles.js";
import { openOpcFiles } from "../../ooxml/package.js";
import { decodeUtf8, encodeUtf8 } from "../../ooxml/codecs.js";
import { nativeXmlParser } from "./native-xml.js";
import { relationshipPartPath, relativePart } from "../../ooxml/opc-paths.js";
import { attr, elements, PKG, R } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { serializeXml } from "../../ooxml/serialize.js";
interface Container { readonly name: string; readonly source: string; readonly head: string; readonly items: string[] }
const order = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
const fields = [["Font", "font"], ["Fill", "fill"], ["Border", "border"], ["Alignment", "alignment"], ["NumberFormat", "numberFormat"], ["Protection", "protection"]] as const;
const entry = (value: KernelValue): { cssClass?: string; css?: string; numberFormatId?: string; nativeStyleIndex?: number } => value && typeof value === "object" && !Array.isArray(value) ? value as { cssClass?: string; css?: string; numberFormatId?: string; nativeStyleIndex?: number } : {};
const stable = (map: SourceStyleMap): string => JSON.stringify(Object.keys(map).sort().map(key => [key, map[key]]));
/** Only appearance tables are patched. Native cellXf/dxf indexes and untouched
 * containers (including extensions) retain their original XML bytes. */
export function patchWorkbookStyles(files: Map<string, Uint8Array>, shared: WorkbookSharedData, themeCss: string, limits: DocumentReadLimits, ruleStyles?: Map<string,number>): boolean {
  const opc = openOpcFiles(files, { limits }, { nodes: 0 }), workbookPart = shared.nativeWorkbookPart ?? opc.related("", "officeDocument")!; let part = opc.related(workbookPart, "styles");
  const source = part ? decodeUtf8(files.get(part)!) : '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"></styleSheet>', parser = nativeXmlParser(source, limits), stack: { start: number; end: number; name: string }[] = [], containers = new Map<string, Container>(); let rootEnd = 0, rootStart = -1, rootSelfClosing = false, prefix = "";
  parser.on("opentag", tag => { const start = source.lastIndexOf("<", parser.position - 1); stack.push({ start, end: parser.position, name: tag.local }); if (stack.length === 1) { rootEnd = parser.position; rootSelfClosing = tag.isSelfClosing; prefix = tag.prefix ? tag.prefix + ":" : ""; } });
  parser.on("closetag", tag => { const frame = stack.pop()!; if (stack.length === 0) rootStart = tag.isSelfClosing ? parser.position : source.lastIndexOf("<", parser.position - 1); if (stack.length === 1) { const body = source.slice(frame.start, parser.position), items: string[] = []; containers.set(frame.name, { name: frame.name, source: body, head: source.slice(frame.start, frame.end), items }); } });
  parser.write(source).close();
  // Parse all direct item spans once with the document's namespace context.
  const spans = nativeXmlParser(source, limits); let depth = 0, current = "", start = 0;
  spans.on("opentag", tag => { depth++; if (depth === 2) current = tag.local; if (depth === 3) start = source.lastIndexOf("<", spans.position - 1); }); spans.on("closetag", () => { if (depth === 3) containers.get(current)?.items.push(source.slice(start, spans.position)); depth--; }); spans.write(source).close();
  const native = new XlsxStyles(opc, workbookPart, limits.maxFileBytes), original = new SourceStyleResolver([native.stylesheet()], limits), resolver = new SourceStyleResolver([themeCss], limits), theme = { tag: "section", attrs: { class: "xlsx-theme" }, parent: undefined };
  const project = (record: ReturnType<typeof entry>) => ({ tag: "td", attrs: { class: record.cssClass ?? "", style: record.css ?? "" }, parent: theme });
  const sourceModel = (shared.nativeMetadata as unknown as { cellStyles?: WorkbookCellStyles })?.cellStyles ?? native.cellStyles(), model = shared.cellStyles ?? sourceModel;
  const changedStyles = shared.styles.map((value, index) => ({ value, index })).filter(({ value, index }) => { const record = entry(value), before = native.cellFormats[index]; return !before || record.nativeStyleIndex !== index || record.numberFormatId !== before.numberFormatId || stable(resolver.specified(project(record))) !== stable(original.specified(project(before))); });
  const namedChanged = JSON.stringify(model) !== JSON.stringify(sourceModel) || model.definitions.some(definition => stable(resolver.specifiedClass(definition.cssClass)) !== stable(original.specifiedClass(definition.cssClass)));
  if (ruleStyles) for (const sheet of shared.sheets) if (sheet.rulesChanged) {
    const metadata=sheet.metadata as unknown as import("@doffi/core").WorkbookSheet;
    for (const rule of metadata.conditionalRules??[]) if ("cssClass" in rule && rule.cssClass &&
        /^v3-rule-fill-[0-9A-F]{6}$/.test(rule.cssClass) && !ruleStyles.has(rule.cssClass))
      ruleStyles.set(rule.cssClass, (containers.get("dxfs")?.items.length ?? 0) + ruleStyles.size);
  }
  if (!changedStyles.length && !namedChanged && !ruleStyles?.size) return false;
  if (!part) {
    const directory = workbookPart.slice(0, workbookPart.lastIndexOf("/") + 1); let serial = 1; do { part = directory + "doffi-styles-" + serial++ + ".xml"; } while (files.has(part));
    const relationshipsPath = relationshipPartPath(workbookPart), relationships = opc.read(relationshipsPath), types = opc.read("[Content_Types].xml"), ids = new Set(elements(relationships, "Relationship", PKG).map(relation => attr(relation, "Id", ""))); let id = "doffiStyles"; while (ids.has(id)) id = "doffiStyles" + serial++;
    const append = (parent: XmlNode, name: string, attrs: Readonly<Record<string, string>>): void => { parent.content.push({ name, uri: parent.uri, part: parent.part, namespaces: parent.namespaces, attrs: new Map(Object.entries(attrs).map(([key, value]) => [" " + key, value])), content: [] }); };
    append(relationships, "Relationship", { Id: id, Type: R + "/styles", Target: relativePart(workbookPart, part) }); append(types, "Override", { PartName: "/" + part, ContentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" });
    files.set(relationshipsPath, encodeUtf8(serializeXml(relationships))); files.set("[Content_Types].xml", encodeUtf8(serializeXml(types)));
  }
  const lists = new Map<string, string[]>(["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles"].map(name => [name, [...containers.get(name)?.items ?? []]]));
  const qualify = (xml: string): string => prefix ? xml.replace(/<(\/?)([A-Za-z][\w]*)(?=[\s/>])/g, "<$1" + prefix + "$2") : xml;
  if (ruleStyles?.size) {
    const dxfs=[...containers.get("dxfs")?.items??[]];
    for (const name of ruleStyles.keys()) dxfs.push(qualify('<dxf><fill><patternFill><bgColor rgb="FF'+name.slice(-6)+'"/></patternFill></fill></dxf>'));
    lists.set("dxfs",dxfs);
  }
  if (!lists.get("fills")!.length) lists.get("fills")!.push(qualify(pattern("none")));
  if (lists.get("fills")!.length < 2) lists.get("fills")!.push(qualify(pattern("gray125")));
  const intern = (name: string, xml: string): number => { const values = lists.get(name)!, source = qualify(xml); let index = values.indexOf(source); if (index < 0) { if (values.length >= 65490) throw new DocumentError("ResourceLimitExceeded", "Native style component table is full."); index = values.length; values.push(source); } return index; };
  const numberFormats = new Map<string, number>(); let maximum = 163;
  for (const raw of lists.get("numFmts")!) { const match = /\bnumFmtId\s*=\s*["'](\d+)/.exec(raw); if (match) maximum = Math.max(maximum, Number(match[1])); }
  for (const format of Array.isArray(shared.numberFormats) ? shared.numberFormats : []) { if (!format || typeof format !== "object" || Array.isArray(format)) continue; const definition = format as { formatId?: string; code?: string; builtinId?: number }; if (!definition.formatId) continue; if (definition.builtinId !== undefined) numberFormats.set(definition.formatId, definition.builtinId); else if (definition.code !== undefined) { const originalId = /^num-(\d+)$/.exec(definition.formatId); const id = originalId && lists.get("numFmts")!.some(raw => new RegExp('\\bnumFmtId=["\\\']' + originalId[1] + '["\\\']').test(raw)) ? Number(originalId[1]) : ++maximum; numberFormats.set(definition.formatId, id); if (!originalId || id !== Number(originalId[1])) lists.get("numFmts")!.push(qualify(empty("numFmt", { numFmtId: id, formatCode: xstring(definition.code) }))); } }
  const namedIds = new Map<string, number>(), nativeNamedCount = containers.get("cellStyleXfs")?.items.length ?? 0; let nextNamed = nativeNamedCount;
  for (const definition of model.definitions) { const match = /^xlsx-style-definition-(\d+)$/.exec(definition.styleId), id = match && Number(match[1]) < nativeNamedCount ? Number(match[1]) : nextNamed++; if (id >= 65490) throw new DocumentError("ResourceLimitExceeded", "Native named style table is full."); namedIds.set(definition.styleId, id); }
  const loss = (_message: string): void => { /* Compiler's bounded native appearance contract supplies deterministic editable fallback. */ };
  const format = (record: ReturnType<typeof entry>, parent?: number, apply?: WorkbookStyleApplication, nativeXf?: string): string => { const node = project(record), raw = resolver.specified(node), css = resolver.get(node), groups = apply ? Object.fromEntries(fields.map(([name, key]) => ["apply" + name, Number(apply[key])])) : { applyFont: 1, applyFill: 1, applyBorder: 1, applyAlignment: 1, applyNumberFormat: 1 };
    const protection = nativeXf?.match(/<(?:[A-Za-z_][\w.-]*:)?protection\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:[A-Za-z_][\w.-]*:)?protection\s*>)/)?.[0], applyProtection = nativeXf?.match(/\s+applyProtection\s*=\s*(["'])[^"']*\1/)?.[0];
    if (applyProtection) delete (groups as Record<string, unknown>).applyProtection;
    let result = qualify(element("xf", alignment(css, loss), { numFmtId: numberFormats.get(record.numberFormatId ?? "") ?? 0, fontId: intern("fonts", font(raw, css, "cell", loss)), fillId: intern("fills", fill(raw, css) || pattern("none")), borderId: intern("borders", border(raw, css, loss) || "<border/>"), xfId: parent, quotePrefix: flag(css["--office-cell-quote-prefix"]), ...groups }));
    if (applyProtection) result = result.replace(/^(<[^>]+)(>)/, "$1" + applyProtection + "$2");
    if (protection) result = result.replace(new RegExp("</" + prefix + "xf>$"), protection + "</" + prefix + "xf>");
    return result; };
  // A valid XLSX may omit all component tables. Reserve their default index
  // before compiling a new colored/font style, so untouched s=0 cells stay default.
  const baseline = project(native.cellFormats[0]!); if (!lists.get("fonts")!.length) intern("fonts", font(original.specified(baseline), original.get(baseline), "cell", loss)); if (!lists.get("borders")!.length) intern("borders", border(original.specified(baseline), original.get(baseline), loss) || "<border/>"); if (!lists.get("cellXfs")!.length) for (const before of native.cellFormats) lists.get("cellXfs")!.push(format(before));
  if (namedChanged) { for (const definition of model.definitions) { const id = namedIds.get(definition.styleId)!; while (lists.get("cellStyleXfs")!.length <= id) lists.get("cellStyleXfs")!.push(qualify('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>')); const previous = sourceModel.definitions.find(before => before.styleId === definition.styleId);
      if (!previous || previous.numberFormatId !== definition.numberFormatId || JSON.stringify(previous.apply) !== JSON.stringify(definition.apply) || stable(resolver.specifiedClass(definition.cssClass)) !== stable(original.specifiedClass(previous.cssClass))) lists.get("cellStyleXfs")![id] = format(definition, undefined, definition.apply); } lists.set("cellStyles", model.names.map(name => qualify(empty("cellStyle", { name: xstring(name.name), xfId: namedIds.get(name.styleId), builtinId: name.builtinId, iLevel: name.level, hidden: Number(name.hidden), customBuiltin: Number(name.customBuiltin) })))); }
  // Match the V1 exporter: deleting a named alias must leave worksheet
  // defaults unambiguous on reopen, including files with no original style part.
  if (!model.names.some(name => name.builtinId === 0)) {
    const normal = native.namedStyles.find(name => name.builtinId === 0), inheritedId = normal ? namedIds.get("xlsx-style-definition-" + normal.format) : undefined, id = inheritedId ?? lists.get("cellStyleXfs")!.length;
    if (inheritedId === undefined) lists.get("cellStyleXfs")!.push(format(normal ? native.styleFormats[normal.format]! : native.cellFormats[0]!));
    const used = new Set(model.names.map(name => name.name.toUpperCase())); let name = "Normal", suffix = 2; while (used.has(name.toUpperCase())) name = "Normal " + suffix++;
    lists.get("cellStyles")!.push(qualify(empty("cellStyle", { name, xfId: id, builtinId: 0 })));
  }
  for (const { value, index } of changedStyles) { const record = entry(value), binding = (record.cssClass ?? "").split(/\s+/).map(token => model.bindings.find(binding => binding.cssClass === token) ?? model.definitions.find(definition => definition.cssClass === token)).find(Boolean); const parent = binding ? namedIds.get(binding.styleId) : undefined; const table = lists.get("cellXfs")!; while (table.length <= index) table.push(qualify('<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>')); table[index] = format(record, parent, binding ? model.bindings.includes(binding as WorkbookCellStyles["bindings"][number]) ? binding.apply : { font: false, fill: false, border: false, alignment: false, numberFormat: false, protection: false } : undefined, record.nativeStyleIndex === undefined ? undefined : containers.get("cellXfs")?.items[record.nativeStyleIndex]); }
  const body = order.map(name => { const items = lists.get(name); if (!items) return containers.get(name)?.source ?? ""; if (!items.length && !containers.has(name)) return ""; const head = containers.get(name)?.head ?? `<${prefix}${name}>`; return head.replace(/\s+count\s*=\s*(["'])[^"']*\1/g, "").replace(/\s*\/?>$/, ` count="${items.length}">`) + items.join("") + `</${prefix}${name}>`; }).join("");
  files.set(part, encodeUtf8(source.slice(0, rootEnd).replace(/\/>$/, ">") + body + (rootSelfClosing ? `</${prefix}styleSheet>` : "") + source.slice(rootStart))); return true;
}
