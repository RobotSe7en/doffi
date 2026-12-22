import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits, WorkbookMetadata, WorkbookSheetDescriptor } from "@doffi/core";
import type { OpcPackage } from "../../ooxml/package.js";
import { attr, child, elements, PKG, R, xml, setXmlAttr } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { relativePart, relationshipPartPath } from "../../ooxml/opc-paths.js";
import { encodeUtf8 } from "../../ooxml/codecs.js";
import { serializeXml } from "../../ooxml/serialize.js";

const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
type DrawingContext = {
  files: Map<string, Uint8Array>; source: ReadonlyMap<string, Uint8Array>;
  types: XmlNode; opc: OpcPackage; limits: DocumentReadLimits;
  workbook: WorkbookMetadata; sheetParts: ReadonlyMap<string, string>;
  collect(part: string): void;
};

function copyFrame(node: XmlNode): XmlNode {
  return { ...node, attrs: new Map(node.attrs), content: node.content.map(n => typeof n === "string" ? n : copyFrame(n)) };
}
function identity(anchor: XmlNode): XmlNode | undefined {
  const shape = elements(anchor, undefined, XDR).find(n => ["sp", "pic", "graphicFrame"].includes(n.name));
  const nonVisual = shape && elements(shape, undefined, XDR).find(n => n.name.startsWith("nv"));
  return child(nonVisual, "cNvPr", XDR);
}
function links(ctx: DrawingContext, owner: string) {
  const part = relationshipPartPath(owner);
  const root = xml(ctx.files.get(part) ?? encodeUtf8('<Relationships xmlns="' + PKG + '"/>'), part, ctx.limits, { nodes: 0 });
  const taken = new Set(elements(root, "Relationship", PKG).map(item => attr(item, "Id", "")));
  let serial = 0;
  return {
    add(type: string, target: string, external = false) {
      let id: string;
      do { id = "rIdCopy" + ++serial; } while (taken.has(id));
      taken.add(id);
      const attrs = new Map([[" Id", id], [" Type", type], [" Target", external ? target : relativePart(owner, target)]]);
      if (external) attrs.set(" TargetMode", "External");
      root.content.push({ ...root, name: "Relationship", attrs, content: [] });
      return id;
    },
    write(used?: ReadonlySet<string>) {
      if (used) root.content.splice(0, root.content.length, ...root.content.filter(n => {
        if (typeof n === "string") return true;
        const id = attr(n, "Id", "")!;
        if (used.has(id)) return true;
        const rel = ctx.opc.relationships(owner).get(id);
        if (!rel || ![R + "/image", R + "/chart", R + "/hyperlink"].includes(rel.type)) return true;
        if (!rel.external) ctx.collect(rel.target);
        return false;
      }));
      if (elements(root, "Relationship", PKG).length) ctx.files.set(part, encodeUtf8(serializeXml(root, undefined, PKG)));
      else ctx.files.delete(part);
    },
  };
}
function relationAttrs(root: XmlNode, rewrite: (id: string) => string): void {
  for (const [key, value] of root.attrs) if (key.startsWith(R + " ")) {
    const next = rewrite(value);
    if (next !== value) setXmlAttr(root, key, next);
  }
  for (const item of root.content) if (typeof item !== "string") relationAttrs(item, rewrite);
}
function newPart(ctx: DrawingContext, directory: string, kind: "drawing" | "chart") {
  let i = 0, part: string;
  do { part = directory + "doffi-" + kind + "-" + ++i + ".xml"; } while (ctx.files.has(part));
  const mime = "application/vnd.openxmlformats-officedocument.drawing" + (kind === "chart" ? "ml.chart" : "") + "+xml";
  ctx.types.content.push({ ...ctx.types, uri: CT, name: "Override",
    attrs: new Map([[" PartName", "/" + part], [" ContentType", mime]]), content: [] });
  return part;
}

/** A copied chart has its own editable part; pictures reuse related image
 * bytes. Only the native frame and its outbound references are duplicated. */
export function copyWorkbookObjects(sheet: WorkbookSheetDescriptor & { nativePart: string }, ctx: DrawingContext):
    { part: string; relationship?: string; charts: ReadonlyMap<string, string> } {
  const { files, source, limits, opc, workbook } = ctx;
  let part = opc.related(sheet.nativePart, "drawing"), relationship: string | undefined;
  if (!part) {
    part = newPart(ctx, sheet.nativePart.split("/").slice(0, -2).concat("drawings", "").join("/"), "drawing");
    const rels = links(ctx, sheet.nativePart);
    relationship = rels.add(R + "/drawing", part); rels.write();
    files.set(part, encodeUtf8('<xdr:wsDr xmlns:xdr="' + XDR + '"/>'));
  }
  const root = xml(files.get(part)!, part, limits, { nodes: 0 });
  const originals = new Map(workbook.objects?.map(o => [o.nodeId, o]));
  const deleted = new Set(sheet.drawingRemovals?.map(id => originals.get(id)?.nativeId));
  if (deleted.size) root.content.splice(0, root.content.length, ...root.content.filter(n => {
    if (typeof n === "string") return true;
    const object = identity(n);
    return !object || !deleted.has(attr(object, "id", ""));
  }));
  const charts = new Map<string, string>();
  const rels = links(ctx, part);
  const frames = new Map<string, Map<string, XmlNode>>();
  for (const copy of sheet.drawingCopies ?? []) {
    const owner = originals.get(copy.sourceNodeId);
    const originalSheet = owner && ctx.sheetParts.get(owner.sheetId);
    const path = originalSheet && opc.related(originalSheet, "drawing");
    if (!owner || !path || !source.has(path)) throw new DocumentError("InvalidDocument", "Missing native drawing source.");
    let byId = frames.get(path);
    if (!byId) {
      byId = new Map(); frames.set(path, byId);
      for (const anchor of elements(xml(source.get(path)!, path, limits, { nodes: 0 }), undefined, XDR)) {
        const object = identity(anchor);
        if (object) byId.set(attr(object, "id", "")!, anchor);
      }
    }
    const original = byId.get(owner.nativeId!);
    if (!original) throw new DocumentError("InvalidDocument", "Missing native object identity.");
    const frame = copyFrame(original);
    const id = identity(frame)!;
    setXmlAttr(id, " id", copy.nativeId);
    setXmlAttr(id, " name", (attr(id, "name", "") ?? "Drawing").slice(0, 32740) + " " + copy.nativeId);
    const copied = new Map<string, string>();
    relationAttrs(frame, old => {
      const existing = copied.get(old);
      if (existing) return existing;
      const relation = opc.relationships(path).get(old);
      if (!relation || relation.external && relation.type !== R + "/hyperlink")
        throw new DocumentError("InvalidDocument", "Missing internal drawing relationship.");
      let target = relation.target;
      if (relation.type === R + "/chart") {
        const chart = source.get(target);
        if (!chart) throw new DocumentError("InvalidDocument", "Missing chart source.");
        const fresh = newPart(ctx, target.slice(0, target.lastIndexOf("/") + 1), "chart");
        files.set(fresh, chart);
        const children = source.get(relationshipPartPath(target));
        if (children) files.set(relationshipPartPath(fresh), children);
        target = fresh;
      }
      const next = rels.add(relation.type, target, relation.external);
      if (relation.type === R + "/chart") charts.set(next, target);
      copied.set(old, next);
      return next;
    });
    root.content.push(frame);
  }
  const used = new Set<string>();
  relationAttrs(root, id => { used.add(id); return id; });
  rels.write(used);
  files.set(part, encodeUtf8(serializeXml(root)));
  return { part, ...(relationship ? { relationship } : {}), charts };
}
