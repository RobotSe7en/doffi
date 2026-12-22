import { DocumentError } from "@doffi/core";
import type { WorkbookHyperlink, WorkbookObject, WorkbookObjectHyperlink, DocumentReadLimits } from "@doffi/core";
import { A, attr, elements, PKG, R, S, xml } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { relationshipPartPath } from "../../ooxml/opc-paths.js";
import { serializeXml } from "../../ooxml/serialize.js";
import { encodeUtf8 } from "../../ooxml/codecs.js";
import { escapeXmlAttr } from "../../ooxml/xml-escape.js";
import { rangeRef, xstring } from "../../xlsx-export/xml.js";

const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const linkType = R + "/hyperlink";

/** Modify link relationships in the live package map, after any table or
 * drawing changes. Multiple targets may share an existing relationship. */
function relationships(files: Map<string, Uint8Array>, owner: string, limits: DocumentReadLimits) {
  const part = relationshipPartPath(owner);
  const root = xml(files.get(part) ?? encodeUtf8('<Relationships xmlns="' + PKG + '"/>'), part, limits, { nodes: 0 });
  const all = elements(root, "Relationship", PKG);
  const ids = new Set(all.map(n => attr(n, "Id", "")));
  const byTarget = new Map(all.filter(n => attr(n, "Type", "") === linkType && attr(n, "TargetMode", "") === "External")
    .map(n => [attr(n, "Target", "")!, attr(n, "Id", "")!]));
  const retained = new Set<string>();
  let serial = 0;
  function add(target: string) {
    let id = byTarget.get(target);
    if (!id) {
      do { id = "rIdDoffiLink" + ++serial; } while (ids.has(id));
      root.content.push({ ...root, name: "Relationship", attrs: new Map([[" Id", id], [" Type", linkType],
        [" Target", target], [" TargetMode", "External"]]), content: [] });
      ids.add(id); byTarget.set(target, id);
    }
    retained.add(id);
    return id;
  }
  function write() {
    root.content.splice(0, root.content.length, ...root.content.filter(entry =>
      typeof entry === "string" || attr(entry, "Type", "") !== linkType || retained.has(attr(entry, "Id", "")!)));
    if (elements(root, "Relationship", PKG).length) files.set(part, encodeUtf8(serializeXml(root, undefined, PKG)));
    else files.delete(part);
  }
  return { add, retained, write };
}

export function writeCellLinks(files: Map<string, Uint8Array>, part: string, links: readonly WorkbookHyperlink[], limits: DocumentReadLimits): string {
  const rels = relationships(files, part, limits);
  const items = links.map(link => {
    const url = link.url ? ' r:id="' + escapeXmlAttr(rels.add(link.url)) + '"' : "";
    const props = (["display", "location", "tooltip"] as const).map(key => link[key] === undefined ? "" :
      " " + key + '="' + escapeXmlAttr(xstring(link[key])) + '"').join("");
    return '<hyperlink ref="' + rangeRef(link.range) + '"' + url + props + '/>';
  });
  rels.write();
  return items.length ? '<hyperlinks xmlns="' + S + '" xmlns:r="' + R + '">' + items.join("") + '</hyperlinks>' : "";
}

export function writeObjectLinks(files: Map<string, Uint8Array>, part: string, objects: readonly WorkbookObject[],
    links: readonly WorkbookObjectHyperlink[], limits: DocumentReadLimits): void {
  const source = files.get(part);
  if (!source) throw new DocumentError("InvalidDocument", "Missing source drawing.");
  const root = xml(source, part, limits, { nodes: 0 }), rels = relationships(files, part, limits);
  const nodes = new Map(objects.map(object => [object.nativeId, object.nodeId]));
  const byId = new Map(links.map(link => [link.nodeId, link]));
  function walk(node: XmlNode): void {
    if (node.uri === XDR && node.name === "cNvPr") {
      const id = attr(node, "id", ""), key = id && nodes.get(id);
      if (key) {
        const link = byId.get(key);
        node.content.splice(0, node.content.length, ...node.content.filter(n => typeof n === "string" || n.uri !== A || n.name !== "hlinkClick"));
        if (link) {
          const target = link.url ?? "#" + link.location;
          const attrs = new Map([[R + " id", rels.add(target)]]);
          if (link.tooltip !== undefined) attrs.set(" tooltip", link.tooltip);
          node.content.unshift({ ...node, uri: A, name: "hlinkClick", attrs, content: [] });
        }
      }
    }
    const relationship = attr(node, "id", R);
    if (relationship) rels.retained.add(relationship);
    for (const child of node.content) if (typeof child !== "string") walk(child);
  }
  walk(root);
  rels.write();
  files.set(part, encodeUtf8(serializeXml(root)));
}
