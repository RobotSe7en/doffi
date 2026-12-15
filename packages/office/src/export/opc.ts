import { relationshipPartPath } from "../ooxml/opc-paths.js";
import { empty, declaration, attributes, XmlParts } from "./xml.js";

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
interface Relation {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** Output part names are generated here, never copied from host paths or IDs. */
export class OutputOpc {
  private readonly relations = new Map<string, Relation[]>();
  private readonly relationIndex = new Map<string, Map<string, string>>();
  private readonly types = new Map<string, string>();
  constructor(readonly parts: XmlParts) {}
  registerStreamedPart(path: string, type: string): void {
    this.parts.reserve(path, 0);
    this.types.set(path, type);
  }
  deferBinary(path: string, type: string, byteLength: number): void {
    this.parts.reserve(path, byteLength);
    this.types.set(path, type);
  }
  binary(path: string, type: string, bytes: Uint8Array): void {
    this.types.set(path, type);
    this.parts.put(path, bytes);
  }
  part(path: string, type: string): ReturnType<XmlParts["buffer"]> {
    this.types.set(path, type);
    return this.parts.buffer(path);
  }
  relate(part: string, type: string, target: string, external = false): string {
    let list = this.relations.get(part);
    let index = this.relationIndex.get(part);
    if (!list || !index) {
      list = [];
      index = new Map();
      this.relations.set(part, list);
      this.relationIndex.set(part, index);
    }
    const fullType = type.includes(":") ? type : REL + type;
    const key = (external ? "1\0" : "0\0") + fullType + "\0" + target;
    const existing = index.get(key);
    if (existing !== undefined) return existing;
    const id = "rId" + (list.length + 1);
    list.push({ id, type: fullType, target, external });
    index.set(key, id);
    return id;
  }
  finish(): void {
    for (const [part, list] of this.relations) {
      const path = relationshipPartPath(part);
      const buffer = this.parts.buffer(path);
      buffer.add(declaration + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">');
      for (const relation of list) {
        buffer.add(
          empty("Relationship", {
            Id: relation.id,
            Type: relation.type,
            Target: relation.target,
            ...(relation.external ? { TargetMode: "External" } : {}),
          }),
        );
      }
      buffer.add("</Relationships>");
      buffer.finish();
    }
    const buffer = this.parts.buffer("[Content_Types].xml");
    buffer.add(declaration + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">');
    buffer.add(
      empty("Default", {
        Extension: "rels",
        ContentType: "application/vnd.openxmlformats-package.relationships+xml",
      }),
    );
    for (const [path, type] of this.types) {
      buffer.add("<Override" + attributes({ PartName: "/" + path, ContentType: type }) + "/>");
    }
    buffer.add("</Types>");
    buffer.finish();
  }
}

export const contentType = (part: string): string =>
  "application/vnd.openxmlformats-officedocument.wordprocessingml." + part + "+xml";
