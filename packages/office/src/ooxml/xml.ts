import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits } from "@doffi/core";
import { SaxesParser } from "saxes";
import { decodeXmlBytes } from "./codecs.js";

export const W: string = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const R: string = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const A: string = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const P: string = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const C: string = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const S: string = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const WP: string = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
export const PIC: string = "http://schemas.openxmlformats.org/drawingml/2006/picture";
export const MC: string = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const PKG: string = "http://schemas.openxmlformats.org/package/2006/relationships";
export const W14: string = "http://schemas.microsoft.com/office/word/2010/wordml";

const aliases: Readonly<Record<string, string>> = {
  "http://purl.oclc.org/ooxml/wordprocessingml/main": W,
  "http://purl.oclc.org/ooxml/officeDocument/relationships": R,
  "http://purl.oclc.org/ooxml/drawingml/main": A,
  "http://purl.oclc.org/ooxml/presentationml/main": P,
  "http://purl.oclc.org/ooxml/drawingml/chart": C,
  "http://purl.oclc.org/ooxml/spreadsheetml/main": S,
  "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing": WP,
  "http://purl.oclc.org/ooxml/drawingml/picture": PIC,
};

export const normalizeXmlNamespace = (uri: string): string => aliases[uri] ?? uri;

class ImmutableEmptyMap extends Map<string, string> {
  override set(): this {
    throw new TypeError("Cannot mutate shared EMPTY_XML_ATTRS; use setXmlAttr().");
  }
  override delete(): boolean {
    throw new TypeError("Cannot mutate shared EMPTY_XML_ATTRS; use deleteXmlAttr().");
  }
  override clear(): void {
    throw new TypeError("Cannot mutate shared EMPTY_XML_ATTRS.");
  }
}

export const EMPTY_XML_ATTRS: ReadonlyMap<string, string> = new ImmutableEmptyMap();
export const EMPTY_XML_NAMESPACES: Readonly<Record<string, string>> = Object.freeze({});

export interface XmlNode {
  readonly name: string;
  readonly uri: string;
  readonly attrs: ReadonlyMap<string, string>;
  readonly namespaces: Readonly<Record<string, string>>;
  readonly content: (XmlNode | string)[];
  readonly part: string;
}

export interface XmlBudget {
  nodes: number;
}

export interface UnsupportedXmlSource {
  node: XmlNode;
  attribute?: string;
  elementType?: boolean;
  collection?: {
    owner: XmlNode;
    names: readonly string[];
    uri: string;
    extra?: readonly { readonly uri: string; readonly names: readonly string[] }[];
  };
}

/** Return a mutable Map for node.attrs, copying on write if currently sharing EMPTY_XML_ATTRS. */
export function mutableXmlAttrs(node: XmlNode): Map<string, string> {
  if (node.attrs === EMPTY_XML_ATTRS) {
    const map = new Map<string, string>();
    (node as { attrs: ReadonlyMap<string, string> }).attrs = map;
    return map;
  }
  return node.attrs as Map<string, string>;
}

export function setXmlAttr(node: XmlNode, key: string, value: string): void {
  mutableXmlAttrs(node).set(key, value);
}

export function deleteXmlAttr(node: XmlNode, key: string): boolean {
  if (node.attrs === EMPTY_XML_ATTRS) return false;
  return (node.attrs as Map<string, string>).delete(key);
}

/** Copy-on-write merge of extra namespace bindings onto a node without mutating shared parent maps. */
export function mergeXmlNamespaces(
  node: XmlNode,
  extra: Readonly<Record<string, string>>,
): void {
  let hasAny = false;
  for (const key in extra) {
    if (Object.prototype.hasOwnProperty.call(extra, key)) {
      hasAny = true;
      break;
    }
  }
  if (!hasAny) return;
  const next: Record<string, string> = { ...node.namespaces };
  for (const key in extra) {
    if (Object.prototype.hasOwnProperty.call(extra, key)) {
      next[key] = extra[key]!;
    }
  }
  (node as { namespaces: Readonly<Record<string, string>> }).namespaces = Object.freeze(next);
}

export function buildXmlAttrs(
  raw: Record<string, { readonly uri: string; readonly local: string; readonly value: string }>,
): ReadonlyMap<string, string> {
  let map: Map<string, string> | undefined;
  for (const key in raw) {
    if (!Object.prototype.hasOwnProperty.call(raw, key)) continue;
    const item = raw[key]!;
    if (!map) map = new Map<string, string>();
    map.set((aliases[item.uri] ?? item.uri) + " " + item.local, item.value);
  }
  return map ?? EMPTY_XML_ATTRS;
}

export function buildXmlNamespaces(
  parent: Readonly<Record<string, string>> | undefined,
  declared: Record<string, string>,
): Readonly<Record<string, string>> {
  let hasOwn = false;
  for (const key in declared) {
    if (Object.prototype.hasOwnProperty.call(declared, key)) {
      hasOwn = true;
      break;
    }
  }
  if (!hasOwn) return parent ?? EMPTY_XML_NAMESPACES;
  const next: Record<string, string> = parent ? { ...parent } : {};
  for (const key in declared) {
    if (Object.prototype.hasOwnProperty.call(declared, key)) {
      const value = declared[key]!;
      next[key] = aliases[value] ?? value;
    }
  }
  return Object.freeze(next);
}

const unsupportedSources = new WeakMap<object, UnsupportedXmlSource>();
export function unsupportedSource(error: unknown): UnsupportedXmlSource | undefined {
  return typeof error === "object" && error !== null ? unsupportedSources.get(error) : undefined;
}

export function fail(
  node: Pick<XmlNode, "part" | "name">,
  message: string,
  code: "InvalidDocument" | "UnsupportedFeature" = "InvalidDocument",
): never {
  throw new DocumentError(code, message, [
    { code, path: [node.part.slice(0, 128), node.name.slice(0, 128)], message },
  ]);
}

export function unsupported(
  node: XmlNode,
  message = "The document contains an unsupported OOXML feature.",
  attribute?: string,
): never {
  const error = new DocumentError("UnsupportedFeature", message, [
    {
      code: "UnsupportedFeature",
      path: [node.part.slice(0, 128), node.name.slice(0, 128)],
      message,
    },
  ]);
  unsupportedSources.set(error, { node, ...(attribute ? { attribute } : {}) });
  throw error;
}

/** A grammar slot cannot map this expanded element name, regardless of attributes. */
export function unsupportedType(node: XmlNode, message?: string): never {
  try {
    unsupported(node, message);
  } catch (error) {
    if (typeof error === "object" && error)
      unsupportedSources.set(error, { node, elementType: true });
    throw error;
  }
}

export function attr(node: XmlNode | undefined, name: string, uri: string = W): string | undefined {
  return node?.attrs.get(uri + " " + name);
}

/** Namespace bindings are syntax, not unsupported feature attributes. */
export function checkAttributes(node: XmlNode, names: readonly string[], uri = ""): void {
  if (node.attrs.size === 0) return;
  const prefix = uri + " ";
  const prefixLen = prefix.length;
  for (const key of node.attrs.keys()) {
    if (key.startsWith("http://www.w3.org/2000/xmlns/ ")) continue;
    if (!key.startsWith(prefix) || !names.includes(key.slice(prefixLen))) {
      try {
        unsupported(node, "This OOXML attribute is not supported.");
      } catch (error) {
        if (typeof error === "object" && error)
          unsupportedSources.set(error, { node, attribute: key });
        throw error;
      }
    }
  }
}

export function elements(node: XmlNode | undefined, name?: string, uri: string = W): XmlNode[] {
  if (!node) return [];
  const content = node.content;
  const result: XmlNode[] = [];
  for (let i = 0, len = content.length; i < len; i++) {
    const item = content[i]!;
    if (typeof item !== "string" && item.uri === uri && (name === undefined || item.name === name)) {
      result.push(item);
    }
  }
  return result;
}

export function child(
  node: XmlNode | undefined,
  name: string,
  uri: string = W,
): XmlNode | undefined {
  if (!node) return undefined;
  const content = node.content;
  let found: XmlNode | undefined;
  for (let i = 0, len = content.length; i < len; i++) {
    const item = content[i]!;
    if (typeof item !== "string" && item.uri === uri && item.name === name) {
      if (found !== undefined) fail(node, "An OOXML singleton is repeated.");
      found = item;
    }
  }
  return found;
}

export function text(node: XmlNode | undefined): string {
  if (!node) return "";
  const content = node.content;
  const len = content.length;
  if (len === 0) return "";
  if (len === 1) {
    const only = content[0]!;
    return typeof only === "string" ? only : text(only);
  }
  let out = "";
  for (let i = 0; i < len; i++) {
    const item = content[i]!;
    out += typeof item === "string" ? item : text(item);
  }
  return out;
}

export function number(value: string | undefined, node: Pick<XmlNode, "part" | "name">, fallback?: number): number {
  if (value === undefined && fallback !== undefined) return fallback;
  if (value === undefined || !/^-?\d+$/.test(value) || !Number.isSafeInteger(Number(value)))
    fail(node, "An OOXML numeric value is invalid.");
  return Number(value);
}

export function on(node: XmlNode | undefined): boolean {
  if (!node) return false;
  const value = attr(node, "val");
  if (value === undefined || value === "1" || value === "true" || value === "on") return true;
  if (value === "0" || value === "false" || value === "off") return false;
  return fail(node, "An OOXML on/off value is invalid.");
}

export function check(
  node: XmlNode | undefined,
  names: readonly string[],
  uri: string = W,
  extra?: readonly { readonly uri: string; readonly names: readonly string[] }[],
): void {
  if (!node) return;
  const content = node.content;
  for (let i = 0, len = content.length; i < len; i++) {
    const item = content[i]!;
    if (typeof item === "string") {
      if (item.trim()) fail(node, "Unexpected OOXML text content.");
    } else if (
      (item.uri !== uri || !names.includes(item.name)) &&
      !extra?.some((group) => item.uri === group.uri && group.names.includes(item.name))
    ) {
      try {
        unsupported(item);
      } catch (error) {
        if (typeof error === "object" && error)
          unsupportedSources.set(error, {
            node: item,
            collection: { owner: node, names, uri, ...(extra ? { extra } : {}) },
          });
        throw error;
      }
    }
  }
}

function detectXmlEncoding(bytes: Uint8Array): string {
  return bytes[0] === 0xff && bytes[1] === 0xfe
    ? "utf-16le"
    : bytes[0] === 0xfe && bytes[1] === 0xff
      ? "utf-16be"
      : "utf-8";
}

export function xml(
  bytes: Uint8Array,
  part: string,
  limits: DocumentReadLimits,
  budget: XmlBudget,
  maxPartNodes: number = limits.maxNodes,
): XmlNode {
  let source: string;
  try {
    source = decodeXmlBytes(bytes, detectXmlEncoding(bytes));
  } catch {
    return fail({ part, name: "XML" }, "An XML part has invalid text encoding.");
  }
  const parser = new SaxesParser({ xmlns: true });
  const stack: XmlNode[] = [];
  let root: XmlNode | undefined;
  let partNodes = 0;
  parser.on("doctype", () =>
    fail({ part, name: "DOCTYPE" }, "DTD and external entities are not allowed."),
  );
  parser.on("processinginstruction", () =>
    fail(
      { part, name: "XML" },
      "XML processing instructions are not supported.",
      "UnsupportedFeature",
    ),
  );
  parser.on("error", () => fail({ part, name: "XML" }, "An XML part is malformed."));
  parser.on("opentag", (tag) => {
    if (
      ++budget.nodes > limits.maxNodes ||
      ++partNodes > maxPartNodes ||
      stack.length + 1 > limits.maxDepth
    )
      throw new DocumentError(
        "ResourceLimitExceeded",
        "XML exceeds the configured node or depth budget.",
      );
    const parent = stack[stack.length - 1];
    const node: XmlNode = {
      name: tag.local,
      uri: aliases[tag.uri] ?? tag.uri,
      attrs: buildXmlAttrs(tag.attributes),
      namespaces: buildXmlNamespaces(parent?.namespaces, tag.ns),
      content: [],
      part,
    };
    if (parent) parent.content.push(node);
    else {
      if (root) fail(node, "An XML part has multiple roots.");
      root = node;
    }
    stack.push(node);
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  const addText = (value: string): void => {
    if (stack.length) {
      if (++budget.nodes > limits.maxNodes || ++partNodes > maxPartNodes)
        throw new DocumentError("ResourceLimitExceeded", "XML exceeds the configured node budget.");
      const content = stack[stack.length - 1]!.content;
      const lastIndex = content.length - 1;
      if (lastIndex >= 0 && typeof content[lastIndex] === "string")
        content[lastIndex] = (content[lastIndex] as string) + value;
      else content.push(value);
    }
  };
  parser.on("text", addText);
  parser.on("cdata", addText);
  try {
    parser.write(source).close();
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    return fail({ part, name: "XML" }, "An XML part could not be parsed.");
  }
  if (!root) return fail({ part, name: "XML" }, "An XML part has no root.");
  return root;
}

/** Validate well-formedness, XML safety, and exact node/depth budgets without allocating an XmlNode tree. */
export function validateXml(
  bytes: Uint8Array,
  part: string,
  limits: DocumentReadLimits,
  budget: XmlBudget,
  maxPartNodes: number = limits.maxNodes,
): void {
  let source: string;
  try {
    source = decodeXmlBytes(bytes, detectXmlEncoding(bytes));
  } catch {
    fail({ part, name: "XML" }, "An XML part has invalid text encoding.");
  }
  const stream = validatingXmlStream(part, limits, budget, maxPartNodes);
  stream.write(source);
  stream.close();
}

// Keep the parser's own generic option types out of consumer declarations.
interface XmlStartTag {
  readonly uri: string;
  readonly local: string;
  readonly attributes: Readonly<Record<string, { readonly value: string }>>;
}
export function validatingXmlStream(
  part: string,
  limits: DocumentReadLimits,
  budget: XmlBudget,
  maxPartNodes: number = limits.maxNodes,
  observe?: (tag: XmlStartTag, parent?: string) => void,
): { write(source: string): void; close(): void } {
  let inText = false;
  const stack: string[] = [];
  const parser = new SaxesParser({ xmlns: true });
  let depth = 0;
  let hasRoot = false;
  let partNodes = 0;
  parser.on("doctype", () =>
    fail({ part, name: "DOCTYPE" }, "DTD and external entities are not allowed."),
  );
  parser.on("processinginstruction", () =>
    fail(
      { part, name: "XML" },
      "XML processing instructions are not supported.",
      "UnsupportedFeature",
    ),
  );
  parser.on("error", () => fail({ part, name: "XML" }, "An XML part is malformed."));
  parser.on("opentag", (tag) => {
    inText = false;
    if (observe) { observe(tag, stack.at(-1)); stack.push(tag.local); }
    if (
      ++budget.nodes > limits.maxNodes ||
      ++partNodes > maxPartNodes ||
      depth + 1 > limits.maxDepth
    )
      throw new DocumentError(
        "ResourceLimitExceeded",
        "XML exceeds the configured node or depth budget.",
      );
    if (depth === 0) {
      if (hasRoot) fail({ part, name: tag.local }, "An XML part has multiple roots.");
      hasRoot = true;
    }
    depth++;
  });
  parser.on("closetag", () => {
    inText = false;
    if (observe) stack.pop();
    depth--;
  });
  const addText = (): void => {
    if (depth > 0 && !inText) {
      inText = true;
      if (++budget.nodes > limits.maxNodes || ++partNodes > maxPartNodes)
        throw new DocumentError("ResourceLimitExceeded", "XML exceeds the configured node budget.");
    }
  };
  parser.on("comment", () => { inText = false; });
  parser.on("text", addText);
  parser.on("cdata", () => { inText = false; addText(); inText = false; });
  function write(source?: string): void {
    try {
      if (source === undefined) parser.close();
      else parser.write(source);
    } catch (error) {
      if (error instanceof DocumentError) throw error;
      fail({ part, name: "XML" }, "An XML part could not be parsed.");
    }
  }
  return { write, close() {
    write();
    if (!hasRoot) fail({ part, name: "XML" }, "An XML part has no root.");
  } };
}
