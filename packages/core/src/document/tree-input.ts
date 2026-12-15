import { defaultTreeAdapter as dom, html } from "parse5";
import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import type { AssetDescriptor, ContentDocumentManifest } from "../contracts/document.js";
import type { DocumentPackage, DocumentReadLimits } from "../runtime.js";
import { createAssetDescriptor } from "../assets.js";
import { sameBytes } from "../internal/plain.js";
import { checkLimit, invalid } from "./validation.js";

export interface ContentTreeNode {
  readonly tag: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly children: readonly (ContentTreeNode | string)[];
}

export interface ContentTreeInput {
  readonly root: ContentTreeNode;
  readonly manifest: ContentDocumentManifest;
  readonly metadata: unknown;
  readonly annotations: unknown;
  readonly styles: readonly string[];
  readonly assets: DocumentPackage;
}

// A descriptor alone cannot vouch for a caller-owned mutable buffer.
const originals = new WeakMap<AssetDescriptor, Uint8Array>();
export function createTreeAssetDescriptor(path: string, mimeType: string, bytes: Uint8Array): AssetDescriptor {
  const owned = new Uint8Array(bytes);
  const asset = createAssetDescriptor(path, mimeType, owned);
  originals.set(asset, owned);
  return asset;
}

export function originalTreeAsset(descriptor: AssetDescriptor, bytes: Uint8Array): Uint8Array | undefined {
  const owned = originals.get(descriptor);
  return sameBytes(owned, bytes) ? owned : undefined;
}

type Encoding = "raw" | "json" | "html" | "attribute" | "text";
export function byteSize(value: string, encoding: Encoding = "raw"): number {
  let bytes = 0;
  for (let i = 0; i < value.length; ++i) {
    const code = value.charCodeAt(i);
    if (encoding === "json") {
      if (code === 34 || code === 92) { bytes += 2; continue; }
      if (code < 32) { bytes += [8, 9, 10, 12, 13].includes(code) ? 2 : 6; continue; }
    } else if (encoding !== "raw") {
      if (code === 38 || code === 13) { bytes += 5; continue; }
      if (code === 34 && encoding !== "text" || code === 160 && encoding !== "html") { bytes += 6; continue; }
      if ((code === 60 || code === 62) && encoding !== "attribute") { bytes += 4; continue; }
      if (code < 32 && code !== 9 && code !== 10 && code !== 12 || code >= 127 && code <= 159)
        invalid("Invalid HTML control character.");
    }
    if (code >= 0xd800 && code <= 0xdfff) {
      if (code < 0xdc00 && (value.charCodeAt(i + 1) & 0xfc00) === 0xdc00) { bytes += 4; i++; }
      else if (encoding === "json") bytes += 6;
      else if (encoding === "raw") bytes += 3;
      else invalid("Unpaired surrogate in HTML.");
    } else bytes += code < 128 ? 1 : code < 2048 ? 2 : 3;
  }
  return bytes;
}

/** Count compact input and two-space canonical JSON in one pass, without producing either. */
export function normalizeJsonSizes(value: unknown, depth = 0): [number, number] {
  let compact = 0, extra = 1; // final newline
  function visit(item: unknown, depth: number): void {
    if (typeof item === "string") compact += 2 + byteSize(item, "json");
    else if (!item || typeof item !== "object") compact += String(item).length;
    else {
      const array = Array.isArray(item);
      let count = 0;
      compact += 2;
      for (const key in item) {
        if (!Object.hasOwn(item, key)) continue;
        const child = (item as Record<string, unknown>)[key];
        // parseContract returns owned records. Match JSON omission of absent
        // optional properties before publishing them to the binary chunk writer.
        if (child === undefined && !array) {
          delete (item as Record<string, unknown>)[key];
          continue;
        }
        if (count++) compact++;
        extra += 3 + 2 * depth;
        if (!array) { compact += 3 + byteSize(key, "json"); extra++; }
        visit(child ?? null, depth + 1);
      }
      if (count) extra += 1 + 2 * depth;
    }
  }
  visit(value, depth);
  return [compact, compact + extra];
}

/** Reproduce the native mapper's HTML shell and the parser's implicit table
 * bodies and adjacent text coalescing. Validation runs on this private tree. */
export function nativeTree(input: ContentTreeInput, limits: DocumentReadLimits): { tree: Tree.Document; raw: number; normalized: number } {
  const { append, sizes } = nativeTreeWriter(limits);
  const tree = dom.createDocument(), metadata = input.metadata as { locale?: string; title?: string };
  dom.setDocumentType(tree, "html", "", "");
  if (typeof input.root === "string") invalid("Invalid HTML node.");
  const head: ContentTreeNode[] = [{ tag: "meta", attrs: { charset: "utf-8" }, children: [] }];
  if (input.manifest.kind === "presentation" && metadata.title)
    head.push({ tag: "title", attrs: {}, children: [metadata.title] });
  for (const href of input.manifest.styles) head.push({ tag: "link", attrs: { rel: "stylesheet", href }, children: [] });
  append(tree, { tag: "html", attrs: metadata.locale ? { lang: metadata.locale } : {}, children: [
    { tag: "head", attrs: {}, children: head }, { tag: "body", attrs: {}, children: [input.root] },
  ] }, 1);
  return { tree, raw: 15 + sizes.raw, normalized: 15 + sizes.normalized };
}

export function nativeTreeWriter(limits: DocumentReadLimits) {
  const sizes = { raw: 0, normalized: 0 };
  let count = 0;
  function append(parent: Tree.ParentNode, node: ContentTreeNode, depth: number, implied = false): Tree.Element {
    if (!node || typeof node !== "object" || Array.isArray(node) || typeof node.tag !== "string" ||
        !node.attrs || typeof node.attrs !== "object" || Array.isArray(node.attrs) || !Array.isArray(node.children))
      invalid("Invalid HTML node.");
    checkLimit(++count, limits.maxNodes, "maxNodes", "HTML");
    checkLimit(depth, limits.maxDepth, "maxDepth", "HTML");
    const { tag, attrs, children } = node;
    const empty = tag === "img" || tag === "br" || tag === "meta" || tag === "link";
    if (empty && children.length) invalid("Void HTML elements cannot have children.");
    const size = empty ? tag.length + 2 : tag.length * 2 + 5;
    if (!implied) sizes.raw += size;
    sizes.normalized += size;
    const element = dom.createElement(tag, html.NS.HTML, []);
    dom.appendChild(parent, element);
    for (const name in attrs) if (Object.hasOwn(attrs, name)) {
      const value = attrs[name]!;
      if (typeof value !== "string") invalid("Invalid HTML attribute.");
      sizes.raw += name.length + 4 + byteSize(value, "html");
      sizes.normalized += name.length + 4 + byteSize(value, "attribute");
      element.attrs.push({ name, value });
    }
    let body: Tree.Element | undefined;
    for (const child of children) {
      if (typeof child === "string") {
        if (!child) continue;
        sizes.raw += byteSize(child, "html");
        sizes.normalized += byteSize(child, "text");
        const target = body ?? element;
        if (target.childNodes.at(-1)?.nodeName !== "#text") checkLimit(++count, limits.maxNodes, "maxNodes", "HTML");
        dom.insertText(target, child);
      } else if (!child || typeof child !== "object") {
        invalid("Invalid HTML node.");
      } else if (tag === "table" && child.tag === "tr") {
        body ??= append(element, { tag: "tbody", attrs: {}, children: [] }, depth + 1, true);
        append(body, child, depth + 2);
      } else {
        body = undefined;
        append(element, child, depth + 1);
      }
    }
    return element;
  }
  return { append, sizes };
}
