import { parse } from "parse5";
import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import { DocumentError } from "@doffi/core";
import { walkContentDocumentTree } from "@doffi/core/internal";
import type { DocumentReadLimits } from "@doffi/core";
import type { ContentDocumentModel, ContentTreeVisitor } from "@doffi/core/internal";

export interface SourceElement {
  readonly tag: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly children: SourceNode[];
  readonly parent: SourceElement | undefined;
  readonly from: number;
  to: number;
}
export interface SourceText { readonly text: string; readonly parent: SourceElement; readonly from: number; readonly to: number }
export type SourceNode = SourceElement | SourceText;
export interface SourceTree {
  readonly document: SourceElement;
  readonly root: SourceElement;
  readonly byId: ReadonlyMap<string, SourceElement>;
  readonly elements: readonly SourceElement[];
}
export const element = (node: SourceNode): node is SourceElement => "tag" in node;
export const children = (node: SourceElement, tag?: string): SourceElement[] => node.children.filter(element).filter((child) => !tag || child.tag === tag);
export function contains(parent: SourceElement, child: SourceNode): boolean {
  for (let current: SourceNode | undefined = child; current; current = current.parent) if (current === parent) return true;
  return false;
}
export function sourceText(node: SourceNode): string {
  if (!element(node)) return node.text;
  if (node.tag === "br") return "\n"; if (node.tag === "img") return "\ufffc";
  return node.children.map(sourceText).join("");
}

type SourceKind = "document" | "presentation" | "workbook-content";

function buildSource(limits: DocumentReadLimits, kind: SourceKind, walk: (visitor: ContentTreeVisitor) => void): SourceTree {
  const byId = new Map<string, SourceElement>(), elements: SourceElement[] = [];
  let parent: SourceElement | undefined, depth = 0, offset = 0, count = 0;
  function check() {
    if (++count > limits.maxNodes || depth > limits.maxDepth)
      throw new DocumentError("ResourceLimitExceeded", "Office source tree exceeds its budget.");
  }
  walk({
    enter(tag, attrs) {
      check();
      const result: SourceElement = { tag, attrs, children: [], parent, from: offset, to: offset };
      elements.push(result);
      parent?.children.push(result);
      if (attrs["data-node-id"]) byId.set(attrs["data-node-id"], result);
      if (tag === "br" || tag === "img") offset++;
      parent = result;
      depth++;
    },
    text(text) {
      check();
      if (parent) parent.children.push({ text, parent, from: offset, to: offset += text.length });
    },
    other: check,
    leave() {
      depth--;
      parent!.to = offset;
      parent = parent!.parent;
    },
  });
  const root = elements.find(node => node.attrs["data-office-kind"] === kind && node.parent?.tag === "body");
  if (!root) throw new DocumentError("UnsupportedFormat", "The native exporter requires the matching Office source kind.");
  return { document: elements[0]!, root, byId, elements };
}

function walkSource(html: string, visitor: ContentTreeVisitor): void {
  function visit(node: Tree.Node): void {
    if ("childNodes" in node) {
      visitor.enter("tagName" in node ? node.tagName : "#document",
        "attrs" in node ? Object.fromEntries(node.attrs.map(attr => [attr.name, attr.value])) : {});
      for (const child of node.childNodes) visit(child);
      visitor.leave();
    } else if ("value" in node) visitor.text(node.value);
    else visitor.other();
  }
  visit(parse(html));
}

export function parseSource(html: string, limits: DocumentReadLimits, kind: SourceKind = "document"): SourceTree {
  return buildSource(limits, kind, visitor => walkSource(html, visitor));
}

export function sourceTreeFromModel(model: ContentDocumentModel, limits: DocumentReadLimits, kind: SourceKind = "document"): SourceTree {
  return buildSource(limits, kind, visitor => {
    if (!walkContentDocumentTree(model, visitor)) walkSource(model.snapshot().html, visitor);
  });
}

/** Prefer individual resources. Each exporter decides which parts are required. */
export function sourceAssets(model: ContentDocumentModel): Pick<ReadonlyMap<string, Uint8Array>, "get"> {
  if (!model.getAsset) return model.serialize();
  const cache = new Map<string, Uint8Array>();
  return {
    get(path) {
      let bytes = cache.get(path);
      if (!bytes) {
        bytes = model.getAsset?.(path);
        if (bytes) cache.set(path, bytes);
      }
      return bytes;
    },
  };
}
