import type { ContentDocumentModel } from "../runtime.js";
import { copyContentAsset } from "./assets.js";
import type { DocumentState } from "./state.js";
import { materializeDocumentFiles } from "./state.js";

const sources = new WeakMap<ContentDocumentModel, () => DocumentState>();

export function registerContentSource(model: ContentDocumentModel, source: () => DocumentState): void {
  sources.set(model, source);
}

export function contentSource(model: ContentDocumentModel): DocumentState | undefined {
  return sources.get(model)?.();
}

export function contentModel(source: DocumentState): ContentDocumentModel {
  const model = Object.freeze<ContentDocumentModel>({
    kind: source.snapshot.manifest.kind,
    snapshot: () => source.snapshot,
    getNode: id => source.html.getNode(id),
    getAsset: (path, maxBytes = source.limits.maxFileBytes) =>
      copyContentAsset(source.files, source.snapshot.manifest.assets, path, maxBytes),
    serialize: () => new Map([...materializeDocumentFiles(source)].map(([path, bytes]) => [path, new Uint8Array(bytes)])),
  });
  registerContentSource(model, () => source);
  return model;
}

export interface ContentTreeVisitor {
  enter(tag: string, attributes: Readonly<Record<string, string>>): void;
  text(value: string): void;
  other(): void;
  leave(): void;
}

/** Emits strings and detached attributes only. False requests the host-model fallback. */
export function walkContentDocumentTree(model: ContentDocumentModel, visitor: ContentTreeVisitor): boolean {
  const tree = contentSource(model)?.html.readTree?.();
  if (!tree) return false;
  function visit(node: import("parse5").DefaultTreeAdapterTypes.Node): void {
    if ("childNodes" in node) {
      const attrs: Record<string, string> = {};
      if ("attrs" in node) for (const attr of node.attrs) attrs[attr.name] = attr.value;
      visitor.enter("tagName" in node ? node.tagName : "#document", attrs);
      for (const child of node.childNodes) visit(child);
      visitor.leave();
    } else if ("value" in node) visitor.text(node.value);
    else visitor.other();
  }
  visit(tree);
  return true;
}
