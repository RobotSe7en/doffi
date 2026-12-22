import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError, SourceStyleResolver } from "@doffi/core";
import type { SourceStyleNode } from "@doffi/core";
import type { LayoutSource } from "./layout-source.js";

const decorationKeys = [
  "text-decoration",
  "text-decoration-line",
  "text-decoration-style",
  "text-decoration-color",
  "--office-font-decoration-reset",
] as const;
const compiled = new WeakMap<Document | ShadowRoot, { readonly css: readonly string[]; readonly resolver: SourceStyleResolver }>();
export function createSourceStyleResolver(
  document: Document,
  revisionIds: ReadonlySet<string> = new Set(),
  root: Document | ShadowRoot = document,
): SourceStyleResolver {
  const scope = root.nodeType === 9 ? document.head : root;
  const sheets = [
      ...scope.querySelectorAll<HTMLStyleElement>(
        "style[data-office-source-styles],style[data-sdk-source-styles]",
      ),
    ];
  if (!sheets.length && root !== document)
    return createSourceStyleResolver(document, revisionIds);
  if (!sheets.length)
    throw new DocumentError("InvalidOperation", "Text styles require their owning source styles.");
  const defaultFont = scope.querySelector<HTMLStyleElement>("style[data-sdk-word-frame-font]");
  if (defaultFont) sheets.unshift(defaultFont);
  const css = sheets.map((sheet) => sheet.textContent ?? "");
  const previous = compiled.get(root);
  if (previous?.css.length === css.length && previous.css.every((text, index) => text === css[index]))
    return previous.resolver.fork(revisionIds);
  // These styles have already passed their package/surface admission budgets.
  // Bound this second, mask-only parse by those captured input strings, rather
  // than imposing a smaller package limit on a host's admitted source.
  const units = css.reduce((total, text) => total + text.length, 0),
    resolver = new SourceStyleResolver(
      css,
      {
        ...DEFAULT_DOCUMENT_READ_LIMITS,
        maxFiles: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxFiles, sheets.length),
        maxCssNodes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxCssNodes, units * 2),
        maxDepth: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxDepth, units),
        maxFileBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxFileBytes, units * 4),
        maxPackageBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxPackageBytes, units * 4),
      },
      revisionIds,
    );
  compiled.set(root, { css, resolver });
  return resolver;
}
const modelStylesCache = new WeakMap<
  readonly { readonly path: string; readonly css: string }[],
  SourceStyleResolver
>();
/** Reuse compiled source stylesheets across compositors sharing the same model styles. */
export function createModelSourceStyleResolver(model: LayoutSource): SourceStyleResolver {
  const styles = model.snapshot().styles;
  let resolver = modelStylesCache.get(styles);
  if (!resolver) {
    resolver = new SourceStyleResolver(
      styles.map((sheet) => sheet.css),
      DEFAULT_DOCUMENT_READ_LIMITS,
    );
    modelStylesCache.set(styles, resolver);
  }
  return resolver.fork();
}
/** Memoize source node ancestry so SourceStyleResolver hits its WeakMap cache. */
export function createModelNodeProjector(
  model: LayoutSource,
): (id: string) => SourceStyleNode {
  const projected = new Map<string, SourceStyleNode>();
  const project = (id: string): SourceStyleNode => {
    let result = projected.get(id);
    if (result) return result;
    const node = model.getNode(id)!;
    result = {
      tag: node.tagName,
      attrs: node.attributes,
      parent: node.parentNodeId ? project(node.parentNodeId) : undefined,
    };
    projected.set(id, result);
    return result;
  };
  return project;
}
export function sourceStyleProjection(
  element: HTMLElement,
  includeFontValues = false,
  cache?: WeakMap<HTMLElement, SourceStyleNode>,
): SourceStyleNode {
  const cached = cache?.get(element);
  if (cached) return cached;
  let parent: SourceStyleNode | undefined;
  const ancestors: HTMLElement[] = [];
  for (let current: HTMLElement | null = element; current; current = current.parentElement) {
    const hit = cache?.get(current);
    if (hit) {
      parent = hit;
      break;
    }
    ancestors.push(current);
  }
  for (let i = ancestors.length - 1; i >= 0; i--) {
    const current = ancestors[i]!;
    const attrs: Record<string, string> = {};
    for (const attribute of current.attributes) {
      if (attribute.name !== "style") attrs[attribute.name] = attribute.value;
    }
    // Exclude private layout positioning. Role queries inspect decoration
    // presence; full text queries also retain inline color, size and variables.
    const styleParts: string[] = [];
    const appendProp = (name: string): void => {
      const value = current.style.getPropertyValue(name);
      if (value) {
        styleParts.push(
          name + ":" + value + (current.style.getPropertyPriority(name) ? "!important" : ""),
        );
      }
    };
    for (const name of decorationKeys) appendProp(name);
    if (includeFontValues) {
      appendProp("color");
      appendProp("font-size");
      for (const name of current.style) {
        if (name.startsWith("--") && name !== "--office-font-decoration-reset") appendProp(name);
      }
    }
    attrs.style = styleParts.join(";");
    parent = { tag: current.localName, attrs, parent };
    cache?.set(current, parent);
  }
  return parent!;
}

/** Per-pass memoized DOM-to-SourceStyleNode projector so SourceStyleResolver hits its WeakMap cache. */
export function createDomStyleProjector(
  includeFontValues = false,
): (element: HTMLElement) => SourceStyleNode {
  const cache = new WeakMap<HTMLElement, SourceStyleNode>();
  return (element) => sourceStyleProjection(element, includeFontValues, cache);
}
