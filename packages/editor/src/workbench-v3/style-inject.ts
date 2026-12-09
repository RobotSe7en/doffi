const roots = new WeakMap<Node, Map<string, HTMLStyleElement>>();
export function ensureWorkbenchStyle(target: HTMLElement | Document | ShadowRoot | null | undefined, styleId: string, css: string): void {
  const doc = target?.nodeType === 9 ? target as Document : target?.ownerDocument ?? (typeof document === "undefined" ? undefined : document);
  if (!doc) return;
  const candidate = target?.getRootNode(), root = candidate?.nodeType === 11 && "host" in candidate ? candidate as ShadowRoot : doc;
  let styles = roots.get(root); if (!styles) { styles = new Map(); roots.set(root, styles); }
  if (styles.get(styleId)?.isConnected) return;
  const parent = root === doc ? doc.head : root;
  if (!parent) return;
  const existing = Array.from(parent.querySelectorAll<HTMLStyleElement>("style[data-doffi-style]")).find(style => style.dataset.doffiStyle === styleId);
  const style = existing ?? doc.createElement("style"); style.dataset.doffiStyle = styleId; style.textContent = css;
  if (!existing) parent.append(style); styles.set(styleId, style);
}
