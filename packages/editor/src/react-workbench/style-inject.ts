import { useEffect, useLayoutEffect } from "react";
import type { RefObject } from "react";
const roots = new WeakMap<Node, Map<string, HTMLStyleElement>>();
export function ensureWorkbenchStyle(
  target: Element,
  id: string,
  css: string,
): void {
  const doc = target.ownerDocument,
    candidate = target.getRootNode();
  const root =
    candidate.nodeType === 11 && "host" in candidate
      ? (candidate as ShadowRoot)
      : doc;
  let styles = roots.get(root);
  if (!styles) {
    styles = new Map();
    roots.set(root, styles);
  }
  if (styles.get(id)?.isConnected) return;
  const parent = root === doc ? doc.head : root;
  if (!parent) return;
  const existing = Array.from(
    parent.querySelectorAll<HTMLStyleElement>("style[data-doffi-style]"),
  ).find((style) => style.dataset.doffiStyle === id);
  const style = existing ?? doc.createElement("style");
  style.dataset.doffiStyle = id;
  style.textContent = css;
  if (!existing) parent.append(style);
  styles.set(id, style);
}
const useIsomorphicLayoutEffect =
  typeof document !== "undefined" ? useLayoutEffect : useEffect;
export function useWorkbenchStyle(
  ref: RefObject<HTMLElement | null>,
  id: string,
  css: string,
): void {
  useIsomorphicLayoutEffect(() => {
    if (ref.current) ensureWorkbenchStyle(ref.current, id, css);
  });
}
