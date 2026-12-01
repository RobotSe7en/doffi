import { useLayoutEffect } from "react";
import type { RefObject } from "react";

const injectedByRoot = new WeakMap<Node, Set<string>>();

/** Inject a named stylesheet at most once per Document or ShadowRoot. */
export function ensureOfficeStyle(
  target: HTMLElement | null,
  styleId: string,
  css: string,
): void {
  const doc = target?.ownerDocument ?? (typeof document !== "undefined" ? document : undefined);
  if (!doc) return;
  const rootNode = target?.getRootNode?.();
  const isShadow = typeof ShadowRoot !== "undefined" && rootNode instanceof ShadowRoot;
  const container: Node = isShadow ? rootNode : doc;
  let seen = injectedByRoot.get(container);
  if (seen?.has(styleId)) return;
  const selector = `style[data-doffi-style="${styleId}"]`;
  const existing = isShadow ? rootNode.querySelector(selector) : doc.head?.querySelector(selector);
  if (!existing) {
    const style = doc.createElement("style");
    style.setAttribute("data-doffi-style", styleId);
    style.textContent = css;
    if (isShadow) rootNode.prepend(style);
    else doc.head?.append(style);
  }
  if (!seen) {
    seen = new Set<string>();
    injectedByRoot.set(container, seen);
  }
  seen.add(styleId);
}

export function useOfficeStyle(
  ref: RefObject<HTMLElement | null>,
  styleId: string,
  css: string,
): void {
  useLayoutEffect(() => {
    ensureOfficeStyle(ref.current, styleId, css);
  }, [ref, styleId, css]);
}
