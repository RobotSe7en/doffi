import { useLayoutEffect } from "react";
import type { RefObject } from "react";

const injectedByRoot = new WeakMap<Node, Map<string, HTMLStyleElement>>();

/** Inject a named stylesheet at most once per connected Document or ShadowRoot. */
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
  const cached = seen?.get(styleId);
  if (cached?.isConnected) return;
  const selector = `style[data-doffi-style="${styleId}"]`;
  const existing = (isShadow ? rootNode : doc.head)?.querySelector<HTMLStyleElement>(selector);
  let styleElement: HTMLStyleElement;
  if (existing) {
    styleElement = existing;
  } else {
    const parent = isShadow ? rootNode : doc.head;
    if (!parent) return;
    styleElement = doc.createElement("style");
    styleElement.setAttribute("data-doffi-style", styleId);
    styleElement.textContent = css;
    if (isShadow) rootNode.prepend(styleElement);
    else parent.append(styleElement);
  }
  if (!seen) {
    seen = new Map<string, HTMLStyleElement>();
    injectedByRoot.set(container, seen);
  }
  seen.set(styleId, styleElement);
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
