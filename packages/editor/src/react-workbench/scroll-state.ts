/** Distinguish a new scroll from a queued notification for movement completed before opening. */
export function captureWorkbenchScroll(
  anchor: HTMLElement,
): (event: Event) => boolean {
  const document = anchor.ownerDocument,
    view = document.defaultView!;
  const positions = new Map<EventTarget, readonly [number, number]>();
  positions.set(document, [view.scrollX, view.scrollY]);
  let node: HTMLElement | null = anchor;
  while (node) {
    positions.set(node, [node.scrollLeft, node.scrollTop]);
    const root = node.getRootNode() as Document | ShadowRoot;
    node =
      node.parentElement ??
      ("host" in root ? (root.host as HTMLElement) : null);
  }
  const box = anchor.getBoundingClientRect();
  return (event) => {
    if (!event.isTrusted) return true;
    const prior = event.target && positions.get(event.target);
    // A sibling document viewport can scroll while the toolbar remains fixed.
    if (!prior) return true;
    const target = event.target as HTMLElement | Document;
    const left =
      target === document ? view.scrollX : (target as HTMLElement).scrollLeft;
    const top =
      target === document ? view.scrollY : (target as HTMLElement).scrollTop;
    const current = anchor.getBoundingClientRect();
    return (
      left !== prior[0] ||
      top !== prior[1] ||
      current.left !== box.left ||
      current.top !== box.top ||
      current.width !== box.width ||
      current.height !== box.height
    );
  };
}
