import { DocumentError } from "@doffi/core";
import { decorateDrawingLists } from "../drawing/lists.js";
export { decorateDrawingLists } from "../drawing/lists.js";

/** Native group scaling changes object rectangles; it does not mirror glyphs
 * or rewrite their point sizes. Resolve the cumulative linear view transform. */
export function textTransform(
  node: HTMLElement,
  rect: { x: number; y: number; width: number; height: number },
): string {
  const view = node.ownerDocument.defaultView!;
  let matrix = new view.DOMMatrix(),
    flipH = false;
  for (
    let current: HTMLElement | null = node;
    current && current.dataset.officeKind !== "slide";
    current = current.parentElement
  ) {
    const transform = view.getComputedStyle(current).transform;
    if (transform !== "none") matrix = new view.DOMMatrix(transform).multiply(matrix);
    if (current.dataset.officeFlipH === "true") flipH = !flipH;
  }
  const scaleX = Math.hypot(matrix.a, matrix.b),
    scaleY = Math.hypot(matrix.c, matrix.d);
  if (!scaleX || !scaleY)
    throw new DocumentError("InvalidDocument", "A text instance has a singular group transform.");
  const angle = Math.atan2(matrix.b * (flipH ? -1 : 1), matrix.a * (flipH ? -1 : 1));
  const rotation = new view.DOMMatrix([
    Math.cos(angle),
    Math.sin(angle),
    -Math.sin(angle),
    Math.cos(angle),
    0,
    0,
  ]);
  matrix.e = 0;
  matrix.f = 0;
  const local = matrix.inverse().multiply(rotation),
    width = rect.width * scaleX,
    height = rect.height * scaleY;
  return `left:${rect.x + (rect.width - width) / 2}pt;top:${rect.y + (rect.height - height) / 2}pt;width:${width}pt;height:${height}pt;transform-origin:50% 50%;transform:matrix(${local.a},${local.b},${local.c},${local.d},0,0)`;
}

export function decorateLists(root: HTMLElement, account: (n: number) => void): void {
  for (const box of root.querySelectorAll<HTMLElement>(".sdk-ppt-text,.sdk-ppt-rich-story")) {
    decorateDrawingLists(box, account);
  }
}
