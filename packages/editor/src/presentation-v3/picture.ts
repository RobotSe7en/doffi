import { DocumentError } from "@doffi/core";
import type { PresentationGeometry, SlideNodeView } from "@doffi/core";

export function pictureMimeType(file: File): string {
  const extension = /\.(png|jpe?g|webp)$/i.exec(file.name)?.[1]?.toLowerCase();
  if (!extension) throw new DocumentError("InvalidOperation", "Images must be PNG, JPEG or WebP.");
  return extension === "jpg" || extension === "jpeg" ? "image/jpeg" : "image/" + extension;
}

type Crop = Record<"left" | "top" | "right" | "bottom", number>;
export function pictureCrop(node: SlideNodeView): Crop {
  const side = (key: string) => Number(node.attributes["data-office-crop-" + key] ?? 0);
  return { left: side("left"), right: side("right"), top: side("top"), bottom: side("bottom") };
}

/** Crop handles move the boundary while the underlying bitmap stays put.
 * Input and output geometry both use the object's parent coordinate system. */
export function croppedPicture(
  original: PresentationGeometry,
  next: PresentationGeometry,
  crop: Crop,
): PresentationGeometry & { crop: Crop } {
  const axis = (origin: number, size: number, from: number, to: number, offset: number, length: number) => {
    const extent = size / (1 - from - to), start = origin - extent * from;
    const left = Math.max(0, (offset - start) / extent);
    const right = Math.max(0, 1 - (offset + length - start) / extent);
    return { start: start + extent * left, size: extent * (1 - left - right), from: left, to: right };
  };
  const x = axis(original.x, original.width, original.flipH ? crop.right : crop.left,
    original.flipH ? crop.left : crop.right, next.x, next.width);
  const y = axis(original.y, original.height, original.flipV ? crop.bottom : crop.top,
    original.flipV ? crop.top : crop.bottom, next.y, next.height);
  return { ...next, x: x.start, y: y.start, width: x.size, height: y.size, crop: {
    left: original.flipH ? x.to : x.from, right: original.flipH ? x.from : x.to,
    top: original.flipV ? y.to : y.from, bottom: original.flipV ? y.from : y.to,
  } };
}
