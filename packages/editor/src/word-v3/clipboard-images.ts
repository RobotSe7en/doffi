import { DocumentError, readChunkImageDimensions, type WordClipboardImage } from "@doffi/core";

export const clipboardRasterTypes: readonly string[] = ["image/png", "image/jpeg", "image/webp"];
const maxBytes = 16 * 1024 * 1024;
function overBudget(): never {
  throw new DocumentError("ResourceLimitExceeded", "粘贴图片总大小超过 16 MiB。");
}
function raster(bytes: Uint8Array, mimeType: string): WordClipboardImage {
  const size = readChunkImageDimensions(bytes, mimeType);
  if (!size) throw new DocumentError("InvalidDocument", "无法读取剪贴板图片尺寸。");
  return { bytes, mimeType, ...size };
}
export async function clipboardRasters(files: readonly Blob[]): Promise<readonly WordClipboardImage[]> {
  const images = files.filter((file) => clipboardRasterTypes.includes(file.type));
  if (images.reduce((total, file) => total + file.size, 0) > maxBytes) overBudget();
  const results: WordClipboardImage[] = [];
  for (const image of images) results.push(raster(new Uint8Array(await image.arrayBuffer()), image.type));
  return results;
}
/** Only clipboard-supplied bytes carry authority. A foreign URL may name an
 * accompanying clipboard raster, but is never resolved or fetched. */
export function htmlClipboardImage(
  node: HTMLElement,
  fallback: () => WordClipboardImage | undefined,
): WordClipboardImage | undefined {
  const source = node.getAttribute("src") ?? "";
  const match = /^data:(image\/(?:png|jpeg|webp));base64,/i.exec(source);
  let image: WordClipboardImage | undefined;
  if (match) {
    const payload = source.slice(match[0].length).replace(/[\t\r\n ]/g, "");
    if (payload.length > Math.ceil(maxBytes / 3) * 4) overBudget();
    const bytes = Uint8Array.from(atob(payload), (c) => c.charCodeAt(0));
    image = raster(bytes, match[1]!.toLowerCase());
  } else if (!/^data:/i.test(source)) image = fallback();
  if (!image) return;
  const dimension = (key: "width" | "height") => {
    const value = node.style[key] || node.getAttribute(key) || "";
    if (!/^\d+(?:\.\d+)?(?:px|pt)?$/i.test(value)) return;
    const n = parseFloat(value) * (/pt$/i.test(value) ? 4 / 3 : 1);
    return Number.isFinite(n) && n > 0 ? n : undefined;
  };
  const width = dimension("width"),
    height = dimension("height");
  return {
    ...image,
    alt: node.getAttribute("alt") ?? "",
    width: width ?? (height ? (height * image.width) / image.height : image.width),
    height: height ?? (width ? (width * image.height) / image.width : image.height),
  };
}
