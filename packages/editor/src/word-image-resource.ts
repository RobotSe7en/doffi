import { DocumentError, createOpaqueId, assetDigest } from "@doffi/core";
import type { TransactionPrepareOptions } from "@doffi/core";
export async function wordImageResource(
  _document: Document,
  file: File,
): Promise<{
  path: string;
  width: number;
  height: number;
  options: TransactionPrepareOptions;
}> {
  if (file.size > 64 * 1024 * 1024)
    throw new DocumentError("ResourceLimitExceeded", "图片超过 64 MiB。");
  const bytes = new Uint8Array(await file.arrayBuffer()),
    sha256 = assetDigest(bytes),
    mime =
      file.type ||
      (/\.jpe?g$/i.test(file.name)
        ? "image/jpeg"
        : /\.webp$/i.test(file.name)
          ? "image/webp"
          : "image/png"),
    ext = mime === "image/jpeg" ? "jpg" : mime === "image/webp" ? "webp" : "png",
    path = "assets/" + createOpaqueId() + "." + ext;
  let bitmap: ImageBitmap;
  try {
    bitmap = await createImageBitmap(file);
  } catch {
    throw new DocumentError("InvalidOperation", "无法解码所选图片，请确认图片文件格式有效。");
  }
  const width = Math.min(360, bitmap.width * 0.75),
    height = (width * bitmap.height) / bitmap.width;
  bitmap.close();
  return {
    path,
    width,
    height,
    options: { assets: [{ descriptor: { path, mimeType: mime, sha256 }, bytes }] },
  };
}
