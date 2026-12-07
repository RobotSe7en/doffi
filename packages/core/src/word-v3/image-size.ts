import { DocumentError } from "../errors.js";
/** Raster headers only; no decoder, DOM, hashing or platform image API. */
export function wordImageSize(bytes: Uint8Array, mimeType: string): {
  width: number;
  height: number;
} | undefined {
  if (!["image/png", "image/jpeg", "image/webp"].includes(mimeType))
    throw new DocumentError("UnsupportedFeature", "Editable Word images support PNG, JPEG and WebP.");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let width = 0, height = 0;
  if (mimeType === "image/png" && bytes.length >= 24) {
    width = view.getUint32(16);
    height = view.getUint32(20);
  }
  else if (mimeType === "image/jpeg" && bytes.length >= 4 && bytes[0] === 255 && bytes[1] === 216) {
    let offset = 2;
    while (offset + 4 < bytes.length) {
      if (bytes[offset++] !== 255)
        break;
      while (bytes[offset] === 255)
        offset++;
      const marker = bytes[offset++]!;
      if (marker === 217 || marker === 218 || offset + 2 > bytes.length)
        break;
      const length = view.getUint16(offset);
      if (length < 2 || offset + length > bytes.length)
        break;
      if (marker >= 192 && marker <= 207 && ![196, 200, 204].includes(marker) && length >= 8) {
        height = view.getUint16(offset + 3);
        width = view.getUint16(offset + 5);
        break;
      }
      offset += length;
    }
  }
  else if (mimeType === "image/webp" && bytes.length >= 16) {
    const kind = String.fromCharCode(...bytes.subarray(12, 16));
    if (kind === "VP8X" && bytes.length >= 30) {
      width = 1 + bytes[24]! + (bytes[25]! << 8) + (bytes[26]! << 16);
      height = 1 + bytes[27]! + (bytes[28]! << 8) + (bytes[29]! << 16);
    }
    else if (kind === "VP8 " && bytes.length >= 30) {
      width = view.getUint16(26, true) & 16383;
      height = view.getUint16(28, true) & 16383;
    }
    else if (kind === "VP8L" && bytes.length >= 25) {
      width = 1 + (bytes[21]! | ((bytes[22]! & 63) << 8));
      height = 1 + ((bytes[22]! >> 6) | (bytes[23]! << 2) | ((bytes[24]! & 15) << 10));
    }
  }
  return width > 0 && height > 0 ? { width, height } : undefined;
}
