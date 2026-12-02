import { toOwnedTransferBytes } from "./byte-transfer.js";

export function downloadBytes(bytes: Uint8Array, name: string, mimeType: string): void {
  const owned = toOwnedTransferBytes(bytes);
  const url = URL.createObjectURL(new Blob([owned], { type: mimeType }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = name;
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 0);
}
