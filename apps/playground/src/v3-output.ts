import { decodeChunkManifest, DocumentError } from "@doffi/core";
import type { ChunkPackageStore } from "@doffi/core";
import { downloadBytes } from "./download.js";
const MAX_MESSAGE_BYTES = 64 * 1024 * 1024;
const base64 = (bytes: Uint8Array): string => { let text = ""; for (let at = 0; at < bytes.length; at += 8192) text += String.fromCharCode(...bytes.subarray(at, at + 8192)); return btoa(text); };
function overBudget(): never { throw new DocumentError("ResourceLimitExceeded", "输出请求超过 64 MiB 字节预算。"); }
/** Hosts may pre-open a window before awaiting draft commits. */
export async function renderV3Output(store: ChunkPackageStore, name: string, format: "pdf" | "png", print = false, preopenedWindow?: Window | null): Promise<void> {
  const popup = print ? preopenedWindow === undefined ? window.open("", "_blank") : preopenedWindow : undefined;
  if (print && !popup) throw new Error("请允许弹出打印窗口。");
  const ownerWindow = typeof window === "undefined" ? undefined : window;
  let outputUrl: string | undefined, cleanupTimer: number | undefined;
  const cleanup = (): void => { if (cleanupTimer !== undefined) ownerWindow?.clearInterval(cleanupTimer); cleanupTimer = undefined; ownerWindow?.removeEventListener("pagehide", cleanup); if (outputUrl) URL.revokeObjectURL(outputUrl); outputUrl = undefined; };
  try {
    if (popup) popup.document.body.textContent = "正在准备打印文件…";
    const manifestBytes = await store.readManifest(), manifest = decodeChunkManifest(manifestBytes), styles = await store.readStyles();
    let base64Bytes = Math.ceil(manifestBytes.byteLength / 3) * 4;
    // Reject large declared assets before allocating or reading their bytes.
    for (const ref of Object.values(manifest.assetIndex)) { base64Bytes += Math.ceil(ref.byteLength / 3) * 4; if (base64Bytes > MAX_MESSAGE_BYTES) overBudget(); }
    const chunks: { chunkId: string; snapshotBase64?: string; opLogBase64?: string }[] = [];
    for (const chunkId of Object.keys(manifest.chunkIndex)) {
      const chunk = await store.readChunk(chunkId);
      for (const bytes of [chunk.snapshot, chunk.opLog]) if (bytes) { base64Bytes += Math.ceil(bytes.byteLength / 3) * 4; if (base64Bytes > MAX_MESSAGE_BYTES) overBudget(); }
      chunks.push({ chunkId, ...(chunk.snapshot ? { snapshotBase64: base64(chunk.snapshot) } : {}), ...(chunk.opLog ? { opLogBase64: base64(chunk.opLog) } : {}) });
    }
    const assets = [];
    for (const [sha256, ref] of Object.entries(manifest.assetIndex)) {
      const bytes = await store.readRange(sha256, 0, ref.byteLength);
      if (bytes.byteLength !== ref.byteLength) throw new DocumentError("InvalidDocument", "输出资源字节数与授权清单不一致。");
      assets.push({ sha256, mimeType: ref.mimeType, bytesBase64: base64(bytes) });
    }
    const request = { format, ...(format === "png" ? { pageIndex: 0 } : {}), envelope: { format: "doffi-chunked-envelope", version: 1, manifestBase64: base64(manifestBytes), ...styles, chunks, assets } };
    // JSON is charged by UTF-8 bytes, including names, CSS and escaped content.
    const body = JSON.stringify(request); if (body.length > MAX_MESSAGE_BYTES || (body.length * 3 > MAX_MESSAGE_BYTES && new TextEncoder().encode(body).byteLength > MAX_MESSAGE_BYTES)) overBudget();
    const response = await fetch("/__doffi/convert", { method: "POST", headers: { "Content-Type": "application/json", "X-Doffi-Dev": "1" }, body });
    const result = await response.json();
    if (!response.ok || !result.ok) throw new Error(result.error?.message ?? "输出失败。");
    const bytes = Uint8Array.from(atob(result.output.bytesBase64), c => c.charCodeAt(0));
    if (popup) {
      if (popup.closed) return;
      outputUrl = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
      popup.location.href = outputUrl;
      // The initial document unloads when the PDF opens; the owning window
      // retains cleanup until the preview really closes, even across origins.
      ownerWindow?.addEventListener("pagehide", cleanup, { once: true });
      cleanupTimer = ownerWindow?.setInterval(() => { if (popup.closed) cleanup(); }, 500);
    }
    else downloadBytes(bytes, name.replace(/\.[^.]+$/, "") + "." + format, result.output.mimeType);
  } catch (error) { cleanup(); popup?.close(); throw error; }
}
