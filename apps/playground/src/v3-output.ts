import { decodeChunkManifest } from "@doffi/core";
import type { ChunkPackageStore } from "@doffi/core";
import { downloadBytes } from "./download.js";
const base64 = (bytes: Uint8Array): string => { let text = ""; for (let at = 0; at < bytes.length; at += 8192) text += String.fromCharCode(...bytes.subarray(at, at + 8192)); return btoa(text); };
export async function renderV3Output(store: ChunkPackageStore, name: string, format: "pdf" | "png", print = false): Promise<void> {
  const popup = print ? window.open("", "_blank") : undefined;
  if (print && !popup) throw new Error("请允许弹出打印窗口。");
  if (popup) popup.document.body.textContent = "正在准备打印文件…";
  try {
    const manifestBytes = await store.readManifest(), manifest = decodeChunkManifest(manifestBytes), styles = await store.readStyles();
    const chunks = await Promise.all(Object.keys(manifest.chunkIndex).map(async chunkId => { const chunk = await store.readChunk(chunkId); return { chunkId, ...(chunk.snapshot ? {snapshotBase64:base64(chunk.snapshot)} : {}), ...(chunk.opLog ? {opLogBase64:base64(chunk.opLog)} : {}) }; }));
    const assets = await Promise.all(Object.entries(manifest.assetIndex).map(async ([sha256, ref]) => ({sha256, mimeType:ref.mimeType, bytesBase64:base64(await store.readRange(sha256, 0, ref.byteLength))})));
    const response = await fetch("/__doffi/convert", {method:"POST", headers:{"Content-Type":"application/json", "X-Doffi-Dev":"1"}, body:JSON.stringify({format, ...(format === "png" ? {pageIndex:0} : {}), envelope:{format:"doffi-chunked-envelope",version:1,manifestBase64:base64(manifestBytes),...styles,chunks,assets}})});
    const result = await response.json();
    if (!response.ok || !result.ok) throw new Error(result.error?.message ?? "输出失败。");
    const bytes = Uint8Array.from(atob(result.output.bytesBase64), c => c.charCodeAt(0));
    if (popup) { const url = URL.createObjectURL(new Blob([bytes], {type:"application/pdf"})); popup.location.href = url; popup.addEventListener("beforeunload", () => URL.revokeObjectURL(url), {once:true}); }
    else downloadBytes(bytes, name.replace(/\.[^.]+$/, "") + "." + format, result.output.mimeType);
  } catch (error) { popup?.close(); throw error; }
}
