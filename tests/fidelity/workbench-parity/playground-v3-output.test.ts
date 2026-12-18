import { expect, it, vi } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { renderV3Output } from "../../../apps/playground/src/v3-output.js";

it("rejects a declared oversized conversion before reading assets or sending and closes the preopened window", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "output-budget", kind: "document", outline: [], chunkIndex: {}, assetIndex: { ["a".repeat(64)]: { byteLength: 49 * 1024 * 1024, mimeType: "image/png" } }, versionVector: {} });
  const read = vi.spyOn(store, "readRange"), fetcher = vi.fn(); vi.stubGlobal("fetch", fetcher);
  const close = vi.fn(), popup = { document: { body: { textContent: "" } }, close } as unknown as Window;
  try { await expect(renderV3Output(store, "large.docx", "pdf", true, popup)).rejects.toMatchObject({ code: "ResourceLimitExceeded" }); expect(read).not.toHaveBeenCalled(); expect(fetcher).not.toHaveBeenCalled(); expect(close).toHaveBeenCalledOnce(); }
  finally { vi.unstubAllGlobals(); }
});

it("charges UTF-8 JSON bytes before sending, including non-ASCII style content", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "output-utf8", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  // The string is below 64 Mi characters but exceeds the HTTP limit in UTF-8.
  vi.spyOn(store, "readStyles").mockResolvedValue({ tokens: { colors: {}, fonts: {}, styles: {}, numbering: {} }, themeCss: "中".repeat(23 * 1024 * 1024) });
  const fetcher = vi.fn(); vi.stubGlobal("fetch", fetcher);
  try { await expect(renderV3Output(store, "large.docx", "pdf")).rejects.toMatchObject({ code: "ResourceLimitExceeded" }); expect(fetcher).not.toHaveBeenCalled(); }
  finally { vi.unstubAllGlobals(); }
});

it("releases a created preview URL on navigation failure and on actual popup close", async () => {
  vi.useFakeTimers();
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "output-url", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const create = vi.spyOn(URL, "createObjectURL").mockReturnValue("blob:output"), revoke = vi.spyOn(URL, "revokeObjectURL").mockImplementation(() => {}), close = vi.fn();
  const owner = { setInterval: (callback: () => void, delay: number) => setInterval(callback, delay), clearInterval: (id: ReturnType<typeof setInterval>) => clearInterval(id), addEventListener: vi.fn(), removeEventListener: vi.fn() };
  vi.stubGlobal("window", owner); vi.stubGlobal("fetch", vi.fn().mockResolvedValue({ ok: true, json: async () => ({ ok: true, output: { bytesBase64: "JVBERg==", mimeType: "application/pdf" } }) }));
  const failed = { document: { body: { textContent: "" } }, closed: false, location: { set href(_value: string) { throw new Error("navigation blocked"); } }, close } as unknown as Window;
  try {
    await expect(renderV3Output(store, "test.docx", "pdf", true, failed)).rejects.toThrow("navigation blocked"); expect(revoke).toHaveBeenCalledWith("blob:output"); expect(close).toHaveBeenCalledOnce(); expect(vi.getTimerCount()).toBe(0);
    const popup = { document: { body: { textContent: "" } }, closed: false, location: { href: "" }, close };
    await renderV3Output(store, "test.docx", "pdf", true, popup as unknown as Window); expect(create).toHaveBeenCalledTimes(2); expect(popup.location.href).toBe("blob:output"); expect(revoke).toHaveBeenCalledTimes(1);
    popup.closed = true; await vi.advanceTimersByTimeAsync(500); expect(revoke).toHaveBeenCalledTimes(2); expect(vi.getTimerCount()).toBe(0);
  } finally { vi.unstubAllGlobals(); vi.restoreAllMocks(); vi.useRealTimers(); }
});
