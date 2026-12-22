import { describe, expect, it, vi } from "vitest";
import { AssetCacheManager } from "@doffi/core";
import type { PresentationCasReference, PresentationKernelSession } from "@doffi/core";
import { PresentationMediaScheduler } from "../../../packages/render/src/presentation/stage/media-scheduler.js";
import { PresentationThumbnailCache } from "../../../packages/render/src/presentation/stage/thumbnail-strip.js";
const ref: PresentationCasReference = { sha256: "a".repeat(64), mimeType: "audio/wav", path: "assets/a.wav", byteLength: 10 };
function session(read: (ref: PresentationCasReference, offset: number, length: number) => Promise<Uint8Array> = async (_ref: PresentationCasReference, _offset: number, length: number) => new Uint8Array(length)): PresentationKernelSession { return { assetCache: new AssetCacheManager({ maxBytes: 1000 }), readMediaRange: vi.fn(read), resolvePlayableUrl: vi.fn(async () => undefined), getStyles: () => ({ presentation: { assets: {} } }) } as unknown as PresentationKernelSession; }
describe("presentation v3 bounded media", () => {
  it("reads fallback in bounded ranges, reuses a cached URL and evicts both cache layers", async () => {
    const source = session(), scheduler = new PresentationMediaScheduler(source, { maxBytes: 100, rangeBytes: 4 }); const generation = scheduler.beginSlide();
    const first = await scheduler.acquire(ref, generation), second = await scheduler.acquire(ref, generation);
    expect(first.url).toBe(second.url); expect(vi.mocked(source.readMediaRange).mock.calls.map(c => c.slice(1))).toEqual([[0, 4], [4, 4], [8, 2]]);
    expect(scheduler.residentBytes).toBe(20); expect(source.assetCache.residentBytes).toBe(10);
    first.release(); first.release(); second.release(); scheduler.dispose();
    expect(scheduler.size).toBe(0); expect(scheduler.residentBytes).toBe(0);
  });
  it("shares one in-flight CAS read across repeated images before cache admission", async () => {
    const source = session(), scheduler = new PresentationMediaScheduler(source, { maxBytes: 30 });
    const [a, b, c] = await Promise.all([scheduler.acquire(ref), scheduler.acquire(ref), scheduler.acquire(ref)]);
    expect(a.url).toBe(b.url); expect(b.url).toBe(c.url); expect(source.readMediaRange).toHaveBeenCalledTimes(1); expect(scheduler.residentBytes).toBe(20); scheduler.dispose(); expect(scheduler.residentBytes).toBe(0);
  });
  it("cancels a stale range after one bounded request and never caches its bytes", async () => {
    let resolve: (bytes: Uint8Array) => void = () => {};
    const source = session(async () => new Promise<Uint8Array>(yes => { resolve = yes; })), scheduler = new PresentationMediaScheduler(source, { maxBytes: 100, rangeBytes: 4 }), pending = scheduler.acquire(ref, scheduler.beginSlide());
    scheduler.beginSlide(); resolve(new Uint8Array(4)); await expect(pending).rejects.toThrow(/superseded/);
    expect(source.readMediaRange).toHaveBeenCalledTimes(1); expect(scheduler.residentBytes).toBe(0); scheduler.dispose();
  });
  it("rejects a resource before reading when pinned bytes would exceed the total budget", async () => {
    const source = session(), scheduler = new PresentationMediaScheduler(source, { maxBytes: 30 });
    await scheduler.acquire(ref, scheduler.beginSlide()); await expect(scheduler.acquire({ ...ref, sha256: "b".repeat(64) })).rejects.toThrow(/byte budget/);
    expect(source.readMediaRange).toHaveBeenCalledTimes(1); scheduler.dispose();
  });
  it("prefers native streaming without reading or caching the complete media", async () => {
    const source = session(); vi.mocked(source.resolvePlayableUrl).mockResolvedValue("http://host.test/authorized.wav"); const scheduler = new PresentationMediaScheduler(source);
    const native = { controls: false, preload: "", isConnected: true, ownerDocument: { baseURI: "http://host.test/" }, dataset: {}, tagName: "AUDIO", src: "", pause() {}, removeAttribute() {}, load() {} } as unknown as HTMLMediaElement;
    await scheduler.attachMedia(native, ref, scheduler.beginSlide()); expect(native.src).toBe("http://host.test/authorized.wav"); expect(native.dataset.presentationStreaming).toBe("true"); expect(source.readMediaRange).not.toHaveBeenCalled(); expect(scheduler.residentBytes).toBe(0); scheduler.dispose();
  });
  it("checks raster headers and rejects excessive decoded pixels before creating a Blob URL", async () => {
    const header = new Uint8Array(24), view = new DataView(header.buffer); view.setUint32(16, 10000); view.setUint32(20, 10000);
    const source = session(async (_ref, offset, length) => header.slice(offset, offset + length)), scheduler = new PresentationMediaScheduler(source, { maxBytes: 1000 });
    const create = vi.spyOn(URL, "createObjectURL");
    await expect(scheduler.acquire({ ...ref, byteLength: 24, mimeType: "image/png", naturalWidth: 1, naturalHeight: 1 })).rejects.toThrow(/byte budget/);
    expect(create).not.toHaveBeenCalled(); expect(scheduler.residentBytes).toBe(0); create.mockRestore(); scheduler.dispose();
  });
  it("rejects executable playable URLs", async () => { const source = session(); vi.mocked(source.resolvePlayableUrl).mockResolvedValue("javascript:alert(1)"); const scheduler = new PresentationMediaScheduler(source), native = { isConnected: true, ownerDocument: { baseURI: "http://host/" } } as HTMLMediaElement; await expect(scheduler.attachMedia(native, ref)).rejects.toThrow(/authorized HTTP/); scheduler.dispose(); });
});
describe("presentation v3 independent thumbnail LRU", () => {
  it("caps count and bytes, updates recency, closes each evicted bitmap exactly once", () => {
    const cache = new PresentationThumbnailCache(2, 80), a = { close: vi.fn() }, b = { close: vi.fn() }, c = { close: vi.fn() }, entry = (source: unknown) => ({ source: source as ImageBitmap, bytes: 40 });
    cache.add("a", entry(a)); cache.add("b", entry(b)); expect(cache.get("a")).toBeDefined(); cache.add("c", entry(c)); expect(b.close).toHaveBeenCalledTimes(1); expect(cache.get("b")).toBeUndefined(); expect(cache.size).toBe(2); expect(cache.residentBytes).toBe(80); cache.dispose(); cache.dispose(); expect(a.close).toHaveBeenCalledTimes(1); expect(c.close).toHaveBeenCalledTimes(1); expect(cache.residentBytes).toBe(0);
  });
  it("clears standard Canvas backing stores in the legacy fallback", () => { const cache = new PresentationThumbnailCache(1, 16), canvas = { width: 2, height: 2 } as HTMLCanvasElement; cache.add("a", { source: canvas, bytes: 16 }); cache.dispose(); expect(canvas.width).toBe(0); expect(canvas.height).toBe(0); });
});
