import { DocumentError, readChunkImageDimensions } from "@doffi/core";
import type { AssetCacheManager, PresentationCasReference, PresentationKernelSession } from "@doffi/core";

export interface PresentationMediaSchedulerOptions {
  /** Includes compressed CAS bytes, Blob bytes, decoded image pixels and reads in flight. */
  readonly maxBytes?: number;
  readonly rangeBytes?: number;
  readonly onError?: (error: unknown) => void;
}
interface MediaEntry { readonly ref: PresentationCasReference; readonly url: string; charge: number; pins: number }
export interface PresentationMediaLease { readonly url: string; release(): void }
/** Media ownership belongs to one stage, with bounded cancellable range reads.
 * Native video/audio URLs bypass the binary cache entirely. No hashes or codecs. */
export class PresentationMediaScheduler {
  readonly maxBytes: number;
  readonly assetCache: AssetCacheManager;
  private readonly entries = new Map<string, MediaEntry>();
  private readonly elements = new Set<HTMLMediaElement>();
  private readonly pending = new Map<string, { readonly generation: number; readonly promise: Promise<PresentationMediaLease> }>();
  private readonly releases = new Set<() => void>();
  private generation = 0;
  private reserved = 0;
  private disposed = false;
  constructor(readonly session: PresentationKernelSession, readonly options: PresentationMediaSchedulerOptions = {}) {
    this.maxBytes = options.maxBytes ?? 120_000_000;
    this.assetCache = session.assetCache;
    if (!Number.isSafeInteger(this.maxBytes) || this.maxBytes < 1 || this.maxBytes > 150_000_000 || !Number.isSafeInteger(options.rangeBytes ?? 262144) || (options.rangeBytes ?? 262144) < 1 || (options.rangeBytes ?? 262144) > 4 * 1024 * 1024) throw new DocumentError("InvalidOperation", "Invalid presentation media budget.");
  }
  get residentBytes(): number { let bytes = this.assetCache.residentBytes + this.reserved; for (const entry of this.entries.values()) bytes += entry.charge; return bytes; }
  get size(): number { return this.entries.size; }
  get activeGeneration(): number { return this.generation; }
  beginSlide(): number {
    this.live(); this.generation++;
    for (const release of [...this.releases]) release();
    for (const media of this.elements) { media.pause(); media.removeAttribute("src"); media.removeAttribute("poster"); media.load(); }
    this.elements.clear(); return this.generation;
  }
  private live(): void { if (this.disposed) throw new DocumentError("InvalidOperation", "Presentation media scheduler is disposed."); }
  private check(generation: number): void { this.live(); if (generation !== this.generation) throw new DocumentError("InvalidOperation", "The slide media request was superseded."); }
  private remove(key: string): boolean {
    const entry = this.entries.get(key); if (!entry || entry.pins) return false;
    this.entries.delete(key); URL.revokeObjectURL(entry.url); this.assetCache.evict(key); return true;
  }
  private room(bytes: number): void {
    for (const key of this.entries.keys()) { if (this.residentBytes + bytes <= this.maxBytes) break; this.remove(key); }
    if (this.residentBytes + bytes > this.maxBytes) throw new DocumentError("ResourceLimitExceeded", "Active presentation media exceeds its explicit byte budget; supply a playable streaming URL.");
  }
  private lease(entry: MediaEntry): PresentationMediaLease {
    this.entries.delete(entry.ref.sha256); this.entries.set(entry.ref.sha256, entry); entry.pins++;
    const unpin = this.assetCache.pin(entry.ref.sha256); let released = false;
    const release = (): void => { if (released) return; released = true; entry.pins--; unpin(); this.releases.delete(release); };
    this.releases.add(release); return { url: entry.url, release };
  }
  async acquire(ref: PresentationCasReference, generation: number = this.generation): Promise<PresentationMediaLease> {
    this.check(generation);
    const existing = this.entries.get(ref.sha256); if (existing) return this.lease(existing);
    const pending = this.pending.get(ref.sha256);
    if (pending) {
      try { await pending.promise; } catch (error) { if (pending.generation === generation) throw error; }
      this.check(generation);
      const shared = this.entries.get(ref.sha256); return shared ? this.lease(shared) : this.acquire(ref, generation);
    }
    const task = { generation, promise: this.acquireOwned(ref, generation) }; this.pending.set(ref.sha256, task);
    try { return await task.promise; } finally { if (this.pending.get(ref.sha256) === task) this.pending.delete(ref.sha256); }
  }
  private async acquireOwned(ref: PresentationCasReference, generation: number): Promise<PresentationMediaLease> {
    this.check(generation);
    const existing = this.entries.get(ref.sha256); if (existing) return this.lease(existing);
    if (!/^[a-f0-9]{64}$/.test(ref.sha256) || !Number.isSafeInteger(ref.byteLength) || ref.byteLength < 0) throw new DocumentError("InvalidDocument", "Invalid slide CAS reference.");
    let decoded = ref.mimeType.startsWith("image/") ? (ref.naturalWidth ?? 0) * (ref.naturalHeight ?? 0) * 4 : 0;
    const cached = this.assetCache.get(ref.sha256); let reserve = ref.byteLength + decoded + (cached ? 0 : ref.byteLength * 2);
    this.room(reserve); this.reserved += reserve;
    try {
      let bytes = cached?.bytes;
      if (!bytes) {
        bytes = new Uint8Array(ref.byteLength);
        const stride = this.options.rangeBytes ?? 262144;
        for (let offset = 0; offset < bytes.length; offset += stride) {
          this.check(generation);
          const length = Math.min(stride, bytes.length - offset), range = await this.session.readMediaRange(ref, offset, length);
          this.check(generation);
          if (range.length !== length) throw new DocumentError("AssetUnavailable", "The media provider returned an incomplete range.");
          bytes.set(range, offset);
        }
      }
      this.check(generation);
      if (ref.mimeType.startsWith("image/")) {
        const dimensions = readChunkImageDimensions(bytes, ref.mimeType);
        if (!dimensions) throw new DocumentError("InvalidDocument", "Image dimensions are unavailable before decoding.");
        const actual = dimensions.width * dimensions.height * 4;
        if (!Number.isSafeInteger(actual)) throw new DocumentError("ResourceLimitExceeded", "Image dimensions exceed the pixel budget.");
        if (actual > decoded) { const additional = actual - decoded; this.room(additional); this.reserved += additional; reserve += additional; }
        decoded = actual;
      }
      const url = URL.createObjectURL(new Blob([new Uint8Array(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength)], { type: ref.mimeType }));
      try {
        if (!cached) this.assetCache.add(ref.sha256, bytes, ref.mimeType);
        const entry: MediaEntry = { ref, url, charge: ref.byteLength + decoded, pins: 0 };
        // Concurrent identical consumers may finish together; keep one URL.
        const duplicate = this.entries.get(ref.sha256);
        if (duplicate) { URL.revokeObjectURL(url); return this.lease(duplicate); }
        this.entries.set(ref.sha256, entry); return this.lease(entry);
      } catch (error) { URL.revokeObjectURL(url); throw error; }
    } finally { this.reserved -= reserve; }
  }
  async attachImage(image: HTMLImageElement, ref: PresentationCasReference, generation: number = this.generation): Promise<void> {
    const lease = await this.acquire(ref, generation);
    if (this.disposed || generation !== this.generation || !image.isConnected) { lease.release(); return; }
    image.src = lease.url;
    try { await image.decode(); this.check(generation); } catch (error) { if (!this.disposed && generation === this.generation) throw error; }
  }
  async attachMedia(media: HTMLMediaElement, ref: PresentationCasReference, generation: number = this.generation, posterReference?: PresentationCasReference): Promise<void> {
    this.check(generation); media.controls = true; media.preload = "metadata";
    const playable = await this.session.resolvePlayableUrl(ref); this.check(generation);
    if (!media.isConnected) return;
    if (playable) {
      const url = new URL(playable, media.ownerDocument.baseURI);
      if (!["http:", "https:", "blob:"].includes(url.protocol)) throw new DocumentError("InvalidDocument", "A playable media URL must be an authorized HTTP or Blob URL.");
      media.src = url.href; media.dataset.presentationStreaming = "true";
    } else {
      const lease = await this.acquire(ref, generation); this.check(generation); media.src = lease.url; media.dataset.presentationStreaming = "false";
    }
    this.elements.add(media);
    if (ref.posterSha256 && media.tagName === "VIDEO") {
      const poster = posterReference ?? Object.values(this.session.getStyles().presentation.assets).find(asset => asset.sha256 === ref.posterSha256);
      if (poster) { const lease = await this.acquire(poster, generation); this.check(generation); (media as HTMLVideoElement).poster = lease.url; }
    }
  }
  dispose(): void {
    if (this.disposed) return; this.beginSlide(); this.disposed = true;
    for (const key of [...this.entries.keys()]) this.remove(key);
    this.entries.clear();
  }
}
