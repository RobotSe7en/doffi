import { DocumentError } from "../errors.js";
import type { AssetStreamProvider } from "../kernel/types.js";

export interface AssetObjectUrlAdapter { createObjectURL(bytes: Uint8Array, mimeType: string): string; revokeObjectURL(url: string): void }
export interface AssetCacheOptions { readonly maxBytes?: number; readonly objectUrls?: AssetObjectUrlAdapter; readonly onRelease?: (sha256: string, byteLength: number) => void }
export interface CachedAsset { readonly sha256: string; readonly bytes: Uint8Array; readonly mimeType: string; readonly url?: string }
interface Entry { readonly asset: CachedAsset; readonly byteLength: number }
/** Host-neutral decoded-media budget. Map insertion order implements LRU without clocks or timers. */
export class AssetCacheManager {
  readonly maxBytes: number;
  private readonly options: AssetCacheOptions;
  private readonly entries = new Map<string, Entry>();
  private readonly pins = new Map<string, number>();
  private readonly pending = new Map<string, Promise<CachedAsset>>();
  private resident = 0;
  private disposed = false;
  constructor(options: AssetCacheOptions = {}) {
    this.maxBytes = options.maxBytes ?? 128 * 1024 * 1024; this.options = options;
    if (!Number.isSafeInteger(this.maxBytes) || this.maxBytes < 1) throw new DocumentError("InvalidOperation", "Invalid asset cache budget.");
  }
  get residentBytes(): number { return this.resident; }
  get size(): number { return this.entries.size; }
  get(sha256: string): CachedAsset | undefined {
    this.live(); const entry = this.entries.get(sha256); if (!entry) return undefined;
    this.entries.delete(sha256); this.entries.set(sha256, entry); return entry.asset;
  }
  /** Pin may precede loading; every call returns an idempotent release function. */
  pin(sha256: string): () => void {
    this.live(); this.pins.set(sha256, (this.pins.get(sha256) ?? 0) + 1); let released = false;
    return () => { if (released) return; released = true; const count = this.pins.get(sha256) ?? 0; if (count <= 1) this.pins.delete(sha256); else this.pins.set(sha256, count - 1); };
  }
  add(sha256: string, bytes: Uint8Array, mimeType: string): CachedAsset {
    this.live(); if (!/^[a-f0-9]{64}$/.test(sha256) || !(bytes instanceof Uint8Array) || !mimeType) throw new DocumentError("InvalidOperation", "Invalid cached asset.");
    const existing = this.get(sha256); if (existing) { if (existing.bytes.length !== bytes.length || existing.mimeType !== mimeType) throw new DocumentError("InvalidOperation", "Conflicting CAS asset metadata."); return existing; }
    if (bytes.length > this.maxBytes) throw new DocumentError("ResourceLimitExceeded", "Asset exceeds the resident cache budget; use range streaming.");
    let reclaimable = 0; for (const [key, entry] of this.entries) if (!this.pins.has(key)) reclaimable += entry.byteLength;
    if (this.resident + bytes.length - reclaimable > this.maxBytes) throw new DocumentError("ResourceLimitExceeded", "Pinned assets occupy the resident cache budget.");
    for (const [key] of this.entries) { if (this.resident + bytes.length <= this.maxBytes) break; if (!this.pins.has(key)) this.remove(key); }
    const owned = bytes.slice(), url = this.options.objectUrls?.createObjectURL(owned, mimeType);
    const asset: CachedAsset = { sha256, bytes: owned, mimeType, ...(url === undefined ? {} : { url }) };
    this.entries.set(sha256, { asset, byteLength: owned.length }); this.resident += owned.length; return asset;
  }
  async load(sha256: string, mimeType: string, byteLength: number, provider: AssetStreamProvider): Promise<CachedAsset> {
    this.live(); const cached = this.get(sha256); if (cached) return cached;
    if (!Number.isSafeInteger(byteLength) || byteLength < 0 || byteLength > this.maxBytes) throw new DocumentError("ResourceLimitExceeded", "Asset exceeds the resident cache budget; use range streaming.");
    const existing = this.pending.get(sha256); if (existing) return existing;
    const promise = provider.readRange(sha256, 0, byteLength).then(bytes => {
      if (bytes.length !== byteLength) throw new DocumentError("AssetUnavailable", "Asset provider returned an incomplete range.");
      return this.add(sha256, bytes, mimeType);
    }); this.pending.set(sha256, promise);
    try { return await promise; } finally { this.pending.delete(sha256); }
  }
  evict(sha256: string): boolean { this.live(); if (this.pins.has(sha256)) return false; return this.remove(sha256); }
  dispose(): void {
    if (this.disposed) return; this.disposed = true; let failure: unknown;
    for (const [key] of this.entries) { try { this.remove(key); } catch (error) { failure ??= error; } }
    this.pins.clear(); if (failure !== undefined) throw failure;
  }
  private live(): void { if (this.disposed) throw new DocumentError("InvalidOperation", "Asset cache is disposed."); }
  private remove(sha256: string): boolean {
    const entry = this.entries.get(sha256); if (!entry) return false;
    this.entries.delete(sha256); this.resident -= entry.byteLength;
    try { if (entry.asset.url !== undefined) this.options.objectUrls?.revokeObjectURL(entry.asset.url); }
    finally { this.options.onRelease?.(sha256, entry.byteLength); } return true;
  }
}
