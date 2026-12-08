import { DocumentError } from "@doffi/core";
import { prepareWorkbookAssets } from "../workbook/assets.js";
import type { WorkbookAssetSource, WorkbookPreparedAssets } from "../workbook/assets.js";

/** Per-surface leases retain validated images across scrolls. Candidates pin
 * their resources; cancellation and disposal cannot revoke an active image. */
export class WorkbookV3DrawingAssets {
  private readonly entries = new Map<string, { lease: WorkbookPreparedAssets; pins: number }>();
  private bytes = 0;
  private pixels = 0;
  private disposed = false;
  async prepare(source: WorkbookAssetSource, paths: readonly string[], signal: AbortSignal): Promise<WorkbookPreparedAssets> {
    const selected = new Map<string, { key: string; lease: WorkbookPreparedAssets }>(), pinned: string[] = [];
    let released = false;
    const release = (): void => { if (released) return; released = true; for (const key of pinned) { const entry = this.entries.get(key); if (entry) entry.pins--; } };
    try {
      if (paths.length > 5000 || new Set(paths).size > 256) throw new DocumentError("ResourceLimitExceeded", "Drawing resources exceed their count budget.");
      for (const path of new Set(paths)) {
        if (this.disposed || signal.aborted) throw new DocumentError("OperationCancelled", "Drawing resources were cancelled.");
        const descriptor = source.snapshot.manifest.assets.find(asset => asset.path === path);
        if (!descriptor) throw new DocumentError("AssetUnavailable", "An image is not declared by the current document.");
        const key = descriptor.sha256 + ":" + descriptor.mimeType;
        let entry = this.entries.get(key);
        if (!entry) {
          const lease = await prepareWorkbookAssets(source, [path], signal);
          if (this.disposed || signal.aborted) { lease.dispose(); throw new DocumentError("OperationCancelled", "Drawing resources were cancelled."); }
          for (const [id, candidate] of this.entries) {
            if (this.bytes + lease.byteLength <= 64 * 1024 * 1024 && this.pixels + lease.pixels <= 64 * 1024 * 1024 && this.entries.size < 256) break;
            if (!candidate.pins) { this.entries.delete(id); this.bytes -= candidate.lease.byteLength; this.pixels -= candidate.lease.pixels; candidate.lease.dispose(); }
          }
          if (this.bytes + lease.byteLength > 64 * 1024 * 1024 || this.pixels + lease.pixels > 64 * 1024 * 1024 || this.entries.size >= 256) { lease.dispose(); throw new DocumentError("ResourceLimitExceeded", "Pinned drawing resources exceed the surface budget."); }
          // A CAS resource can have multiple source paths. Keep the original
          // path only inside its private lease; callers get the same safe URL.
          entry = { lease: { ...lease, url: () => lease.url(path) }, pins: 0 };
          this.entries.set(key, entry); this.bytes += lease.byteLength; this.pixels += lease.pixels;
        } else { this.entries.delete(key); this.entries.set(key, entry); }
        entry.pins++; pinned.push(key); selected.set(path, { key, lease: entry.lease });
      }
      return { count: selected.size, byteLength: [...selected.values()].reduce((total, item) => total + item.lease.byteLength, 0), pixels: [...selected.values()].reduce((total, item) => total + item.lease.pixels, 0), url: path => selected.get(path)?.lease.url(path), dispose: release };
    } catch (error) { release(); throw error; }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const entry of this.entries.values()) entry.lease.dispose(); this.entries.clear(); this.bytes = this.pixels = 0; }
}
