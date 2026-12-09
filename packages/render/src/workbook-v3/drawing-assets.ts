import { DocumentError } from "@doffi/core";
import type { WorkbookAssetSource, WorkbookPreparedAssets } from "../workbook/assets.js";
import { workbookImageFootprint } from "../workbook/image-footprint.js";
import { checkWindowCancellation, checkWindowIdentity } from "../workbook/window-source.js";

interface ImageEntry { readonly url: string; readonly bytes: number; readonly pixels: number; pins: number }
const maxBytes = 64 * 1024 * 1024, maxPixels = 64 * 1024 * 1024, maxAssets = 256;

/** Session-authorized CAS bytes need no second digest on the display thread.
 * Each candidate pins its URLs until replacement; four readers bound in-flight
 * media without serializing independent image requests. */
export class WorkbookV3DrawingAssets {
  private readonly entries = new Map<string, ImageEntry>();
  private descriptorSource: WorkbookAssetSource["snapshot"]["manifest"]["assets"] | undefined;
  private descriptors = new Map<string, WorkbookAssetSource["snapshot"]["manifest"]["assets"][number]>();
  private bytes = 0;
  private pixels = 0;
  private disposed = false;
  async prepare(source: WorkbookAssetSource, paths: readonly string[], signal: AbortSignal): Promise<WorkbookPreparedAssets> {
    const selected = new Map<string, ImageEntry>(), pinned: ImageEntry[] = [], unique = [...new Set(paths)];
    let released = false;
    const release = (): void => { if (released) return; released = true; for (const entry of pinned) entry.pins--; };
    if (paths.length > 5000) throw new DocumentError("ResourceLimitExceeded", "Drawing resources exceed their count budget.");
    if (this.descriptorSource !== source.snapshot.manifest.assets) { this.descriptorSource = source.snapshot.manifest.assets; this.descriptors = new Map(this.descriptorSource.map(asset => [asset.path, asset])); }
    const descriptors = this.descriptors;
    const groups = new Map<string, { path: string; paths: string[]; mimeType: string }>();
    for (const path of unique) {
      const descriptor = descriptors.get(path);
      if (!descriptor) throw new DocumentError("AssetUnavailable", "An image is not declared by the current document.");
      const key = descriptor.sha256 + ":" + descriptor.mimeType, group = groups.get(key);
      if (group) group.paths.push(path); else groups.set(key, { path, paths: [path], mimeType: descriptor.mimeType });
    }
    if (groups.size > maxAssets) throw new DocumentError("ResourceLimitExceeded", "Drawing resources exceed their count budget.");
    let rejectCancelled: (error: Error) => void;
    const cancelled = new Promise<never>((_, reject) => { rejectCancelled = reject; });
    const abort = (): void => rejectCancelled(new DocumentError("OperationCancelled", "Drawing resources were cancelled."));
    signal.addEventListener("abort", abort, { once: true }); void cancelled.catch(() => {});
    const pending = [...groups], failures: unknown[] = []; let index = 0;
    const check = (): void => { checkWindowCancellation(signal); if (this.disposed) throw new DocumentError("OperationCancelled", "Drawing resources were disposed."); };
    try {
      check();
      await Promise.all(Array.from({ length: Math.min(4, pending.length) }, async () => {
        try {
          while (index < pending.length && !failures.length) {
            const [key, group] = pending[index++]!; check();
            let entry = this.entries.get(key);
            if (!entry) {
              const request = { documentId: source.snapshot.manifest.documentId, revision: source.snapshot.manifest.revision, path: group.path, maxBytes: 8 * 1024 * 1024 };
              const response = await Promise.race([source.readAsset(request, signal), cancelled]); check();
              checkWindowIdentity(response, source.snapshot);
              if (response.path !== group.path || !(response.bytes instanceof Uint8Array)) throw new DocumentError("InvalidDocument", "An image response differs from its request.");
              if (response.bytes.byteLength > request.maxBytes) throw new DocumentError("ResourceLimitExceeded", "An image exceeds its byte budget.");
              const footprint = workbookImageFootprint(response.bytes, group.mimeType, 16 * 1024 * 1024, 256);
              for (const [id, candidate] of this.entries) {
                if (this.bytes + response.bytes.byteLength <= maxBytes && this.pixels + footprint.pixels <= maxPixels && this.entries.size < maxAssets) break;
                if (!candidate.pins) { this.entries.delete(id); this.bytes -= candidate.bytes; this.pixels -= candidate.pixels; URL.revokeObjectURL(candidate.url); }
              }
              if (this.bytes + response.bytes.byteLength > maxBytes || this.pixels + footprint.pixels > maxPixels || this.entries.size >= maxAssets) throw new DocumentError("ResourceLimitExceeded", "Pinned drawing images exceed the surface budget.");
              const url = URL.createObjectURL(new Blob([response.bytes as Uint8Array<ArrayBuffer>], { type: group.mimeType }));
              entry = { url, bytes: response.bytes.byteLength, pixels: footprint.pixels, pins: 0 };
              this.entries.set(key, entry); this.bytes += entry.bytes; this.pixels += entry.pixels;
            } else { this.entries.delete(key); this.entries.set(key, entry); }
            entry.pins++; pinned.push(entry); for (const path of group.paths) selected.set(path, entry);
          }
        } catch (error) { failures.push(error); }
      }));
      if (failures.length) throw failures[0];
      check();
      return { count: groups.size, byteLength: pinned.reduce((sum, entry) => sum + entry.bytes, 0), pixels: pinned.reduce((sum, entry) => sum + entry.pixels, 0), url: path => selected.get(path)?.url, dispose: release };
    } catch (error) { release(); throw error; }
    finally { signal.removeEventListener("abort", abort); }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const entry of this.entries.values()) URL.revokeObjectURL(entry.url); this.entries.clear(); this.descriptors.clear(); this.descriptorSource = undefined; this.bytes = this.pixels = 0; }
}
