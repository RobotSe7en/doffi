import type { WordCasReference, WordChunkView } from "./types.js";
/** Live embeddings carry their own CAS descriptors, including unsnapshotted
* OpLog inserts. A shared-style checkpoint is not required for native export. */
export function wordChunkAssetReferences(view: WordChunkView): readonly WordCasReference[] {
  const result = new Map<string, WordCasReference>();
  for (const node of view.nodes.values())
    for (const run of node.runs ?? []) {
      const embed = run.embed, path = embed?.source.attributes.src;
      if (embed && path && embed.sha256 && embed.mimeType && embed.byteLength !== undefined)
        result.set(path, { path, sha256: embed.sha256, mimeType: embed.mimeType, byteLength: embed.byteLength });
    }
  for (const record of view.records) if (record.field === "numberingDefinitions") { const assets = (record.value as unknown as {assets?:Readonly<Record<string,WordCasReference>>}).assets; for (const ref of Object.values(assets??{})) if (/^[a-f0-9]{64}$/.test(ref.sha256) && ["image/png","image/jpeg","image/webp"].includes(ref.mimeType) && Number.isSafeInteger(ref.byteLength) && ref.byteLength > 0) result.set(ref.path,ref); }
  return [...result.values()];
}
