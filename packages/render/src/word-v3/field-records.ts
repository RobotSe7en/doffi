import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordMetadata, WordRecord } from "@doffi/core";
/** Chunk LWW field records override shared import metadata. Retired nested
 * cached fields remain suppressed across refreshes and native reopen assembly. */
export function wordV3FieldsFromRecords(shared: readonly DeepReadonly<WordMetadata["fields"][number]>[], records: readonly WordRecord[]): readonly DeepReadonly<WordMetadata["fields"][number]>[] {
  const removed = new Set<string>(), fields = new Map(shared.map(field => [field.nodeId, field]));
  for (const record of records) {
    if (record.field === "fieldRemovals") {
      if (!Array.isArray(record.value) || record.value.length > 1_000_000 || record.value.some(value => typeof value !== "string" || !value || value.length > 1024)) throw new DocumentError("InvalidDocument", "Invalid retired field identities.");
      for (const id of record.value as readonly string[]) removed.add(id);
    } else if (record.field === "fields") { const field = record.value as unknown as DeepReadonly<WordMetadata["fields"][number]>; fields.set(field.nodeId, field); }
  }
  return [...fields.values()].filter(field => !removed.has(field.nodeId));
}
