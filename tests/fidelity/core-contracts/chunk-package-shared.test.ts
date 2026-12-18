import { expect, it } from "vitest";
import { StyleTokensSchema } from "../../../packages/core/src/chunk-package/schema.js";
import { BoundedSyncHistory } from "../../../packages/core/src/chunk-package/sync-history.js";
import type { OpEnvelope } from "../../../packages/core/src/kernel/types.js";

it("keeps optional format slots opaque and validates their version and values", () => {
  const data = { sheetIds: ["sheet-1"] }, base = { colors: {}, fonts: {}, styles: {}, numbering: {} };
  expect(StyleTokensSchema.parse(base)).toEqual(base);
  for (const kind of ["workbook", "presentation"] as const) {
    const slot = { format: `doffi-${kind}-chunks`, version: 1, data };
    expect(StyleTokensSchema.parse({ ...base, [kind]: slot })[kind]!.data).toBe(data);
    expect(StyleTokensSchema.safeParse({ ...base, [kind]: { ...slot, version: 2 } }).success).toBe(false);
    expect(StyleTokensSchema.safeParse({ ...base, [kind]: { ...slot, data: undefined } }).success).toBe(false);
  }
});
it("bounds resend payloads and asks persistence for gaps outside its window", () => {
  const history = new BoundedSyncHistory();
  for (let seq = 1; seq <= 1100; seq++) {
    const op: OpEnvelope = { opId: { actor: "a", seq }, clock: seq, actorKind: "human", branchId: "main", chunkId: "one", payload: { kind: "map-set", nodeId: "n", key: "x", value: seq } };
    history.observe(op);
  }
  expect(history.missing({})).toHaveLength(1024);
  expect(history.missing({ a: 1098 }).map(op => op.opId.seq)).toEqual([1099, 1100]);
  expect(history.needsStore({}, { a: 1100 })).toBe(true);
  expect(history.needsStore({ a: 76 }, { a: 1100 })).toBe(false);
  expect(history.vector()).toEqual({ a: 1100 });
});
