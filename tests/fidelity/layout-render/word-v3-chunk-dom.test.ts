import { describe, expect, it, vi } from "vitest";
import { createWordChunkPlan, createWordDocumentSource, openDocument } from "@doffi/core/internal";
import type { WordChunkView, WordNodeView, WordStyles } from "@doffi/core";
import { wordChunkNumberingStarts, wordTableRowSlice, validateWordChunkRecord, WordLanguageProjectionCache } from "../../../packages/render/src/word-v3/chunk-dom.js";
import { loadWordFontProbe, releaseWordFontProbe } from "../../../packages/render/src/word-font-probe.js";
import { wordV3FieldsFromRecords } from "../../../packages/render/src/word-v3/field-records.js";
import { WordTaskScheduler } from "../../../packages/render/src/word-v3/task-scheduler.js";
const node = (nodeId: string, tagName = "p", attributes: Readonly<Record<string, string>> = {}, children: readonly WordNodeView[] = []): WordNodeView => ({ nodeId, tagName, kind: "paragraph", attributes: { "data-node-id": nodeId, ...attributes }, properties: {}, children });
describe("chunk-local Word bridge", () => {
  it("reuses immutable language projections without serializing text and rejects changed styling/order", () => {
    const cache = new WordLanguageProjectionCache(), original: WordNodeView = { ...node("p"), text: "A𠀀\uFE0F中", from: 0, to: 5,
      properties: { "css:margin": "0", "css:margin-left": "12pt", marks: { bold: true } } };
    cache.set(original, { data: { tag: "p", attrs: {}, children: [original.text!] }, owners: [], bytes: 32, nodes: 2, context: "roles", requestedFonts: new Set(["Arial"]) });
    const expected = cache.get(original, "roles"), moved = { ...structuredClone(original), from: 100, to: 105 };
    let restored: unknown;
    const serialize = vi.spyOn(JSON, "stringify").mockImplementation(() => { throw new Error("Language cache must not serialize typed nodes."); });
    try { restored = cache.get(moved, "roles"); } finally { serialize.mockRestore(); }
    expect(restored).toBe(expected);
    expect(cache.get({ ...moved, properties: { ...moved.properties, marks: { bold: false } } }, "roles")).toBeUndefined();
    expect(cache.get({ ...moved, properties: { "css:margin-left": "12pt", "css:margin": "0", marks: { bold: true } } }, "roles")).toBeUndefined();
    expect(cache.get({ ...moved, text: "A𠀀中" }, "roles")).toBeUndefined();
    expect(cache.get(moved, "new-role-context")).toBeUndefined();
  });

  it("falls back to real timer tasks and unwinds a pending checkpoint on disposal", async () => {
    let next = 0;
    const callbacks = new Map<number, () => void>(), clearTimeout = vi.fn((id: number) => callbacks.delete(id));
    const scheduler = new WordTaskScheduler({ setTimeout(fn: () => void) { callbacks.set(++next, fn); return next; }, clearTimeout } as unknown as Window);
    const task = vi.fn(); scheduler.post(task); expect(task).not.toHaveBeenCalled(); callbacks.get(1)!(); expect(task).toHaveBeenCalledOnce();
    const pending = scheduler.yield(); scheduler.dispose(); await pending;
    expect(clearTimeout).toHaveBeenCalledWith(2);
  });
  it("continues explicit and style-linked numbering without mutating the descriptor seed", () => {
    const plan = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "numbering" }), { kind: "document" }));
    const styles: WordStyles = { ...plan.styles, word: { ...plan.styles.word, metadata: { ...plan.styles.word.metadata, word: { ...plan.styles.word.metadata.word!, numbering: [{ numberingId: "n", levels: [{ level: 0, start: 1, format: "decimal", text: "%1.", suffix: "space", cssClass: "marker", pStyle: "List" }] }] } } } };
    const blocks = [node("p0", "p", { "data-word-numbering": "n" }), node("p1", "p", { "data-word-style": "List" }), node("p2", "p", { "data-word-style": "List" })];
    const view: WordChunkView = { chunkId: "one", blocks, nodes: new Map(blocks.map(n => [n.nodeId, n])), records: [], annotations: [], suggestions: [], headings: [] };
    const descriptor = { ...plan.styles.word.chunks[0]!, numberingStart: { n: [30] } };
    const starts = wordChunkNumberingStarts(view, styles, descriptor);
    expect(starts.get("p0")!.n).toEqual([30]); expect(starts.get("p1")!.n).toEqual([31]); expect(starts.get("p2")!.n).toEqual([32]);
    expect(descriptor.numberingStart.n).toEqual([30]);
  });
  it("lets local field records override global controls and permanently retires nested caches", () => {
    const toc = { nodeId: "toc", instruction: "TOC", resultState: "cached" as const, endNodeId: "old-end" }, nested = { nodeId: "page", instruction: "PAGEREF old", resultState: "cached" as const };
    expect(wordV3FieldsFromRecords([toc, nested], [{ field: "fields", index: 0, value: { nodeId: "toc", instruction: "TOC", resultState: "cached" } }, { field: "fieldRemovals", index: 1, value: ["page"] }, { field: "fields", index: 2, value: nested }])).toEqual([{ nodeId: "toc", instruction: "TOC", resultState: "cached" }]);
    expect(() => wordV3FieldsFromRecords([], [{ field: "fieldRemovals", index: 0, value: [false] }])).toThrow();
  });
  it("rejects untyped metadata before it reaches CSS-generating legacy composers", () => {
    expect(() => validateWordChunkRecord({ field: "controls", index: 0, value: { nodeId: "control", kind: "script" } })).toThrow();
    expect(() => validateWordChunkRecord({ field: "styleDefinitions", index: 0, value: { css: "p{background:url(https://evil.test/x)}", style: { styleId: "safe", kind: "paragraph", cssClass: "safe" } } })).toThrow();
    expect(() => validateWordChunkRecord({ field: "fields", index: 0, value: { nodeId: "field", instruction: "PAGE", resultState: "cached", resultNodeIds: ["result"] } })).not.toThrow();
  });
  it("does not install a private font face after its scope was already disposed", async () => {
    let created!: FontFace, complete!: (face: FontFace) => void;
    const loaded = new Promise<FontFace>(resolve => { complete = resolve; });
    class Face { constructor() { created = this as unknown as FontFace; } load(): Promise<FontFace> { return loaded; } }
    const fonts = { add: vi.fn(), delete: vi.fn() }, document = { defaultView: { FontFace: Face }, fonts } as unknown as Document;
    const pending = loadWordFontProbe(document); releaseWordFontProbe(document); complete(created); await pending;
    expect(fonts.add).not.toHaveBeenCalled(); expect(fonts.delete).toHaveBeenCalledWith(created);
  });
  it("repeats native imported data-word-repeat-header rows in later slices", () => {
    const header = node("header", "tr", { "data-word-repeat-header": "true" }, [node("hcell", "td")]);
    const rows = [header, node("r1", "tr"), node("r2", "tr")], table = node("table", "table", {}, [node("body", "tbody", {}, rows)]);
    const slice = wordTableRowSlice(table, 2, 3);
    expect(slice.children[0]!.tagName).toBe("thead"); expect(slice.children[0]!.children[0]).toBe(header);
    expect(table.children[0]!.children).toHaveLength(3);
  });
  it("selects a row interval and repeated THEAD in data before creating any DOM", () => {
    const rows = Array.from({ length: 520 }, (_, i) => node("row" + i, "tr", {}, [node("cell" + i, "td")]));
    const table = node("table", "table", {}, [node("thead", "thead", {}, [rows[0]!]), node("tbody", "tbody", {}, rows.slice(1))]);
    const sliced = wordTableRowSlice(table, 400, 402);
    const ids: string[] = []; const visit = (n: WordNodeView): void => { if (n.tagName === "tr") ids.push(n.nodeId); for (const child of n.children) visit(child); }; visit(sliced);
    expect(ids).toEqual(["row0", "row400", "row401"]); expect(table.children[1]!.children).toHaveLength(519);
  });
});
