import { expect, it } from "vitest";
import type { WordChunkView, WordSourceElement } from "@doffi/core";
import { projectWordV3TocCandidate } from "../../../packages/editor/src/word-v3/fields.js";
it("projects a 662-line TOC candidate without mutating source, ItemIds or unrelated nodes", () => {
  const field: WordSourceElement = { kind: "element", tagName: "span", attributes: { "data-node-id": "toc", "data-word-field": "simple" }, children: [{ kind: "text", text: "cached" }] };
  const paragraph = { nodeId: "p", kind: "paragraph", tagName: "p", attributes: { "data-node-id": "p" }, properties: {}, children: [], text: "\ufffc", runs: [{ from: 0, to: 1, text: "\ufffc", path: [], marks: {}, embed: { itemId: { actor: "source", seq: 1 }, kind: "field" as const, source: field, path: [] } }] };
  const view: WordChunkView = { chunkId: "c", blocks: [paragraph], nodes: new Map([["p", paragraph]]), records: [], annotations: [], suggestions: [], headings: [] };
  const original = JSON.stringify(view.blocks), entries = Array.from({ length: 662 }, (_, index) => ({ targetNodeId: "h" + index, text: "章节" + index, level: index % 3 + 1, pageLabel: String(index + 1) }));
  const candidate = projectWordV3TocCandidate(view, "toc", entries), source = candidate.blocks[0]!.runs![0]!.embed!.source;
  expect(candidate).not.toBe(view); expect(source.children).toHaveLength(662); expect(JSON.stringify(view.blocks)).toBe(original);
  expect(source.children[0]).toMatchObject({ tagName: "span", attributes: { class: "sdk-field-line", "data-word-toc-target": "h0" } });
  expect(candidate.blocks[0]!.runs![0]!.embed!.itemId).toBe(paragraph.runs[0]!.embed.itemId);
  expect(projectWordV3TocCandidate(view, "missing", entries)).toBe(view);
});

it("normalizes a native cross-chunk begin/end TOC with nested PAGEREF caches while preserving same-paragraph surroundings", async () => {
  const { InMemoryChunkStore, createWordKernelSession } = await import("@doffi/core"), { importDocxToChunkedPackage } = await import("@doffi/office");
  const { completeDocxV3Fixture } = await import("../shared/docx-v3-complete-fixture.js"), { planWordV3TocRefresh } = await import("../../../packages/editor/src/word-v3/toc-plan.js");
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "native-complex-toc", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 12, revisions: 0, tableRows: 2, complexToc: true, tocRows: 6, tocSharedText: true }), store, { documentId: "native-complex-toc", blocksPerChunk: 2 });
  const session = createWordKernelSession({ actorId: "candidate", store, clientOptions: { inlineFallback: true } }); await session.open();
  try {
    const ids = session.getStyles().word.chunks.filter(descriptor => descriptor.sectionIndex !== undefined).map(descriptor => descriptor.chunkId); await session.ensureChunksLoaded(ids);
    const views = ids.map(id => session.getChunk(id)!), fields = [...session.getStyles().word.metadata.word!.fields, ...views.flatMap(view => view.records.filter(record => record.field === "fields").map(record => record.value as unknown as import("../../../packages/editor/src/word-v3/toc-plan.js").WordV3TocField))], field = fields.find(value => /^\s*TOC\b/i.test(value.instruction))!;
    expect(field.endNodeId).toBeDefined(); expect(field.resultNodeIds!.length).toBeGreaterThan(6);
    const before = JSON.stringify(views.map(view => view.blocks)), entries = session.readOutline().map((heading, index) => ({ targetNodeId: heading.nodeId, text: heading.title, level: heading.level, pageLabel: String(index + 1) }));
    const plan = planWordV3TocRefresh(views, field, entries), candidates = views.map(view => plan.candidates.get(view.chunkId) ?? view), text = candidates.flatMap(view => view.blocks.map(node => node.text ?? "")).join("\n");
    expect(JSON.stringify(views.map(view => view.blocks))).toBe(before); expect(text).toContain("目录前同段正文"); expect(text).toContain("目录后同段正文"); expect(text).not.toContain("旧目录缓存");
    expect(plan.changes.filter(change => change.deleteNode)).toHaveLength(4); expect(plan.removedFieldIds).toHaveLength(6); expect(plan.field.endNodeId).toBeUndefined(); expect(plan.field.resultNodeIds).toBeUndefined();
    const oldBegin = views.flatMap(view => view.blocks.flatMap(node => node.runs ?? [])).find(run => run.embed?.source.attributes["data-node-id"] === field.nodeId)!.embed!;
    const newBegin = candidates.flatMap(view => view.blocks.flatMap(node => node.runs ?? [])).find(run => run.embed?.source.attributes["data-node-id"] === field.nodeId)!.embed!;
    expect(newBegin.itemId).toEqual(oldBegin.itemId); expect(newBegin.source.attributes["data-word-field"]).toBe("simple"); expect(newBegin.source.attributes.class).toContain("sdk-field-display sdk-field-lines"); expect(newBegin.source.children).toHaveLength(12);
    expect(candidates.flatMap(view => view.records.filter(record => record.field === "fields")).every(record => !plan.removedFieldIds.includes(String((record.value as { nodeId: string }).nodeId)))).toBe(true);
  } finally { await session.dispose(); }
});
