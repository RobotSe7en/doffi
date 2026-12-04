import { expect, it } from "vitest";
import type { WordChunkView, WordSourceElement } from "@doffi/core";
import { projectWordV3TocCandidate } from "../src/word-v3/fields.js";
it("projects a 662-line TOC candidate without mutating source, ItemIds or unrelated nodes", () => {
  const field: WordSourceElement = { kind: "element", tagName: "span", attributes: { "data-node-id": "toc", "data-word-field": "simple" }, children: [{ kind: "text", text: "cached" }] };
  const paragraph = { nodeId: "p", kind: "paragraph", tagName: "p", attributes: { "data-node-id": "p" }, properties: {}, children: [], text: "\ufffc", runs: [{ from: 0, to: 1, text: "\ufffc", path: [], marks: {}, embed: { itemId: { actor: "source", seq: 1 }, kind: "field" as const, source: field, path: [] } }] };
  const view: WordChunkView = { chunkId: "c", blocks: [paragraph], nodes: new Map([["p", paragraph]]), records: [], annotations: [], suggestions: [], headings: [] };
  const original = JSON.stringify(view.blocks), entries = Array.from({ length: 662 }, (_, index) => ({ targetNodeId: "h" + index, text: "章节" + index, level: index % 3 + 1, pageLabel: String(index + 1) }));
  const candidate = projectWordV3TocCandidate(view, "toc", entries), source = candidate.blocks[0]!.runs![0]!.embed!.source;
  expect(candidate).not.toBe(view); expect(source.children).toHaveLength(662); expect(JSON.stringify(view.blocks)).toBe(original);
  expect(source.children[0]).toMatchObject({ tagName: "div", attributes: { class: "sdk-field-line", "data-word-toc-target": "h0" } });
  expect(candidate.blocks[0]!.runs![0]!.embed!.itemId).toBe(paragraph.runs[0]!.embed.itemId);
  expect(projectWordV3TocCandidate(view, "missing", entries)).toBe(view);
});
