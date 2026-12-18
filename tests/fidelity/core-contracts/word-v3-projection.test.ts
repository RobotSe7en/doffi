import { expect, it } from "vitest";
import { projectWordChunk, samePathElement, wordChunkHtml } from "../../../packages/core/src/word-v3/block-projection.js";
import type { ChunkProjectionSnapshot, KernelValue } from "../../../packages/core/src/kernel/types.js";
import type { WordStyles, WordSourceElement } from "../../../packages/core/src/word-v3/types.js";

const element = (id: string, tagName = "span", css = "original"): WordSourceElement => ({ kind: "element", tagName, attributes: { "data-node-id": id, class: css }, children: [] });
it("compares only own path attributes regardless of order or prototype", () => {
  const a = element("a");
  const attributes = Object.assign(Object.create(null) as Record<string, string>, { class: "original", "data-node-id": "a" });
  const b = { ...a, attributes };
  expect(samePathElement(a, a)).toBe(true);
  expect(samePathElement(a, b)).toBe(true);
  expect(samePathElement(a, { ...a, tagName: "a" })).toBe(false);
  expect(samePathElement(a, element("b"))).toBe(false);
  Object.assign(attributes, { hasOwnProperty: "shadow" });
  expect(samePathElement(a, b)).toBe(false);
  expect(samePathElement(b, a)).toBe(false);
  const inherited = Object.assign(Object.create({ class: "original" }) as Record<string, string>, { "data-node-id": "a" });
  expect(samePathElement(a, { ...a, attributes: inherited })).toBe(false);
});
it.each([[false, false], [true, false], [false, true], [true, true]])("projects inline format=%s/review=%s across text and embeddings without changing source paths", (format, review) => {
  const outer = element("outer"), revision = element("revision", "ins"), run = element("run"), image = { ...element("image", "img"), attributes: { "data-node-id": "image", src: "assets/test.png" } };
  const textPath = [outer, revision, run], embedPath = [outer, revision];
  const root: Record<string, KernelValue> = {};
  if (format) root["inline-format:run"] = element("run", "span", "updated") as unknown as KernelValue;
  if (review) root["record:review:revision"] = { field: "review", index: 0, value: { revision: { nodeId: "revision", kind: "insert" }, decision: "accept" } };
  const source: ChunkProjectionSnapshot = {
    chunkId: "one", text: "\u2029A\ufffcB\u2029", runs: [{ start: { actor: "a", seq: 1 }, text: "\u2029A\ufffcB\u2029", deleted: false }], marks: [], suggestions: [],
    nodes: [{ nodeId: "root", parentId: null, position: "0", nodeKind: "section-slice", deleted: false }, { nodeId: "p", parentId: "root", position: "0", nodeKind: "paragraph", deleted: false }],
    properties: { root, p: { tagName: "p", textRange: { start: { actor: "a", seq: 1 }, end: { actor: "a", seq: 5 } }, origins: [{ start: { actor: "a", seq: 2 }, end: { actor: "a", seq: 2 }, path: textPath }, { start: { actor: "a", seq: 4 }, end: { actor: "a", seq: 4 }, path: [outer, run] }], embeds: [{ itemId: { actor: "a", seq: 3 }, path: embedPath, source: image }] } } as unknown as ChunkProjectionSnapshot["properties"],
  };
  const view = projectWordChunk(source, {} as WordStyles), paragraph = view.nodes.get("p")!, runs = paragraph.runs!;
  expect(paragraph.text).toBe("A\ufffcB");
  expect(runs[0]!.path.map(value => value.attributes["data-node-id"])).toEqual(review ? ["outer", "run"] : ["outer", "revision", "run"]);
  expect(runs[0]!.path[runs[0]!.path.length - 1]!.attributes.class).toBe(format ? "updated" : "original");
  expect(runs[1]!.embed!.path.map(value => value.attributes["data-node-id"])).toEqual(review ? ["outer"] : ["outer", "revision"]);
  expect(runs[1]!.embed!.source).toBe(image);
  expect(textPath).toEqual([outer, revision, run]); expect(embedPath).toEqual([outer, revision]);
  expect(run.attributes.class).toBe("original");
  const html = wordChunkHtml(view);
  expect(html.includes('data-node-id="revision"')).toBe(!review);
  expect(html).toContain('src="assets/test.png"');
});
