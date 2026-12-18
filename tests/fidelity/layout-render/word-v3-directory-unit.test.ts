import { expect, it } from "vitest";
import { createWordTocResult, type WordNodeView, type WordSourceElement, type WordStyles } from "@doffi/core";
import { appendDirectoryFragment, directoryUnit, wordNodeCost } from "../../../packages/render/src/word-v3/directory-unit.js";
import { applyWordTheme, type WordDomData } from "../../../packages/render/src/word-v3/chunk-dom.js";
import type { WordPageFragment } from "../../../packages/render/src/word-v3/measure-pool.js";

function paragraph(count: number): WordNodeView {
  const span: WordSourceElement = { kind: "element", tagName: "span", attributes: {}, children: [] };
  const field = createWordTocResult({ ...span, attributes: { "data-node-id": "toc" } },
    Array.from({ length: count }, (_, index) => ({ level: 1, pageLabel: String(index), targetNodeId: "h" + index, text: "目录" + index })));
  const source = { ...span, children: [{ ...span, children: [field] }] };
  const run = { from: 0, to: 1, path: [], marks: {}, text: "前" };
  return { nodeId: "para", tagName: "p", kind: "paragraph", attributes: { "data-word-numbering": "one" }, properties: {},
    text: "前\ufffc后", children: [], runs: [run,
      { ...run, from: 1, to: 2, text: "\ufffc", embed: { itemId: { actor: "source", seq: 1 }, kind: "native-inline", source, path: [] } },
      { ...run, from: 2, to: 3, text: "后" }] };
}

it("keeps ordinary directories intact and bounds nested field batches including source siblings", () => {
  const ordinary = paragraph(256);
  expect(directoryUnit(ordinary, 0, wordNodeCost(ordinary))).toBeUndefined();
  expect(directoryUnit(ordinary, 0, 900)!.end).toBeLessThan(128);
  const node = paragraph(257), first = directoryUnit(node, 0, 7900)!;
  expect(first.end).toBe(128); expect(first.block.runs!.map(run => run.text)).toEqual(["前", "\ufffc"]);
  expect(first.block.attributes["data-word-numbering"]).toBe("one");
  const middle = directoryUnit(node, 128, 7900)!, last = directoryUnit(node, 256, 7900)!;
  expect(middle.block.runs!.map(run => run.text)).toEqual(["\ufffc"]);
  expect(last.block.runs!.map(run => run.text)).toEqual(["\ufffc", "后"]);
  for (const part of [middle, last]) {
    expect(part.block.attributes["data-word-numbering-off"]).toBe("true");
    expect(part.block.attributes["data-word-numbering"]).toBeUndefined();
  }
  expect(directoryUnit(node, 0, 7900, 2)!.end).toBe(2);
  expect(node.runs).toHaveLength(3);
});

it("joins same-page directory slices once without mutating an already published fragment", () => {
  const node = paragraph(257), fragments: WordPageFragment[] = [];
  const span = (children: WordDomData["children"], attrs = {}): WordDomData => ({ tag: "span", attrs, children });
  const fragment = (topPx: number, label: string): WordPageFragment => {
    const field = span([span([label], { class: "sdk-field-line" })], { class: "sdk-field-lines", "data-node-id": "toc" });
    const run = span([span([field])], { "data-word-source-node": "para", "data-word-from": "100", "data-word-to": "200" });
    const data = span(topPx === 0 ? ["前", run] : [run, "后"]);
    return { page: 4, blockId: "para", topPx, leftPx: 1, widthPx: 200, heightPx: 20, data };
  };
  appendDirectoryFragment(fragments, directoryUnit(node, 0, 7900)!, fragment(0, "甲"), 4, false, "");
  const prior = fragments[0]!, snapshot = structuredClone(prior);
  appendDirectoryFragment(fragments, directoryUnit(node, 128, 7900)!, fragment(20, "乙"), 4, true, "");
  expect(fragments).toHaveLength(1); expect(prior).toEqual(snapshot); expect(fragments[0]).not.toBe(prior);
  expect(fragments[0]).toMatchObject({ heightPx: 40, data: { children: ["前", {
    attrs: { "data-word-from": "1", "data-word-to": "2" },
    children: [{ children: [{ children: [{ children: ["甲"] }, { children: ["乙"] }] }] }],
  }, "后"] } });
});

it("keeps the full bounds when the next slice starts higher in the second column", () => {
  const node = paragraph(257), fragments: WordPageFragment[] = [];
  const first: WordPageFragment = { page: 0, blockId: "para", topPx: 80, leftPx: 0, widthPx: 200, heightPx: 20,
    data: { tag: "span", attrs: { class: "sdk-field-lines", "data-node-id": "toc" }, children: ["甲"] } };
  appendDirectoryFragment(fragments, directoryUnit(node, 0, 7900), first, 0, false, "", true);
  const prior = fragments[0]!;
  appendDirectoryFragment(fragments, directoryUnit(node, 128, 7900),
    { ...first, leftPx: 220, topPx: 0, heightPx: 30, data: { ...first.data, children: ["乙"] } }, 0, true, "", true);
  expect(prior).toMatchObject({ topPx: 80, heightPx: 20, data: { children: ["甲"] } });
  expect(fragments).toMatchObject([{ topPx: 0, leftPx: 0, widthPx: 420, heightPx: 100, data: { children: ["甲", "乙"] } }]);
});

it("coordinates theme writes for a shared sheet without reading its text", () => {
  const writes: string[] = [];
  const sheet = { get textContent(): string { throw new Error("unexpected DOM read"); }, set textContent(css: string) { writes.push(css); } } as HTMLStyleElement;
  const a = { themeCss: "p{color:red}" } as WordStyles, b = { themeCss: "p{color:blue}" } as WordStyles;
  for (const styles of [a, { ...a }, b, b, a]) applyWordTheme(sheet, styles);
  expect(writes).toEqual([a.themeCss, b.themeCss, a.themeCss]);
});
