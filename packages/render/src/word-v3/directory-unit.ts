import type { WordNodeView, WordSourceElement, WordSourceNode } from "@doffi/core";
import type { WordDomData } from "./chunk-dom.js";
import type { WordPageFragment } from "./measure-pool.js";

// Embedded fields and opaque native fallbacks can contain thousands of source
// nodes behind one CRDT item. Count that complete subtree before creating DOM.
function wordSourceCost(node: WordSourceNode): number { return 1 + (node.kind === "element" ? node.children.reduce((total, child) => total + wordSourceCost(child), 0) : 0); }
export function wordNodeCost(node: WordNodeView): number {
  const opaque = node.properties.opaque as unknown as WordSourceNode | undefined;
  if (opaque) return wordSourceCost(opaque);
  return 1 + (node.runs?.reduce((n, r) => n + 1 + r.path.length + (r.embed ? wordSourceCost(r.embed.source) : 1), 0) ?? 0)
    + node.children.reduce((n, c) => n + wordNodeCost(c), 0);
}

const fieldLines = (attrs: Readonly<Record<string, string>>): boolean => /(?:^|\s)sdk-field-lines(?:\s|$)/.test(attrs.class ?? "");
interface Field {
  readonly source: WordSourceElement;
  slice(from: number, to: number): WordSourceElement;
}
/** Keep native wrappers, including siblings outside the field, exactly once. */
function directory(source: WordSourceElement): Field | undefined {
  if (fieldLines(source.attributes)) return { source, slice: (from, to) => ({ ...source, children: source.children.slice(from, to) }) };
  for (const [i, child] of source.children.entries()) {
    if (child.kind !== "element") continue;
    const field = directory(child);
    if (field) return { source: field.source, slice: (from, to) => ({ ...source, children: [
      ...(!from ? source.children.slice(0, i) : []), field.slice(from, to),
      ...(to === field.source.children.length ? source.children.slice(i + 1) : []),
    ] }) };
  }
  return undefined;
}
export interface DirectoryUnit {
  readonly block: WordNodeView;
  readonly rows: number;
  readonly end: number;
  readonly id: string | undefined;
  readonly from: number;
  readonly to: number;
}
/** Slice only an oversized field. Source offsets and the Kernel embed stay
 * atomic. Leave room for script/language expansion and the measurement shell. */
export function directoryUnit(node: WordNodeView, start: number, maxNodes: number, cap = 128): DirectoryUnit | undefined {
  if (!node.runs || !/^(p|h[1-6]|li)$/.test(node.tagName)) return;
  const runs = node.runs;
  for (let i = 0; i < runs.length; i++) {
    const run = runs[i]!, embed = run.embed;
    if (!embed) continue;
    const field = directory(embed.source);
    if (!field) continue;
    const lines = field.source.children, rows = lines.length;
    if (!rows || rows <= 256 && wordNodeCost(node) <= maxNodes) continue;
    const attributes = { ...node.attributes };
    if (start) {
      delete attributes["data-word-numbering"]; delete attributes["data-word-level"];
      attributes["data-word-numbering-off"] = "true";
    }
    const slice = (end: number): WordNodeView => ({ ...node, attributes, runs: [
      ...(!start ? runs.slice(0, i) : []),
      { ...run, embed: { ...embed, source: field.slice(start, end) } },
      ...(end === rows ? runs.slice(i + 1) : []),
    ] });
    const limit = Math.floor(maxNodes / 3);
    let end = start, cost = wordNodeCost(slice(start));
    while (end < rows && end < start + cap) {
      cost += wordSourceCost(lines[end]!);
      if (end > start && cost > limit) break;
      end++;
    }
    let block = slice(end);
    if (end === rows && end > start + 1 && wordNodeCost(block) > limit) block = slice(--end);
    return { block, rows, end, id: field.source.attributes["data-node-id"], from: run.from, to: run.to };
  }
  return undefined;
}

export function directoryEdges(first: boolean, last: boolean): string {
  return (first ? "" : ";margin-top:0;padding-top:0;border-top:none;break-before:auto;text-indent:0") +
    (last ? "" : ";margin-bottom:0;padding-bottom:0;border-bottom:none;break-after:auto");
}

/** Find the common field through projected run and script wrappers. Rebuild
 * only the path to it. Progress snapshots keep their original immutable data. */
function directoryPath(data: WordDomData, id: string | undefined, path: number[] = []): number[] | undefined {
  if (fieldLines(data.attrs) && data.attrs["data-node-id"] === id) return path;
  for (const [i, child] of data.children.entries()) {
    if (typeof child === "string") continue;
    path.push(i);
    if (directoryPath(child, id, path)) return path;
    path.pop();
  }
  return undefined;
}
function combine(unit: DirectoryUnit, next: WordDomData, prior?: WordDomData): WordDomData {
  const path = directoryPath(next, unit.id);
  if (!path) return prior ? { ...prior, children: [...prior.children, ...next.children] } : next;
  const previous = prior && directoryPath(prior, unit.id);
  const visit = (right: WordDomData, left: WordDomData | undefined, depth: number): WordDomData => {
    const i = path[depth], j = previous?.[depth];
    if (i === undefined) return left ? { ...left, children: [...left.children, ...right.children] } : right;
    const parent = left ?? right;
    const attrs = parent.attrs["data-word-source-node"] === undefined ? parent.attrs :
      { ...parent.attrs, "data-word-from": String(unit.from), "data-word-to": String(unit.to) };
    return { ...parent, attrs, children: [
      ...(left && j !== undefined ? left.children.slice(0, j) : right.children.slice(0, i)),
      visit(right.children[i] as WordDomData, j === undefined ? undefined : left?.children[j] as WordDomData, depth + 1),
      ...right.children.slice(i + 1),
    ] };
  };
  const merged = visit(next, previous ? prior : undefined, 0);
  return prior && !previous ? { ...merged, children: [...prior.children, ...merged.children] } : merged;
}
export function appendDirectoryFragment(fragments: WordPageFragment[], unit: DirectoryUnit, next: WordPageFragment,
    firstPage: number, last: boolean, style: string): void {
  let i = fragments.length - 1;
  while (i >= 0 && fragments[i]!.page === next.page && fragments[i]!.blockId !== next.blockId) i--;
  const prior = i >= 0 && fragments[i]!.page === next.page ? fragments[i] : undefined;
  const data = combine(unit, next.data, prior?.data);
  const fragment = { ...(prior ?? next), data: { ...data, attrs: {
    ...data.attrs, style: style + directoryEdges(next.page === firstPage, last),
  } } };
  if (!prior) fragments.push(fragment);
  else fragments[i] = { ...fragment, heightPx: next.topPx + (next.heightPx ?? 0) - prior.topPx,
    ...(next.lineBands ? { lineBands: [...(prior.lineBands ?? []), ...next.lineBands] } : {}) };
}
