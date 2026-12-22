import type { WordNodeView, WordSourceElement, WordSourceNode } from "@doffi/core";
import { wordDomData, type WordDomData } from "./chunk-dom.js";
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
/** Column projection moves individual rows, leaving their common paragraph in
 * the narrow logical flow. Its bounding box can miss a whole physical column.
 * Capture each row once, with no dependency on gaps or rows on other pages. */
export function columnDirectory(element: HTMLElement, field: HTMLElement, origin: DOMRect, pitch: number): {
  first: number; last: number; startTop: number;
  fragment(page: number): Omit<WordPageFragment, "blockId" | "page"> | undefined;
} | undefined {
  const pages = new Map<number, { top: number; bottom: number; left: number; right: number; rows: WordDomData[] }>();
  let startTop: number | undefined;
  for (const line of field.querySelectorAll<HTMLElement>(":scope > .sdk-field-line")) {
    const box = line.getBoundingClientRect();
    const page = Math.max(0, Math.floor((box.top - origin.top + .1) / pitch));
    const x = box.left - origin.left, y = Math.max(0, box.top - origin.top - page * pitch);
    startTop ??= page * pitch + y;
    let group = pages.get(page);
    if (!group) pages.set(page, group = { top: y, bottom: y, left: x, right: x, rows: [] });
    group.top = Math.min(group.top, y); group.bottom = Math.max(group.bottom, y + box.height);
    group.left = Math.min(group.left, x); group.right = Math.max(group.right, x + box.width);
    const data = wordDomData(line);
    // The page origin stays fixed even when a second batch expands the
    // wrapper upward or sideways. Do not rewrite already published rows.
    const style = (data.attrs.style ?? "") + `;position:absolute;width:${box.width}px;left:calc(${x}px - var(--word-toc-x));top:calc(${y}px - var(--word-toc-y))`;
    group.rows.push({ ...data, attrs: { ...data.attrs, style } });
  }
  if (startTop === undefined) return;
  const first = Math.min(...pages.keys()), last = Math.max(...pages.keys());
  const slice = (parent: HTMLElement, page: number, rows: WordDomData[]): WordDomData => {
    const children: (WordDomData | string)[] = [];
    if (parent === field) children.push(...rows);
    else {
      let before = true;
      for (const child of parent.childNodes) {
        if (child.contains(field)) {
          children.push(slice(child as HTMLElement, page, rows)); before = false;
        } else if (page === (before ? first : last)) {
          if (child.nodeType === 1 && !(child as Element).classList.contains("sdk-page-gap")) children.push(wordDomData(child as Element));
          if (child.nodeType === 3) children.push(child.nodeValue ?? "");
        }
      }
    }
    const attrs = Object.fromEntries([...parent.attributes].filter(a => a.name !== "src").map(a => [a.name, a.value]));
    attrs.style = (attrs.style ?? "") + ";position:static";
    return { tag: parent.localName, attrs, children };
  };
  return { first, last, startTop, fragment(page: number) {
    const group = pages.get(page);
    if (!group) return;
    return { topPx: group.top, leftPx: group.left, widthPx: group.right - group.left, heightPx: group.bottom - group.top,
      data: slice(element, page, group.rows) };
  } };
}
export function appendDirectoryFragment(fragments: WordPageFragment[], unit: DirectoryUnit | undefined, next: WordPageFragment,
    firstPage: number, last: boolean, style: string, columns = false): void {
  let i = fragments.length - 1;
  while (i >= 0 && fragments[i]!.page === next.page && fragments[i]!.blockId !== next.blockId) i--;
  const prior = i >= 0 && fragments[i]!.page === next.page ? fragments[i] : undefined;
  const data = unit ? combine(unit, next.data, prior?.data) : next.data;
  const start = prior ?? next;
  const topPx = Math.min(start.topPx, next.topPx), leftPx = Math.min(start.leftPx, next.leftPx);
  const widthPx = Math.max(start.leftPx + start.widthPx, next.leftPx + next.widthPx) - leftPx;
  const heightPx = Math.max(start.topPx + (start.heightPx ?? 0), next.topPx + (next.heightPx ?? 0)) - topPx;
  if (columns) style += `;position:static;--word-toc-x:${leftPx}px;--word-toc-y:${topPx}px;height:${heightPx}px`;
  const fragment = { ...next, topPx, leftPx, widthPx, heightPx, data: { ...data, attrs: {
    ...data.attrs, style: style + directoryEdges(next.page === firstPage, last),
  } } };
  if (!prior) fragments.push(fragment);
  else fragments[i] = { ...fragment,
    ...(next.lineBands ? { lineBands: [...(prior.lineBands ?? []), ...next.lineBands] } : {}) };
}
