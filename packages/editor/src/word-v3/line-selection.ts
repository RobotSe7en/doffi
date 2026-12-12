import { wordParagraphContentEnd } from "@doffi/core";
import { wordV3DomPoint, type WordV3Range, type WordV3Selection } from "./selection.js";

const arrow = "<svg xmlns='http://www.w3.org/2000/svg' width='20' height='23'><path d='M18 2L18 17L14 13L11 20L8 18L11 12L5 12Z' fill='white' stroke='#212832' stroke-width='1.2'/></svg>";
const cursor = 'url("data:image/svg+xml,' + encodeURIComponent(arrow) + '") 18 2, default';

export function wordMarginPage(event: MouseEvent): HTMLElement | undefined {
  const target = event.target as HTMLElement;
  if (!target.classList.contains("word-v3-page")) return;
  const body = target.querySelector(".word-v3-body")?.getBoundingClientRect();
  if (body && event.clientX < body.left - 3 && event.clientY >= body.top && event.clientY < body.bottom) return target;
  return undefined;
}

// Use painted line bands, so soft wraps, zoom and page fragments all resolve
// to the same UTF-16 positions used by the editor's normal selection.
function hitLine(stage: HTMLElement, page: Element, y: number): WordV3Range | undefined {
  const body = page.querySelector(".word-v3-body");
  if (!body) return;
  const block = [...body.querySelectorAll("p,h1,h2,h3,h4,h5,h6,li,blockquote")].find(node => {
    if (node.closest("td,th,[data-word-drawing],[data-office-story=textBox]")) return false;
    const rect = node.getBoundingClientRect();
    return y >= rect.top && y < rect.bottom;
  });
  if (!block) return;
  const doc = stage.ownerDocument, range = doc.createRange();
  range.selectNodeContents(block);
  const distance = (r: DOMRect) => Math.max(0, r.top - y, y - r.bottom);
  const band = [...range.getClientRects()].filter(r => r.width && r.height).sort((a, b) => distance(a) - distance(b))[0];
  if (!band || distance(band) > Math.max(12, band.height * .75)) return;
  const walker = doc.createTreeWalker(block, 4);
  let anchor, focus;
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (!node.parentElement?.closest("[data-word-source-node]")) continue;
    const text = node.textContent!, offsets = [0];
    for (const char of text) offsets.push(offsets[offsets.length - 1]! + char.length);
    const bound = (after: boolean): number => {
      let lo = 0, hi = offsets.length - 1;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        range.setStart(node!, offsets[mid]!);
        range.setEnd(node!, offsets[mid + 1]!);
        const rect = range.getBoundingClientRect();
        if (after ? rect.top < band.bottom - 1 : rect.bottom <= band.top + 1) lo = mid + 1;
        else hi = mid;
      }
      return offsets[lo]!;
    };
    const from = bound(false), to = bound(true);
    if (from >= to) continue;
    anchor ??= wordV3DomPoint(stage, node, from);
    focus = wordV3DomPoint(stage, node, to);
  }
  return anchor && focus ? { anchor, focus } : undefined;
}

export function bindWordMargin(stage: HTMLElement, selection: WordV3Selection, enabled: () => boolean, changed: () => void, onError: (error: unknown) => void): () => void {
  const controller = new AbortController(), options = { signal: controller.signal };
  let hover: HTMLElement | undefined, drag: WordV3Range | undefined, paragraph = false;
  const clear = () => { if (hover) hover.style.removeProperty("cursor"); hover = undefined; };
  const whole = ({ anchor }: WordV3Range): WordV3Range => {
    const node = selection.session.getChunk(anchor.chunkId)!.nodes.get(anchor.nodeId)!;
    return { anchor: { ...anchor, offset: 0 }, focus: { ...anchor, offset: wordParagraphContentEnd(node) } };
  };
  const extend = (start: WordV3Range, end: WordV3Range) => {
    if (selection.compare(end.anchor, start.anchor) < 0) selection.set(start.focus, end.anchor);
    else selection.set(start.anchor, end.focus);
    changed();
  };
  stage.addEventListener("mousedown", event => {
    if (event.button || !enabled()) return;
    const page = wordMarginPage(event), line = page && hitLine(stage, page, event.clientY);
    if (!line) return;
    event.preventDefault();
    stage.focus({ preventScroll: true });
    if (event.detail >= 3 || event.ctrlKey || event.metaKey) {
      void selection.selectAll().then(changed, onError);
      return;
    }
    paragraph = event.detail === 2;
    const unit = paragraph ? whole(line) : line, anchor = event.shiftKey && selection.range?.anchor;
    drag = anchor ? { anchor, focus: anchor } : unit;
    extend(drag, unit);
  }, options);
  stage.addEventListener("mousemove", event => {
    if (!event.buttons) drag = undefined;
    const page = enabled() ? wordMarginPage(event) : undefined;
    if (page !== hover) {
      clear();
      if (page) { hover = page; page.style.cursor = cursor; }
    }
    if (!drag || !enabled()) return;
    const paper = (event.target as Element).closest(".word-v3-page");
    const line = paper && hitLine(stage, paper, event.clientY);
    if (line) extend(drag, paragraph ? whole(line) : line);
  }, options);
  stage.addEventListener("mouseleave", clear, options);
  stage.ownerDocument.addEventListener("mouseup", () => { drag = undefined; }, options);
  return () => { clear(); controller.abort(); };
}
