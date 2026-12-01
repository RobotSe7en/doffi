import type { PageSetup } from '@doffi/core';
import type { DocumentRenderReport } from '@doffi/render';

const blocks = 'p,h1,h2,h3,h4,h5,h6,li,td,th';
const selectionCursor = "url(\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='20' height='23' viewBox='0 0 20 23'%3E%3Cpath d='M18 2L18 17L14 13L11 20L8 18L11 12L5 12Z' fill='white' stroke='%23212832' stroke-width='1.2'/%3E%3C/svg%3E\") 18 2, default";
/** Word's left selection bar uses rendered lines, including soft wraps. It
 * changes the native selection only; input/history retain their existing owner. */
export function bindWordLineSelection(frame: Document, root: HTMLElement, options: { signal: AbortSignal; enabled(): boolean; ignored(node: Node): boolean; layout(): DocumentRenderReport | undefined; setup(): Readonly<PageSetup>; changed(): void }): void {
  // A text box owns its own input area. Its leading text is never the page's
  // left selection bar, regardless of the box's position or inner margins.
  if (root.dataset.officeStory === 'textBox' || root.dataset.sdkWordTextStory) return;
  const cursorStyle = frame.createElement('style'); cursorStyle.textContent = `html[data-doffi-line-cursor],html[data-doffi-line-cursor] *{cursor:${selectionCursor}!important}`; frame.head.append(cursorStyle);
  const clearCursor = (): void => { frame.documentElement.removeAttribute('data-doffi-line-cursor'); };
  frame.documentElement.addEventListener('mouseleave', clearCursor, { signal: options.signal });
  let dragging: Range | undefined, dragUnit: 'line' | 'paragraph' | 'document' = 'line', anchorBlock: HTMLElement | undefined, pressed = false, scheduled: number | undefined, hoverScheduled: number | undefined, latest: { x: number; y: number } | undefined, hoverPoint: { x: number; y: number } | undefined, cursorActive = false;
  let cachedRootRect: DOMRect | undefined;
  const invalidateRect = (): void => { cachedRootRect = undefined; };
  frame.defaultView?.addEventListener('scroll', invalidateRect, { signal: options.signal, passive: true });
  frame.defaultView?.addEventListener('resize', invalidateRect, { signal: options.signal, passive: true });
  function rootRect(fresh = false): DOMRect {
    if (fresh || !cachedRootRect) cachedRootRect = root.getBoundingClientRect();
    return cachedRootRect;
  }
  function margin(x: number, y: number, extending = false, fresh = false): number | undefined {
    if (!options.enabled()) return;
    const box = rootRect(fresh), report = options.layout(), page = report?.layout === 'pages' ? report.pages.find(page => y >= box.top + page.rect.y * 4 / 3 && y < box.top + (page.rect.y + page.rect.height) * 4 / 3) : undefined;
    if (report?.layout === 'pages' && (!page || page.blank)) return;
    const setup = page?.setup ?? options.setup(), left = box.left + (page?.rect.x ?? 0) * 4 / 3, content = left + setup.margins.left * 4 / 3;
    if (!extending && (x < left || x >= content - 3)) return;
    return content;
  }
  function blockAtY(content: number, y: number): HTMLElement | undefined {
    const caret = frame.caretPositionFromPoint?.(content + 2, y), native = caret ? undefined : frame.caretRangeFromPoint?.(content + 2, y);
    const node = caret?.offsetNode ?? native?.startContainer, offset = caret?.offset ?? native?.startOffset;
    if (node && offset !== undefined && root.contains(node) && !options.ignored(node)) {
      const element = node.nodeType === 1 ? node as HTMLElement : node.parentElement, hit = element?.closest<HTMLElement>(blocks);
      if (hit && root.contains(hit) && !hit.closest('td,th')) {
        const rect = hit.getBoundingClientRect();
        if (rect.height > 0 && y >= rect.top - 2 && y <= rect.bottom + 2) return hit;
      }
    }
    let best: HTMLElement | undefined;
    for (const candidate of root.querySelectorAll<HTMLElement>(blocks)) {
      if (options.ignored(candidate) || candidate.closest('td,th')) continue;
      const rect = candidate.getBoundingClientRect();
      if (rect.height <= 0 || y < rect.top || y > rect.bottom) continue;
      if (!best || best.contains(candidate)) best = candidate;
    }
    return best;
  }
  function line(x: number, y: number, extending = false): { range: Range; block: HTMLElement } | undefined {
    const content = margin(x, y, extending, true); if (content === undefined) return;
    const block = blockAtY(content, y);
    if (!block) return;
    const all = frame.createRange(); all.selectNodeContents(block);
    const rects = [...all.getClientRects()].filter(rect => rect.width && rect.height);
    if (!rects.length) return;
    let band = rects.find(rect => y >= rect.top && y < rect.bottom);
    if (!band) {
      let best: DOMRect | undefined, bestDist = Infinity;
      for (const rect of rects) {
        const dist = y < rect.top ? rect.top - y : y > rect.bottom ? y - rect.bottom : 0;
        if (dist < bestDist) { bestDist = dist; best = rect; }
      }
      if (best && bestDist <= Math.max(12, best.height * 0.75)) band = best;
    }
    if (!band) return;
    const walker = frame.createTreeWalker(block, 4), result = frame.createRange(); let text: Node | null, found = false;
    while ((text = walker.nextNode())) {
      if (!text.textContent || options.ignored(text)) continue;
      const current = text, offsets = [0]; for (const character of current.textContent!) offsets.push(offsets.at(-1)! + character.length);
      const rect = (index: number): DOMRect | undefined => { const range = frame.createRange(); range.setStart(current, offsets[index]!); range.setEnd(current, offsets[index + 1]!); return [...range.getClientRects()].find(rect => rect.height > 0); };
      const lower = (after: boolean): number => { let low = 0, high = offsets.length - 1; while (low < high) { const middle = (low + high) >>> 1, current = rect(middle); const before = current && (after ? current.top < band.bottom - 1 : current.bottom <= band.top + 1); if (before) low = middle + 1; else high = middle; } return low; };
      const from = lower(false), to = lower(true); if (from >= to) continue;
      if (!found) { result.setStart(current, offsets[from]!); found = true; } result.setEnd(current, offsets[to]!);
    }
    return found ? { range: result, block } : undefined;
  }
  function select(range: Range): void {
    frame.defaultView!.focus(); if (root.isContentEditable) root.focus({ preventScroll: true });
    const selected = frame.getSelection()!; selected.removeAllRanges(); selected.addRange(range); options.changed();
  }
  frame.addEventListener('mousedown', event => {
    if (event.button !== 0) return;
    const selected = line(event.clientX, event.clientY); if (!selected) return;
    event.preventDefault(); event.stopImmediatePropagation(); pressed = true;
    if (event.detail >= 3 || event.ctrlKey || event.metaKey) { dragUnit = 'document'; anchorBlock = undefined; selected.range.selectNodeContents(root); }
    else if (event.detail === 2) { dragUnit = 'paragraph'; anchorBlock = selected.block; selected.range.selectNodeContents(selected.block); }
    else { dragUnit = 'line'; anchorBlock = undefined; }
    if (event.shiftKey) {
      const native = frame.getSelection(); if (native?.anchorNode && root.contains(native.anchorNode)) {
        const anchor = frame.createRange(); anchor.setStart(native.anchorNode, native.anchorOffset); anchor.collapse(true);
        if (selected.range.compareBoundaryPoints(0, anchor) < 0) selected.range.setEnd(anchor.startContainer, anchor.startOffset); else selected.range.setStart(anchor.startContainer, anchor.startOffset);
      }
    }
    dragging = selected.range.cloneRange(); select(selected.range);
  }, { signal: options.signal });
  function extend(): void {
    if (!dragging || !pressed || !latest || dragUnit === 'document') return;
    const selected = line(latest.x, latest.y, true); if (!selected) return;
    if (dragUnit === 'paragraph') {
      if (selected.block === anchorBlock) return;
      const blockRange = frame.createRange();
      blockRange.selectNodeContents(selected.block);
      const range = dragging.cloneRange();
      if (blockRange.compareBoundaryPoints(0, dragging) < 0) range.setStart(blockRange.startContainer, blockRange.startOffset);
      else range.setEnd(blockRange.endContainer, blockRange.endOffset);
      select(range);
      return;
    }
    const range = dragging.cloneRange();
    if (selected.range.compareBoundaryPoints(0, dragging) < 0) range.setStart(selected.range.startContainer, selected.range.startOffset);
    else range.setEnd(selected.range.endContainer, selected.range.endOffset);
    select(range);
  }
  const updateHoverCursor = (): void => {
    hoverScheduled = undefined;
    if (!hoverPoint) return;
    const inside = margin(hoverPoint.x, hoverPoint.y, false, true) !== undefined;
    if (inside !== cursorActive) {
      cursorActive = inside;
      frame.documentElement.toggleAttribute('data-doffi-line-cursor', inside);
    }
  };
  frame.addEventListener('mousemove', event => {
    hoverPoint = { x: event.clientX, y: event.clientY };
    if (hoverScheduled === undefined) {
      hoverScheduled = frame.defaultView!.requestAnimationFrame(updateHoverCursor);
    }
    if (!dragging || !pressed || !event.buttons) return;
    event.preventDefault(); latest = { x: event.clientX, y: event.clientY };
    if (scheduled === undefined) scheduled = frame.defaultView!.requestAnimationFrame(() => { scheduled = undefined; extend(); });
  }, { signal: options.signal });
  frame.addEventListener('mouseup', () => { extend(); if (pressed) options.changed(); pressed = false; dragging = undefined; anchorBlock = undefined; dragUnit = 'line'; latest = undefined; }, { signal: options.signal });
  frame.addEventListener('dblclick', event => { if (margin(event.clientX, event.clientY, false, true) !== undefined) event.preventDefault(); }, { signal: options.signal });
  frame.addEventListener('click', event => { if (margin(event.clientX, event.clientY, false, true) !== undefined && line(event.clientX, event.clientY)) event.preventDefault(); }, { signal: options.signal });
  options.signal.addEventListener('abort', () => { clearCursor(); cursorActive = false; cursorStyle.remove(); if (scheduled !== undefined) frame.defaultView!.cancelAnimationFrame(scheduled); if (hoverScheduled !== undefined) frame.defaultView!.cancelAnimationFrame(hoverScheduled); }, { once: true });
}
