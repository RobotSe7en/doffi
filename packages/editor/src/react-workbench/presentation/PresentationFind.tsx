import { useEffect, useRef, useState, type ReactElement } from "react";
import { presentationV3TableCells } from "../../editors/presentation/state.js";
import type { PresentationRuntime } from "./presentation-runtime.js";

interface Match {
  chunkId: string;
  objectId: string;
  sourceId: string;
  from: number;
  to: number;
  index: number;
}
interface Results { current?: Match; total: number }

/** Scan only on an explicit request. Retain at most three candidate ranges,
 * including the wrap-around matches, even for a single-character query. */
async function search(
  runtime: PresentationRuntime,
  query: string,
  exactCase: boolean,
  direction: -1 | 1,
  previous: Match | undefined,
  signal: AbortSignal,
): Promise<Results> {
  const { session, stage } = runtime.editor;
  const literal = query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const pattern = new RegExp(literal, exactCase ? "gu" : "giu");
  const slides = session.getSlides();
  const active = Math.max(0, slides.findIndex(s => s.chunkId === stage.activeChunkId));
  const resume = previous && previous.chunkId === stage.activeChunkId;
  let first: Match | undefined, last: Match | undefined, current: Match | undefined, total = 0;
  for (const [index, slide] of slides.entries()) {
    if (signal.aborted || runtime.disposed) break;
    const view = session.getSlide(slide.chunkId) ?? await session.loadSlide(slide.chunkId);
    if (signal.aborted || runtime.disposed) break;
    for (const object of view.objects) {
      const ids = object.kind === "table"
        ? presentationV3TableCells(view, object.nodeId).map(cell => cell.cellNodeId)
        : object.kind === "geometry" || object.kind === "text" ? [object.nodeId] : [];
      for (const sourceId of ids) {
        const text = view.nodes.get(sourceId)?.text;
        if (!text) continue;
        for (const occurrence of text.matchAll(pattern)) {
          const from = occurrence.index;
          last = { chunkId: slide.chunkId, objectId: object.nodeId, sourceId, from, to: from + occurrence[0].length, index: ++total };
          first ??= last;
          if (resume ? total === previous.index + direction : direction > 0 ? index >= active && !current : index <= active)
            current = last;
        }
      }
    }
    if (index % 16 === 15) await new Promise(resolve => setTimeout(resolve, 0));
  }
  current ??= direction > 0 ? first : last;
  return current ? { current, total } : { total };
}

/** Keep the input focused. A view-only overlay also works in read-only mode
 * and survives a repaint without modifying slides, text runs or history. */
function highlight(runtime: PresentationRuntime, match: Match): () => void {
  const { stage } = runtime.editor;
  const marks: HTMLElement[] = [];
  const clear = (): void => { marks.splice(0).forEach(mark => mark.remove()); };
  const paint = (): void => {
    clear();
    const slide = stage.slide;
    if (!slide || stage.activeChunkId !== match.chunkId) return;
    const object = stage.objectElement(match.objectId);
    const target = match.objectId === match.sourceId
      ? object?.querySelector<HTMLElement>("[data-presentation-text-object]")
      : [...object?.querySelectorAll<HTMLElement>("[data-presentation-table-cell]") ?? []].find(cell => cell.dataset.nodeId === match.sourceId);
    if (!target) return;
    const frame = slide.getBoundingClientRect(), scale = stage.scale, document = slide.ownerDocument;
    const walker = document.createTreeWalker(target, 4);
    let offset = 0;
    for (let leaf = walker.nextNode(); leaf && offset < match.to; leaf = walker.nextNode()) {
      if (leaf.parentElement?.closest(".sdk-ppt-marker")) continue;
      const length = leaf.textContent?.length ?? 0;
      const start = Math.max(0, match.from - offset), end = Math.min(length, match.to - offset);
      offset += length;
      if (start >= end) continue;
      const range = document.createRange();
      range.setStart(leaf, start);
      range.setEnd(leaf, end);
      for (const rect of range.getClientRects()) {
        const mark = document.createElement("div");
        mark.className = "wb-ppt-match";
        mark.setAttribute("aria-hidden", "true");
        // The slide lives in its own shadow root, outside workbench CSS.
        Object.assign(mark.style, {
          position: "absolute", pointerEvents: "none", zIndex: "10",
          background: "rgba(255, 202, 40, .45)", outline: "1px solid #ca8a04",
          left: (rect.left - frame.left) / scale + "px", top: (rect.top - frame.top) / scale + "px",
          width: rect.width / scale + "px", height: rect.height / scale + "px",
        });
        marks.push(mark);
        slide.append(mark);
      }
    }
  };
  const offSlide = stage.onSlide(paint), offResize = stage.onResize(paint);
  paint();
  return () => { offSlide(); offResize(); clear(); };
}

export function PresentationFind({ runtime, request, onClose }: {
  runtime: PresentationRuntime;
  request: number;
  onClose: () => void;
}): ReactElement {
  const input = useRef<HTMLInputElement>(null);
  const task = useRef<AbortController | null>(null);
  const [query, setQuery] = useState(""), [exactCase, setCase] = useState(false);
  const [results, setResults] = useState<Results>();
  const reset = (): void => { task.current?.abort(); setResults(undefined); };
  const close = (): void => {
    reset();
    onClose();
    runtime.editor.focusTextSelection();
  };
  useEffect(() => {
    input.current?.focus();
    input.current?.select();
  }, [request]);
  useEffect(() => {
    const unsubscribe = runtime.editor.session.onChange(reset);
    return () => { task.current?.abort(); unsubscribe(); };
  }, [runtime]);
  useEffect(() => {
    return results?.current ? highlight(runtime, results.current) : undefined;
  }, [runtime, results]);
  const move = (direction: -1 | 1): void => {
    if (!query || runtime.unavailable()) return;
    task.current?.abort();
    const { signal } = task.current = new AbortController();
    void runtime.run(async () => {
      const next = await search(runtime, query, exactCase, direction, results?.current, signal);
      if (signal.aborted || runtime.disposed) return;
      const { current } = next;
      if (current) {
        if (runtime.editor.stage.activeChunkId !== current.chunkId) await runtime.editor.showSlide(current.chunkId);
        if (signal.aborted || runtime.disposed) return;
        runtime.editor.select([current.objectId]);
      }
      setResults(next);
      input.current?.focus();
    }, false).catch(error => { if (!signal.aborted) runtime.report(error); });
  };
  return (
    <section className="wb-ppt-find" aria-label="查找幻灯片文本" onKeyDown={event => {
      if (event.nativeEvent.isComposing) return;
      if (event.key === "Escape") { event.preventDefault(); close(); }
      if (event.key === "Enter" && event.target === input.current) {
        event.preventDefault();
        move(event.shiftKey ? -1 : 1);
      }
    }}>
      <input ref={input} type="search" aria-label="幻灯片查找内容" placeholder="查找" value={query}
        onChange={event => { reset(); setQuery(event.currentTarget.value); }} />
      <span role="status">{results && (results.current ? results.current.index + " / " + results.total : "未找到")}</span>
      <button type="button" aria-label="上一个匹配" disabled={!query || runtime.unavailable()} onClick={() => move(-1)}>↑</button>
      <button type="button" aria-label="下一个匹配" disabled={!query || runtime.unavailable()} onClick={() => move(1)}>↓</button>
      <button type="button" aria-label="关闭查找" onClick={close}>×</button>
      <label><input type="checkbox" checked={exactCase} onChange={event => {
        reset(); setCase(event.currentTarget.checked);
      }} />区分大小写</label>
    </section>
  );
}
