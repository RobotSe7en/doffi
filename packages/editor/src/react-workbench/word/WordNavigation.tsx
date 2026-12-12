import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

type Props = { readonly runtime: WordWorkbenchRuntime };
export function WordNavigationTabs({ runtime: r }: Props): ReactElement {
  return (
    <div role="tablist" aria-label="导航窗格" className="wb-word-nav-tabs">
      {(["标题", "页面", "结果"] as const).map((label) => (
        <button
          key={label}
          type="button"
          role="tab"
          aria-selected={label === (r.findVisible ? "结果" : r.navigationTab)}
          onClick={() => {
            if (label === "结果") r.showFind(false);
            else {
              r.navigationTab = label;
              r.findVisible = false;
              r.outlineVisible = true;
              r.refresh();
            }
          }}
        >
          {label}
        </button>
      ))}
    </div>
  );
}

const step = 172;
type FragmentNode = {
  readonly tag: string;
  readonly children: readonly (FragmentNode | string)[];
};
function text(node: FragmentNode): string {
  if (node.tag === "img") return "▧";
  return node.children
    .map((c) => (typeof c === "string" ? c : text(c)))
    .join("");
}
/** Paint a reduced page from the same measured fragments as the live
 * viewport. No duplicate editing surfaces, asset requests or page DOM. */
function PagePreview({
  runtime: r,
  index,
  revision,
}: {
  readonly runtime: WordWorkbenchRuntime;
  readonly index: number;
  readonly revision: number;
}): ReactElement {
  const ref = useRef<HTMLCanvasElement>(null);
  const view = r.editor.canvas,
    layout = view.layout,
    pool = view.measurePool;
  useEffect(() => {
    const target = ref.current;
    if (!target || index >= layout.pageCount()) return;
    let cancelled = false;
    const paint = async () => {
      const band = layout.page(index);
      for (const part of band.chunkSlices) {
        if (cancelled) return;
        if (!pool.get(part.chunkId))
          await pool.request(part.chunkId, "background");
      }
      if (cancelled || layout !== view.layout || index >= layout.pageCount())
        return;
      const page = layout.page(index),
        scale = Math.min(118 / page.rect.width, 142 / page.rect.height);
      target.width = Math.round(page.rect.width * scale * 2);
      target.height = Math.round(page.rect.height * scale * 2);
      target.style.width = target.width / 2 + "px";
      target.style.height = target.height / 2 + "px";
      const ctx = target.getContext("2d")!;
      ctx.scale(scale * 2, scale * 2);
      ctx.fillStyle = "white";
      ctx.fillRect(0, 0, page.rect.width, page.rect.height);
      ctx.fillStyle = "#35383d";
      ctx.textBaseline = "top";
      for (const part of page.chunkSlices) {
        const local = index - layout.firstPageForChunk(part.chunkId);
        for (const frag of pool.get(part.chunkId)?.fragments ?? []) {
          if (frag.page !== local) continue;
          const content = text(frag.data).trim();
          const bands = frag.lineBands,
            lines = Math.max(1, bands?.length ?? 0);
          const left = (page.setup.margins.left * 4) / 3 + frag.leftPx;
          const top = (page.setup.margins.top * 4) / 3 + frag.topPx;
          const count = Math.ceil(content.length / lines);
          if (!content) {
            if (frag.heightPx && frag.heightPx > 25) {
              ctx.strokeStyle = "#9aabba";
              ctx.strokeRect(left, top, frag.widthPx, frag.heightPx);
            }
            continue;
          }
          for (let i = 0; i < lines; i++) {
            const band = bands?.[i];
            ctx.font =
              (band
                ? Math.min(28, Math.max(11, (band.bottom - band.top) * 0.8))
                : 15) + "px sans-serif";
            ctx.fillText(
              content.slice(i * count, (i + 1) * count),
              left,
              top + (band?.top ?? 0),
              frag.widthPx,
            );
          }
        }
      }
    };
    void paint().catch((error) => {
      if (
        !cancelled &&
        view.measurePool === pool &&
        error?.code !== "OperationCancelled"
      )
        r.report(error);
    });
    return () => {
      cancelled = true;
    };
  }, [view, layout, pool, index, revision]);
  return (
    <button
      type="button"
      className="wb-word-page-preview"
      aria-label={"转到第 " + (index + 1) + " 页"}
      aria-current={r.state.pageIndex === index ? "page" : undefined}
      style={{ top: index * step, height: step }}
      onClick={() =>
        void r
          .run(() => view.jumpToPage(index), false, false)
          .catch((e) => r.report(e))
      }
    >
      <canvas ref={ref} aria-hidden="true" />
      <span>{index + 1}</span>
    </button>
  );
}

export function WordPageList({ runtime: r }: Props): ReactElement {
  const ref = useRef<HTMLDivElement>(null);
  const count = r.state.pageCount;
  const [revision, changed] = useState(0);
  useEffect(() => r.editor.session.subscribe(() => changed((v) => v + 1)), [r]);
  const [window, setWindow] = useState({
    start: Math.max(0, r.state.pageIndex - 1),
    length: 5,
  });
  useEffect(() => {
    const el = ref.current!;
    el.scrollTop = Math.max(
      0,
      r.state.pageIndex * step - (el.clientHeight - step) / 2,
    );
    const update = () => {
      const start = Math.max(0, Math.floor(el.scrollTop / step) - 1),
        length = Math.ceil(el.clientHeight / step) + 2;
      setWindow((old) =>
        old.start === start && old.length === length ? old : { start, length },
      );
    };
    const observer = new ResizeObserver(update);
    observer.observe(el);
    el.addEventListener("scroll", update);
    update();
    return () => {
      observer.disconnect();
      el.removeEventListener("scroll", update);
    };
  }, [r]);
  return (
    <div
      ref={ref}
      className="wb-word-pages"
      role="navigation"
      aria-label="页面缩略图"
    >
      <div style={{ height: count * step, position: "relative" }}>
        {Array.from(
          {
            length: Math.max(0, Math.min(count - window.start, window.length)),
          },
          (_, i) => (
            <PagePreview
              key={window.start + i}
              runtime={r}
              index={window.start + i}
              revision={revision}
            />
          ),
        )}
      </div>
    </div>
  );
}
