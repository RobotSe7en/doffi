import { memo, useEffect, useReducer, useRef, useState } from "react";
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
// Compare just this page's current inputs. A prefix reflow can change the
// local page within a chunk even if that chunk was never edited.
function previewSource(r: WordWorkbenchRuntime, index: number, dirty: ReadonlyMap<string, number>) {
  const view = r.editor.canvas, { layout, measurePool: pool } = view;
  const { themeCss, word: { metadata } } = r.editor.session.getStyles();
  const page = layout.page(index);
  return {
    view, layout, pool, index, themeCss, theme: metadata.word?.theme,
    setup: metadata.sections[page.sectionIndex]?.pageSetup ?? metadata.pageSetup,
    slices: page.chunkSlices.map(slice => {
      const id = slice.chunkId, local = index - layout.firstPageForChunk(id), result = pool.get(id);
      const fragments = result && !result.metrics.estimated && result.metrics.startInsetPx === layout.chunkStartInset(id) &&
        result.metrics.precedingMarginPx === layout.precedingMargin(id) ? result.fragments.filter(f => f.page === local) : undefined;
      return { ...slice, local, dirty: dirty.get(id), measured: layout.getChunk(id), fragments };
    }),
  };
}
type Source = ReturnType<typeof previewSource>;
function sameSource(a: Source, b: Source): boolean {
  return a.layout === b.layout && a.pool === b.pool && a.index === b.index &&
    a.themeCss === b.themeCss && a.theme === b.theme && a.setup === b.setup &&
    a.slices.length === b.slices.length && a.slices.every((part, i) => {
      const next = b.slices[i]!;
      return part.chunkId === next.chunkId && part.local === next.local &&
        part.offsetPx === next.offsetPx && part.topPx === next.topPx && part.heightPx === next.heightPx &&
        // A new chunk measurement may have reused this entire local page.
        (part.dirty === next.dirty && part.measured === next.measured ||
          !!part.fragments && part.fragments.length === next.fragments?.length &&
          part.fragments.every((fragment, j) => fragment === next.fragments![j]));
    });
}

/** Paint a reduced page from the same measured fragments as the live
 * viewport. No duplicate editing surfaces, asset requests or page DOM. */
const PagePreview = memo(function PagePreview({
  runtime: r,
  source,
  measured,
}: Props & { readonly source: Source; readonly measured: () => void }): ReactElement {
  const ref = useRef<HTMLCanvasElement>(null);
  const { view, layout, pool, index } = source;
  useEffect(() => {
    const target = ref.current;
    if (!target || index >= layout.pageCount()) return;
    let cancelled = false;
    const paint = async () => {
      const version = layout.version;
      for (const part of source.slices) {
        if (cancelled) return;
        // request also checks whether the preceding chunk moved the inset.
        await pool.request(part.chunkId, "background");
      }
      if (cancelled || layout !== view.layout) return;
      if (version !== layout.version) measured();
      if (index >= layout.pageCount()) return;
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
  }, [source, measured, r]);
  return <canvas ref={ref} aria-hidden="true" />;
}, (a, b) => a.runtime === b.runtime && sameSource(a.source, b.source));

export function WordPageList({ runtime: r }: Props): ReactElement {
  const ref = useRef<HTMLDivElement>(null);
  const view = r.editor.canvas, count = view.layout.pageCount();
  const [, measured] = useReducer((n: number) => n + 1, 0);
  const dirty = useRef(new Map<string, number>());
  // The editor refreshes the workbench after invalidating its measurement
  // pool. Remember only changed owners here, including offscreen previews.
  useEffect(() => r.editor.session.subscribe(ids => {
    for (const id of ids) dirty.current.set(id, (dirty.current.get(id) ?? 0) + 1);
  }), [r]);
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
          (_, i) => {
            const index = window.start + i;
            return (
              <button
                key={index}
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
                <PagePreview runtime={r} source={previewSource(r, index, dirty.current)} measured={measured} />
                <span>{index + 1}</span>
              </button>
            );
          },
        )}
      </div>
    </div>
  );
}
