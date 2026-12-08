import { useEffect, useRef } from "react";
import type { PresentationV3Editor, PresentationV3EditorState } from "@doffi/editor";
import { PresentationThumbnailStrip } from "@doffi/render";
interface Props { readonly editor: PresentationV3Editor | undefined; readonly state: PresentationV3EditorState | undefined; readonly disabled: boolean; readonly run: (work: () => Promise<unknown> | void) => void; readonly onError: (error: unknown) => void }
export function SlideThumbRail({ editor, state, disabled, run, onError }: Props) {
  const host = useRef<HTMLDivElement>(null), strip = useRef<PresentationThumbnailStrip | undefined>(undefined);
  useEffect(() => {
    if (!editor || !host.current) return;
    const thumbnails = new PresentationThumbnailStrip(host.current, editor.session, { width: 150, maxEntries: 64, maxBytes: 24_000_000, onSelect: chunkId => run(() => editor.showSlide(chunkId)), onError: error => { if (editor.element.isConnected) onError(error); }, imageSource: sha => [...editor.stage.slide?.querySelectorAll<HTMLImageElement>("img[data-asset-sha256]") ?? []].find(image => image.dataset.assetSha256 === sha && image.complete && image.naturalWidth > 0) });
    strip.current = thumbnails;
    const decorate = (snapshot = editor.getState()): void => {
      const state = snapshot, active = state.slides[state.activeSlideIndex]?.chunkId; if (active) thumbnails.setActive(active);
      for (const button of thumbnails.element.querySelectorAll<HTMLButtonElement>("[data-slide-chunk-id]")) {
        const item = state.slides.find(slide => slide.chunkId === button.dataset.slideChunkId); if (!item) continue;
        button.title = item.title + (item.commentCount ? ` · ${item.commentCount} 条批注` : "");
        if (item.commentCount) button.dataset.commentCount = String(item.commentCount); else delete button.dataset.commentCount;
      }
    };
    const observer = new MutationObserver(() => decorate()); observer.observe(thumbnails.element, { childList: true, subtree: true }); const off = editor.subscribe(decorate); void thumbnails.ready.then(() => decorate()).catch(error => { if (editor.element.isConnected) onError(error); });
    return () => { off(); observer.disconnect(); thumbnails.dispose(); if (strip.current === thumbnails) strip.current = undefined; };
  }, [editor]);
  useEffect(() => { const id = state?.slides[state.activeSlideIndex]?.chunkId; if (id) strip.current?.setActive(id); }, [state?.activeSlideIndex, state?.slides]);
  const button = (label: string, work: () => Promise<unknown> | void, unavailable = disabled || !editor) => <button type="button" disabled={unavailable} onClick={() => run(work)}>{label}</button>;
  return <aside className="ppt-wb-rail" aria-label="幻灯片导航"><div className="ppt-wb-rail-heading"><strong>幻灯片</strong><span>{state?.slideCount ?? 0} 页</span></div><div className="ppt-wb-rail-actions">{button("新建幻灯片", () => editor?.addSlide())}{button("复制幻灯片", () => editor?.duplicateSlide())}{button("删除幻灯片", () => editor?.deleteSlide(), disabled || !editor || (state?.slideCount ?? 0) < 2)}{button("上移幻灯片", () => { const before = state?.slides[(state?.activeSlideIndex ?? 0) - 1]?.chunkId; if (before) return editor?.reorderSlide(before); return undefined; }, disabled || !editor || (state?.activeSlideIndex ?? 0) < 1)}{button("下移幻灯片", () => editor?.reorderSlide(state?.slides[(state?.activeSlideIndex ?? 0) + 2]?.chunkId), disabled || !editor || (state?.activeSlideIndex ?? 0) + 1 >= (state?.slideCount ?? 0))}</div><div className="ppt-wb-thumb-host" ref={host} /></aside>;
}
