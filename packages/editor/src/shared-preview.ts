import { DocumentError } from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";
import { mountPreview } from "./preview.js";
import type { DocumentPreviewOptions } from "./preview.js";
import type { SourceProjection } from "@doffi/render";
import { captureZoomAnchor, restoreZoomAnchor } from "./viewport-zoom.js";

/** The workbench owns the canvas; interaction and input only borrow it. */
export interface SharedPreviewHost {
  /** Exact host-owned model/session supplied at construction. */
  readonly owner: ContentDocumentModel;
  readonly preview: ReturnType<typeof mountPreview>;
  readonly stage: HTMLElement;
  readonly plane: HTMLElement;
  readonly iframe: HTMLIFrameElement;
  readonly root: HTMLElement | undefined;
  readonly projection: SourceProjection | undefined;
  readonly mode: "readonly" | "editing";
  readonly zoom: number;
  setInteractiveMode(mode: "readonly" | "editing"): void;
  acquireMutationLock(owner: "interaction" | "editor"): void;
  updateLayoutMode(next: ContentDocumentModel): void;
  setZoom(zoom: number): void;
  onFontsReady(listener: () => void): () => void;
  dispose(): void;
}

export function createSharedPreviewHost(
  stage: HTMLElement,
  model: ContentDocumentModel,
  options: DocumentPreviewOptions = {},
): SharedPreviewHost {
  const owner = model;
  const plane = stage.ownerDocument.createElement("div");
  plane.style.cssText = "position:relative;margin-inline:auto;min-width:0";
  stage.append(plane);
  const fontListeners = new Set<() => void>();
  let mode: SharedPreviewHost["mode"] = "readonly", disposed = false, zoom = 1;
  const preview = mountPreview(plane, model, {
    ...options,
    onFontsReady() {
      if (disposed) return;
      if (fontListeners.size) for (const listener of fontListeners) listener();
      else preview.update(model);
    },
  });
  function resize(): void {
    if (disposed || !stage.clientWidth) return;
    const setup = model.snapshot().metadata;
    const pageSetup = setup.pageSetup ?? { width: 595.3 };
    const minimum = Math.max(pageSetup.width,
      ...(setup.sections ?? []).map(section => (section.pageSetup ?? pageSetup).width)) * 4 / 3 + 48;
    const width = Math.max(stage.clientWidth, minimum) + "px";
    if (preview.element.style.width !== width) preview.element.style.width = width;
    preview.element.style.transformOrigin = "0 0";
    preview.element.style.transform = `scale(${zoom})`;
    plane.style.width = preview.element.offsetWidth * zoom + "px";
    plane.style.height = preview.element.offsetHeight * zoom + "px";
  }
  const observer = new ResizeObserver(resize);
  observer.observe(stage);
  observer.observe(preview.element);
  void preview.ready.then(resize, () => {});
  return {
    owner, preview, stage, plane, iframe: preview.element,
    get root() { return preview.source()?.root; },
    get projection() { return preview.projection?.(); },
    get mode() { return mode; },
    get zoom() { return zoom; },
    setInteractiveMode(next) {
      if (disposed) throw new DocumentError("InvalidOperation", "The shared preview has been disposed.");
      mode = next;
      preview.element.title = next === "editing" ? "正文编辑" : options.title ?? "文档只读预览";
      const root = preview.source()?.root;
      if (root) root.contentEditable = next === "editing" ? "true" : "false";
    },
    acquireMutationLock(owner) {
      if (disposed || (owner === "editor") !== (mode === "editing"))
        throw new DocumentError("InvalidOperation", "The other surface owns the shared preview.");
    },
    updateLayoutMode(next) {
      model = next;
      preview.update(next);
    },
    setZoom(value) {
      if (zoom === value) return;
      const anchor = captureZoomAnchor(stage, plane, zoom);
      zoom = value;
      resize();
      restoreZoomAnchor(stage, plane, zoom, anchor);
    },
    onFontsReady(listener) {
      fontListeners.add(listener);
      return () => { fontListeners.delete(listener); };
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      observer.disconnect();
      fontListeners.clear();
      preview.dispose();
      plane.remove();
    },
  };
}
