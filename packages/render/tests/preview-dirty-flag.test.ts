import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { createPresentation } from "@doffi/core";
import { openContentFixture as openDocument } from "../../../tests/content-fixture.js";

const spies = vi.hoisted(() => ({
  wordPaginateMeasure: vi.fn(),
  wordReindex: vi.fn(),
  wordPaginate: vi.fn(),
  wordMaterializeAll: vi.fn(),
  hasStoryFloats: false,
  wordContextualSpacing: vi.fn(),
  wordTypography: vi.fn(),
  pptCanvasMeasure: vi.fn(),
  pptEnsureSlide: vi.fn(),
  pptFinalizeCharts: vi.fn(),
  createPrintDocument: vi.fn(() => ({ head: {}, body: {} })),
  waitForPreviewImages: vi.fn(async () => false),
}));

vi.mock("../src/preview-package.js", () => ({
  packagePath: (ref: string) => ref,
  safeStyleText: (css: string) => css,
  preparePreviewPackage: (model: unknown) => ({ model, document: createFakeDomDocument(), nativeUrls: new Map() }),
  releasePreviewUrls: () => {},
}));

vi.mock("../src/preview-host.js", () => ({
  createPreviewIframe: (_doc: unknown, _title: string) => createFakeIframe(),
  waitForPreviewImages: spies.waitForPreviewImages,
  formatFontDiagnosticsNote: () => undefined,
}));

vi.mock("../src/print.js", () => ({
  createPrintDocument: spies.createPrintDocument,
}));

const createdDocs: Record<string, unknown>[] = [];
const mockFontsState = {
  hasUnloaded: false,
  faces: [] as {
    family: string;
    style: string;
    weight: string;
    stretch: string;
    unicodeRange: string;
    featureSettings: string;
    variationSettings: string;
    ascentOverride: string;
    descentOverride: string;
    lineGapOverride: string;
    display: string;
    status: string;
  }[],
};

vi.mock("../src/fonts.js", () => ({
  collectDocumentFontNames: () => new Set<string>(),
  hasUnloadedWordWebFonts: () => mockFontsState.hasUnloaded,
  loadWordWebFonts: async () => new Map(),
  resolvePreviewDefaultFont: (_doc: unknown, stack: string) => stack,
  resolvePreviewFonts: () => [],
  resolvePreviewFontsInScope: () => [],
}));

vi.mock("../src/source-index.js", () => ({
  PreviewSource: class {
    root = createFakeNode("div");
    elements = new Map();
    tokens = [];
    setPages() {}
    reindex() { spies.wordReindex(); }
  },
}));

vi.mock("../src/projection.js", () => ({
  SourceProjection: class {
    ignored = () => false;
    capture() {}
  },
}));

vi.mock("../src/flow-selection.js", () => ({
  retainFlowSelection: () => () => {},
}));

vi.mock("../src/word-text-runs.js", () => ({ composeWordTextRuns: () => {} }));
vi.mock("../src/word-paragraph-marks.js", () => ({ composeWordParagraphMarks: () => {} }));
vi.mock("../src/word-languages.js", () => ({ composeWordLanguages: () => {} }));
vi.mock("../src/word-run-decorations.js", () => ({ composeWordRunDecorations: () => {} }));
vi.mock("../src/word-contextual-spacing.js", () => ({
  composeWordContextualSpacing: spies.wordContextualSpacing,
}));
vi.mock("../src/word-typography.js", () => ({
  composeWordTypography: spies.wordTypography,
  syncWordTypographySnapshot: () => {},
}));
vi.mock("../src/word-numbering.js", () => ({ composeWordNumbering: () => [] }));
vi.mock("../src/word-line-spacing.js", () => ({ composeWordAutoLineSpacing: () => {} }));
vi.mock("../src/word-table-properties.js", () => ({ composeWordTableProperties: () => {} }));
vi.mock("../src/word-table-spacing.js", () => ({ composeWordTableSpacing: () => {} }));
vi.mock("../src/word-row-spacing.js", () => ({ composeWordRowSpacing: () => ({}) }));
vi.mock("../src/word-table-bidi.js", () => ({ composeWordTableBidi: () => {} }));
vi.mock("../src/word-table-indent.js", () => ({ composeWordTableIndent: () => {} }));
vi.mock("../src/word-row-exceptions.js", () => ({ composeWordRowExceptions: () => {} }));
vi.mock("../src/word-table-layout.js", () => ({ composeWordTableLayout: () => {} }));
vi.mock("../src/word-continuation-cells.js", () => ({ composeWordContinuationCells: () => () => {} }));
vi.mock("../src/word-floating-tables.js", () => ({ composeWordFloatingTables: () => undefined }));
vi.mock("../src/word-native.js", () => ({ composeWordNative: () => {} }));
vi.mock("../src/word-controls.js", () => ({ composeWordControls: () => {} }));
vi.mock("../src/word-math.js", () => ({ composeWordMath: () => {} }));
vi.mock("../src/fields.js", () => ({ layoutFields: () => undefined }));
vi.mock("../src/word-drawings.js", () => ({ composeWordDrawings: () => undefined }));
vi.mock("../src/word-center-wrap.js", () => ({ wordCenterWrap: () => undefined }));
vi.mock("../src/word-notes.js", () => ({
  composeWordNotes: () => ({
    attachSections() {},
    reserved: () => 0,
    minimumPage: () => undefined,
    measure: (pages: unknown) => pages,
    changed: false,
    requiredPages: 0,
    dispose() {},
  }),
}));
vi.mock("../src/word-font-probe.js", () => ({ loadWordFontProbe: async () => {} }));
vi.mock("../src/word-run-width.js", () => ({ wordRunWidthLayout: () => undefined }));
vi.mock("../src/word-tabs.js", () => ({ wordTabLayout: () => undefined }));
vi.mock("../src/word-punctuation.js", () => ({ wordPunctuationLayout: () => undefined }));
vi.mock("../src/word-grid.js", () => ({ applyWordGrid: () => undefined }));
vi.mock("../src/word-floating-placement.js", () => ({
  wordFloatingPlacement: () => ({ add() {}, place() {} }),
}));
vi.mock("../src/pagination.js", () => ({
  paginate: (...args: unknown[]) => {
    spies.wordPaginate(...args);
    return {
      hasStories: true,
      get hasStoryFloats() { return spies.hasStoryFloats; },
      measure() {
        spies.wordPaginateMeasure();
        return [
          {
            pageId: "page-1",
            index: 0,
            sectionId: "s1",
            number: 1,
            label: "1",
            rect: { x: 0, y: 0, width: 595, height: 842 },
            setup: { unit: "pt", width: 595, height: 842, margins: { top: 72, right: 72, bottom: 72, left: 72 } },
            blank: false,
          },
        ];
      },
      storyDiagnostics: () => [],
      contentBottom: () => 0,
      nodePages: () => ({}),
      materializeAll: spies.wordMaterializeAll,
      syncViewport() {},
      diagnostics: [],
      dispose() {},
    };
  },
}));
vi.mock("../src/presentation/canvas.js", () => ({
  composePresentation: () => ({
    source: { root: createFakeNode("article"), reindex() {} },
    fields: [],
    ensureSlide(slideId: string) {
      return spies.pptEnsureSlide(slideId);
    },
    fontScopes: () => [],
    finalizeCharts() {
      spies.pptFinalizeCharts();
    },
    measure() {
      spies.pptCanvasMeasure();
      return {
        pages: [
          {
            pageId: "slide-1",
            index: 1,
            sectionId: "slide-1",
            number: 1,
            label: "1",
            rect: { x: 0, y: 0, width: 720, height: 540 },
            setup: { unit: "pt", width: 720, height: 540, margins: { top: 0, right: 0, bottom: 0, left: 0 } },
            blank: false,
          },
        ],
        nodePages: {},
        diagnostics: [],
      };
    },
  }),
}));

const rafQueue: FrameRequestCallback[] = [];
const resizeCallbacks: ResizeObserverCallback[] = [];

function createFakeNode(tag = "div") {
  const listeners = new Map<string, (() => void)[]>();
  const styleProps = new Map<string, string>();
  const attrs = new Map<string, string>();
  const children: Record<string, unknown>[] = [];
  const detach = (child: Record<string, unknown>) => {
    const parent = child.parentElement as Record<string, unknown> | null;
    if (parent && Array.isArray(parent.children)) {
      const idx = parent.children.indexOf(child);
      if (idx >= 0) parent.children.splice(idx, 1);
    }
    child.parentElement = null;
  };
  const node: Record<string, unknown> = {
    nodeType: 1,
    tagName: tag.toUpperCase(),
    localName: tag.toLowerCase(),
    dataset: new Proxy({} as Record<string, string | undefined>, {
      get: (_t, prop: string) => attrs.get("data-" + prop.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase())),
      set: (_t, prop: string, val: string | undefined) => {
        const k = "data-" + prop.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase());
        if (val === undefined) attrs.delete(k);
        else attrs.set(k, String(val));
        return true;
      },
      deleteProperty: (_t, prop: string) => {
        attrs.delete("data-" + prop.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase()));
        return true;
      },
    }),
    style: new Proxy(
      {
        cssText: "",
        setProperty(k: string, v: string) {
          styleProps.set(k, v);
        },
        getPropertyValue(k: string) {
          return styleProps.get(k) ?? "";
        },
        removeProperty(k: string) {
          styleProps.delete(k);
        },
        getPropertyPriority() {
          return "";
        },
      },
      {
        get(t, p: string) {
          if (p in t) return (t as Record<string, unknown>)[p];
          return styleProps.get(p) ?? "";
        },
        set(t, p: string, v: string) {
          if (p in t) (t as Record<string, unknown>)[p] = v;
          else styleProps.set(p, v);
          return true;
        },
      },
    ),
    classList: { add() {}, remove() {}, contains: () => false },
    children,
    childNodes: children,
    images: [],
    isConnected: true,
    clientWidth: 800,
    clientHeight: 600,
    scrollHeight: 600,
    textContent: "",
    outerHTML: "<html/>",
    parentElement: null,
    append(...items: Record<string, unknown>[]) {
      for (const item of items) {
        if (item && typeof item === "object") {
          detach(item);
          item.parentElement = node;
          children.push(item);
        }
      }
    },
    prepend(...items: Record<string, unknown>[]) {
      for (const item of [...items].reverse()) {
        if (item && typeof item === "object") {
          detach(item);
          item.parentElement = node;
          children.unshift(item);
        }
      }
    },
    insertBefore(item: Record<string, unknown>, ref: Record<string, unknown> | null) {
      detach(item);
      item.parentElement = node;
      const idx = ref ? children.indexOf(ref) : -1;
      if (idx >= 0) children.splice(idx, 0, item);
      else children.push(item);
    },
    after(...items: Record<string, unknown>[]) {
      const parent = node.parentElement as Record<string, unknown> | null;
      if (!parent || !Array.isArray(parent.children)) return;
      const idx = parent.children.indexOf(node);
      for (let i = 0; i < items.length; i++) {
        const item = items[i]!;
        detach(item);
        item.parentElement = parent;
        parent.children.splice(idx + 1 + i, 0, item);
      }
    },
    remove() {
      detach(node);
    },
    replaceWith(next: Record<string, unknown>) {
      const parent = node.parentElement as Record<string, unknown> | null;
      if (!parent || !Array.isArray(parent.children)) return;
      const idx = parent.children.indexOf(node);
      if (idx >= 0) {
        detach(next);
        next.parentElement = parent;
        parent.children[idx] = next;
        node.parentElement = null;
      }
    },
    replaceChildren(...items: Record<string, unknown>[]) {
      for (const child of [...children]) detach(child);
      (node.append as (...args: Record<string, unknown>[]) => void)(...items);
    },
    setAttribute(name: string, val: string) {
      attrs.set(name.toLowerCase(), String(val));
    },
    removeAttribute(name: string) {
      attrs.delete(name.toLowerCase());
    },
    getAttribute: (name: string) => attrs.get(name.toLowerCase()) ?? null,
    hasAttribute: (name: string) => attrs.has(name.toLowerCase()),
    matches: () => false,
    querySelector(sel: string) {
      if (sel === "style") return children.find((c) => c.localName === "style") ?? createFakeNode("style");
      const attrM = /\[([a-z0-9-]+)\]/.exec(sel);
      if (attrM) {
        const attr = attrM[1]!.toLowerCase();
        const found = children.find((c) => (c.hasAttribute as (a: string) => boolean)(attr));
        if (found) return found;
        if (sel.includes("data-sdk-word-frame-font")) return createFakeNode("style");
        return null;
      }
      return children.find((c) => c.localName === sel) ?? createFakeNode("style");
    },
    querySelectorAll(sel: string) {
      if (sel === "style") return children.filter((c) => c.localName === "style");
      return [];
    },
    getBoundingClientRect: () => ({ left: 0, top: 0, right: 800, bottom: 600, width: 800, height: 600 }),
    addEventListener(type: string, cb: () => void) {
      const list = listeners.get(type) ?? [];
      list.push(cb);
      listeners.set(type, list);
    },
    removeEventListener(type: string, cb: () => void) {
      const list = listeners.get(type);
      if (list) listeners.set(type, list.filter((fn) => fn !== cb));
    },
    dispatch(type: string) {
      for (const cb of [...(listeners.get(type) ?? [])]) cb();
    },
  };
  return node;
}

function createFakeDomDocument() {
  const doc = createFakeNode("document") as Record<string, unknown>;
  doc.head = createFakeNode("head");
  doc.body = createFakeNode("body");
  doc.documentElement = createFakeNode("html");
  (doc.documentElement as Record<string, unknown>).outerHTML = "<html/>";
  doc.images = [];
  doc.fonts = {
    ready: Promise.resolve(),
    status: "loaded",
    get size() {
      return mockFontsState.faces.length;
    },
    *[Symbol.iterator]() {
      for (const face of mockFontsState.faces) yield face;
    },
  };
  doc.createElement = (tag: string) => createFakeNode(tag);
  doc.importNode = (n: unknown) => n;
  createdDocs.push(doc);
  return doc;
}

function createFakeIframe() {
  const iframe = createFakeNode("iframe") as Record<string, unknown>;
  iframe.contentDocument = createFakeDomDocument();
  iframe.srcdoc = "";
  return iframe;
}

function createHostContainer() {
  const hostDocument = createFakeDomDocument();
  hostDocument.defaultView = {
    requestAnimationFrame(cb: FrameRequestCallback) {
      rafQueue.push(cb);
      return rafQueue.length;
    },
    cancelAnimationFrame() {},
  };
  return { ownerDocument: hostDocument, append() {} } as unknown as HTMLElement;
}

function createWordModel() {
  const files = new Map(
    ["manifest.json", "content.html", "styles.css", "metadata.json", "annotations.json"].map((path) => [
      path,
      new Uint8Array(readFileSync(new URL("../../../examples/report/" + path, import.meta.url))),
    ]),
  );
  return openDocument(files);
}

describe("preview & presentation dirty-flag measure() skip", () => {
  const originalGlobals = {
    DOMParser: globalThis.DOMParser,
    ResizeObserver: globalThis.ResizeObserver,
    CSS: (globalThis as { CSS?: unknown }).CSS,
  };

  afterEach(() => {
    rafQueue.length = 0;
    resizeCallbacks.length = 0;
    createdDocs.length = 0;
    mockFontsState.hasUnloaded = false;
    mockFontsState.faces.length = 0;
    spies.hasStoryFloats = false;
    vi.clearAllMocks();
    globalThis.DOMParser = originalGlobals.DOMParser;
    globalThis.ResizeObserver = originalGlobals.ResizeObserver;
    if (originalGlobals.CSS === undefined) delete (globalThis as { CSS?: unknown }).CSS;
    else (globalThis as { CSS?: unknown }).CSS = originalGlobals.CSS;
  });

  function installGlobals() {
    (globalThis as { CSS?: unknown }).CSS = { escape: (value: string) => value };
    globalThis.DOMParser = class {
      parseFromString() {
        return createFakeDomDocument();
      }
    } as unknown as typeof DOMParser;
    globalThis.ResizeObserver = class {
      constructor(cb: ResizeObserverCallback) {
        resizeCallbacks.push(cb);
      }
      observe() {}
      disconnect() {}
    } as unknown as typeof ResizeObserver;
  }

  it("keeps interactive preview and edit measurement lazy, with eager story floats and explicit printing", async () => {
    installGlobals();
    const { mountPreview } = await import("../src/preview.js");
    const model = createWordModel();
    const view = mountPreview(createHostContainer(), model);
    (view.element as unknown as { dispatch(t: string): void }).dispatch("load");
    await view.ready;
    expect(spies.wordPaginate.mock.calls[0]![3]).toEqual(expect.objectContaining({
      maxPages: 1024, maxNodes: 300_000,
    }));
    spies.wordReindex.mockClear();
    view.reflow!(model);
    expect(spies.wordReindex).not.toHaveBeenCalled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(2);
    expect(spies.wordMaterializeAll).not.toHaveBeenCalled();
    await view.settled();
    expect(spies.wordMaterializeAll).not.toHaveBeenCalled();
    spies.waitForPreviewImages.mockResolvedValueOnce(true);
    await view.settled();
    expect(spies.wordMaterializeAll).not.toHaveBeenCalled();
    spies.hasStoryFloats = true;
    view.reflow!(model);
    expect(spies.wordMaterializeAll).toHaveBeenCalledOnce();
    spies.hasStoryFloats = false;
    view.printDocument();
    expect(spies.wordMaterializeAll).toHaveBeenCalledTimes(2);
    view.dispose();
  });

  it("mountPreview skips redundant measure() across initial ResizeObserver, settled(), and printDocument() until invalidated", async () => {
    installGlobals();
    const { mountPreview } = await import("../src/preview.js");
    const model = createWordModel();
    const view = mountPreview(createHostContainer(), model);
    (view.element as unknown as { dispatch(t: string): void }).dispatch("load");

    // 1. ready resolves -> initial render ran measure(true) once without repeating contextual/typography
    await view.ready;
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(1);
    expect(spies.wordContextualSpacing).toHaveBeenCalledTimes(1);
    expect(spies.wordTypography).toHaveBeenCalledTimes(1);

    // 2. Initial ResizeObserver callback with unchanged geometry does not re-measure
    for (const cb of resizeCallbacks) cb([], {} as ResizeObserver);
    while (rafQueue.length) rafQueue.shift()!(0);
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(1);

    // 3. settled() & printDocument() skip redundant measure() when layoutClean & no image decoded
    spies.waitForPreviewImages.mockResolvedValueOnce(false);
    await view.settled();
    expect(spies.wordMaterializeAll).not.toHaveBeenCalled();
    view.printDocument();
    expect(spies.wordMaterializeAll).toHaveBeenCalledOnce();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(1);
    expect(spies.createPrintDocument).toHaveBeenCalledTimes(1);

    // 4. syncTextModel invalidates layoutClean -> next settled() re-measures once
    view.syncTextModel!(model);
    spies.waitForPreviewImages.mockResolvedValueOnce(false);
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(2);
    expect(spies.wordContextualSpacing).toHaveBeenCalledTimes(2);

    // 5. Async image decode forces re-measure in settled(), then subsequent printDocument() skips
    spies.waitForPreviewImages.mockResolvedValueOnce(true);
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(3);
    view.printDocument();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(3);

    // 6. Toggling data-doffi-show-marks invalidates geometry() -> settled() re-measures
    view.source()!.root.setAttribute("data-doffi-show-marks", "");
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(4);

    // 7. Appending a review <style> into frame.head invalidates geometry() -> settled() re-measures
    const frameDoc = (view.element as unknown as { contentDocument: Record<string, unknown> }).contentDocument;
    const reviewStyle = (frameDoc.createElement as (t: string) => Record<string, unknown>)("style");
    reviewStyle.textContent = '[data-sdk-word-deleted]{display:none!important}';
    (frameDoc.head as { append(n: unknown): void }).append(reviewStyle);
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(5);

    // 8. Late FontFace epoch change invalidates layoutClean even if geometry matches
    mockFontsState.faces.push({
      family: "LateFont",
      style: "normal",
      weight: "400",
      stretch: "normal",
      unicodeRange: "U+0-FFFF",
      featureSettings: "normal",
      variationSettings: "normal",
      ascentOverride: "normal",
      descentOverride: "normal",
      lineGapOverride: "normal",
      display: "auto",
      status: "loaded",
    });
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(6);

    // 9. Paused measurement + geometry invalidation during rAF leaves layoutClean = false after resume
    view.pauseMeasurement!(true);
    const prevWidth = (view.element as unknown as { clientWidth: number }).clientWidth;
    (view.element as unknown as { clientWidth: number }).clientWidth = 0; // zero viewport -> measure() returns early
    for (const cb of resizeCallbacks) cb([], {} as ResizeObserver);
    while (rafQueue.length) rafQueue.shift()!(0);
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(6);
    (view.element as unknown as { clientWidth: number }).clientWidth = prevWidth;
    view.pauseMeasurement!(false);
    await view.settled(); // geometry matches again, but layoutClean stayed false -> re-measures!
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(7);

    // 10. Incomplete image during measure() leaves layoutClean = false until complete && naturalWidth > 0
    const pendingImg = {
      complete: false,
      naturalWidth: 0,
      isConnected: true,
      addEventListener() {},
    };
    (frameDoc.images as unknown[]).push(pendingImg);
    view.syncTextModel!(model); // dirty -> triggers measure() while pendingImg is incomplete
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(8);
    pendingImg.complete = true;
    pendingImg.naturalWidth = 120;
    // waitForPreviewImages mock still returns false, yet layoutClean stayed false -> re-measures!
    await view.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(9);
    await view.settled(); // now genuinely clean -> skipped
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(9);

    // 11. options.onFontsReady on update() invalidates layoutClean
    view.dispose();
    vi.clearAllMocks();
    let onFontsReadyCalls = 0;
    const hostedView = mountPreview(createHostContainer(), model, {
      wordWebFonts: [{ family: "Hosted", aliases: [], load: async () => new ArrayBuffer(0) }],
      onFontsReady: () => {
        onFontsReadyCalls++;
      },
    });
    (hostedView.element as unknown as { dispatch(t: string): void }).dispatch("load");
    await hostedView.ready;
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(1);
    mockFontsState.hasUnloaded = true;
    hostedView.update(model);
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(2);
    await Promise.resolve();
    await Promise.resolve();
    expect(onFontsReadyCalls).toBe(1);
    await hostedView.settled();
    expect(spies.wordPaginateMeasure).toHaveBeenCalledTimes(3);

    hostedView.dispose();
  });

  it("mountPresentationPreview skips redundant canvas.measure() across ResizeObserver, settled(), and printDocument()", async () => {
    installGlobals();
    const { mountPresentationPreview } = await import("../src/presentation/preview.js");
    const files = createPresentation({ documentId: "ppt-dirty-test" });
    const model = openDocument(files);
    const view = mountPresentationPreview(createHostContainer(), model, {});
    (view.element as unknown as { dispatch(t: string): void }).dispatch("load");

    // 1. ready -> measure runs once
    await view.ready;
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);

    // 2. ResizeObserver with identical body.clientWidth skips re-measure
    for (const cb of resizeCallbacks) cb([], {} as ResizeObserver);
    while (rafQueue.length) rafQueue.shift()!(0);
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);

    // 3. settled() & printDocument() skip redundant canvas.measure()
    spies.waitForPreviewImages.mockResolvedValueOnce(false);
    await view.settled();
    view.printDocument();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);

    // 4. Async image decode invalidates clean state -> settled() re-measures once
    spies.waitForPreviewImages.mockResolvedValueOnce(true);
    await view.settled();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(2);

    // 5. Body clientWidth change invalidates settled() and printDocument()
    const pptDoc = (view.element as unknown as { contentDocument: { body: { clientWidth: number }; images: unknown[] } }).contentDocument;
    pptDoc.body.clientWidth = 1024;
    await view.settled();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(3);
    pptDoc.body.clientWidth = 1280;
    view.printDocument();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(4);

    // 6. Late font epoch change & incomplete images force re-measure
    mockFontsState.faces.push({
      family: "PptLateFont",
      style: "normal",
      weight: "400",
      stretch: "normal",
      unicodeRange: "U+0-FFFF",
      featureSettings: "normal",
      variationSettings: "normal",
      ascentOverride: "normal",
      descentOverride: "normal",
      lineGapOverride: "normal",
      display: "auto",
      status: "loaded",
    });
    await view.settled();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(5);

    const img = { complete: false, naturalWidth: 0 };
    pptDoc.images.push(img);
    pptDoc.body.clientWidth = 1440; // dirty -> measure() runs while img is incomplete -> layoutClean stays false
    await view.settled();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(6);
    img.complete = true;
    img.naturalWidth = 50;
    await view.settled(); // image finished before waitForPreviewImages() -> still re-measures once
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(7);
    await view.settled(); // now clean -> skipped
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(7);

    // 7. showCanvasSlide only triggers re-measure if ensureSlide actually added a new slide
    spies.pptEnsureSlide.mockReturnValueOnce(false);
    expect(view.showCanvasSlide("slide-1")).toBe(false);
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(7);

    // 8. options.onFontsReady invalidates layoutClean on presentation update()
    view.dispose();
    vi.clearAllMocks();
    let pptFontsReady = 0;
    const hostedPpt = mountPresentationPreview(createHostContainer(), model, {
      wordWebFonts: [{ family: "HostedPpt", aliases: [], load: async () => new ArrayBuffer(0) }],
      onFontsReady: () => {
        pptFontsReady++;
      },
    });
    (hostedPpt.element as unknown as { dispatch(t: string): void }).dispatch("load");
    await hostedPpt.ready;
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);
    mockFontsState.hasUnloaded = true;
    hostedPpt.update(model);
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(2);
    await Promise.resolve();
    await Promise.resolve();
    expect(pptFontsReady).toBe(1);
    await hostedPpt.settled();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(3);
    hostedPpt.dispose();

    // 9. presentationEditingSlideId + printDocument
    vi.clearAllMocks();
    const editView = mountPresentationPreview(createHostContainer(), model, {
      presentationEditingSlideId: "slide-1",
    });
    (editView.element as unknown as { dispatch(t: string): void }).dispatch("load");
    await editView.ready;
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);

    // printDocument when ensureSlide returns false skips measure(false)
    spies.pptEnsureSlide.mockReturnValue(false);
    editView.printDocument();
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(1);
    expect(spies.pptFinalizeCharts).toHaveBeenCalledTimes(1);

    // printDocument when ensureSlide adds an uncomposed slide re-runs measure(false) & finalizeCharts
    spies.pptEnsureSlide.mockReturnValueOnce(true);
    editView.printDocument();
    expect(spies.pptFinalizeCharts).toHaveBeenCalledTimes(2);
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(2);

    editView.dispose();
  });
});
