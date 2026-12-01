import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { createPresentation } from "@doffi/core";
import { openContentFixture as openDocument } from "../../../tests/content-fixture.js";

const spies = vi.hoisted(() => ({
  wordPaginateMeasure: vi.fn(),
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

vi.mock("../src/fonts.js", () => ({
  collectDocumentFontNames: () => new Set<string>(),
  hasUnloadedWordWebFonts: () => false,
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
    reindex() {}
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
  paginate: () => ({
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
    diagnostics: [],
    dispose() {},
  }),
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
  const node: Record<string, unknown> = {
    nodeType: 1,
    tagName: tag.toUpperCase(),
    localName: tag.toLowerCase(),
    dataset: {},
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
    children: [],
    childNodes: [],
    images: [],
    isConnected: true,
    clientWidth: 800,
    clientHeight: 600,
    scrollHeight: 600,
    outerHTML: "<html/>",
    parentElement: null,
    append() {},
    prepend() {},
    insertBefore() {},
    after() {},
    remove() {},
    replaceWith() {},
    replaceChildren() {},
    setAttribute() {},
    removeAttribute() {},
    getAttribute: () => null,
    hasAttribute: () => false,
    matches: () => false,
    querySelector: () => createFakeNode("style"),
    querySelectorAll: () => [],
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
  doc.fonts = { ready: Promise.resolve() };
  doc.createElement = (tag: string) => createFakeNode(tag);
  doc.importNode = (n: unknown) => n;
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
    view.printDocument();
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

    view.dispose();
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

    // 5. showCanvasSlide only triggers re-measure if ensureSlide actually added a new slide
    spies.pptEnsureSlide.mockReturnValueOnce(false);
    expect(view.showCanvasSlide("slide-1")).toBe(false);
    expect(spies.pptCanvasMeasure).toHaveBeenCalledTimes(2);

    // Wait: showCanvasSlide is guarded by editingSlide option; test with presentationEditingSlideId
    view.dispose();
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
