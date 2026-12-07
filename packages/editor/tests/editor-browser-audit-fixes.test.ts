import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import ts from "typescript";
import { afterEach, describe, expect, test, vi } from "vitest";
import { createDocumentSession, createWordDocument, DocumentError, openDocument } from "@doffi/core";
import type { DocumentOperation } from "@doffi/core";
import { bindWordLineSelection } from "../src/line-selection.js";
import { readTextFormat } from "../src/text-format-state.js";
import { createWordCommandRouter } from "../src/rich-text/word-command-router.js";
import type { WordCommandRouterHost } from "../src/rich-text/word-command-router.js";
import { tryPatchSingleParagraph } from "../src/rich-text/local-reconcile.js";
import type { LocalReconcileContext } from "../src/rich-text/local-reconcile.js";
import { wordImageResource } from "../src/word-image-resource.js";
import { officeRibbonStyles } from "../src/react-office/styles.js";
import { scrollToWordPage } from "../src/viewport-zoom.js";
import type { SelectionBookmark } from "../src/rich-text/dom.js";
import { blockSelector, caretAt, inputProofs, inputStep, offsetAt, sourceText } from "../src/rich-text/dom.js";
import { nativeDeletionRange } from "../src/rich-text/operations.js";

const source = (file: string) => readFileSync(resolve(__dirname, "../src", file), "utf8");

// Execute the actual closure-owned DOM handlers with a small explicit context.
// This keeps the Node regression suite independent of a browser installation.
function domHandler(file: string, name: string, scope: Record<string, unknown>): (...args: any[]) => any {
  if (!("suspended" in scope)) scope.suspended = false;
  const ast = ts.createSourceFile(file, source(file), ts.ScriptTarget.Latest, true, file.endsWith("tsx") ? ts.ScriptKind.TSX : ts.ScriptKind.TS);
  let handler: ts.FunctionExpression | undefined;
  const visit = (node: ts.Node): void => {
    if ((ts.isFunctionDeclaration(node) || ts.isFunctionExpression(node) || ts.isMethodDeclaration(node)) && node.name?.getText(ast) === name && node.body) {
      handler = ts.factory.createFunctionExpression(undefined, undefined, undefined, undefined, node.parameters, undefined, node.body);
    }
    if (ts.isVariableDeclaration(node) && node.name.getText(ast) === name && node.initializer && ts.isArrowFunction(node.initializer)) {
      const arrow = node.initializer;
      handler = ts.factory.createFunctionExpression(undefined, undefined, undefined, undefined, arrow.parameters, undefined, arrow.body as ts.Block);
    }
    if (name === "popupMouseDown" && ts.isJsxOpeningElement(node) && node.attributes.properties.some(attr =>
      ts.isJsxAttribute(attr) && attr.name.getText(ast) === "className" && attr.initializer && ts.isStringLiteral(attr.initializer) && attr.initializer.text === "office-menu-popup")) {
      const attr = node.attributes.properties.find(attr => ts.isJsxAttribute(attr) && attr.name.getText(ast) === "onMouseDown") as ts.JsxAttribute;
      const arrow = (attr.initializer as ts.JsxExpression).expression as ts.ArrowFunction;
      handler = ts.factory.createFunctionExpression(undefined, undefined, undefined, undefined, arrow.parameters, undefined, arrow.body as ts.Block);
    }
    ts.forEachChild(node, visit);
  };
  visit(ast);
  expect(handler, `${file}: ${name}`).toBeDefined();
  const expression = ts.createPrinter().printNode(ts.EmitHint.Expression, handler!, ast);
  const compiled = ts.transpileModule(`const handler = ${expression};`, { compilerOptions: { target: ts.ScriptTarget.ES2022 } }).outputText;
  if (file === "rich-text.ts" && ["formatAppearance", "align", "selectedParagraphs"].includes(name))
    scope.focusAndRestoreSelection = domHandler(file, "focusAndRestoreSelection", scope);
  return new Function("scope", `with (scope) { ${compiled}; return handler; }`)(scope);
}

afterEach(() => { vi.unstubAllGlobals(); vi.useRealTimers(); });

const selectedBookmark: SelectionBookmark = {
  anchor: { nodeId: "p2", path: [1], offset: 2 },
  focus: { nodeId: "p2", path: [1], offset: 5 },
};
const collapsedBookmark: SelectionBookmark = { anchor: selectedBookmark.anchor, focus: selectedBookmark.anchor };
const isNonCollapsedBookmark = domHandler("rich-text.ts", "isNonCollapsedBookmark", {});

describe("live-browser editor audit regressions", () => {
  test("the line-selection cursor uses a Blob URL and revokes it on abort", async () => {
    const createObjectURL = vi.fn((_blob: Blob) => "blob:selection-cursor"), revokeObjectURL = vi.fn();
    vi.stubGlobal("URL", { createObjectURL, revokeObjectURL });
    const style = { textContent: "", remove: vi.fn() };
    const documentElement = Object.assign(new EventTarget(), { removeAttribute: vi.fn() });
    const frame = Object.assign(new EventTarget(), {
      createElement: () => style,
      documentElement,
      head: { append: vi.fn() },
      defaultView: { cancelAnimationFrame: vi.fn() },
    });
    const controller = new AbortController();
    bindWordLineSelection(frame as unknown as Document, { dataset: {} } as HTMLElement, {
      signal: controller.signal, enabled: () => true, ignored: () => false, layout: () => undefined,
      setup: () => ({ unit: "pt", width: 600, height: 800, margins: { top: 72, right: 72, bottom: 72, left: 72 } }), changed: vi.fn(),
    });
    expect(style.textContent).toContain('url("blob:selection-cursor") 18 2, default');
    const blob = createObjectURL.mock.calls[0]![0] as Blob;
    expect(blob.type).toBe("image/svg+xml");
    expect(await blob.text()).toContain("<svg");
    expect(style.textContent).not.toContain("data:image");
    controller.abort();
    controller.abort();
    expect(revokeObjectURL).toHaveBeenCalledExactlyOnceWith("blob:selection-cursor");
    expect(style.remove).toHaveBeenCalledOnce();
  });

  test.each(["Blob", "URL", "createObjectURL"])("line selection supports minimal mocks without %s", missing => {
    if (missing === "createObjectURL") vi.stubGlobal("URL", {});
    else vi.stubGlobal(missing, undefined);
    const style = { textContent: "", remove: vi.fn() };
    const frame = Object.assign(new EventTarget(), {
      createElement: () => style, head: { append: vi.fn() },
      documentElement: Object.assign(new EventTarget(), { removeAttribute: vi.fn() }),
      defaultView: { cancelAnimationFrame: vi.fn() },
    });
    const controller = new AbortController();
    bindWordLineSelection(frame as unknown as Document, { dataset: {} } as HTMLElement, {
      signal: controller.signal, enabled: () => false, ignored: () => false, layout: () => undefined,
      setup: vi.fn(), changed: vi.fn(),
    });
    expect(style.textContent).toContain("cursor:default!important");
    controller.abort();
  });

  test.each([
    ["underline line-through", true, true], ["line-through", false, true],
    ["underline", true, false], ["none", false, false], ["not-underline not-line-through", false, false],
  ])("typing decoration tokens %s override both underline and strike", (value, underline, strikethrough) => {
    const computed = {
      fontWeight: "400", fontStyle: "normal", fontSize: "16px", fontFamily: "serif",
      textDecorationLine: "underline line-through", verticalAlign: "baseline", backgroundColor: "transparent",
      color: "black", textAlign: "left", getPropertyValue: () => "",
    };
    const document = { defaultView: { getComputedStyle: () => computed } };
    const root = { ownerDocument: document, style: {}, contains: () => true, closest: () => null } as unknown as HTMLElement;
    const paragraph: HTMLElement = { dataset: {}, style: {}, tagName: "P", getAttribute: () => null, parentElement: root, closest: () => paragraph } as unknown as HTMLElement;
    const text = { nodeType: 3, parentElement: paragraph };
    const range = { collapsed: true, startContainer: text, startOffset: 1 } as unknown as Range;
    for (const property of ["text-decoration", "text-decoration-line"]) {
      const format = readTextFormat(root, range, new Map([[property, value]]));
      expect(format).toMatchObject({ underline, strikethrough });
    }
    expect(readTextFormat(root, range, new Map([["text-decoration", "none"], ["text-decoration-line", value]])))
      .toMatchObject({ underline, strikethrough });
  });

  test("menu commands preserve selection while popup input controls retain focus", () => {
    class Input {} class TextArea {} class Select {}
    const mouseDown = domHandler("react-office/OfficeMenu.tsx", "popupMouseDown", {
      HTMLInputElement: Input, HTMLTextAreaElement: TextArea, HTMLSelectElement: Select,
    });
    const preventDefault = vi.fn();
    mouseDown({ target: {}, preventDefault });
    expect(preventDefault).toHaveBeenCalledOnce();
    for (const target of [new Input(), new TextArea(), new Select()]) {
      preventDefault.mockClear();
      mouseDown({ target, preventDefault });
      expect(preventDefault).not.toHaveBeenCalled();
    }
    expect(source("react-office/OfficeRibbon.tsx")).toMatch(/role="tab"\s+onMouseDown=\{\(event\) => event.preventDefault\(\)\}/);
  });

  test("style gallery cards override generic radio menu sizing and keep labels visible", () => {
    const selector = ".office-menu-popup .office-style-grid>button[role=menuitemradio]{";
    expect(officeRibbonStyles.indexOf(selector)).toBeGreaterThan(officeRibbonStyles.indexOf(".office-menu-popup button[role=menuitemradio][aria-checked=true]"));
    const rule = officeRibbonStyles.slice(officeRibbonStyles.indexOf(selector)).split("}")[0]!;
    for (const declaration of ["display:flex", "flex-direction:column", "align-items:center", "justify-content:space-between", "width:98px", "height:54px", "min-height:54px", "padding:3px 4px 4px", "text-align:center"])
      expect(rule).toContain(declaration);
    expect(officeRibbonStyles).toContain(".office-style-grid>button>small{color:#333;font-size:10px;line-height:14px");
  });

  test("image uploads work on LAN HTTP without a secure-context digest provider", async () => {
    const close = vi.fn();
    vi.stubGlobal("crypto", { getRandomValues: (bytes: Uint8Array) => bytes.fill(1) });
    vi.stubGlobal("createImageBitmap", vi.fn().mockResolvedValue({ width: 800, height: 400, close }));
    const file = { size: 3, name: "image.png", type: "image/png", arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer } as File;
    const result = await wordImageResource({ defaultView: null } as unknown as Document, file);
    expect(result).toMatchObject({ width: 360, height: 180, options: { assets: [{ descriptor: { mimeType: "image/png", sha256: "039058c6f2c0cb492c533b0a4d14ef77cc0f78abccced5287d84a1a2011cfb81" }, bytes: new Uint8Array([1, 2, 3]) }] } });
    expect(close).toHaveBeenCalledOnce();
  });

  test("invalid image bitmap decoding produces an actionable DocumentError", async () => {
    vi.stubGlobal("createImageBitmap", vi.fn().mockRejectedValue(new Error("InvalidStateError")));
    const document = { defaultView: { crypto: { subtle: { digest: vi.fn().mockResolvedValue(new ArrayBuffer(32)) } } } } as unknown as Document;
    const file = { size: 3, name: "broken.png", type: "image/png", arrayBuffer: async () => new ArrayBuffer(3) } as File;
    await expect(wordImageResource(document, file)).rejects.toMatchObject({ code: "InvalidOperation", message: "无法解码所选图片，请确认图片文件格式有效。" });
  });
});

function commandHarness() {
  const session = createDocumentSession(openDocument(createWordDocument({ documentId: "browser-audit" }), { kind: "document" }));
  const story = session.snapshot().metadata.word!.stories[0]!.rootNodeId;
  const paragraphId = session.getNode(session.getNode(story)!.childNodeIds[0]!)!.childNodeIds[0]!;
  function commit(operations: DocumentOperation[]) {
    const manifest = session.snapshot().manifest;
    session.commit(session.prepare({ protocolVersion: 1, documentId: manifest.documentId, baseRevision: manifest.revision, operations }));
  }
  commit([{ op: "replaceText", nodeId: paragraphId, from: 0, to: 0, expectedText: "", text: "source target" }]);
  const selected = { anchorNode: null, removeAllRanges: vi.fn(), addRange: vi.fn() };
  const document = { getSelection: () => selected };
  const paragraph = { ownerDocument: document, dataset: { nodeId: paragraphId }, querySelector: () => null } as unknown as HTMLElement;
  const root = Object.assign(new EventTarget(), { ownerDocument: document, dataset: { nodeId: story }, focus: vi.fn(), removeAttribute: vi.fn() }) as unknown as HTMLElement;
  const range = { collapsed: false, selectNodeContents: vi.fn(() => { range.collapsed = false; }) };
  const notifyFormat = vi.fn(), onError = vi.fn(), setViewAttribute = vi.fn();
  const formatAppearance = vi.fn((properties: ReadonlyMap<string, string>) => {
    const text = session.getNode(paragraphId)!.text;
    commit([{ op: "formatWordText", nodeId: paragraphId, from: 0, to: text.length, expectedText: text, properties: Object.fromEntries(properties) }]);
  });
  const router = createWordCommandRouter({
    session, document, typingStyles: new Map(),
    multiSelection: { size: 0 },
    getRoot: () => root, getFrame: () => ({ defaultView: { getComputedStyle: () => ({ marginLeft: "0px", textIndent: "0px" }) } }),
    getProjection: () => ({ ignored: () => false, setViewAttribute }),
    isDisposed: () => false, isComposing: () => false, clearLivePreviewIfActive: vi.fn(), ensureBodyEditable: vi.fn(),
    selectedParagraphs: () => [paragraph], selectedRange: () => range, setSavedSelection: vi.fn(),
    currentSource: () => ({ textAnchor: () => ({ kind: "text", nodeId: paragraphId, from: 0, to: session.getNode(paragraphId)!.text.length, quote: session.getNode(paragraphId)!.text }) }),
    notifyFormat, onError, formatAppearance,
  } as unknown as WordCommandRouterHost);
  const syncParagraph = () => {
    const attrs = session.getNode(paragraphId)!.attributes;
    paragraph.dataset.wordStyle = attrs["data-word-style"]!;
    if (attrs["data-word-numbering"]) paragraph.dataset.wordNumbering = attrs["data-word-numbering"];
    else delete paragraph.dataset.wordNumbering;
    if (attrs["data-word-level"]) paragraph.dataset.wordLevel = attrs["data-word-level"];
    else delete paragraph.dataset.wordLevel;
  };
  return { session, paragraphId, paragraph, root, range, selected, router, commit, syncParagraph, notifyFormat, onError, formatAppearance, setViewAttribute };
}

describe("Word format painter and inherited list commands", () => {
  test("Tab and Shift+Tab resolve numbering through basedOn styles and preserve undo", () => {
    const h = commandHarness();
    h.commit([
      { op: "setWordNumbering", nodeId: "document-root", numberingId: "inherited", levels: [{ level: 0, start: 1, format: "decimal", text: "%1.", suffix: "tab", cssClass: "inherited-0", pStyle: "Heading1" }] },
      { op: "setWordStyle", nodeId: "document-root", style: { styleId: "InheritedChild", kind: "paragraph", cssClass: "inherited-child", basedOn: "Heading1" } },
      { op: "setWordParagraph", nodeId: h.paragraphId, styleId: "InheritedChild" },
    ]);
    h.syncParagraph();
    expect(h.router.isListSelection()).toBe(true);
    const steps = h.session.history().undoSteps;
    h.router.changeListLevel(1);
    expect(h.session.getNode(h.paragraphId)!.attributes).toMatchObject({ "data-word-numbering": "inherited", "data-word-level": "1" });
    expect(h.session.snapshot().metadata.word!.numbering[0]!.levels.some(level => level.level === 1)).toBe(true);
    expect(h.session.history().undoSteps).toBe(steps + 1);
    h.syncParagraph();
    h.router.changeListLevel(-1);
    expect(h.session.getNode(h.paragraphId)!.attributes["data-word-level"]).toBe("0");
    h.session.undo(); h.session.undo();
    expect(h.session.getNode(h.paragraphId)!.attributes["data-word-numbering"]).toBeUndefined();
    expect(h.session.getNode(h.paragraphId)!.attributes["data-word-style"]).toBe("InheritedChild");
    expect(source("rich-text.ts")).toContain('parent?.closest("[data-word-numbering]") || commandRouter.isListSelection()');
    expect(source("react-office/OfficeRibbon.tsx")).toMatch(/label="多级列表"[^\n]+split=\{\(\) => wordCommand\(\{ type: "word", action: "list", kind: "numbering", level: 0 \}\)\}/);
    h.router.dispose(); h.session.dispose();
  });

  test.each([false, true])("format painter applies on deferred pointerup, sticky=%s", async sticky => {
    const h = commandHarness(), controller = new AbortController();
    h.router.bindFormatPainter(h.root, controller.signal);
    const properties = { color: "#ff0000" };
    h.router.executeWordCommand({ type: "word", action: "formatPainter", mode: sticky ? "sticky" : "once", properties, paragraphProperties: { "text-align": "center" } });
    properties.color = "#0000ff";
    expect(h.setViewAttribute).toHaveBeenLastCalledWith(h.root, "data-doffi-format-painter", "true");
    const beforePaint = h.session.history().undoSteps;
    h.range.collapsed = true;
    h.root.dispatchEvent(new Event("pointerup"));
    expect(h.formatAppearance).not.toHaveBeenCalled();
    await Promise.resolve();
    expect(h.onError).not.toHaveBeenCalled();
    expect(h.range.selectNodeContents).toHaveBeenCalledWith(h.paragraph);
    expect(h.selected.addRange).toHaveBeenCalledWith(h.range);
    expect(h.session.getNode(h.paragraphId)!.html).toContain("#ff0000");
    expect(h.session.getNode(h.paragraphId)!.html).toContain("text-align:center");
    expect(h.session.history().undoSteps).toBe(beforePaint + 1);
    expect(h.router.formatPainterMode()).toBe(sticky ? "sticky" : "off");
    if (sticky) {
      h.root.dispatchEvent(new Event("pointerup"));
      await Promise.resolve();
      expect(h.router.formatPainterMode()).toBe("sticky");
      expect(h.router.cancelFormatPainter()).toBe(true);
    }
    expect(h.router.formatPainterMode()).toBe("off");
    while (h.session.history().undoSteps > beforePaint) h.session.undo();
    expect(h.session.getNode(h.paragraphId)!.html).not.toContain("#ff0000");
    controller.abort(); h.router.dispose(); h.session.dispose();
  });

  test("format painter off and disposal cancel a queued paint without editing", async () => {
    const h = commandHarness(), controller = new AbortController();
    h.router.bindFormatPainter(h.root, controller.signal);
    h.router.executeWordCommand({ type: "word", action: "formatPainter", mode: "once", properties: { color: "#ff0000" } });
    h.root.dispatchEvent(new Event("pointerup"));
    h.router.executeWordCommand({ type: "word", action: "formatPainter", mode: "off" });
    await Promise.resolve();
    expect(h.formatAppearance).not.toHaveBeenCalled();
    h.router.executeWordCommand({ type: "word", action: "formatPainter", mode: "sticky", properties: { color: "#ff0000" } });
    h.root.dispatchEvent(new Event("pointerup"));
    controller.abort();
    await Promise.resolve();
    expect(h.formatAppearance).not.toHaveBeenCalled();
    h.router.dispose(); h.session.dispose();
  });
});

describe("selection and annotation handlers in edit mode", () => {
  test("effectiveRange restores a saved iframe selection only when the browser has lost it", () => {
    const range = {}, root = {}, savedSelection = {}, ignored = () => false;
    const selectedRange = vi.fn().mockReturnValueOnce(undefined).mockReturnValue(range);
    const restoreBookmark = vi.fn();
    const effectiveRange = domHandler("rich-text.ts", "effectiveRange", { root, savedSelection, projection: { ignored }, selectedRange, restoreBookmark, isNonCollapsedBookmark });
    expect(effectiveRange()).toBe(range);
    expect(restoreBookmark).toHaveBeenCalledExactlyOnceWith(root, savedSelection, ignored);
    restoreBookmark.mockClear();
    expect(effectiveRange()).toBe(range);
    expect(restoreBookmark).not.toHaveBeenCalled();
    const text = source("rich-text.ts");
    for (const controls of ["drawingControls", "referenceControls", "chartControls", "controlControls", "mathControls", "linkControls"]) {
      const callback = text.slice(text.indexOf(`  const ${controls} =`)).split("    report,")[0]!;
      expect(callback).toContain("const range = effectiveRange(),");
    }
    expect(text).toMatch(/const readParitySelection = \(\) => \{\s+const range = effectiveRange\(\);\s+const paragraphs = selectedParagraphs\(\);/);
  });

  test("bookmark collapse compares source identity, UTF-16 offset and structural path", () => {
    expect(isNonCollapsedBookmark(undefined)).toBe(false);
    expect(isNonCollapsedBookmark(collapsedBookmark)).toBe(false);
    for (const focus of [
      { ...selectedBookmark.anchor, nodeId: "p3" },
      { ...selectedBookmark.anchor, offset: 3 },
      { ...selectedBookmark.anchor, path: [2] },
      { ...selectedBookmark.anchor, path: [1, 0] },
    ]) expect(isNonCollapsedBookmark({ anchor: selectedBookmark.anchor, focus })).toBe(true);
    expect(isNonCollapsedBookmark({ anchor: selectedBookmark.anchor, focus: { ...selectedBookmark.anchor, path: [1] } })).toBe(false);
  });

  test.each(["rich-text.ts", "interaction.ts"])("%s protects the whole parent pointer cycle and clears on frame input", file => {
    vi.useFakeTimers();
    const property = file === "rich-text.ts" ? "hostPointerActive" : "hostPointerDown";
    const preview = { element: {} };
    const scope: Record<string, unknown> = { [property]: false, preview, document: { defaultView: { setTimeout } } };
    scope.clearHostPointer = domHandler(file, "clearHostPointer", scope);
    const down = domHandler(file, file === "rich-text.ts" ? "hostPointerDown" : "hostPointerStarted", scope);
    const up = domHandler(file, "releaseHostPointer", scope);
    down({ composedPath: () => [{}] });
    expect(scope[property]).toBe(true);
    up();
    // A click runs before the pointerup timer, including selectionchange/blur.
    expect(scope[property]).toBe(true);
    vi.runAllTimers();
    expect(scope[property]).toBe(false);
    down({ composedPath: () => [{}] });
    (scope.clearHostPointer as Function)();
    expect(scope[property]).toBe(false);
    down({ composedPath: () => [preview.element] });
    expect(scope[property]).toBe(false);
    const text = source(file);
    for (const event of ["pointerdown", "keydown"])
      expect(text).toContain(`frame.addEventListener("${event}", clearHostPointer, { capture: true, signal`);
    expect(text).toMatch(/document.addEventListener\("pointerdown", function \w+\(event\) \{[^}]+\}, \{ capture: true, signal/s);
    expect(text).toMatch(/document.addEventListener\("pointerup",[\s\S]*?\{ capture: true, signal/);
    if (file === "rich-text.ts") expect(text).toContain('document.addEventListener("blur", releaseHostPointer, { capture: true, signal: controls.signal })');
  });

  test.each([undefined, collapsedBookmark])("editor selectionchange preserves a selected bookmark during blur or host pointerdown (%j)", next => {
    const notifyFormat = vi.fn(), typingStyles = new Map([["font-weight", "700"]]);
    const scope = {
      composing: false, committing: false, root: {}, frame: { hasFocus: () => false }, hostPointerActive: false,
      livePreview: { hasWraps: () => false, isSelectionSuppressed: () => false }, projection: { ignored: () => false },
      savedSelection: selectedBookmark as SelectionBookmark | undefined, bookmark: vi.fn(() => next), isNonCollapsedBookmark,
      typingAnchor: "old" as string | undefined, typingStyles, notifyFormat,
    };
    const changed = domHandler("rich-text.ts", "selectionChanged", scope);
    changed();
    scope.frame.hasFocus = () => true;
    scope.hostPointerActive = true;
    changed();
    expect(scope.savedSelection).toBe(selectedBookmark);
    expect(notifyFormat).not.toHaveBeenCalled();
    expect(typingStyles.size).toBe(1);
    // An intentional caret move in the focused iframe is still accepted.
    scope.hostPointerActive = false;
    scope.bookmark.mockReturnValue(collapsedBookmark);
    changed();
    expect(scope.savedSelection).toBe(collapsedBookmark);
    expect(typingStyles.size).toBe(0);
    expect(notifyFormat).toHaveBeenCalledOnce();
  });

  test.each([[false, false], [true, true], [true, false]])("effectiveRange restores a collapsed iframe range with focus=%s, host pointer=%s", (focused, hostPointerActive) => {
    const original = { collapsed: true }, restored = { collapsed: false }, root = {};
    let range = original;
    const restoreBookmark = vi.fn(() => { range = restored; });
    const effectiveRange = domHandler("rich-text.ts", "effectiveRange", {
      root, savedSelection: selectedBookmark, isNonCollapsedBookmark, hostPointerActive,
      frame: { hasFocus: () => focused }, projection: { ignored: () => false }, selectedRange: () => range, restoreBookmark,
    });
    expect(effectiveRange()).toBe(!focused || hostPointerActive ? restored : original);
    expect(restoreBookmark).toHaveBeenCalledTimes(!focused || hostPointerActive ? 1 : 0);
  });

  test("Ribbon format state retains the selected text through focus transfer and clears on a real caret move", () => {
    const range: { collapsed: boolean; startContainer?: unknown } = { collapsed: true };
    const cached = { enabled: true, hasSelection: true, bold: true, editingText: true };
    const scope = {
      session: { snapshot: () => ({ metadata: {} }) }, drawingControls: { selectedNodeIds: () => [] }, activeStoryId: undefined,
      root: { dataset: {} }, composing: false, disposed: false, selectedRange: () => range,
      frame: { hasFocus: () => false }, hostPointerActive: false, savedSelection: selectedBookmark, isNonCollapsedBookmark,
      livePreview: { withPreviewDisabled: (read: Function) => read() }, readTextFormat: () => ({ enabled: true, hasSelection: false, bold: false }),
      typingStyles: new Map(), projection: { ignored: () => false }, lastNonCollapsedFormat: cached as unknown,
      currentSection: () => "section", commandRouter: { formatPainterMode: () => "off" }, revisionDisplay: "all",
      drawTable: { mode: () => "off" }, multiSelection: { size: 0 },
    };
    const state = domHandler("rich-text.ts", "formatState", scope);
    expect(state()).toEqual(cached);
    scope.frame.hasFocus = () => true;
    scope.hostPointerActive = true;
    expect(state()).toEqual(cached);
    scope.lastNonCollapsedFormat = undefined;
    expect(state()).toMatchObject({ enabled: true, hasSelection: true });
    scope.lastNonCollapsedFormat = cached;
    scope.hostPointerActive = false;
    range.startContainer = { nodeType: 3, parentElement: undefined };
    expect(state()).toMatchObject({ hasSelection: false, bold: false });
    expect(scope.lastNonCollapsedFormat).toBeUndefined();
  });

  test.each([0, 1])("preview preserves the revision-bound selection during parent clicks with rangeCount=%s", rangeCount => {
    const setSelection = vi.fn();
    const scope = {
      mode: "text", view: { getSelection: () => ({ rangeCount, isCollapsed: true }) },
      frame: { hasFocus: () => false }, hostPointerDown: false, setSelection,
    };
    const changed = domHandler("interaction.ts", "selectionChanged", scope);
    changed();
    scope.frame.hasFocus = () => true;
    scope.hostPointerDown = true;
    changed();
    expect(setSelection).not.toHaveBeenCalled();
    scope.hostPointerDown = false;
    changed();
    expect(setSelection).toHaveBeenCalledExactlyOnceWith(undefined);
  });

  test.each([undefined, { collapsed: true }])("formatAppearance restores the user's selection after focus creates a caret (%j)", beforeFocus => {
    const h = commandHarness(), selected = { collapsed: false };
    let range = beforeFocus;
    const root = { focus: vi.fn(() => { range = { collapsed: true }; }) };
    const restoreBookmark = vi.fn(() => {
      expect(root.focus).toHaveBeenCalledExactlyOnceWith({ preventScroll: true });
      range = selected;
    });
    const history = h.session.history().undoSteps, html = h.session.getNode(h.paragraphId)!.html;
    const format = domHandler("rich-text.ts", "formatAppearance", {
      root, composing: false, ensureBodyEditable: vi.fn(), clearLivePreview: vi.fn(), multiSelection: { size: 0 },
      savedSelection: selectedBookmark, isNonCollapsedBookmark, restoreBookmark, selectedRange: () => range,
      projection: { ignored: () => false }, bookmark: () => selectedBookmark, session: h.session,
      currentSource: () => ({ textAnchor: (actual: unknown) => {
        expect(actual).toBe(selected);
        return { kind: "text", nodeId: h.paragraphId, from: 7, to: 13, quote: "target" };
      } }),
      simpleLocalBlock: () => undefined, committing: false, refresh: vi.fn(),
    });
    format(new Map([["font-weight", "700"]]));
    expect(restoreBookmark).toHaveBeenCalledWith(root, selectedBookmark, expect.any(Function));
    expect(h.session.getNode(h.paragraphId)!.html).toMatch(/source <span[^>]*font-weight:700[^>]*>target<\/span>/);
    expect(h.session.history().undoSteps).toBe(history + 1);
    h.session.undo();
    expect(h.session.getNode(h.paragraphId)!.html).toBe(html);
    h.router.dispose(); h.session.dispose();
  });

  test.each([
    [{ kind: "text", nodeId: 'p"1', from: 2, to: 5 }, 2, 5],
    [{ kind: "text-set", ranges: [{ nodeId: 'p"1', from: 1, to: 3 }] }, 1, 3],
    [{ kind: "node", nodeId: 'p"1' }, 0, 0],
    [{ kind: "region", nodeIds: ['p"1'] }, 0, 0],
  ])("editor focusAnnotation locates %j and selects the source offsets", (anchor, from, to) => {
    const node = { scrollIntoView: vi.fn() }, text = {};
    const root = { dataset: { nodeId: "root" }, querySelector: vi.fn(() => node), focus: vi.fn() };
    const range = { setStart: vi.fn(), setEnd: vi.fn() };
    const selection = { removeAllRanges: vi.fn(), addRange: vi.fn() };
    const notifyFormat = vi.fn(), bookmark = vi.fn(() => "saved"), caretAt = vi.fn((_node: unknown, offset: number) => [text, offset]);
    const scope = {
      root, frame: { createRange: () => range, getSelection: () => selection }, disposed: false, composing: false,
      session: { getAnnotations: () => [{ annotationId: "a", status: "open", anchor }] },
      CSS: { escape: (value: string) => value.replaceAll('"', '\\"') },
      projection: { ignored: () => false }, caretAt, bookmark, notifyFormat, savedSelection: undefined,
    };
    const focus = domHandler("rich-text.ts", "focusAnnotation", scope);
    expect(focus("a")).toBe(true);
    expect(root.querySelector).toHaveBeenCalledWith('[data-node-id="p\\"1"]');
    expect(node.scrollIntoView).toHaveBeenCalledWith({ block: "center" });
    expect(range.setStart).toHaveBeenCalledWith(text, from);
    expect(range.setEnd).toHaveBeenCalledWith(text, to);
    expect(selection.addRange).toHaveBeenCalledWith(range);
    expect(scope.savedSelection).toBe("saved");
    expect(notifyFormat).toHaveBeenCalledOnce();
    expect(focus("missing")).toBe(false);
    root.querySelector.mockReturnValueOnce(null as never);
    expect(focus("a")).toBe(false);
  });

  test("suspended annotation navigation updates the active card and locates the visible editor", () => {
    const cards = [{ dataset: { annotationId: "a", active: "false" } }, { dataset: { annotationId: "b", active: "false" } }];
    const onFocusAnnotation = vi.fn(() => true);
    const scope: Record<string, unknown> = {
      disposed: false, suspended: true, activeAnnotation: undefined, layoutKey: "current",
      session: { getAnnotations: () => ["a", "b"].map(annotationId => ({ annotationId, status: "open", anchor: { kind: "text", nodeId: "p", from: 0, to: 2 } })) },
      options: { onFocusAnnotation }, list: { querySelectorAll: () => cards }, DocumentError,
      source: undefined,
    };
    scope.highlight = domHandler("interaction.ts", "highlight", scope);
    scope.focusAnnotation = domHandler("interaction.ts", "focusAnnotation", scope);
    const step = domHandler("interaction.ts", "stepAnnotation", scope);
    step(1);
    expect(onFocusAnnotation).toHaveBeenLastCalledWith("a");
    expect(cards[0]!.dataset.active).toBe("true");
    step(1);
    expect(onFocusAnnotation).toHaveBeenLastCalledWith("b");
    expect(cards.map(card => card.dataset.active)).toEqual(["false", "true"]);
    step(-1);
    expect(scope.activeAnnotation).toBe("a");
    onFocusAnnotation.mockReturnValueOnce(false);
    expect(() => (scope.focusAnnotation as Function)("a")).toThrow("当前预览中无法定位该批注。");
    expect(source("workbench.ts")).toContain("onFocusAnnotation: (annotationId) => textEditor?.focusAnnotation(annotationId) ?? false");
  });

  test.each([true, false])("startAnnotation uses the visible panel when suspended=%s or the stage is hidden", suspended => {
    class Box {
      children: Box[] = [];
      parentElement: Box | undefined;
      hidden = true;
      focus = vi.fn();
      get lastElementChild() { return this.children.at(-1)!; }
      insertBefore(child: Box, before: Box | null) {
        if (child.parentElement) child.parentElement.children.splice(child.parentElement.children.indexOf(child), 1);
        this.children.splice(before ? this.children.indexOf(before) : this.children.length, 0, child);
        child.parentElement = this;
      }
    }
    const panel = new Box(), list = new Box(), draft = new Box(), composer = new Box(), popoverContainer = new Box(), hint = new Box();
    panel.insertBefore(list, null);
    for (const child of [draft, composer, hint]) popoverContainer.insertBefore(child, null);
    const chosen = { documentId: "doc", baseRevision: 4, anchor: { kind: "text", nodeId: "p", from: 0, to: 2, quote: "hi" } };
    const popover = { open: vi.fn(), close: vi.fn() };
    const scope: Record<string, unknown> = {
      suspended, document: { defaultView: { getComputedStyle: () => ({ display: "none" }) } }, stage: {},
      panel, list, draft, composer, popoverContainer, popover, DocumentError,
      session: { snapshot: () => ({ manifest: { documentId: "doc", revision: 4 } }) },
      AnchorSchema: { parse: (anchor: unknown) => anchor }, setSelection: vi.fn(), requireSelection: vi.fn(),
    };
    scope.openComposer = domHandler("interaction.ts", "openComposer", scope);
    const start = domHandler("interaction.ts", "startAnnotation", scope);
    start(chosen);
    expect(scope.setSelection).toHaveBeenCalledWith(chosen.anchor, false);
    expect(popover.open).not.toHaveBeenCalled();
    expect(draft.parentElement).toBe(panel);
    expect(composer.parentElement).toBe(panel);
    expect(draft.hidden).toBe(false);
    expect(composer.hidden).toBe(false);
    expect(draft.focus).toHaveBeenCalledOnce();
    expect(() => start({ ...chosen, baseRevision: 3 })).toThrow("批注选区已过期。");
    scope.suspended = false;
    scope.document = { defaultView: { getComputedStyle: () => ({ display: "block" }) } };
    start(chosen);
    expect(popover.open).toHaveBeenCalledOnce();
    expect(popoverContainer.children).toEqual([draft, composer, hint]);
    expect(source("workbench.ts")).toContain("interaction.startAnnotation(selection ?? textEditor?.selection())");
  });

  test("Escape cancels the editor's format painter and notifies the Ribbon", () => {
    const h = commandHarness();
    h.router.executeWordCommand({ type: "word", action: "formatPainter", mode: "sticky", properties: { color: "#ff0000" } });
    const keydown = domHandler("rich-text.ts", "keydown", { root: h.root, composing: false, clearLivePreviewIfActive: vi.fn(), commandRouter: h.router });
    const preventDefault = vi.fn();
    h.notifyFormat.mockClear();
    keydown({ key: "Escape", preventDefault });
    expect(preventDefault).toHaveBeenCalledOnce();
    expect(h.router.formatPainterMode()).toBe("off");
    expect(h.notifyFormat).toHaveBeenCalledOnce();
    h.router.dispose(); h.session.dispose();
  });
});

describe("virtualized Word page navigation", () => {
  test.each([[300, 0.75], [600, 1.5]])("page %s scrolls from layout geometry at zoom %s when its paper is detached", (index, zoom) => {
    vi.stubGlobal("CSS", { escape: (value: string) => value });
    const stage = { scrollTop: 250, clientTop: 2, getBoundingClientRect: () => ({ top: 100 }) };
    const anchorEl = { getBoundingClientRect: () => ({ top: 24 }) };
    let paper: { getBoundingClientRect: () => { top: number } } | undefined = { getBoundingClientRect: () => ({ top: 500 }) };
    const querySelector = vi.fn((selector: string) => selector.startsWith(".sdk-paper") ? paper : anchorEl);
    const frame = { contentDocument: { querySelector }, getBoundingClientRect: () => ({ top: -120 }) };
    const pages = Array.from({ length: 600 }, (_, i) => ({ pageId: `page-${i + 1}`, rect: { y: i * 860 } }));
    const report = { layout: "pages", pages } as unknown as Parameters<typeof scrollToWordPage>[2];
    scrollToWordPage(stage as HTMLElement, frame as unknown as HTMLIFrameElement, report, index!, zoom!);
    expect(stage.scrollTop).toBe(250 - 120 + 500 * zoom! - 100 - 2 - 12);
    expect(querySelector).toHaveBeenCalledExactlyOnceWith(`.sdk-paper[data-page-id="page-${index}"]`);
    // Virtualization removes only the paper; the source flow remains mounted.
    paper = undefined;
    stage.scrollTop = 250;
    scrollToWordPage(stage as HTMLElement, frame as unknown as HTMLIFrameElement, report, index!, zoom!);
    expect(stage.scrollTop).toBe(250 - 120 + (24 + pages[index! - 1]!.rect.y * 96 / 72) * zoom! - 100 - 2 - 12);
    expect(querySelector).toHaveBeenLastCalledWith('[data-office-story="main"], [data-office-kind="document"], article');
    for (const invalid of [0, 601, 1.5, NaN])
      expect(() => scrollToWordPage(stage as HTMLElement, frame as unknown as HTMLIFrameElement, report, invalid, zoom!)).toThrow("页码超出当前页面视图。");
    querySelector.mockReturnValue(undefined);
    expect(() => scrollToWordPage(stage as HTMLElement, frame as unknown as HTMLIFrameElement, report, index!, zoom!)).toThrow("页码超出当前页面视图。");
  });
});

// Run the actual workbench and interaction mount functions, replacing only their
// rendering/UI dependencies so iframe creation and suspension stay observable.
function workbenchMountHarness() {
  const boxes: Box[] = [];
  class Box {
    constructor(readonly tag: string) { boxes.push(this); }
    ownerDocument = document;
    children: Box[] = [];
    parentElement: Box | undefined;
    shadowRoot: Box | undefined;
    dataset: Record<string, string> = {};
    style: Record<string, string> = {};
    className = "";
    textContent = "";
    value = "";
    hidden = false;
    clientWidth = 1000;
    offsetWidth = 1000;
    offsetHeight = 800;
    addEventListener = vi.fn();
    setAttribute = vi.fn();
    querySelector = () => undefined;
    querySelectorAll = () => [];
    get options() { return this.children; }
    attachShadow() { return this.shadowRoot = new Box("shadow"); }
    get nextElementSibling() { return this.parentElement?.children[this.parentElement.children.indexOf(this) + 1]; }
    append(...children: Box[]) { for (const child of children) this.insertBefore(child, null); }
    insertBefore(child: Box, before: Box | null) {
      child.remove();
      this.children.splice(before ? this.children.indexOf(before) : this.children.length, 0, child);
      child.parentElement = this;
    }
    replaceChildren(...children: Box[]) { for (const child of [...this.children]) child.remove(); this.append(...children); }
    remove() {
      if (this.parentElement) this.parentElement.children.splice(this.parentElement.children.indexOf(this), 1);
      this.parentElement = undefined;
    }
  }
  const document = Object.assign(new EventTarget(), { createElement: (tag: string) => new Box(tag) });
  const container = new Box("container");
  const session = createDocumentSession(openDocument(createWordDocument({ documentId: "lazy-workbench" }), { kind: "document" }));
  const mountPreview = vi.fn((host: Box) => {
    const element = new Box("iframe");
    host.append(element);
    return { element, ready: new Promise<void>(() => {}), dispose: () => element.remove() };
  });
  const mountDocumentInteraction = domHandler("interaction.ts", "mountDocumentInteraction", {
    DocumentError, wordPaneStyles: "", workspaceControls: "", annotationPopoverStyles: "", mountPreview,
    captureZoomAnchor: () => undefined, restoreZoomAnchor: vi.fn(),
    createWordCommentControls: () => ({ dispose: vi.fn() }),
    createWordReadingControls: () => ({ dispose: vi.fn(), refresh: vi.fn() }),
    createAnnotationPopover: (shadow: Box, _draft: Box, content: Box[]) => {
      const popup = new Box("popup");
      popup.append(...content); shadow.append(popup);
      return { close: vi.fn(), dispose: vi.fn() };
    },
  });
  let editorReady!: () => void;
  const mountDocumentTextEditor = vi.fn((_host: Box) => {
    const ready = new Promise<void>(resolve => { editorReady = resolve; });
    return { ready, setZoom: vi.fn(), setSuspended: () => ready, dispose: vi.fn() };
  });
  const createSharedPreviewHost = vi.fn((stage: Box) => {
    const preview = mountPreview(stage);
    return { preview, setInteractiveMode: vi.fn(), dispose: preview.dispose };
  });
  const sharedInteraction = vi.fn(() => ({
    ready: Promise.resolve(), setSuspended: vi.fn(), dispose: vi.fn(),
  }));
  const mountContentWorkbench = domHandler("workbench.ts", "mountContentWorkbench", {
    DocumentError, workspaceControls: "", createSharedPreviewHost, mountDocumentInteraction: sharedInteraction, mountDocumentTextEditor,
  });
  const mountDocumentWorkbench = domHandler("workbench.ts", "mountDocumentWorkbench", { DocumentError, mountContentWorkbench });
  return { container, session, boxes, mountPreview, mountDocumentInteraction, mountDocumentTextEditor, mountDocumentWorkbench, resolveEditor: () => editorReady() };
}

describe("initial edit mode mounts one iframe", () => {
  test.each(["default", "workspace"])("%s workbench retains the shared iframe across initialEditing and repeated switches", async appearance => {
    const h = workbenchMountHarness();
    const view = h.mountDocumentWorkbench(h.container, h.session, { initialEditing: true, appearance });
    expect(h.mountPreview).toHaveBeenCalledOnce();
    expect(h.mountDocumentTextEditor).toHaveBeenCalledOnce();
    expect(h.boxes.filter(box => box.tag === "iframe")).toHaveLength(1);
    expect(view.element.dataset.editing).toBe("true");
    expect(h.boxes.find(box => box.className === "editing-host")!.hidden).toBe(false);
    expect(h.boxes.find(box => box.className === "interaction-host")!.hidden).toBe(false);
    let ready = false;
    const waiting = view.ready.then(() => { ready = true; });
    await Promise.resolve();
    expect(ready).toBe(false);
    h.resolveEditor();
    await waiting;
    expect(ready).toBe(true);
    for (const editing of [false, true, false]) {
      await view.setEditing(editing);
      expect(view.element.dataset.editing).toBe(editing ? "true" : undefined);
      expect(h.mountPreview).toHaveBeenCalledOnce();
      expect(h.mountDocumentTextEditor).toHaveBeenCalledOnce();
    }
    view.dispose(); h.session.dispose();
  });

  test.each([{}, { initialEditing: true, editable: false }])("preview-first shared canvas remains for %j", async options => {
    const h = workbenchMountHarness();
    const view = h.mountDocumentWorkbench(h.container, h.session, options);
    expect(h.mountPreview).toHaveBeenCalledOnce();
    expect(h.mountDocumentTextEditor).not.toHaveBeenCalled();
    await view.ready;
    if (!("editable" in options) || options.editable !== false) {
      const entering = view.setEditing(true);
      expect(h.mountDocumentTextEditor).toHaveBeenCalledOnce();
      h.resolveEditor();
      await entering;
      await view.setEditing(false);
    }
    expect(view.element.dataset.editing).toBeUndefined();
    view.dispose(); h.session.dispose();
  });

  test("a suspended editor's ready callback does not activate or mutate the preview DOM", () => {
    const frame = { addEventListener: vi.fn() };
    const root = { contentEditable: "inherit", querySelectorAll: vi.fn() };
    const snapshot = { manifest: { revision: 0 } };
    const activate = vi.fn(), refresh = vi.fn();
    const scope = {
      disposed: false, suspended: true, preview: { element: { contentDocument: frame } },
      frame: undefined, root: undefined, rootElement: () => root,
      shared: { projection: {} }, projection: {}, controls: new AbortController(),
      clearHostPointer: vi.fn(), initial: snapshot, renderedSnapshot: undefined,
      revision: 0, session: { snapshot: () => snapshot }, activate, refresh,
      options: { appearance: "workspace" }, resizePlane: vi.fn(), notifyFormat: vi.fn(),
    };
    domHandler("rich-text.ts", "initializeEditingView", scope)();
    expect(activate).not.toHaveBeenCalled();
    expect(refresh).not.toHaveBeenCalled();
    expect(root.querySelectorAll).not.toHaveBeenCalled();
    expect(root.contentEditable).toBe("inherit");
  });

  test("a suspended shared editor leaves font refresh to the active preview", () => {
    const refresh = vi.fn();
    const scope = { disposed: false, suspended: true, shared: {}, root: {}, frame: {},
      fontRefreshPending: false, composing: false, refresh };
    domHandler("rich-text.ts", "refreshFonts", scope)();
    expect(scope.fontRefreshPending).toBe(false);
    expect(refresh).not.toHaveBeenCalled();
  });

  test("a suspended interaction stays unmounted through ready and settled until resumed", async () => {
    const h = workbenchMountHarness();
    const view = h.mountDocumentInteraction(h.container, h.session, { initialSuspended: true });
    await view.ready;
    expect(h.mountPreview).not.toHaveBeenCalled();
    expect(view.layout()).toBeUndefined();
    await expect(view.settled()).rejects.toMatchObject({ code: "InvalidOperation" });
    expect(h.mountPreview).not.toHaveBeenCalled();
    view.setSuspended(false);
    expect(h.mountPreview).toHaveBeenCalledOnce();
    view.dispose(); h.session.dispose();
    expect(source("react.ts")).toContain("initialEditing: Boolean(latest.current.initialEditing)");
  });
});

describe("local formatting and editor budgets", () => {
  test.each([false, true, undefined])("clearing double strike uses local patch only when it is inactive (%s)", doubleStrikethrough => {
    const snapshot = { manifest: { documentId: "doc", revision: 1 }, metadata: { word: {} }, styles: {} };
    const candidate = { preview: snapshot };
    const range = { collapsed: false }, root = { focus: vi.fn() }, block = {};
    const session = { snapshot: () => snapshot, prepare: vi.fn(() => candidate), commit: vi.fn(), discard: vi.fn() };
    const tryPatchSingleParagraph = vi.fn(() => true), refresh = vi.fn();
    const formatAppearance = domHandler("rich-text.ts", "formatAppearance", {
      root, composing: false, ensureBodyEditable: vi.fn(), clearLivePreview: vi.fn(), multiSelection: { size: 0 },
      savedSelection: undefined, isNonCollapsedBookmark,
      selectedRange: () => range, bookmark: () => ({}), projection: { ignored: () => false }, typingStyles: new Map(),
      session, currentSource: () => ({ textAnchor: () => ({ kind: "text", nodeId: "p", from: 0, to: 2, quote: "hi" }) }),
      livePreview: { withPreviewDisabled: (read: () => unknown) => read() }, readTextFormat: () => ({ doubleStrikethrough }),
      simpleLocalBlock: () => block, committing: false, tryPatchSingleParagraph, refresh,
    });
    formatAppearance(new Map([["text-decoration-line", "line-through"], ["--word-dstrike", "0"]]));
    expect(session.commit).toHaveBeenCalledWith(candidate);
    expect(tryPatchSingleParagraph).toHaveBeenCalledTimes(doubleStrikethrough === false ? 1 : 0);
    expect(refresh).toHaveBeenCalledTimes(doubleStrikethrough === false ? 0 : 1);
    expect(source("react-office/OfficeRibbon.tsx")).toContain('...(format.doubleStrikethrough ? { "--word-dstrike": "0" } : {})');
  });

  test.each(["0", "1"])("paragraph reconciliation patches inactive double strike only (%s)", value => {
    const makeParagraph = (html: string) => ({
      localName: "p", outerHTML: html, isConnected: true, dataset: { nodeId: "p" },
      attributes: [], parentElement: null, childNodes: [],
      matches: (selector: string) => selector === "p,h1,h2,h3,h4,h5,h6",
      closest: () => null, querySelectorAll: () => [], querySelector: () => null, getAttribute: () => null,
      replaceChildren: vi.fn(),
    });
    const block = makeParagraph('<p data-node-id="p">text</p>');
    const parsed = makeParagraph(`<p data-node-id="p" style="--word-dstrike:${value};text-decoration-line:line-through">text</p>`);
    vi.stubGlobal("DOMParser", class { parseFromString() { return { body: { firstElementChild: parsed } }; } });
    const snapshot = { annotations: [], metadata: {}, styles: {} };
    const scheduleReflow = vi.fn(), capture = vi.fn();
    const context = {
      root: block, frame: { importNode: () => parsed }, model: { getNode: () => ({ html: parsed.outerHTML }) },
      previous: snapshot, next: snapshot, projection: { shell: () => block, capture, ignored: () => false },
      selection: undefined, composeParagraph: vi.fn(), beforeHeight: () => 20, scheduleReflow,
    } as unknown as LocalReconcileContext;
    expect(tryPatchSingleParagraph(context, block as unknown as HTMLElement)).toBe(value === "0");
    expect(capture).toHaveBeenCalledTimes(value === "0" ? 1 : 0);
    expect(scheduleReflow).toHaveBeenCalledTimes(value === "0" ? 1 : 0);
  });

  test("both editor decorations default to 300,000 nodes and retain explicit limits", () => {
    expect(source("rich-text.ts").match(/options\.limits\?\.maxNodes \?\? 300_000/g)).toHaveLength(2);
    const showWordWhitespace = vi.fn(() => vi.fn());
    const scope = { root: {}, clearMarks: vi.fn(), projection: { setViewAttribute: vi.fn() }, showMarks: true, showWordWhitespace, options: {} };
    const updateMarks = domHandler("rich-text.ts", "updateMarks", scope);
    updateMarks();
    expect(showWordWhitespace).toHaveBeenLastCalledWith(scope.root, scope.projection, 300_000);
    scope.options = { limits: { maxNodes: 1234 } };
    updateMarks();
    expect(showWordWhitespace).toHaveBeenLastCalledWith(scope.root, scope.projection, 1234);
  });
});

describe("daily editing avoids document-wide work", () => {
  type OperationMock = (tx: { operations: { op: string; nodeId: string; properties?: Record<string, string> }[] }) => object;

  test.each(["deleteContentBackward", "deleteContentForward"])("%s on a collapsed caret never visits sibling blocks", kind => {
    const text = { nodeType: 3, textContent: "abc", nextSibling: null, parentElement: undefined as unknown };
    const block = { nodeType: 1, localName: "p", firstChild: text, hasAttribute: () => false, closest: () => block };
    text.parentElement = block;
    const expanded = { setStart: vi.fn(), setEnd: vi.fn() };
    const root = { ownerDocument: { createRange: () => expanded }, get firstChild() { throw new Error("Scanned document root"); } };
    const range = { collapsed: true, startContainer: text, endContainer: text, startOffset: 1, endOffset: 1 };
    expect(nativeDeletionRange(root as unknown as HTMLElement, range as unknown as Range, kind, () => false)).toBe(expanded);
    expect(expanded.setStart).toHaveBeenCalledWith(text, kind.endsWith("Backward") ? 0 : 1);
    expect(expanded.setEnd).toHaveBeenCalledWith(text, kind.endsWith("Backward") ? 1 : 2);
    const selection = { ...range, collapsed: false, endOffset: 2 };
    expect(nativeDeletionRange(root as unknown as HTMLElement, selection as unknown as Range, kind, () => false)).toBe(selection);
  });

  test.each([undefined, { collapsed: true }])("alignment restores the selected paragraphs after focus transfer (%j)", before => {
    let range = before;
    const selected = { collapsed: false, startContainer: { nodeType: 1 } }, nodes = [{ dataset: { nodeId: "p2" } }, { dataset: { nodeId: "p3" } }];
    const root = { focus: vi.fn(() => { range = { collapsed: true }; }), querySelectorAll: vi.fn(() => nodes) };
    const restoreBookmark = vi.fn(() => { range = selected; }), prepare = vi.fn<OperationMock>(() => ({})), commit = vi.fn();
    const align = domHandler("rich-text.ts", "align", {
      root, composing: false, clearLivePreviewIfActive: vi.fn(), ensureBodyEditable: vi.fn(), selectedRange: () => range,
      savedSelection: selectedBookmark, isNonCollapsedBookmark, restoreBookmark, projection: { ignored: () => false },
      blockSelector, rangeTouchesBlock: vi.fn((actual: unknown) => actual === selected), bookmark: () => selectedBookmark, revision: 1,
      session: { snapshot: () => ({ manifest: { documentId: "doc" } }), prepare, commit },
    });
    align("center");
    expect(root.focus).toHaveBeenCalledWith({ preventScroll: true });
    expect(restoreBookmark).toHaveBeenCalledOnce();
    expect(prepare.mock.calls[0]![0].operations).toEqual(nodes.map(node => ({ op: "setWordParagraph", nodeId: node.dataset.nodeId,
      properties: { "text-align": "center", "--word-distributed": "0" } })));
    expect(commit).toHaveBeenCalledOnce();
  });

  test("collapsed alignment resolves only its containing block", () => {
    const block = { dataset: { nodeId: "p8044" } }, closest = vi.fn(() => block);
    const range = { collapsed: true, startContainer: { nodeType: 3, parentElement: { closest } } };
    const root = { focus: vi.fn(), querySelectorAll: vi.fn(() => { throw new Error("Scanned 8,044 blocks"); }) }, prepare = vi.fn<OperationMock>(() => ({}));
    const align = domHandler("rich-text.ts", "align", {
      root, composing: false, clearLivePreviewIfActive: vi.fn(), ensureBodyEditable: vi.fn(), selectedRange: () => range,
      savedSelection: collapsedBookmark, isNonCollapsedBookmark, projection: { ignored: () => false }, blockSelector,
      bookmark: () => collapsedBookmark, revision: 1, session: { snapshot: () => ({ manifest: {} }), prepare, commit: vi.fn() },
    });
    align("right");
    expect(closest).toHaveBeenCalledExactlyOnceWith(blockSelector);
    expect(root.querySelectorAll).not.toHaveBeenCalled();
    expect(prepare.mock.calls[0]![0].operations[0]!.nodeId).toBe("p8044");
  });

  test("paragraph commands share selection restoration and honor focus=false", () => {
    const paragraph = { dataset: { nodeId: "p2" } };
    const selected = { collapsed: true, startContainer: { nodeType: 1, closest: () => paragraph } };
    let range: unknown;
    const root = { focus: vi.fn(() => { range = selected; }) }, restoreBookmark = vi.fn(() => { range = selected; });
    const paragraphs = domHandler("rich-text.ts", "selectedParagraphs", {
      root, selectedRange: () => range, savedSelection: selectedBookmark, isNonCollapsedBookmark, restoreBookmark, projection: { ignored: () => false },
    });
    expect(paragraphs()).toEqual([paragraph]);
    expect(restoreBookmark).toHaveBeenCalledOnce();
    root.focus.mockClear(); restoreBookmark.mockClear();
    expect(paragraphs(false)).toEqual([paragraph]);
    expect(root.focus).not.toHaveBeenCalled();
    expect(restoreBookmark).not.toHaveBeenCalled();
  });

  test("React workbench captures initialEditing without depending on later toggles", () => {
    const text = source("react.ts").split("export function DocumentWorkbench(")[1]!;
    expect(text).toContain("initialEditing: Boolean(latest.current.initialEditing)");
    const dependencies = text.match(/\}, \[([^\]]+)\]\);/)![1]!;
    expect(dependencies).toContain("props.session");
    expect(dependencies).not.toContain("initialEditing");
  });

  test("table resize measures rows inside their table and clears guides after each commit", () => {
    const text = source("word-table-resize.ts");
    expect(text).toContain("table.querySelector<HTMLTableRowElement>");
    expect(text).not.toContain("root.querySelector<HTMLTableRowElement>");
    expect(text).toMatch(/commit\(axis, delta, baseRevision, initialRowHeight\);\s+clear\(\);/);
    expect(text).toMatch(/session\.snapshot\(\)\.manifest\.revision,\s+\);\s+clear\(\);/);
  });
});

// Minimal paragraph DOM for running the actual local merge closure against a real
// editing session. DOM deletion is supplied explicitly; proofs/caret mapping are real.
class MergeElement {
  readonly nodeType = 1;
  parentElement: MergeElement | null = null;
  children: MergeElement[] = [];
  attrs = new Map<string, string>();
  text: { nodeType: number; textContent: string; parentElement: MergeElement; nextSibling: null } | undefined;
  constructor(readonly localName: string) {}
  get dataset() { return { nodeId: this.attrs.get("data-node-id"), wordNumbering: this.attrs.get("data-word-numbering") }; }
  get childNodes(): any[] { return this.text ? [this.text] : this.children; }
  get firstChild(): any { return this.childNodes[0] ?? null; }
  get nextSibling(): MergeElement | null { return this.nextElementSibling; }
  get previousElementSibling(): MergeElement | null {
    return this.parentElement?.children[this.parentElement.children.indexOf(this) - 1] ?? null;
  }
  get nextElementSibling(): MergeElement | null {
    return this.parentElement?.children[this.parentElement.children.indexOf(this) + 1] ?? null;
  }
  get textContent(): string { return this.text?.textContent ?? this.children.map(child => child.textContent).join(""); }
  get innerHTML(): string { return this.text?.textContent ?? this.children.map(child => child.outerHTML).join(""); }
  get outerHTML(): string { return `<${this.localName}${[...this.attrs].map(([k, v]) => ` ${k}="${v}"`).join("")}>${this.innerHTML}</${this.localName}>`; }
  get isConnected(): boolean { return Boolean(this.parentElement); }
  hasAttribute(name: string): boolean { return this.attrs.has(name); }
  removeAttribute(name: string): void { this.attrs.delete(name); }
  matches(selector: string): boolean {
    return selector.split(",").some(part => part === this.localName ||
      (part === "[data-node-id]" && this.attrs.has("data-node-id")) ||
      part === `[data-node-id="${this.dataset.nodeId}"]`);
  }
  closest(selector: string): MergeElement | null {
    return this.matches(selector) ? this : this.parentElement?.closest(selector) ?? null;
  }
  querySelectorAll(selector: string): MergeElement[] {
    return this.children.flatMap(child => [...(child.matches(selector) ? [child] : []), ...child.querySelectorAll(selector)]);
  }
  querySelector(selector: string): MergeElement | null { return this.querySelectorAll(selector)[0] ?? null; }
  append(...children: MergeElement[]): void {
    for (const child of children) { child.remove(); child.parentElement = this; this.children.push(child); }
  }
  remove(): void {
    if (this.parentElement) this.parentElement.children.splice(this.parentElement.children.indexOf(this), 1);
    this.parentElement = null;
  }
  replaceWith(node: MergeElement): void {
    const parent = this.parentElement!, index = parent.children.indexOf(this);
    this.remove(); node.remove(); node.parentElement = parent; parent.children.splice(index, 0, node);
  }
  replaceChildren(...children: MergeElement[]): void {
    for (const child of this.children) child.parentElement = null;
    this.children = []; this.append(...children);
  }
  clone(): MergeElement { return mergeParse(this.outerHTML); }
}
function mergeParse(html: string): MergeElement {
  const holder = new MergeElement("body"), stack = [holder];
  for (const token of html.match(/<[^>]*>|[^<]+/g) ?? []) {
    if (token.startsWith("</")) { stack.pop(); continue; }
    if (!token.startsWith("<")) {
      const parent = stack.at(-1)!;
      parent.text = { nodeType: 3, textContent: token, parentElement: parent, nextSibling: null };
      continue;
    }
    const element = new MergeElement(/^<(\w+)/.exec(token)![1]!);
    for (const match of token.matchAll(/([\w-]+)="([^"]*)"/g)) element.attrs.set(match[1]!, match[2]!);
    stack.at(-1)!.append(element);
    if (element.localName !== "br") stack.push(element);
  }
  const result = holder.children[0]!; result.remove(); return result;
}

describe("adjacent paragraph merge transactions", () => {
  test.each([
    ["Enter then Backspace", "AB", "", 2, 0, "AB"],
    ["Backspace at paragraph start", "AB", "CD", 2, 0, "ABCD"],
    ["Delete at paragraph end", "AB", "CD", 2, 0, "ABCD"],
    ["selected text across two paragraphs", "AB", "CD", 1, 1, "AD"],
  ])("%s strips moved identities, keeps the exact caret and supports Undo/Redo without refresh", (label, a, b, from, to, expected) => {
    const session = createDocumentSession(openDocument(createWordDocument({ documentId: "local-merge" }), { kind: "document" }));
    const sectionId = session.snapshot().metadata.sections![0]!.rootNodeId;
    const apply = (operations: DocumentOperation[]) => {
      const manifest = session.snapshot().manifest;
      return session.commit(session.prepare({ protocolVersion: 1, documentId: manifest.documentId, baseRevision: manifest.revision, operations }));
    };
    const enter = label === "Enter then Backspace";
    apply([{ op: "reconcileFragment", nodeId: sectionId, html: `<p><span>${a}</span></p>` + (enter ? "" : `<p><span>${b}</span></p>`), textEdits: [] }]);
    const firstId = session.getNode(sectionId)!.childNodeIds[0]!;
    const first = mergeParse(session.getNode(firstId)!.html), root = new MergeElement("section");
    root.append(first);
    const beforeHtml = session.getNode(firstId)!.html;
    const firstRun = first.children[0]!;
    let last: MergeElement, lastRun: MergeElement;
    const createRange = () => ({
      startContainer: firstRun.text! as any, endContainer: firstRun.text! as any, startOffset: from, endOffset: from,
      get collapsed() { return this.startContainer === this.endContainer && this.startOffset === this.endOffset; },
      setStart(node: unknown, offset: number) { this.startContainer = node; this.startOffset = offset; },
      setEnd(node: unknown, offset: number) { this.endContainer = node; this.endOffset = offset; },
    });
    const refresh = vi.fn(), report = vi.fn(), capture = vi.fn(), composeParagraph = vi.fn(), scheduleReflow = vi.fn(), select = vi.fn();
    const ignored = () => false;
    const scope: Record<string, any> = {
      root, frame: { createRange, importNode: (node: MergeElement) => node.clone() },
      composing: false, disposed: false, proofs: [], activeStoryId: undefined, revisionDisplay: "all", showMarks: false,
      protectedLocalSelector: "ins,del,img", wordMetadata: () => session.snapshot().metadata,
      session, revision: session.snapshot().manifest.revision, blockSelector, offsetAt, CSS: { escape: (value: string) => value },
      projection: { ignored, serialize: (node: MergeElement) => node.clone(), capture },
      inputStep: vi.fn(inputStep),
      inputProofs, sourceText, caretAt, select, bookmark: () => ({ anchor: { nodeId: firstId, path: [], offset: from }, focus: { nodeId: firstId, path: [], offset: from } }),
      deleteRange: vi.fn(() => {
        firstRun.text!.textContent = a.slice(0, from);
        if (lastRun.text) lastRun.text.textContent = b.slice(to);
        first.append(...last.children); last.remove();
      }),
      preview: { reflow: vi.fn(), composeParagraph }, viewModel: () => session,
      committing: false, error: { hidden: false }, compositionRevision: 0,
      savedSelection: undefined, renderedSnapshot: session.snapshot(), sourceDirty: false, pendingParagraphPatch: false,
      scheduleReflow, refresh, report,
    };
    scope.isSimpleLocalParagraph = domHandler("rich-text.ts", "isSimpleLocalParagraph", scope);
    scope.simpleLocalBlock = domHandler("rich-text.ts", "simpleLocalBlock", scope);
    scope.filterNormalizedProofs = domHandler("rich-text.ts", "filterNormalizedProofs", scope);
    vi.stubGlobal("DOMParser", class { parseFromString(html: string) { return { body: { firstElementChild: mergeParse(html) } }; } });
    try {
      if (enter) {
        scope.paragraphBreak = () => root.append(mergeParse("<p><span></span></p>"));
        const paragraphBreak = domHandler("rich-text.ts", "commitLocalParagraphBreak", scope);
        expect(paragraphBreak(createRange())).toBe(true);
        expect(refresh).not.toHaveBeenCalled();
        expect(report).not.toHaveBeenCalled();
        select.mockClear(); capture.mockClear(); scheduleReflow.mockClear(); scope.inputStep.mockClear();
      }
      const lastId = session.getNode(sectionId)!.childNodeIds[1]!;
      last = enter ? first.nextElementSibling! : mergeParse(session.getNode(lastId)!.html);
      if (!enter) root.append(last);
      lastRun = last.children[0]!;
      const removedIds = [lastId, ...last.querySelectorAll("[data-node-id]").map(el => el.dataset.nodeId)];
      const beforeHistory = session.history().undoSteps;
      let range = createRange();
      range.setEnd(lastRun.text ?? lastRun, to);
      if (label !== "selected text across two paragraphs") {
        const backward = label !== "Delete at paragraph end";
        const caret = createRange();
        if (backward) { caret.setStart(lastRun.text ?? lastRun, 0); caret.setEnd(lastRun.text ?? lastRun, 0); }
        Object.assign(root, { ownerDocument: scope.frame });
        range = nativeDeletionRange(root as unknown as HTMLElement, caret as unknown as Range,
          backward ? "deleteContentBackward" : "deleteContentForward", ignored) as unknown as typeof range;
      }
      const merge = domHandler("rich-text.ts", "commitLocalParagraphMerge", scope);
      expect(merge(range)).toBe(true);
      expect(report).not.toHaveBeenCalled();
      expect(refresh).not.toHaveBeenCalled();
      expect(session.getNode(firstId!)!.text).toBe(expected);
      expect(first.textContent).toBe(expected);
      expect(session.getNode(lastId!)).toBeUndefined();
      for (const id of removedIds) expect(session.getNode(id!)).toBeUndefined();
      expect(session.history().undoSteps).toBe(beforeHistory + 1);
      expect(select).toHaveBeenCalledExactlyOnceWith(...caretAt(first as unknown as HTMLElement, from, ignored));
      expect(scope.savedSelection.anchor.offset).toBe(from);
      expect(scope.inputStep.mock.calls[0]![0]).toBe(first);
      expect(capture).toHaveBeenCalledWith(first, expect.any(MergeElement));
      expect(scheduleReflow).toHaveBeenCalledWith(first, -1);
      if (enter) expect(session.getNode(firstId!)!.html).toBe(beforeHtml);
      session.undo();
      expect(session.getNode(firstId!)!.html).toBe(beforeHtml);
      expect(session.getNode(lastId!)!.text).toBe(b);
      session.redo();
      expect(session.getNode(firstId!)!.text).toBe(expected);
      expect(session.getNode(lastId!)).toBeUndefined();
      expect(refresh).not.toHaveBeenCalled();
    } finally { session.dispose(); }
  });
});
