import { expect, it, vi } from "vitest";
import { SourceStyleResolver, createWordKernelSession, encodeChunkSnapshot, InMemoryChunkStore } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";
import type { KernelOpPayload, WordKernelSession } from "@doffi/core";
import { WordV3Find } from "../../../packages/editor/src/editors/word/find.js";
import { WordV3Commands } from "../../../packages/editor/src/editors/word/commands.js";
import { WordV3Selection } from "../../../packages/editor/src/editors/word/selection.js";
import { WordV3StateReader, wordV3SelectionFormat, wordV3TableCells, wordV3TableContext } from "../../../packages/editor/src/editors/word/state.js";
import { createWordV3EditorBrowser } from "../../performance/stress/word-editor-benchmark.mjs";
import { wordStoreData } from "../shared/word-browser-harness.mjs";

async function fixture(paragraphs: readonly string[], continuation = false) {
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "workbench" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, paragraphs.map((text, i) => `<p data-node-id="p${i}">${text}</p>`).join(""))));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const [i, snapshot] of plan.snapshots.entries()) {
    const payload: KernelOpPayload | undefined = continuation && i < 2 ? { kind: "map-set", nodeId: "p" + i, key: i ? "continuationOf" : "continuationNext", value: { chunkId: "s0.c" + (i ? 0 : 1), nodeId: i ? "p0" : "p1" } } : undefined;
    const operations = payload ? [...snapshot.operations, { opId: { actor: "continuations", seq: i + 1 }, clock: 100000 + i, chunkId: snapshot.chunkId, actorKind: "system" as const, branchId: "main" as const, payload }] : snapshot.operations;
    await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot({ ...snapshot, operations }), 0);
  }
  const session = createWordKernelSession({ actorId: "workbench", store, clientOptions: { inlineFallback: true } }); await session.open();
  return { store, session };
}
function commands(session: WordKernelSession) { const selection = new WordV3Selection(session); return { selection, commands: new WordV3Commands(session, selection, work => work()) }; }

it("reports mixed marks and applies true to a mixed selection without loading intervening cold chunks", async () => {
  const { store, session } = await fixture(['<span data-node-id="bold-run" style="font-weight:bold">AB</span>CD', "cold", "last"]), c = commands(session);
  c.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 4 });
  expect(wordV3SelectionFormat(session, c.selection.range)).toMatchObject({ bold: false, mixed: { bold: true } });
  await c.commands.toggleMark("bold"); expect(wordV3SelectionFormat(session, c.selection.range)).toMatchObject({ bold: true });
  await session.undo();
  await session.ensureChunksLoaded(["s0.c2"]); const reads = vi.spyOn(store, "readChunk");
  c.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c2", nodeId: "p2", offset: 4 });
  const state = wordV3SelectionFormat(session, c.selection.range);
  expect(state?.bold).toBe(false); expect(Object.values(state!.mixed).every(Boolean)).toBe(true); expect(Object.keys(state!.mixed).sort()).toEqual(["bold", "italic", "underline", "strike", "background", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink", "dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "outlineLevel", "fontFamily", "align", "styleId", "numberingId", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"].sort()); expect(reads).not.toHaveBeenCalled();
  await session.dispose();
});

it("finds only complete logical paragraphs, preserves UTF-16 and bounds cold scans", async () => {
  const { store, session } = await fixture(["alpha😀", "beta alpha", "outside alpha"], true), read = vi.spyOn(store, "readChunk"), finder = new WordV3Find(session);
  expect(await finder.find("alpha")).toMatchObject({ matches: [], skippedIncompleteParagraphs: 1 });
  expect(read).not.toHaveBeenCalled();
  const result = await finder.find("😀beta", { loadColdChunks: true });
  expect(result.matches).toEqual([{ chunkId: "s0.c0", nodeId: "p0", from: 5, to: 11, text: "😀beta" }]);
  const c = commands(session); c.selection.set({ chunkId: "s0.c1", nodeId: "p1", offset: 0 }, { chunkId: "s0.c1", nodeId: "p1", offset: 4 });
  await c.commands.setTextColor("#ff0000");
  expect((await session.readParagraph("p0")).runs!.find(run => run.from === 7)?.marks.color).toBe("#ff0000");
  await session.undo();
  await session.replaceTextRanges(result.matches.map(match => ({ target: { chunkId: match.chunkId, nodeId: match.nodeId }, from: match.from, to: match.to, text: "替换" })));
  expect((await session.readParagraph("p0")).text).toBe("alpha替换 alpha");
  await session.undo(); expect((await session.readParagraph("p0")).text).toBe("alpha😀beta alpha");
  expect((await finder.find("alpha", { maxMatches: 1 })).matches).toHaveLength(1);
  expect((await finder.find("alpha", { maxMatches: 1 })).truncated).toBe(true);
  expect((await finder.find("\ude00")).matches).toHaveLength(0);
  expect((await finder.find("ALPHA", { caseSensitive: true })).matches).toHaveLength(0);
  const abort = new AbortController(); abort.abort(); await expect(finder.find("alpha", { signal: abort.signal })).rejects.toMatchObject({ code: "OperationCancelled" });
  await expect(finder.find("alpha", { maxMatches: 0 })).rejects.toMatchObject({ code: "InvalidOperation" });
  await session.dispose();
});

it("reads cold indexes and page geometry without warming chunks or reading source-span boxes", async () => {
  const { store, session } = await fixture(["loaded", "cold"]), read = vi.spyOn(store, "readChunk"), styles = session.getStyles(), view = session.getChunk("s0.c0")!;
  vi.spyOn(session, "getStyles").mockReturnValue({ ...styles, word: { ...styles.word, revisionChunks: { cold: ["s0.c1"], shared: ["s0.c0", "s0.c1"] }, annotationChunks: { coldComment: "s0.c1" } } });
  vi.spyOn(session, "readOutline").mockReturnValue([{ nodeId: "p1", chunkId: "s0.c1", title: "Cold heading", level: 1 }]);
  const original = session.getChunk.bind(session);
  vi.spyOn(session, "getChunk").mockImplementation(id => id === "s0.c0" ? { ...view, records: [...view.records, { field: "revisions", index: 0, value: { nodeId: "p0", revisionId: "shared" } }], annotations: [{ annotationId: "loadedComment" } as any] } : original(id));
  const pageAtScrollY = vi.fn(() => 2), canvas = { element: { scrollTop: 100 }, stage: { style: { height: "5000px" }, getBoundingClientRect() { throw new Error("Unexpected DOM measurement"); } }, layout: { totalHeightPx: () => 10000, pageCount: () => 10, pageAtScrollY } };
  const state = new WordV3StateReader().read(session, canvas as any, "readonly", undefined);
  expect(state.counts).toEqual({ revisions: 2, annotations: 2 }); expect(state.outline).toEqual([{ nodeId: "p1", chunkId: "s0.c1", title: "Cold heading", level: 1, loaded: false }]);
  expect(state.availableNumbering.map(value => value.numberingId)).toEqual(expect.arrayContaining(["doffi-bullet", "doffi-decimal"]));
  expect(state.pageIndex).toBe(2); expect(pageAtScrollY).toHaveBeenCalledWith(200); expect(read).not.toHaveBeenCalled();
  await session.dispose();
});

it("skips preserved objects and placeholders rather than treating them as editable text", async () => {
  const { session } = await fixture(["alpha", "native alpha"]); await session.ensureChunksLoaded(["s0.c1"]);
  await session.insertPageBreak("p0", 2);
  const view = session.getChunk("s0.c1")!, native = view.nodes.get("p1")!;
  // A preserved native paragraph is represented by this same public projection attribute.
  const nativeView = { ...view, nodes: new Map(view.nodes).set("p1", { ...native, attributes: { ...native.attributes, "data-word-native-object": "equation" } }) };
  const original = session.getChunk.bind(session); vi.spyOn(session, "getChunk").mockImplementation(id => id === "s0.c1" ? nativeView : original(id));
  const finder = new WordV3Find(session);
  expect((await finder.find("alpha")).matches).toHaveLength(0);
  expect((await finder.find("native")).matches).toHaveLength(0);
  expect((await finder.find("\ufffc")).matches).toHaveLength(0);
  await session.dispose();
});

it("toggles authored marks, validates links and uses real lists and table targets", async () => {
  const { session } = await fixture(['<span data-node-id="bold" style="font-weight:bold">alpha</span>']), c = commands(session);
  c.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 5 });
  expect(wordV3SelectionFormat(session, c.selection.range)?.bold).toBe(true);
  await c.commands.toggleMark("bold"); expect(wordV3SelectionFormat(session, c.selection.range)?.bold).toBe(false);
  await c.commands.setHighlightColor("#ffee00"); await c.commands.toggleMark("strike");
  expect(wordV3SelectionFormat(session, c.selection.range)).toMatchObject({ background: "#ffee00", strike: true });
  await expect(c.commands.setHyperlink("javascript:alert(1)")).rejects.toMatchObject({ code: "InvalidOperation" });
  await c.commands.setHyperlink("mailto:example@example.com"); await c.commands.setHyperlink(null);
  expect(wordV3SelectionFormat(session, c.selection.range)?.hyperlink).toBeNull();
  await c.commands.setParagraphProperties({ align: "center", lineHeight: 1.5 });
  expect(wordV3SelectionFormat(session, c.selection.range)?.align).toBe("center");
  await c.commands.setParagraphStyle("Heading1"); await c.commands.clearFormatting();
  expect(wordV3SelectionFormat(session, c.selection.range)).toMatchObject({ styleId: "Heading1", bold: true, strike: false });
  await c.commands.toggleList("bullet"); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.attributes["data-word-numbering"]).toBe("doffi-bullet");
  await c.commands.toggleList("decimal"); await c.commands.indentList(1);
  expect(session.getChunk("s0.c0")!.nodes.get("p0")!.attributes["data-word-level"]).toBe("1");
  const tableId = await c.commands.insertTableAtSelection(2, 2), table = session.getChunk("s0.c0")!.nodes.get(tableId)!, first = wordV3TableCells(table).cells[0]!.node;
  const p = first.text !== undefined ? first : first.children[0]!;
  c.selection.set({ chunkId: "s0.c0", nodeId: p.nodeId, offset: 0 });
  expect(wordV3TableContext(session, c.selection.range?.focus)).toMatchObject({ tableId, row: 0, col: 0 });
  await c.commands.mergeTableCells({ chunkId: "s0.c0", nodeId: tableId }, 0, 0, 1, 0);
  const insertRow = vi.spyOn(session, "insertTableRow"); await c.commands.insertRowRelative("after"); expect(insertRow.mock.calls[0]).toEqual([{ chunkId: "s0.c0", nodeId: tableId }, 2]);
  const split = vi.spyOn(session, "splitTableCell"); await c.commands.splitCurrentCell(); expect(split.mock.calls[0]![0]).toEqual({ chunkId: "s0.c0", nodeId: first.nodeId });
  const secondTable = await c.commands.insertTableAtSelection(1, 1);
  expect(session.getChunk("s0.c0")!.blocks.some(block => block.nodeId === secondTable)).toBe(true);
  await session.dispose();
});

it("routes TOC caption switches to TOF refresh using parsed field arguments", async () => {
  const { session } = await fixture(["text"]), selection = new WordV3Selection(session), fields = { refreshToc: vi.fn(async (_id: string) => []), refreshDirectoryField: vi.fn(async (_id: string) => []) };
  const c = new WordV3Commands(session, selection, work => work(), () => fields as any);
  const styles = session.getStyles(); vi.spyOn(session, "getStyles").mockReturnValue({ ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word!, fields: [{ nodeId: "toc", instruction: 'TOC \\o "1-3"', resultState: "cached" }, { nodeId: "tof", instruction: 'TOC \\c "Figure"', resultState: "cached" }, { nodeId: "index", instruction: 'INDEX \\c "2"', resultState: "cached" }] } } } });
  await c.refreshDirectory("toc"); await c.refreshDirectory("tof"); await c.refreshDirectory("index");
  expect(fields.refreshToc.mock.calls).toEqual([["toc"]]); expect(fields.refreshDirectoryField.mock.calls).toEqual([["tof"], ["index"]]);
  await session.dispose();
});

it("publishes cold-safe state, performs atomic replaceAll and preserves LAN native plain paste", async () => {
  const { store, session } = await fixture(['<span data-node-id="bold" style="font-weight:bold">alpha alpha😀</span>', "cold heading"]);
  await session.dispose(); const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "browser", store, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], requests: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onRequest: (kind: string) => requests.push(kind), onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const snapshots: any[] = [], unsubscribe = editor.subscribe((value: any) => snapshots.push(value)); const stage = editor.canvas.stage as HTMLElement;
      editor.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 5 }); editor.changedSelection();
      const authored = editor.getState().selection.bold;
      stage.focus(); editor.input.restore(); const bold = new KeyboardEvent("keydown", { key: "b", ctrlKey: true, bubbles: true, cancelable: true }); stage.dispatchEvent(bold); await editor.idle();
      const off = !editor.getState().selection.bold;
      await editor.commands.toggleMark("strike"); await editor.commands.toggleMark("underline"); await editor.commands.setHighlightColor("#ffff00"); await editor.idle();
      const readPaint = (): { strike: boolean; underline: boolean; highlight: boolean } => { const span = [...stage.querySelectorAll<HTMLElement>("[data-word-source-node]")].find(node => node.textContent?.includes("alpha"))!; const style = getComputedStyle(span.querySelector<HTMLElement>(".sdk-word-text-run") ?? span); return { strike: style.textDecorationLine.includes("line-through"), underline: style.textDecorationLine.includes("underline"), highlight: style.backgroundColor === "rgb(255, 255, 0)" }; };
      const editingPaint = readPaint(); const page = stage.querySelector<HTMLElement>(".word-v3-page")!, pageWidth = page.getBoundingClientRect().width; await editor.setZoom(1.5); const zoomRatio = page.getBoundingClientRect().width / pageWidth, samePage = stage.querySelector(".word-v3-page") === page, zoomState = editor.getState().zoom; editor.setMode("readonly"); await editor.idle(); const readonlyPaint = readPaint(); editor.setMode("edit"); await editor.setZoom(1);
      await editor.commands.undo(); await editor.commands.undo(); await editor.commands.undo(); await editor.idle();
      const replaced = await editor.replaceAll("alpha", "beta"), after = (await session.readParagraph("p0")).text; await editor.commands.undo(); const undone = (await session.readParagraph("p0")).text;
      editor.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }); stage.focus(); editor.input.restore();
      const plain = new KeyboardEvent("keydown", { key: "v", ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }); stage.dispatchEvent(plain);
      const clipboard = new DataTransfer(); clipboard.setData("text/plain", "plain"); clipboard.setData("text/html", "<p><b>rich</b></p>"); stage.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: clipboard })); await editor.idle();
      const pasted = (await session.readParagraph("p0")).text;
      for (const key of ["f", "h", "k"]) stage.dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true, cancelable: true }));
      const state = editor.getState(); unsubscribe(); const before = snapshots.length; await editor.refresh(); const unsubscribed = before === snapshots.length;
      await editor.dispose(); await session.dispose(); return { zoomRatio, samePage, zoomState, editingPaint, readonlyPaint, authored, off, preventedBold: bold.defaultPrevented, nativePlainGesture: !plain.defaultPrevented, replaced, after, undone, pasted, requests, canUndo: state.canUndo, pageCount: state.pageCount, snapshots: before, unsubscribed, errors };
    }, await wordStoreData(store));
    expect(result).toMatchObject({ zoomRatio: 1.5, samePage: true, zoomState: 1.5, editingPaint: { strike: true, underline: true, highlight: true }, readonlyPaint: { strike: true, underline: true, highlight: true }, authored: true, off: true, preventedBold: true, nativePlainGesture: true, replaced: 2, after: "beta beta😀", undone: "alpha alpha😀", pasted: "plainalpha alpha😀", requests: ["find", "replace", "link"], canUndo: true, unsubscribed: true, errors: [] });
    expect(result.pageCount).toBeGreaterThan(0); expect(result.snapshots).toBeGreaterThan(1);
  } finally { await harness.close(); }
}, 120000);

it("applies pending caret formatting to native typing in one undo without changing source before input", async () => {
  const { store, session } = await fixture(["seed"]); await session.dispose(); const harness = await createWordV3EditorBrowser();
  try {
    const before = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.__typingSession = w.wordV3.createWordKernelSession({ actorId: "typing", store, clientOptions: { inlineFallback: true } }); await session.open();
      const editor = w.__typingEditor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready;
      editor.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 4 }); editor.changedSelection(); editor.canvas.stage.focus(); editor.input.restore();
      await editor.commands.toggleMark("bold"); await editor.commands.setHighlightColor("#ffff00");
      return { bold: editor.getState().selection.bold, before: (await session.readParagraph("p0")).text, canUndo: session.canUndo };
    }, await wordStoreData(store));
    expect(before).toEqual({ bold: true, before: "seed", canUndo: false }); await harness.page.keyboard.type("X");
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, editor = w.__typingEditor, session = w.__typingSession; await editor.idle();
      const run = (await session.readParagraph("p0")).runs.find((run: any) => run.text.includes("X")), state = editor.getState();
      await editor.commands.undo(); const undo = (await session.readParagraph("p0")).text; await editor.commands.redo(); const redo = (await session.readParagraph("p0")).text;
      const surface = editor.canvas.stage.querySelector(".word-v3-page"); await editor.setZoom(1.5); editor.setMode("readonly"); await editor.canvas.syncViewport(); editor.setMode("edit"); await editor.canvas.syncViewport(); const sameSurface = surface === editor.canvas.stage.querySelector(".word-v3-page");
      await editor.dispose(); await session.dispose(); return { sameSurface, marks: run.marks, bold: state.selection.bold, undo, redo };
    });
    expect(result).toMatchObject({ sameSurface: true, marks: { bold: true, background: "#ffff00" }, bold: true, undo: "seed", redo: "seedX" });
  } finally { await harness.close(); }
}, 120000);

it("converts zoom and capped scroll heights precisely while reusing unchanged selection formatting", async () => {
  const { session } = await fixture(["scroll state"]), reader = new WordV3StateReader();
  const range = { anchor: { chunkId: "s0.c0", nodeId: "p0", offset: 0 }, focus: { chunkId: "s0.c0", nodeId: "p0", offset: 4 } };
  const pageAtScrollY = vi.fn((y: number) => Math.floor(y / 1000)), canvas = { zoom: 1.5, element: { scrollTop: 3000 }, stage: { style: { height: "15000px" } }, layout: { totalHeightPx: () => 10000, pageCount: () => 10, pageAtScrollY } };
  const css = vi.spyOn(SourceStyleResolver.prototype, "get"), chunk = vi.spyOn(session, "getChunk");
  try {
    const first = reader.read(session, canvas as any, "edit", range); expect(first.pageIndex).toBe(2); expect(pageAtScrollY).toHaveBeenLastCalledWith(2000); expect(css).toHaveBeenCalled();
    css.mockClear(); chunk.mockClear(); canvas.element.scrollTop = 4500;
    const scrolled = reader.read(session, canvas as any, "edit", { anchor: { ...range.anchor }, focus: { ...range.focus } });
    expect(scrolled.pageIndex).toBe(3); expect(scrolled.selection).toBe(first.selection); expect(scrolled.inTable).toBe(first.inTable); expect(css).not.toHaveBeenCalled(); expect(chunk).toHaveBeenCalledTimes(session.loadedChunkIds.length);
    for (const [height, scroll, logical] of [[5000, 2000, 4000], [2000, 1000, 5000], [0, 1000, 1000]]) {
      canvas.stage.style.height = height + "px"; canvas.element.scrollTop = scroll!;
      reader.read(session, canvas as any, "edit", range); expect(pageAtScrollY).toHaveBeenLastCalledWith(logical);
    }
    reader.read(session, canvas as any, "edit", { ...range, focus: { ...range.focus, offset: 5 } }); expect(css).toHaveBeenCalled(); css.mockClear();
    await session.replaceTextRanges([{ target: { chunkId: "s0.c0", nodeId: "p0" }, from: 0, to: 1, text: "S" }]);
    reader.read(session, canvas as any, "edit", range); expect(css).toHaveBeenCalled();
  } finally { css.mockRestore(); chunk.mockRestore(); await session.dispose(); }
});

it("reuses 2,500 outline rows through typing and tracks cold/live review identities and chunk releases", async () => {
  const { session } = await fixture(["typing", "first review", "second review", "cold"]);
  const reader = new WordV3StateReader(), styles = session.getStyles();
  const raw = Array.from({ length: 2500 }, (_, i) => ({ chunkId: "s0.c" + i % 4, nodeId: "h" + i, level: 1, title: "标题" + i }));
  vi.spyOn(session, "readOutline").mockReturnValue(raw);
  const projected = { ...styles, word: { ...styles.word, revisionChunks: { shared: ["s0.c1", "s0.c2"], cold: ["s0.c3"] },
    annotationChunks: { shared: "s0.c1", cold: "s0.c3" }, annotationFragments: { shared: ["s0.c1", "s0.c2"] } } };
  vi.spyOn(session, "getStyles").mockReturnValue(projected);
  const get = session.getChunk.bind(session), reviews = new Map<string, ReturnType<typeof get>>();
  vi.spyOn(session, "getChunk").mockImplementation(id => reviews.get(id) ?? get(id));
  const read = () => reader.read(session, { element: { scrollTop: 0 }, stage: { style: {} },
    layout: { totalHeightPx: () => 0, pageCount: () => 1, pageAtScrollY: () => 0 } } as any, "edit", undefined);
  try {
    const first = read();
    expect(first.counts).toEqual({ revisions: 2, annotations: 2 });
    await session.insertText("p0", 1, "甲"); expect(read().outline).toBe(first.outline);
    for (const id of ["s0.c1", "s0.c2"]) {
      await session.ensureChunksLoaded([id]);
      reviews.set(id, { ...get(id)!, records: [{ field: "revisions", index: 0, value: { revisionId: "shared" } }],
        annotations: [{ annotationId: "shared" } as any] });
      const next = read();
      expect(next.counts).toEqual({ revisions: 2, annotations: 2 });
      expect(next.outline.find(row => row.chunkId === id)?.loaded).toBe(true);
      await session.insertText("p0", 1, "乙"); expect(read().outline).toBe(next.outline);
    }
    expect(await session.releaseReadChunks(["s0.c1"])).toEqual(["s0.c1"]); reviews.delete("s0.c1");
    const released = read();
    expect(released.outline[1]!.loaded).toBe(false); expect(released.outline[2]!.loaded).toBe(true);
    expect(released.counts).toEqual({ revisions: 2, annotations: 2 });
    vi.mocked(session.readOutline).mockReturnValue([{ ...raw[0]!, title: "新标题" }, ...raw.slice(1)]);
    expect(read().outline[0]!.title).toBe("新标题");
  } finally { await session.dispose(); }
});
