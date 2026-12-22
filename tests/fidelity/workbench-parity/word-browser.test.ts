import { expect, it } from "vitest";
import { InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
import { createWordEditorBrowser, measureWordEditor, syntheticWordEditorStore } from "../../performance/stress/word-editor-benchmark.mjs";
it("runs the Word browser input, IME pin, cross-page copy, table drag and two collaboration modes", async () => {
  const source = await syntheticWordEditorStore(), harness = await createWordEditorBrowser();
  try { const result = await measureWordEditor(harness, source, "synthetic-2000-pages"); console.log(JSON.stringify(result)); expect(result).toMatchObject({ passed: true, selectAllColdPreserved: true, coldCopyExact: true }); expect(result.coldBodyChunksBefore).toBeGreaterThan(4); }
  finally { await harness.close(); }
}, 120000);

it("accepts native input and Chinese composition from an empty paragraph element boundary", async () => {
  const plan = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "empty-editor" }), { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const harness = await createWordEditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, source = await w.wordStore(data), session = w.doffiWord.createWordKernelSession({ actorId: "empty", store: source, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordFonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const stage = editor.canvas.stage as HTMLElement, p = stage.querySelector("p")!; stage.focus(); const range = document.createRange(); range.setStart(p, 0); range.collapse(true);
      const native = (stage.getRootNode() as ShadowRoot & { getSelection(): Selection }).getSelection(); native.removeAllRanges(); native.addRange(range); const captured = editor.input.capture();
      stage.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "甲" })); await editor.idle();
      const inserted = (await session.readParagraph("paragraph-1")).text === "甲";
      await editor.selection.selectAll(); await editor.run(() => editor.selection.delete()); editor.input.restore();
      stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); const span = stage.querySelector("[data-word-source-node]")!; span.textContent = "中文";
      stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "中文" })); await editor.idle();
      const composed = (await session.readParagraph("paragraph-1")).text === "中文"; await editor.dispose(); await session.dispose(); return { captured, inserted, composed, errors };
    }, await wordStoreData(store));
    expect(result).toEqual({ captured: true, inserted: true, composed: true, errors: [] });
  } finally { await harness.close(); }
}, 120000);

it("draws dense select-all into one bounded viewport bitmap across scroll, resize and high DPR", async () => {
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "dense-selection" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="dense" style="font-size:10pt;line-height:1">' + Array.from({ length: 1200 }, (_, i) => `<span data-node-id="dense-run-${i}">字</span>`).join("") + '</p>')));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const harness = await createWordEditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, source = await w.wordStore(data), session = w.doffiWord.createWordKernelSession({ actorId: "dense", store: source, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], host = document.getElementById("host")!, editor = w.WordEditorController.mountWordEditor(host, { session, canvas: { background: false, fonts: w.wordFonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const viewport = editor.canvas.element as HTMLElement, root = viewport.shadowRoot!, stage = editor.canvas.stage as HTMLElement, canvas = root.querySelector<HTMLCanvasElement>("canvas[data-doffi-word-selection]")!;
      const before = root.querySelectorAll("*").length, sourceSpans = stage.querySelectorAll("[data-word-source-node]").length;
      await editor.selection.selectAll(); editor.changedSelection(); await editor.idle();
      const after = root.querySelectorAll("*").length, canvasCount = root.querySelectorAll("canvas[data-doffi-word-selection]").length, noRectangleDom = canvas.childNodes.length === 0;
      const visible = (): boolean => { const pixels = canvas.getContext("2d")!.getImageData(0, 0, canvas.width, canvas.height).data; for (let i = 3; i < pixels.length; i += 4) if (pixels[i]) return true; return false; };
      const firstPaint = visible() && Number(canvas.dataset.doffiWordSelectionRects) > 100;
      const settle = async (): Promise<void> => { await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))); await editor.idle(); };
      viewport.scrollTop = 200; viewport.dispatchEvent(new Event("scroll")); await settle();
      const scrolled = canvas.style.top === viewport.scrollTop + "px" && visible();
      host.style.width = "620px"; host.style.height = "360px"; await settle();
      const resized = canvas.style.width === viewport.clientWidth + "px" && canvas.style.height === viewport.clientHeight + "px" && visible();
      Object.defineProperty(window, "devicePixelRatio", { configurable: true, value: 8 }); window.dispatchEvent(new Event("resize")); await settle();
      const bounded = canvas.width <= viewport.clientWidth * 2 && canvas.height <= viewport.clientHeight * 2 && canvas.width <= 4096 && canvas.height <= 4096 && canvas.height < editor.canvas.layout.totalHeightPx();
      editor.selection.clear(); await editor.refresh(); const cleared = !visible();
      const dimensions = { width: canvas.width, height: canvas.height, viewportWidth: viewport.clientWidth, viewportHeight: viewport.clientHeight };
      await editor.dispose(); const disposed = canvas.width === 0 && canvas.height === 0 && !canvas.isConnected; await session.dispose();
      return { before, after, sourceSpans, canvasCount, noRectangleDom, firstPaint, scrolled, resized, bounded, cleared, disposed, dimensions, errors };
    }, await wordStoreData(store));
    expect(result.sourceSpans).toBeGreaterThanOrEqual(1200);
    expect(result.after).toBe(result.before);
    expect(result).toMatchObject({ canvasCount: 1, noRectangleDom: true, firstPaint: true, scrolled: true, resized: true, bounded: true, cleared: true, disposed: true, errors: [] });
  } finally { await harness.close(); }
}, 120000);

it("preserves header tables on body Ctrl+A and keeps scroll-only decoration nodes with a collapsed caret", async () => {
  const { wordStoryStore } = await import("../shared/fixtures/word-stories.js"), { createWordKernelSession } = await import("@doffi/core"), store = await wordStoryStore();
  const seed = createWordKernelSession({ actorId: "seed", store, clientOptions: { inlineFallback: true } }); await seed.open();
  const headerTable = await seed.insertTable("header-p", 1, 1), bodyTable = await seed.insertTable("body-1", 2, 2); await seed.flush(); await seed.dispose();
  const harness = await createWordEditorBrowser();
  try {
    const result = await harness.page.evaluate(async ({ data, headerTable, bodyTable }) => {
      const w = window as unknown as Record<string, any>, source = await w.wordStore(data), relay = new w.doffiWord.InMemorySyncRelay();
      const session = w.doffiWord.createWordKernelSession({ actorId: "editor", store: source, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = []; const onError = (event: ErrorEvent): void => { errors.push(event.message); }; window.addEventListener("error", onError);
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, canvas: { background: false, fonts: w.wordFonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const stage = editor.canvas.stage as HTMLElement, viewport = editor.canvas.element as HTMLElement;
      await editor.canvas.measureAll(); await editor.canvas.syncViewport();
      editor.setMode("edit"); await editor.idle();
      const headerExists = !!stage.querySelector(`[data-office-story="header"] table[data-node-id="${headerTable}"]`);
      const noHeaderHandles = !stage.querySelector(`[data-doffi-word-resize-table="${headerTable}"]`), bodyHandles = stage.querySelectorAll(`[data-doffi-word-resize-table="${bodyTable}"]`).length;
      const peer = w.doffiWord.createWordKernelSession({ actorId: "peer", store: source, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await peer.open();
      peer.sendPresence({ chunkId: "s0.c0", anchor: { kind: "node-item", nodeId: "body-1" }, status: "idle" }); await editor.idle();
      editor.selection.set({ chunkId: "s0.c0", nodeId: "body-1", offset: 0 }); editor.changedSelection();
      const settle = async (): Promise<void> => { await new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))); await editor.idle(); }; await settle();
      const resize = stage.querySelector("[data-doffi-word-resize]")!, collaboration = stage.querySelector("[data-doffi-word-collaboration]")!, beforeResize = [...resize.childNodes], beforeCollaboration = [...collaboration.childNodes];
      const mounted = [...stage.querySelectorAll(".doffi-word-page")]; let mutations = 0, spanBounds = 0;
      const observer = new MutationObserver(records => { mutations += records.length; }); observer.observe(resize, { childList: true }); observer.observe(collaboration, { childList: true });
      const originals = [...stage.querySelectorAll<HTMLElement>("[data-word-source-node]")].map(span => { const original = span.getBoundingClientRect; span.getBoundingClientRect = () => { spanBounds++; return original.call(span); }; return () => { span.getBoundingClientRect = original; }; });
      for (let i = 1; i <= 3; i++) { viewport.scrollTop = i * 2; viewport.dispatchEvent(new Event("scroll")); await settle(); }
      observer.disconnect(); originals.forEach(restore => restore());
      const unchanged = mounted.length === stage.querySelectorAll(".doffi-word-page").length && mounted.every((page, i) => page === stage.querySelectorAll(".doffi-word-page")[i]) && beforeResize.every((node, i) => node === resize.childNodes[i]) && beforeCollaboration.every((node, i) => node === collaboration.childNodes[i]);
      const selectionRects = viewport.shadowRoot!.querySelector<HTMLCanvasElement>("canvas[data-doffi-word-selection]")!.dataset.doffiWordSelectionRects;
      const storyIds = session.getStyles().word.chunks.filter((d: any) => d.sectionIndex === undefined).map((d: any) => d.chunkId);
      const beforeStories = storyIds.map((id: string) => session.getChunk(id));
      stage.dispatchEvent(new KeyboardEvent("keydown", { key: "a", ctrlKey: true, bubbles: true, cancelable: true })); await editor.idle();
      const clipboard = new DataTransfer(); stage.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: clipboard })); await editor.idle();
      const copied = clipboard.getData("text/plain"), bodyOnly = copied.includes("第一节𠀀") && copied.includes("第二节") && !copied.includes("页眉") && !copied.includes("页脚");
      await editor.run(() => editor.selection.replace("替换正文")); const replacementPreservesStories = storyIds.every((id: string, i: number) => session.getChunk(id) === beforeStories[i]);
      await session.undo(); await editor.idle(); await editor.selection.selectAll(); await editor.run(() => editor.selection.delete());
      const deletionPreservesStories = storyIds.every((id: string, i: number) => session.getChunk(id) === beforeStories[i]);
      await editor.dispose(); await peer.dispose(); await session.dispose(); window.removeEventListener("error", onError);
      return { headerExists, noHeaderHandles, bodyHandles, unchanged, mutations, spanBounds, selectionRects, presenceCount: beforeCollaboration.length, bodyOnly, replacementPreservesStories, deletionPreservesStories, errors };
    }, { data: await wordStoreData(store), headerTable, bodyTable });
    expect(result).toMatchObject({ headerExists: true, noHeaderHandles: true, unchanged: true, mutations: 0, spanBounds: 0, selectionRects: "0", bodyOnly: true, replacementPreservesStories: true, deletionPreservesStories: true, errors: [] });
    expect(result.bodyHandles).toBeGreaterThan(0); expect(result.presenceCount).toBeGreaterThan(0);
  } finally { await harness.close(); }
}, 120000);
