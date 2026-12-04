import { expect, it } from "vitest";
import { createWordDocument, openDocument, createWordChunkPlan, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { createWordV3EditorBrowser, measureWordV3Editor, syntheticWordV3EditorStore } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
it("runs the Word v3 browser input, IME pin, cross-page copy, table drag and two collaboration modes", async () => {
  const source = await syntheticWordV3EditorStore(), harness = await createWordV3EditorBrowser();
  try { const result = await measureWordV3Editor(harness, source, "synthetic-2000-pages"); console.log(JSON.stringify(result)); expect(result).toMatchObject({ passed: true }); }
  finally { await harness.close(); }
}, 120000);

it("accepts native input and Chinese composition from an empty paragraph element boundary", async () => {
  const plan = createWordChunkPlan(openDocument(createWordDocument({ documentId: "empty-editor" }), { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "empty", store: source, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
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
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocument({ documentId: "dense-selection" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="dense" style="font-size:10pt;line-height:1">' + Array.from({ length: 1200 }, (_, i) => `<span data-node-id="dense-run-${i}">字</span>`).join("") + '</p>')));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "dense", store: source, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], host = document.getElementById("host")!, editor = w.WordV3Editor.mountWordV3Editor(host, { session, canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const viewport = editor.canvas.element as HTMLElement, root = viewport.shadowRoot!, stage = editor.canvas.stage as HTMLElement, canvas = root.querySelector<HTMLCanvasElement>("canvas[data-word-v3-selection]")!;
      const before = root.querySelectorAll("*").length, sourceSpans = stage.querySelectorAll("[data-word-source-node]").length;
      await editor.selection.selectAll(); editor.changedSelection(); await editor.idle();
      const after = root.querySelectorAll("*").length, canvasCount = root.querySelectorAll("canvas[data-word-v3-selection]").length, noRectangleDom = canvas.childNodes.length === 0;
      const visible = (): boolean => { const pixels = canvas.getContext("2d")!.getImageData(0, 0, canvas.width, canvas.height).data; for (let i = 3; i < pixels.length; i += 4) if (pixels[i]) return true; return false; };
      const firstPaint = visible() && Number(canvas.dataset.wordV3SelectionRects) > 100;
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
