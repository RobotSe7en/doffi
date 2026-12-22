import { afterEach, expect, it, vi } from "vitest";
import { InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import { strFromU8, unzipSync } from "../macos-1to1/word-zip.js";
import { WordV3Pins } from "../../../packages/editor/src/editors/word/table-resize.js";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
import { createWordV3EditorBrowser, syntheticWordV3EditorStore } from "../../performance/stress/word-editor-benchmark.mjs";

afterEach(() => vi.unstubAllGlobals());

it("pins a mounted semantic offset's fragment and its buffer rather than the long block", () => {
  vi.stubGlobal("CSS", { escape: (value: string) => value });
  const fragment = { dataset: { wordSourceNode: "long", wordFrom: "500", wordTo: "600" }, closest: (selector: string) => selector === "[data-word-chunk-id]" ? { dataset: { wordChunkId: "one" } } : { dataset: { wordPageIndex: "100" } }, getBoundingClientRect: () => ({ top: 0, bottom: 100 }) };
  const block = vi.fn(() => ({ id: 1 })), pages = vi.fn(() => ({ id: 2 })), unpin = vi.fn(), canvas = { stage: { querySelectorAll: () => [fragment] }, element: { getBoundingClientRect: () => ({ top: 0, bottom: 700 }) }, layout: { chunkIds: ["one"], pageCount: () => 250 }, pinBlock: block, pinPageRange: pages, unpin } as unknown as VirtualizedWordCanvas;
  const pins = new WordV3Pins(canvas); pins.pin("focus", { chunkId: "one", nodeId: "long", offset: 550 });
  expect(block).toHaveBeenCalledWith("one", "long", 100); expect(pages).toHaveBeenCalledWith(98, 102);
  const viewport = vi.spyOn(canvas.element, "getBoundingClientRect"), geometry = vi.spyOn(fragment, "getBoundingClientRect");
  pins.pin("focus", { chunkId: "one", nodeId: "long", offset: 551 });
  expect(block).toHaveBeenCalledTimes(1); expect(pages).toHaveBeenCalledTimes(1); expect(unpin).not.toHaveBeenCalled();
  expect(viewport).not.toHaveBeenCalled(); expect(geometry).not.toHaveBeenCalled();
  pins.pin("composition", { chunkId: "one", nodeId: "long", offset: 550 }, 100); pins.release("focus"); expect(pins.count).toBe(2);
  pins.dispose(); expect(pins.count).toBe(0); expect(unpin).toHaveBeenCalledTimes(4);
});

it("renews a fragment lease when a changed page count changes its pinned buffer", () => {
  let pageCount = 3, sequence = 0;
  const block = vi.fn(() => ({ id: ++sequence })), pages = vi.fn(() => ({ id: ++sequence })), unpin = vi.fn();
  const canvas = { layout: { chunkIds: ["one"], pageCount: () => pageCount }, pinBlock: block, pinPageRange: pages, unpin } as unknown as VirtualizedWordCanvas;
  const pins = new WordV3Pins(canvas), point = { chunkId: "one", nodeId: "long", offset: 0 };
  pins.pin("focus", point, 1); pins.pin("focus", point, 1); expect(pages.mock.calls).toEqual([[0, 2]]);
  pageCount = 4; pins.pin("focus", point, 1); expect(pages.mock.calls).toEqual([[0, 2], [0, 3]]); expect(unpin).toHaveBeenCalledTimes(2);
  pins.dispose(); expect(unpin).toHaveBeenCalledTimes(4);
});
async function fixture(kind: "paragraph" | "table", count?: number) {
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "long-pin-" + kind }));
  const html = kind === "paragraph" ? '<p data-node-id="long" style="margin:0;line-height:96px">' + Array.from({ length: count ?? 800 }, (_, i) => `长段行${i}<br>`).join("") + '</p>' : '<table data-node-id="giant" style="width:400pt;border-collapse:collapse"><tbody>' + Array.from({ length: count ?? 600 }, (_, i) => `<tr data-node-id="row${i}"><td data-node-id="cell${i}"><p data-node-id="text${i}" style="margin:0;line-height:96px">表格行${i}</p></td></tr>`).join("") + '</tbody></table>';
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
  const metadata = JSON.parse(decoder.decode(files.get("metadata.json")!)), setup = { unit: "pt", width: 600, height: 240, margins: { top: 12, right: 12, bottom: 12, left: 12 } };
  metadata.pageSetup = setup; metadata.sections.forEach((section: Record<string, unknown>) => { section.pageSetup = setup; });
  if (kind === "table") metadata.word.tables.push({ nodeId: "giant", grid: [400] });
  files.set("metadata.json", encoder.encode(JSON.stringify(metadata)));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return store;
}
for (const kind of ["paragraph", "table"] as const) it(`keeps only the active middle ${kind} fragment pinned through far scrolling`, async () => {
  const source = await fixture(kind), harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async ({ data, kind }) => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "fragment", store, clientOptions: { inlineFallback: true } }); await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement; let peakNodes = 0, peakPages = 0;
      const sample = (): void => { peakNodes = Math.max(peakNodes, canvas.element.shadowRoot.querySelectorAll("*").length); peakPages = Math.max(peakPages, canvas.window().mountedPages.length); };
      const observer = new MutationObserver(sample); observer.observe(canvas.element.shadowRoot, { childList: true, subtree: true });
      await canvas.measureAll(); const pageCount = canvas.layout.pageCount(), middle = Math.floor(pageCount / 2), far = Math.max(middle + 20, pageCount - 5);
      let invalidRejected = false; try { canvas.pinBlock("s0.c0", kind === "table" ? "giant" : "long", -1); } catch { invalidRejected = true; }
      const calls: { nodeId: string; pageIndex: number | undefined }[] = [], originalPin = canvas.pinBlock.bind(canvas); canvas.pinBlock = (chunk: string, id: string, pageIndex?: number) => { calls.push({ nodeId: id, pageIndex }); return originalPin(chunk, id, pageIndex); };
      await canvas.jumpToPage(middle); await editor.idle();
      const page = stage.querySelector<HTMLElement>('[data-word-page-index="' + middle + '"]')!, span = [...page.querySelectorAll<HTMLElement>("[data-word-source-node]")].find(item => item.textContent?.trim())!, nodeId = span.dataset.wordSourceNode!, chunkId = span.closest<HTMLElement>("[data-word-chunk-id]")!.dataset.wordChunkId!;
      const first = span.firstChild!, native = (stage.getRootNode() as ShadowRoot & { getSelection(): Selection }).getSelection(); stage.focus(); const range = document.createRange(); range.setStart(first, 0); range.collapse(true); native.removeAllRanges(); native.addRange(range); editor.input.capture();
      const paragraph = span.closest("p")!, from = Number(span.dataset.wordFrom), before = (await session.readParagraph({ chunkId, nodeId })).text;
      stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); const insertion = first.nodeType === 3 ? first : span.ownerDocument.createTextNode(""); if (first.nodeType !== 3) span.prepend(insertion); insertion.textContent = "中" + insertion.textContent;
      await canvas.jumpToPage(far); await canvas.syncViewport(); await editor.idle();
      const keptComposition = paragraph.isConnected && stage.contains(paragraph), mountedDuringIme = canvas.window().mountedPages.length, nodesDuringIme = canvas.element.shadowRoot.querySelectorAll("*").length;
      stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "中" })); await editor.idle();
      const text = (await session.readParagraph({ chunkId, nodeId })).text, imeCommitted = text === before.slice(0, from) + "中" + before.slice(from);
      let dragKept = true, mountedDuringDrag = 0, dragPage = -1;
      if (kind === "table") {
        editor.pins.release("focus"); await canvas.jumpToPage(middle); await editor.idle();
        const currentPage = stage.querySelector<HTMLElement>('[data-word-page-index="' + middle + '"]')!, table = currentPage.querySelector("table")!;
        const tableHandle = stage.querySelector<HTMLElement>('[data-word-v3-resize-page="' + middle + '"][data-word-v3-resize-column]');
        if (!tableHandle) throw new Error("Missing current-fragment table resize handle.");
        const rect = tableHandle.getBoundingClientRect();
        tableHandle.dispatchEvent(new PointerEvent("pointerdown", { pointerId: 39, clientX: rect.left + 3, clientY: rect.top + 20, bubbles: true, cancelable: true }));
        dragPage = middle; await canvas.jumpToPage(far); await canvas.syncViewport(); dragKept = table.isConnected && stage.contains(table); mountedDuringDrag = canvas.window().mountedPages.length;
        window.dispatchEvent(new PointerEvent("pointercancel", { pointerId: 39 })); await editor.idle();
      }
      sample(); const scopedCalls = calls.every(call => call.pageIndex === middle), finalNodes = canvas.element.shadowRoot.querySelectorAll("*").length; observer.disconnect(); await editor.dispose(); const pins = editor.pins.count, hostChildren = document.getElementById("host")!.childNodes.length; await session.dispose();
      return { kind, pageCount, middle, far, from, invalidRejected, scopedCalls, peakNodes, peakPages, keptComposition, imeCommitted, mountedDuringIme, nodesDuringIme, dragKept, mountedDuringDrag, dragPage, finalNodes, pins, hostChildren, errors };
    }, { data: await wordStoreData(source), kind });
    console.log(JSON.stringify(result));
    expect(result.pageCount).toBeGreaterThan(100); expect(result.middle).toBeGreaterThan(50); expect(result.far - result.middle).toBeGreaterThan(20);
    expect(result.mountedDuringIme).toBeLessThan(25); expect(result.mountedDuringDrag).toBeLessThan(25); expect(result.nodesDuringIme).toBeLessThan(8000); expect(result.finalNodes).toBeLessThan(8000); expect(result.peakNodes).toBeLessThan(8000); expect(result.peakPages).toBeLessThan(25);
    expect(result).toMatchObject({ invalidRejected: true, scopedCalls: true, keptComposition: true, imeCommitted: true, dragKept: true, pins: 0, hostChildren: 0, errors: [] });
    if (kind === "paragraph") expect(result.from).toBeGreaterThan(0);
    else expect(result.dragPage).toBe(result.middle);
  } finally { await harness.close(); }
}, 120000);

it("retains legacy whole-block pins while rejecting invalid fragment ordinals", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "legacy-pin", store, clientOptions: { inlineFallback: true } }); await session.open();
      const canvas = w.wordV3.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordV3Fonts }); await canvas.ready; await canvas.measureAll();
      const pages = canvas.layout.pageCount(), original = canvas.stage.querySelector('[data-node-id="long"]'), legacy = canvas.pinBlock("s0.c0", "long"); await canvas.syncViewport();
      const legacyAllPages = canvas.window().mountedPages.length === pages, scoped = canvas.pinBlock("s0.c0", "long", 0); canvas.unpin(legacy); await canvas.jumpToPage(pages - 1); await canvas.syncViewport();
      const scopedBounded = canvas.window().mountedPages.length < pages, identity = original === canvas.stage.querySelector('[data-word-page-index="0"] [data-node-id="long"]');
      let invalid = 0; for (const page of [-1, pages, .5]) try { canvas.pinBlock("s0.c0", "long", page); } catch { invalid++; }
      canvas.unpin(scoped); canvas.dispose(); await session.dispose(); return { pages, legacyAllPages, scopedBounded, identity, invalid };
    }, await wordStoreData(await fixture("paragraph", 40)));
    expect(result.pages).toBeGreaterThan(10); expect(result).toMatchObject({ legacyAllPages: true, scopedBounded: true, identity: true, invalid: 3 });
  } finally { await harness.close(); }
}, 120000);

it("keeps the previous input lease alive if acquiring the new buffer fails", () => {
  let id = 0;
  const block = vi.fn(() => ({ id: ++id })), pages = vi.fn(() => ({ id: ++id })), unpin = vi.fn();
  const canvas = { layout: { chunkIds: ["one"], pageCount: () => 20 }, pinBlock: block, pinPageRange: pages, unpin } as unknown as VirtualizedWordCanvas;
  const pins = new WordV3Pins(canvas), point = { chunkId: "one", nodeId: "long", offset: 0 };
  pins.pin("focus", point, 3);
  pages.mockImplementationOnce(() => { throw new Error("buffer unavailable"); });
  expect(() => pins.pin("focus", point, 10)).toThrow("buffer unavailable");
  expect(unpin.mock.calls).toEqual([[{ id: 3 }]]);
  expect(pins.count).toBe(2); expect(pins.focusPage).toBe(3);
  pins.dispose(); expect(unpin).toHaveBeenCalledTimes(3);
});

it.each([true, false])("moves a typing lease and paints the new page while a stale paint is in flight (chunk left old page = %s)", async crossed => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async ({ data, crossed }) => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), errors: string[] = [];
      const session = w.wordV3.createWordKernelSession({ actorId: "input-reflow", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement, native = canvas.element.shadowRoot.getSelection();
      const id = crossed ? "p20" : "p31", chunk = "s0.c1", prefix = "s0.c0";
      try {
        await editor.ready; await canvas.measureAll(); await canvas.jumpToNode(id, chunk); await editor.idle();
        const span = stage.querySelector<HTMLElement>('[data-word-source-node="' + id + '"]')!;
        const oldPage = Number(span.closest<HTMLElement>("[data-word-page-index]")!.dataset.wordPageIndex);
        stage.focus({ preventScroll: true }); native.collapse(span.firstChild, 0); editor.input.capture();
        let enter!: () => void, release!: () => void;
        const entered = new Promise<void>(yes => { enter = yes; }), gate = new Promise<void>(yes => { release = yes; });
        const fields = canvas.painter.fields.bind(canvas.painter);
        canvas.painter.fields = async (...args: unknown[]) => { canvas.painter.fields = fields; enter(); await gate; return fields(...args); };
        await canvas.waitForPaint();
        const painting = canvas.syncViewport(); await entered;
        // A preceding chunk finishes a late measurement. Advance the physical
        // prefix beyond the old overscan while keeping its fractional inset.
        const layout = canvas.layout, before = layout.getChunk(prefix);
        layout.updateChunkMetrics(prefix, { ...before, heightPx: before.heightPx + 9 * layout.pitchForChunk(prefix), pageCount: before.pageCount + 9 });
        const oldHasChunk = layout.page(oldPage).chunkSlices.some((s: any) => s.chunkId === chunk);
        if (crossed) editor.pins.release("focus");
        stage.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "回显", bubbles: true, cancelable: true }));
        const idle = editor.idle();
        await new Promise(yes => requestAnimationFrame(() => requestAnimationFrame(yes)));
        release(); await painting; await idle;
        const target = layout.firstPageForChunk(chunk) + canvas.measurePool.get(chunk).fragments.find((f: any) => f.blockId === id).page;
        const nodes = [...stage.querySelectorAll<HTMLElement>('[data-node-id="' + id + '"]')];
        const rect = nodes[0]?.getBoundingClientRect(), box = canvas.element.getBoundingClientRect();
        const nativeSpan = native.focusNode?.parentElement?.closest("[data-word-source-node]");
        return { oldHasChunk, delta: target - oldPage, count: nodes.length, mounted: canvas.window().mountedPages.includes(target),
          visible: !!rect && rect.bottom > box.top && rect.top < box.bottom, source: session.getChunk(chunk).nodes.get(id).text.startsWith("回显"),
          echo: nodes[0]?.textContent?.startsWith("回显"), page: Number(nodes[0]?.closest<HTMLElement>("[data-word-page-index]")?.dataset.wordPageIndex) === target,
          active: canvas.element.shadowRoot.activeElement === stage, focus: editor.selection.range.focus.offset, nativeId: nativeSpan?.dataset.wordSourceNode,
          nativeOffset: native.focusOffset + Number(nativeSpan?.dataset.wordFrom), errors };
      } finally { await editor.dispose(); await session.dispose(); }
    }, { data: await wordStoreData(await syntheticWordV3EditorStore(64)), crossed });
    expect(result).toEqual({ oldHasChunk: !crossed, delta: 9, count: 1, mounted: true, visible: true, source: true,
      echo: true, page: true, active: true, focus: 2, nativeId: crossed ? "p20" : "p31", nativeOffset: 2, errors: [] });
  } finally { await harness.close(); }
}, 30000);

it("honors a newly selected page during redo refresh and advances queued typing from the same native caret", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), errors: string[] = [];
      const session = w.wordV3.createWordKernelSession({ actorId: "queued-input", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement, native = canvas.element.shadowRoot.getSelection();
      const select = (id: string): void => {
        const span = stage.querySelector<HTMLElement>('[data-word-source-node="' + id + '"]')!;
        stage.focus({ preventScroll: true }); native.collapse(span.firstChild, 0);
        document.dispatchEvent(new Event("selectionchange"));
      };
      const type = (data: string): void => { stage.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data, bubbles: true, cancelable: true })); };
      const text = (id: string): string => session.getChunk("s0.c0").nodes.get(id).text;
      try {
        await editor.ready; await canvas.measureAll(); await editor.idle();
        const original = text("p0"), target = text("p1");
        select("p0"); type("A"); await editor.idle();
        await editor.run(() => session.undo()); await canvas.jumpToNode("p1", "s0.c0"); await editor.idle();
        let enter!: () => void, release!: () => void;
        const entered = new Promise<void>(yes => { enter = yes; }), gate = new Promise<void>(yes => { release = yes; });
        const invalidate = canvas.invalidateChunks.bind(canvas);
        canvas.invalidateChunks = async (ids: string[]) => { canvas.invalidateChunks = invalidate; enter(); await gate; return invalidate(ids); };
        const redo = editor.run(() => session.redo()); await entered;
        select("p1"); type("B"); type("C");
        release(); await redo; await editor.idle();
        const caret = native.getRangeAt(0).getBoundingClientRect(), box = canvas.element.getBoundingClientRect();
        return { old: text("p0") === "A" + original, target: text("p1") === "BC" + target,
          id: editor.selection.range.focus.nodeId, offset: editor.selection.range.focus.offset,
          visible: caret.height > 0 && caret.bottom > box.top && caret.top < box.bottom,
          nativeId: native.focusNode?.parentElement?.closest("[data-word-source-node]")?.dataset.wordSourceNode, errors };
      } finally { await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(await syntheticWordV3EditorStore(24)));
    expect(result).toEqual({ old: true, target: true, id: "p1", offset: 2, visible: true, nativeId: "p1", errors: [] });
  } finally { await harness.close(); }
}, 30000);

it("anchors a visible partial page to its input chunk, retaining fractional prefix shifts", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data);
      const session = w.wordV3.createWordKernelSession({ actorId: "partial-input", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts },
      });
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement, layout = canvas.layout;
      const chunk = "s0.c1", prefix = "s0.c0";
      try {
        await editor.ready; await canvas.measureAll(); await canvas.jumpToNode("p25", chunk); await editor.idle();
        const span = stage.querySelector<HTMLElement>('[data-word-source-node="p25"]')!;
        const page = Number(span.closest<HTMLElement>("[data-word-page-index]")!.dataset.wordPageIndex);
        const start = layout.scrollTopForPage(page), native = canvas.element.shadowRoot.getSelection();
        stage.focus({ preventScroll: true }); native.collapse(span.firstChild, 0); editor.input.capture();
        canvas.element.scrollTop = start + 64;
        const top = canvas.element.scrollTop, full = layout.getChunk(chunk), before = layout.getChunk(prefix);
        // The provisional fragment extends into the end page of an estimate.
        // Its last 32px of estimated height are above the current viewport.
        layout.updateChunkMetrics(chunk, { ...full, estimated: true, heightPx: start - layout.chunkTop(chunk) + 32 });
        const caret = native.getRangeAt(0).getBoundingClientRect(), box = canvas.element.getBoundingClientRect();
        const visible = caret.height > 0 && caret.bottom > box.top && caret.top < box.bottom;
        canvas.measured({ chunkId: chunk, metrics: full });
        const ownDelta = canvas.element.scrollTop - top, shift = 2.75 * layout.pitchForChunk(prefix);
        canvas.measured({ chunkId: prefix, metrics: { ...before, heightPx: before.heightPx + shift, pageCount: before.pageCount + 3 } });
        const prefixDelta = canvas.element.scrollTop - top;
        const baked = layout.scrollTopForPage(layout.firstPageForChunk(chunk)) + full.startInsetPx;
        const expected = baked - (layout.chunkTop(chunk) - shift);
        const correction = -42;
        const blocks = full.blocks.map((block: any) => block.blockId === "p25" ? { ...block, relTopPx: block.relTopPx + correction } : block);
        canvas.measured({ chunkId: chunk, metrics: { ...full, blocks, startInsetPx: layout.chunkStartInset(chunk) } });
        return { visible, ownDelta, prefixApplied: Math.abs(prefixDelta - expected) < 1,
          settled: Math.abs(canvas.element.scrollTop - top - shift - correction) < 1 };
      } finally { await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(await syntheticWordV3EditorStore(64)));
    expect(result).toEqual({ visible: true, ownDelta: 0, prefixApplied: true, settled: true });
  } finally { await harness.close(); }
}, 30000);

it("reveals typing on a distant mounted caret even after a second viewport shift, without following background updates", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), errors: string[] = [];
      const session = w.wordV3.createWordKernelSession({ actorId: "distant-caret", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement, native = canvas.element.shadowRoot.getSelection();
      const id = "p1", chunkId = "s0.c0", token = "Zq012qZ";
      try {
        await editor.ready; await canvas.measureAll(); await canvas.jumpToNode(id, chunkId); await editor.idle();
        const target = (): HTMLElement => stage.querySelector<HTMLElement>('[data-word-source-node="' + id + '"]')!;
        stage.focus({ preventScroll: true }); native.collapse(target().firstChild, 0); editor.input.capture();
        const originalPage = editor.pins.focusPage;
        await canvas.jumpToPage(51); await editor.idle();
        const far = canvas.element.scrollTop;
        await session.replaceText({ chunkId, nodeId: "p2" }, 0, 0, "更新"); await editor.idle();
        const untouched = canvas.element.scrollTop === far;
        // The span has no box but its text is editable and still pinned.
        target().style.display = "contents";
        native.collapse(target().firstChild, 0); document.dispatchEvent(new Event("selectionchange"));
        const offscreen = native.getRangeAt(0).getBoundingClientRect().bottom < canvas.element.getBoundingClientRect().top;
        let shifted = false;
        const sync = canvas.syncViewport.bind(canvas);
        canvas.syncViewport = async () => {
          await sync();
          if (!shifted && canvas.element.scrollTop < far / 2) {
            shifted = true; canvas.element.scrollTop += 2 * canvas.element.clientHeight;
          }
        };
        stage.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: token, bubbles: true, cancelable: true }));
        await editor.idle();
        const caret = native.getRangeAt(0).getBoundingClientRect(), box = canvas.element.getBoundingClientRect();
        const marker = document.createRange(); marker.selectNodeContents(target());
        const rect = marker.getBoundingClientRect();
        return { untouched, offscreen, shifted, samePage: editor.pins.focusPage === originalPage,
          text: target().textContent?.startsWith(token), source: session.getChunk(chunkId).nodes.get(id).text.startsWith(token),
          visible: rect.height > 0 && rect.bottom > box.top && rect.top < box.bottom && rect.left < box.right && rect.right > box.left,
          caret: caret.height > 0 && caret.bottom <= box.bottom && caret.top >= box.top,
          active: canvas.element.shadowRoot.activeElement === stage, offset: editor.selection.range.focus.offset, errors };
      } finally { await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(await syntheticWordV3EditorStore(64)));
    expect(result).toEqual({ untouched: true, offscreen: true, shifted: true, samePage: true, text: true, source: true,
      visible: true, caret: true, active: true, offset: 7, errors: [] });
  } finally { await harness.close(); }
}, 30000);

it("routes a mounted native footnote edit to the note story and persists it only in the footnotes part", async () => {
  const documentId = "footnote-input";
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 1, revisions: 0, tableRows: 2 }), store, { documentId, blocksPerChunk: 4 });
  const harness = await createWordV3EditorBrowser(), pageErrors: string[] = [];
  harness.page.on("pageerror", (error: Error) => pageErrors.push(error.message));
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), errors: string[] = [];
      const session = w.wordV3.createWordKernelSession({ actorId: "footnote-typing", store, clientOptions: { inlineFallback: true } });
      await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
        session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message),
      });
      const canvas = editor.canvas, stage = canvas.stage as HTMLElement, native = canvas.element.shadowRoot.getSelection();
      try {
        await editor.ready; await canvas.measureAll(); await editor.idle();
        const noteId = session.getNotes().find((note: any) => note.kind === "footnote").noteId;
        const note = await session.readNote(noteId), selector = '.word-v3-body [data-word-source-node="' + note.nodeId + '"]';
        const span = stage.querySelector<HTMLElement>(selector)!;
        const owner = span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
        const body = span.closest<HTMLElement>('[data-word-layer="body"][data-word-chunk-id]')?.dataset.wordChunkId;
        stage.focus({ preventScroll: true }); native.collapse(span.firstChild, 0); document.dispatchEvent(new Event("selectionchange"));
        const prevented = !stage.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: "NoteEdit", bubbles: true, cancelable: true }));
        await editor.idle();
        const edited = await session.readNote(noteId), selected = editor.selection.range?.focus;
        const text = (): string => [...stage.querySelectorAll(selector)].map(item => item.textContent).join("");
        const echo = text(), caret = native.getRangeAt(0).getBoundingClientRect(), box = canvas.element.getBoundingClientRect();
        await editor.run(() => session.undo()); const undone = text();
        await editor.run(() => session.redo()); const redone = text();
        await session.flush();
        const source = await store.readChunk(note.chunkId);
        const clock = w.wordV3.decodeChunkManifest(await store.readManifest()).chunkIndex[note.chunkId].compactedClock ?? 0;
        return { separate: owner === note.chunkId && owner !== body, prevented, echo, edited: edited.text, undone, redone,
          focus: selected?.chunkId === note.chunkId && selected?.nodeId === note.nodeId && selected?.offset === 8,
          visible: caret.height > 0 && caret.top < box.bottom && caret.bottom > box.top, errors,
          persisted: { id: note.chunkId, clock, snapshot: [...source.snapshot], log: [...(source.opLog ?? [])] } };
      } finally { await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(store));
    const { persisted, ...observed } = result;
    expect(pageErrors).toEqual([]);
    expect(observed).toEqual({ separate: true, prevented: true, echo: "NoteEdit脚注内容𠀀", edited: "NoteEdit脚注内容𠀀",
      undone: "脚注内容𠀀", redone: "NoteEdit脚注内容𠀀", focus: true, visible: true, errors: [] });
    await store.commitChunkSnapshot(persisted.id, Uint8Array.from(persisted.snapshot), persisted.clock);
    if (persisted.log.length) await store.writeChunkDelta(persisted.id, Uint8Array.from(persisted.log));
    const parts = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
    expect(strFromU8(parts["word/footnotes.xml"]!)).toContain("NoteEdit");
    expect(strFromU8(parts["word/document.xml"]!)).not.toContain("NoteEdit");
  } finally { await harness.close(); }
}, 30000);
