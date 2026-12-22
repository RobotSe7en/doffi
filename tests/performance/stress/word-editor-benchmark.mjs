// Real Chromium; run after pnpm build:packages. No source DOCX bytes are copied into Git.
import { readFile, writeFile, mkdir, rm } from "node:fs/promises";
import { resolve, basename } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { cpus } from "node:os";
import { build } from "vite";
import { InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createWordV3Browser, wordStoreData } from "../../fidelity/shared/word-browser-harness.mjs";
const root = fileURLToPath(new URL("../../../", import.meta.url));
export async function createWordV3EditorBrowser() {
  const harness = await createWordV3Browser(), directory = resolve(root, ".cache/phase2-3-editor-" + process.pid + "-" + Math.random().toString(36).slice(2));
  try {
    await mkdir(directory, { recursive: true });
    await build({ configFile: false, logLevel: "error", build: { target: "es2019", minify: false, outDir: directory, lib: { entry: resolve(root, "packages/editor/src/editors/word/index.ts"), formats: ["iife"], name: "WordEditorController", fileName: () => "editor.js" } } });
    await harness.page.addScriptTag({ content: await readFile(resolve(directory, "editor.js"), "utf8") });
    return { ...harness, async close() { await harness.close(); await rm(directory, { recursive: true, force: true }); } };
  } catch (error) { await harness.close(); await rm(directory, { recursive: true, force: true }); throw error; }
}
export async function syntheticWordV3EditorStore(count = 2000) {
  const enc = new TextEncoder(), dec = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "word-v3-editor-" + count }));
  files.set("content.html", enc.encode(dec.decode(files.get("content.html")).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: count }, (_, i) => `<p data-node-id="p${i}" class="word-normal" style="break-before:page"><span data-node-id="r${i}">中文 ABC𠀀 第 ${i + 1} 页</span></p>`).join(""))));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 20 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return store;
}
export async function measureWordV3Editor(harness, store, source) {
  await harness.page.evaluate(async data => { window.editorTestStore = await window.wordV3Store(data); }, await wordStoreData(store));
  await harness.page.exposeFunction("__wordV3PhysicalDrag", async ({ x, y, dx = 40, dy = 0 }) => { await harness.page.mouse.move(x, y); await harness.page.mouse.down(); await harness.page.mouse.move(x + dx, y + dy, { steps: 5 }); await harness.page.mouse.up(); });
  return harness.page.evaluate(async ({ source, profile }) => {
    const errors = [], { createWordKernelSession, InMemorySyncRelay } = window.wordV3;
    const relay = new InMemorySyncRelay(), session = createWordKernelSession({ actorId: "editor-human", allowDirectCommit: true, store: window.editorTestStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    await session.open();
    const editor = window.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "readonly", canvas: { fonts: window.wordV3Fonts, background: false }, onError: error => errors.push(String(error?.stack ?? error)) });
    await editor.ready;
    let reviewLabel;
    const reviewTrace = [];
    if (profile) {
      const track = (target, method) => { const original = target[method]; target[method] = async function (...args) { const label = reviewLabel, start = performance.now(); try { return await original.apply(this, args); } finally { if (label) reviewTrace.push({ label, method, ms: performance.now() - start }); } }; };
      for (const method of ["acceptHunk", "rejectBranch", "rejectHunk", "acceptBranch", "refresh", "persist"]) track(session, method);
      for (const method of ["manageSuggestionBranch", "applyLocalOps", "querySemanticSlice"]) track(session.client, method);
      track(editor.canvas, "invalidateChunks"); track(editor, "refresh"); track(editor, "activatePatchedMedia");
    }
    const canvas = editor.canvas, stage = canvas.stage, firstId = canvas.layout.chunkIds[0], view = session.getChunk(firstId), nodes = [...view.nodes.values()].filter(n => n.text !== undefined && !n.attributes["data-word-native-object"]), first = nodes.find(n => n.text.length >= 4), second = nodes.find(n => n !== first && n.text.length > 0) ?? first;
    if (!first) throw new Error("No editable paragraph of at least four UTF-16 units in first chunk.");
    await canvas.jumpToNode(first.nodeId, firstId);
    const focus = (id, offset = 0) => {
      const node = stage.querySelector('[data-word-source-node="' + CSS.escape(id) + '"]'); if (!node) throw new Error("Missing mounted text span " + id);
      const boundary = window.WordEditorController.wordV3DomBoundary(stage, { chunkId: node.closest("[data-word-chunk-id]").dataset.wordChunkId, nodeId: id, offset });
      if (!boundary) throw new Error("Missing exact DOM boundary " + id + ":" + offset);
      stage.focus(); const range = document.createRange(); range.setStart(boundary.node, boundary.offset); range.collapse(true);
      const selection = stage.getRootNode().getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); editor.input.capture();
      return node.closest("p,h1,h2,h3,h4,h5,h6");
    };
    let peakDom = 0;
    const sample = () => { peakDom = Math.max(peakDom, canvas.element.shadowRoot.querySelectorAll("*").length + 1); };
    const observer = new MutationObserver(sample); observer.observe(canvas.element.shadowRoot, { childList: true, subtree: true }); sample();
    // Finish the initial viewport work before attributing reads to selection.
    for (let pass = 0; pass < 16; pass++) {
      const window = canvas.window(), viewportIds = new Set();
      for (let page = window.startPage; page <= window.endPage; page++) for (const slice of canvas.layout.page(page).chunkSlices) viewportIds.add(slice.chunkId);
      const pending = [...viewportIds].filter(id => canvas.layout.getChunk(id).estimated);
      if (!pending.length) break;
      // Await only the current viewport + original overscan, never the full source.
      const settled = await Promise.allSettled(pending.map(id => canvas.measurePool.request(id, "viewport")));
      for (const result of settled) if (result.status === "rejected" && result.reason?.code !== "OperationCancelled") throw result.reason;
      await canvas.syncViewport();
      if (pass === 15) throw new Error("Initial viewport measurement did not settle.");
    }
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await editor.idle();
    // Ctrl+A must leave intermediate model chunks cold until a real copy gesture.
    const coldDigestStart = window.__wordV3DigestCalls ?? 0;
    const bodyIds = session.getStyles().word.chunks.filter(d => d.sectionIndex !== undefined).map(d => d.chunkId), lastBody = bodyIds[bodyIds.length - 1];
    const coldBeforeAll = bodyIds.filter(id => !session.getChunk(id)), unexpectedReads = [];
    const readChunk = window.editorTestStore.readChunk.bind(window.editorTestStore);
    window.editorTestStore.readChunk = async id => { unexpectedReads.push(id); return readChunk(id); };
    stage.dispatchEvent(new KeyboardEvent("keydown", { key: "a", ctrlKey: true, bubbles: true, cancelable: true })); await editor.idle();
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))); await editor.idle();
    const coldAfterAll = bodyIds.filter(id => !session.getChunk(id));
    const selectAllColdPreserved = unexpectedReads.every(id => id === lastBody) && coldBeforeAll.every(id => id === lastBody || coldAfterAll.includes(id));
    window.editorTestStore.readChunk = readChunk;
    let copiedColdText; const execCommand = document.execCommand;
    document.execCommand = function(command, ...args) { if (command === "copy") { copiedColdText = document.activeElement?.value; return true; } return execCommand.call(this, command, ...args); };
    const coldClipboard = new DataTransfer();
    try { stage.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: coldClipboard })); await editor.idle(); }
    finally { document.execCommand = execCommand; }
    const coldExpected = [];
    for (const id of bodyIds) { const walk = n => { if (n.text !== undefined) coldExpected.push((coldExpected.length && !n.properties.continuationOf ? "\n" : "") + n.text); else n.children.forEach(walk); }; session.getChunk(id).blocks.forEach(walk); }
    const coldSelectionAssetDigestCalls = (window.__wordV3DigestCalls ?? 0) - coldDigestStart;
    const coldCopyExact = (copiedColdText ?? coldClipboard.getData("text/plain")) === coldExpected.join("") && coldExpected.join("").length > 0;
    editor.selection.clear(); editor.changedSelection();
    editor.setMode("edit"); focus(first.nodeId, 2);
    stage.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); await editor.idle();
    const splitId = editor.selection.range.focus.nodeId, splitCommitted = session.getChunk(firstId).nodes.get(first.nodeId).text === first.text.slice(0, 2) && session.getChunk(firstId).nodes.get(splitId).text === first.text.slice(2);
    focus(splitId, 0); stage.dispatchEvent(new KeyboardEvent("keydown", { key: "Backspace", bubbles: true, cancelable: true })); await editor.idle();
    const mergeCommitted = (await session.readParagraph(first.nodeId)).text === first.text;
    stage.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true })); await editor.idle();
    const nativeUndo = session.getChunk(firstId).nodes.get(splitId)?.text === first.text.slice(2);
    stage.dispatchEvent(new KeyboardEvent("keydown", { key: "y", ctrlKey: true, bubbles: true, cancelable: true })); await editor.idle();
    const nativeRedo = (await session.readParagraph(first.nodeId)).text === first.text;
    if (!splitCommitted || !mergeCommitted || !nativeUndo || !nativeRedo) throw new Error(JSON.stringify({ splitCommitted, mergeCommitted, nativeUndo, nativeRedo, original: first.text, current: (await session.readParagraph(first.nodeId)).text }));
    // CAS upload is an explicit digest boundary, outside the hot-path counter.
    await editor.commands.insertImage(first.nodeId, first.text.length, new Uint8Array([137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82,0,0,0,1,0,0,0,1,8,4,0,0,0,181,28,12,2,0,0,0,11,73,68,65,84,120,218,99,252,255,31,0,3,3,2,0,239,154,67,105,0,0,0,0,73,69,78,68,174,66,96,130]), "image/png", { width: 8, height: 8 });
    await editor.commands.insertField(first.nodeId, first.text.length + 1, "PAGE", "1");
    const embedsBeforeIme = session.getChunk(firstId).nodes.get(first.nodeId).runs.filter(run => run.embed).length;
    window.__wordV3DigestCalls = 0;
    const beforeMode = stage.querySelector(".word-v3-page"), beforeModeParagraph = stage.querySelector('[data-node-id="' + CSS.escape(first.nodeId) + '"]'), modes = [], modeMutations = [];
    const modeObserver = new MutationObserver(records => modeMutations.push(...records)); modeObserver.observe(stage, { childList: true, subtree: true });
    for (let i = 0; i < 20; i++) { const start = performance.now(); editor.setMode(i % 2 ? "readonly" : "edit"); modes.push(performance.now() - start); }
    modeMutations.push(...modeObserver.takeRecords()); modeObserver.disconnect();
    const modePreserved = beforeMode === stage.querySelector(".word-v3-page") && beforeModeParagraph === stage.querySelector('[data-node-id="' + CSS.escape(first.nodeId) + '"]') && modeMutations.length === 0; editor.setMode("edit");
    const active = focus(first.nodeId, 0), typings = [];
    for (let i = 0; i < 10; i++) { const start = performance.now(); stage.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "测" })); await editor.idle(); typings.push(performance.now() - start); }
    const typingCommitted = session.getChunk(firstId).nodes.get(first.nodeId).text.startsWith("测".repeat(10)), activePreserved = active === stage.querySelector('[data-node-id="' + CSS.escape(first.nodeId) + '"]');
    // Browser composition events and its editable DOM buffer, not an OS IME claim.
    focus(first.nodeId, 0); stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
    const composingNode = stage.querySelector('[data-node-id="' + CSS.escape(first.nodeId) + '"]');
    const composingSpan = composingNode.querySelector("[data-word-source-node]"); composingSpan.firstChild.textContent = "输入法" + composingSpan.firstChild.textContent;
    stage.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "输入法", isComposing: true }));
    await canvas.measureAll();
    const measuredPages = canvas.layout.pageCount(), targetPage = Math.min(500, measuredPages - 1), targetChunk = canvas.layout.page(targetPage).chunkSlices[0].chunkId;
    await canvas.jumpToPage(targetPage); await canvas.syncViewport();
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    const compositionSelectionViewport = canvas.element.shadowRoot.querySelector("canvas[data-word-v3-selection]").style.top === canvas.element.scrollTop + "px";
    const compositionPreserved = composingNode.isConnected && composingNode === stage.querySelector('[data-node-id="' + CSS.escape(first.nodeId) + '"]');
    stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "输入法" })); await editor.idle();
    const compositionCommitted = session.getChunk(firstId).nodes.get(first.nodeId).text.startsWith("输入法"), imeEmbedsRetained = session.getChunk(firstId).nodes.get(first.nodeId).runs.filter(run => run.embed).length === embedsBeforeIme;
    // Logical select-all reads cold model bytes without adding pages to the DOM.
    const mountedBeforeAll = canvas.window().mountedPages.length;
    stage.dispatchEvent(new KeyboardEvent("keydown", { key: "a", ctrlKey: true, bubbles: true, cancelable: true })); await editor.idle();
    const all = await editor.selection.text(), expected = [], expectedNodes = []; let expectedLength = 0;
    for (const descriptor of session.getStyles().word.chunks.filter(d => d.sectionIndex !== undefined)) {
      const walk = n => { if (n.text !== undefined) { const separator = expected.length && !n.properties.continuationOf ? "\n" : ""; expectedNodes.push({ chunkId: descriptor.chunkId, nodeId: n.nodeId, start: expectedLength + separator.length }); expected.push(separator + n.text); expectedLength += separator.length + n.text.length; } else n.children.forEach(walk); };
      session.getChunk(descriptor.chunkId).blocks.forEach(walk);
    }
    const allExact = all === expected.join(""), mountedAfterAll = canvas.window().mountedPages.length;
    const selectionBitmap = canvas.element.shadowRoot.querySelector("canvas[data-word-v3-selection]"), selectionCanvasConstant = !!selectionBitmap && selectionBitmap.childNodes.length === 0 && canvas.element.shadowRoot.querySelectorAll("canvas[data-word-v3-selection]").length === 1;
    const selectionBitmapBounded = selectionBitmap.width <= canvas.element.clientWidth * 2 && selectionBitmap.height <= canvas.element.clientHeight * 2 && selectionBitmap.width <= 4096 && selectionBitmap.height <= 4096;
    const clipboard = new DataTransfer(); stage.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: clipboard })); await editor.idle(); const clipboardExact = clipboard.getData("text/plain") === all;
    // Shift+Click uses the existing anchor and one mounted distant endpoint.
    editor.selection.set({ chunkId: firstId, nodeId: first.nodeId, offset: 0 });
    await canvas.jumpToPage(targetPage);
    const endSpan = stage.querySelector('[data-word-page-index="' + targetPage + '"] [data-word-source-node]'), targetText = session.getChunk(targetChunk).nodes.get(endSpan.dataset.wordSourceNode), rect = endSpan.getBoundingClientRect();
    endSpan.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, composed: true, shiftKey: true, pointerId: 9, clientX: rect.right - .1, clientY: rect.top + rect.height / 2 })); await editor.idle();
    const shifted = editor.selection.range, shiftCrossChunk = shifted?.anchor.chunkId === firstId && shifted?.focus.chunkId === targetChunk, shiftText = await editor.selection.text();
    const shiftClipboard = new DataTransfer(); stage.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: shiftClipboard })); await editor.idle();
    const shiftClipboardExact = shiftClipboard.getData("text/plain") === shiftText;
    const sourcePrefix = expected.join("").slice(expectedNodes.find(n => n.chunkId === firstId && n.nodeId === first.nodeId).start, expectedNodes.find(n => n.chunkId === shifted.focus.chunkId && n.nodeId === shifted.focus.nodeId).start + shifted.focus.offset), shiftTextExact = shiftText === sourcePrefix;
    // Real pointer drag controller persists pt units at pointerup.
    editor.pins.release("focus"); await canvas.jumpToNode(first.nodeId, firstId); const table = await editor.commands.insertTable(first.nodeId, 2, 2);
    const beforeWidth = performance.now();
    await editor.refresh();
    const handle = stage.querySelector('[data-word-v3-resize-table="' + CSS.escape(table) + '"][data-word-v3-resize-column="0"]');
    if (!handle) throw new Error("No mounted table column resize handle.");
    const handleRect = handle.getBoundingClientRect();
    await window.__wordV3PhysicalDrag({ x: handleRect.left + handleRect.width / 2, y: handleRect.top + handleRect.height / 3 });
    await session.idle(); await editor.idle(); const widthDragMs = performance.now() - beforeWidth;
    const widths = session.getChunk(firstId).nodes.get(table).properties.grid, tableWidthPersisted = Array.isArray(widths) && widths[0] === 102;
    const tableNode = session.getChunk(firstId).nodes.get(table), rows = [];
    const collectRows = node => { if (node.kind === "row") rows.push(node); else node.children.forEach(collectRows); }; collectRows(tableNode);
    const rowId = rows[0]?.nodeId, rowHandle = rowId ? stage.querySelector('[data-word-v3-resize-row="' + CSS.escape(rowId) + '"]') : undefined;
    if (!rowHandle) throw new Error("No mounted row resize handle for the inserted table.");
    const rowRect = rowHandle.getBoundingClientRect();
    await window.__wordV3PhysicalDrag({ x: rowRect.left + rowRect.width / 3, y: rowRect.top + rowRect.height / 2, dx: 0, dy: 20 }); await session.idle(); await editor.idle();
    const rowHeightPersisted = session.getChunk(firstId).nodes.get(rowId).properties["css:--word-row-height-rule"] === "exact";
    const reopened = createWordKernelSession({ actorId: "drag-reopen", allowDirectCommit: true, store: window.editorTestStore, clientOptions: { inlineFallback: true } }); await reopened.open();
    const dragReopened = reopened.getChunk(firstId).nodes.get(table).properties.grid[0] === 102 && reopened.getChunk(firstId).nodes.get(rowId).properties["css:--word-row-height-rule"] === "exact"; await reopened.dispose();
    const agent = createWordKernelSession({ actorId: "agent-overlay", actorKind: "agent", allowDirectCommit: true, agentRunId: "overlay", store: window.editorTestStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await agent.open();
    const humanBefore = session.getChunk(firstId).nodes.get(second.nodeId)?.text;
    await agent.insertText(first.nodeId, 0, "建议"); await session.idle(); await editor.idle();
    if (second.nodeId !== first.nodeId) { await session.insertText(second.nodeId, 0, "人"); await editor.idle(); }
    const hunk = session.getChunk(firstId).suggestions.find(h => h.status === "pending" && h.operation.payload.kind === "text-insert"), overlayVisible = !!stage.querySelector("[data-word-v3-hunk]");
    if (second.nodeId !== first.nodeId) focus(second.nodeId, 0);
    const review = [];
    if (hunk) { reviewLabel = "acceptHunk"; let start = performance.now(); await editor.collaboration.acceptHunk(hunk.branchId, hunk.hunkId); review.push(performance.now() - start); reviewLabel = undefined; }
    const acceptedDom = [...stage.querySelectorAll('[data-word-source-node="' + CSS.escape(first.nodeId) + '"]')].map(span => span.textContent).join("").includes("建议");
    await agent.insertText(first.nodeId, 0, "拒绝"); await session.idle(); await editor.idle();
    reviewLabel = "rejectBranch"; let start = performance.now(); await editor.collaboration.rejectBranch("sug:overlay"); review.push(performance.now() - start); reviewLabel = undefined;
    await agent.insertText(first.nodeId, 0, "逐块拒绝"); await session.idle(); await editor.idle();
    const rejectHunk = session.getChunk(firstId).suggestions.find(h => h.status === "pending" && h.operation.payload.kind === "text-insert");
    reviewLabel = "rejectHunk"; start = performance.now(); await editor.collaboration.rejectHunk(rejectHunk.branchId, rejectHunk.hunkId); review.push(performance.now() - start); reviewLabel = undefined;
    await agent.insertText(first.nodeId, 0, "整支采纳"); await session.idle(); await editor.idle();
    reviewLabel = "acceptBranch"; start = performance.now(); await editor.collaboration.acceptBranch("sug:overlay"); review.push(performance.now() - start); reviewLabel = undefined;
    agent.sendPresence({ chunkId: firstId, anchor: { kind: "node-item", nodeId: first.nodeId }, agentRunId: "overlay", status: "thinking" }); await editor.refresh();
    const presenceVisible = !!stage.querySelector('[data-word-v3-presence="agent-overlay"]');
    const accepted = session.getChunk(firstId).nodes.get(first.nodeId).text.includes("建议") && session.getChunk(firstId).nodes.get(first.nodeId).text.includes("整支采纳"), rejected = !session.getChunk(firstId).nodes.get(first.nodeId).text.includes("拒绝"), concurrentHuman = second.nodeId === first.nodeId || session.getChunk(firstId).nodes.get(second.nodeId).text === "人" + humanBefore;
    if (second.nodeId !== first.nodeId) focus(second.nodeId, 0);
    const protectedParagraph = stage.querySelector('[data-node-id="' + CSS.escape(second.nodeId) + '"]');
    const suggestedTable = await agent.insertTable(first.nodeId, 1, 1); await session.idle(); await editor.idle(); await editor.collaboration.acceptBranch("sug:overlay");
    const agentTableVisible = !!stage.querySelector('[data-node-id="' + CSS.escape(suggestedTable) + '"]'), agentPreservedFocus = protectedParagraph === stage.querySelector('[data-node-id="' + CSS.escape(second.nodeId) + '"]');
    const direct = createWordKernelSession({ actorId: "agent-direct", actorKind: "agent", agentRunId: "direct", collaborationMode: "direct_commit", allowDirectCommit: true, store: window.editorTestStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await direct.open();
    await direct.insertText(first.nodeId, 0, "直写"); await session.idle(); await session.insertText(first.nodeId, session.getChunk(firstId).nodes.get(first.nodeId).text.length, "人后"); await editor.idle(); await editor.collaboration.revertAgentRun("direct");
    const reverted = !session.getChunk(firstId).nodes.get(first.nodeId).text.includes("直写") && session.getChunk(firstId).nodes.get(first.nodeId).text.endsWith("人后");
    await session.undo(); await editor.idle(); await session.redo(); await editor.idle(); sample();
    editor.setMode("edit"); await canvas.jumpToNode(first.nodeId, firstId); focus(first.nodeId, 0); stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    const digestCalls = window.__wordV3DigestCalls, pinBeforeDispose = editor.pins.count, pages = canvas.layout.pageCount(), beforeDisposedInput = session.getChunk(firstId).nodes.get(first.nodeId).text;
    observer.disconnect(); await editor.dispose(); const disposedPins = editor.pins.count, disposedDom = document.getElementById("host").childNodes.length;
    stage.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "不得写入" }));
    stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "不得写入" }));
    await session.idle(); const disposedListeners = session.getChunk(firstId).nodes.get(first.nodeId).text === beforeDisposedInput;
    await agent.dispose(); await direct.dispose(); await session.dispose();
    const result = { source, selectAllColdPreserved, coldBodyChunksBefore: coldBeforeAll.length, coldBodyChunksAfterAll: coldAfterAll.length, coldCopyExact, coldSelectionAssetDigestCalls, selectionReadChunks: unexpectedReads, splitCommitted, mergeCommitted, nativeUndo, nativeRedo, presenceVisible, modeMaxMs: Math.max(...modes), typingMaxMs: Math.max(...typings), modePreserved, typingCommitted, activePreserved, compositionPreserved, compositionSelectionViewport, compositionCommitted, imeEmbedsRetained, allExact, clipboardExact, mountedBeforeAll, mountedAfterAll, selectionCanvasConstant, selectionBitmapBounded, shiftCrossChunk, shiftClipboardExact, shiftTextExact, targetPage, measuredPages, shiftTextLength: shiftText.length, tableWidthPersisted, rowHeightPersisted, dragReopened, widthDragMs, overlayVisible, acceptedDom, agentTableVisible, agentPreservedFocus, modeChildListMutations: modeMutations.length, reviewMaxMs: Math.max(0, ...review), reviewSamplesMs: review, modeSamplesMs: modes, typingSamplesMs: typings, ...(profile ? { reviewTrace } : {}), accepted, rejected, concurrentHuman, reverted, digestCalls, peakDom, pinBeforeDispose, disposedPins, disposedDom, disposedListeners, pages, errors, imeMethod: "Chromium composition events + native editable DOM buffer, not OS IME" };
    result.passed = selectAllColdPreserved && coldCopyExact && coldSelectionAssetDigestCalls === 0 && (source !== "synthetic-2000-pages" || coldBeforeAll.length > 4) && splitCommitted && mergeCommitted && nativeUndo && nativeRedo && presenceVisible && result.modeMaxMs < 50 && result.typingMaxMs < 50 && result.reviewMaxMs < 30 && modePreserved && typingCommitted && activePreserved && compositionPreserved && compositionSelectionViewport && compositionCommitted && imeEmbedsRetained && allExact && clipboardExact && selectionCanvasConstant && selectionBitmapBounded && mountedAfterAll <= mountedBeforeAll + 1 && shiftCrossChunk && shiftClipboardExact && shiftTextExact && (source !== "synthetic-2000-pages" || measuredPages >= 2000) && tableWidthPersisted && rowHeightPersisted && dragReopened && overlayVisible && acceptedDom && agentTableVisible && agentPreservedFocus && accepted && rejected && concurrentHuman && reverted && digestCalls === 0 && peakDom < 8000 && pinBeforeDispose >= 4 && disposedPins === 0 && disposedDom === 0 && disposedListeners && !errors.length;
    return result;
  }, { source, profile: process.env.DOFFI_WORD_V3_PROFILE === "1" });
}
async function main() {
  const path = process.env.DOFFI_STRESS_DOCX, sources = [{ name: "synthetic-2000-pages", store: await syntheticWordV3EditorStore() }];
  if (path) { const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "word-v3-editor-real", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage(new Uint8Array(await readFile(path)), store, { documentId: "word-v3-editor-real", blocksPerChunk: 20 }); sources.push({ name: basename(path), store }); }
  const results = []; let chromiumVersion;
  for (const source of sources) { const harness = await createWordV3EditorBrowser(); try { chromiumVersion = await harness.browser.version(); const result = await measureWordV3Editor(harness, source.store, source.name); results.push(result); console.log(JSON.stringify(result, null, 2)); } finally { await harness.close(); } }
  const report = { measuredAt: new Date().toISOString(), runtime: process.version, cpu: cpus()[0]?.model, chromiumVersion, realOriginalMeasured: !!path, sources: results, passed: !!path && results.every(result => result.passed) };
  const reportPath = process.env.DOFFI_WORD_V3_EDITOR_REPORT; if (reportPath) await writeFile(reportPath, JSON.stringify(report, null, 2) + "\n");
  if (!report.passed) process.exitCode = 1;
}
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) await main();
