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
