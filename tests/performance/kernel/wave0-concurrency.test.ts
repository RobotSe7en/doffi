import { checkTiming } from "../shared/timing-budget.js";
import { expect, it } from "vitest";
import { wordStoreData } from "../../fidelity/shared/word-browser-harness.mjs";
import { createWordV3EditorBrowser, syntheticWordV3EditorStore } from "../stress/word-editor-benchmark.mjs";

it.each([2000, 3000])("Wave 0 preserves input, focus, IME and selection across two concurrent agents on a %i-page document", async pages => {
  const iterations = pages === 3000 ? 120 : 48;
  const data = await wordStoreData(await syntheticWordV3EditorStore(pages)), h = await createWordV3EditorBrowser();
  try {
    const measurement = await h.page.evaluate(async ({source, iterations}) => {
      const w = window as any, relay = new w.wordV3.InMemorySyncRelay(), errors: string[] = [];
      const create = async (actorId: string, mode?: string) => {
        const store = await w.wordV3Store(source);
        const session = w.wordV3.createWordKernelSession({ actorId, store, clientOptions: { inlineFallback: true },
          transport: relay.createTransport(), allowDirectCommit: true,
          ...(mode ? { actorKind: "agent", agentRunId: actorId, collaborationMode: mode } : {}) });
        await session.open();
        return session;
      };
      const human = await create("person"), first = await create("one", "suggestion_overlay"), second = await create("two", "direct_commit");
      const sessions = [human, first, second];
      const settle = async () => { for (let pass = 0; pass < 3; pass++) await Promise.all(sessions.map(s => s.idle())); };
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session: human, mode: "edit",
        canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) });
      await editor.ready;
      await editor.canvas.jumpToNode("p0", "s0.c0"); await editor.idle(); await settle();
      const stage = editor.canvas.stage as HTMLElement, root = stage.getRootNode() as ShadowRoot;
      const reads: string[] = [], read = human.store.readChunk.bind(human.store);
      human.store.readChunk = (id: string) => { reads.push(id); return read(id); };
      const point = { chunkId: "s0.c0", nodeId: "p0", offset: 0 };
      stage.focus(); editor.selection.set(point); editor.input.restore();
      const start = performance.now(), digests = w.__wordV3DigestCalls ?? 0;
      stage.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "甲" }));
      await editor.idle();
      const inputMs = performance.now() - start;
      stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
      const span = stage.querySelector('[data-word-source-node="p0"]')!;
      const node = document.createTreeWalker(span, NodeFilter.SHOW_TEXT).nextNode() as Text;
      node.insertData(1, "乙");
      const selection = (root as any).getSelection?.() ?? document.getSelection();
      selection.collapse(node, 2);
      await Promise.all([first.insertText("p199", 0, "建议"), second.insertText("p999", 0, "直接")]);
      await settle();
      const composing = editor.input.composing, focused = root.activeElement === stage;
      const stable = node.isConnected && selection.focusNode === node && selection.focusOffset === 2;
      const cold = !human.getChunk("s0.c9") && !human.getChunk("s0.c49");
      stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "乙" }));
      await editor.idle(); await settle();
      const hunk = first.getChunk("s0.c9").suggestions.find((entry: any) => entry.status === "pending");
      const review = performance.now();
      await human.acceptHunk("sug:one", hunk.hunkId);
      const reviewMs = performance.now() - review;
      await human.revertAgentRun("two"); await settle(); await editor.idle();
      const texts = await Promise.all(sessions.map(async s => Promise.all(["p0", "p199", "p999"].map(async id => (await s.readParagraph(id)).text))));
      const selectionAfter = editor.selection.range?.focus;
      const input: number[] = [], reviews: number[] = [], reverts: number[] = [];
      const p95 = (list: number[]) => [...list].sort((a, b) => a - b)[Math.ceil(.95 * list.length) - 1]!;
      const stats = (list: number[]) => ({ first16: p95(list.slice(0, 16)), last16: p95(list.slice(-16)), all: p95(list) });
      let peakHeapBytes = 0;
      for (let i = 0; i < iterations; i++) {
        const run = "round-" + i;
        await Promise.all([first.formatText("p199", 0, 1, { bold: !(i % 2) }), second.insertText("p999", 0, "改", { agentRunId: run })]);
        await settle();
        const suggestion = first.getChunk("s0.c9").suggestions.find((entry: any) => entry.status === "pending");
        let t = performance.now();
        await human.acceptHunk("sug:one", suggestion.hunkId);
        reviews.push(performance.now() - t);
        t = performance.now();
        await human.revertAgentRun(run);
        reverts.push(performance.now() - t);
        await settle(); await editor.idle();
        t = performance.now();
        stage.dispatchEvent(new InputEvent("beforeinput", { bubbles: true, cancelable: true, inputType: "insertText", data: "a" }));
        await editor.idle();
        input.push(performance.now() - t);
        await settle();
        peakHeapBytes = Math.max(peakHeapBytes, (performance as any).memory?.usedJSHeapSize ?? 0);
      }
      const final = await Promise.all(sessions.map(async s => [(await s.readParagraph("p0")).text, (await s.readParagraph("p999")).text]));
      const result = { final, peakHeapBytes, rounds: { input: stats(input), review: stats(reviews), revert: stats(reverts) },
        texts, errors, cold, composing, focused, stable, inputMs, reviewMs, reads, resident: human.loadedChunkIds.length,
        assetDigest: (w.__wordV3DigestCalls ?? 0) - digests, focusAfter: root.activeElement === stage,
        selectionAfter, finalSelection: editor.selection.range?.focus, heapBytes: (performance as any).memory?.usedJSHeapSize };
      await editor.dispose();
      for (const session of sessions) await session.dispose();
      return result;
    }, {source:data, iterations});
    console.log("Word collaboration Chromium", pages, measurement);
    expect(measurement).toMatchObject({ errors: [], cold: true, composing: true, focused: true, stable: true,
      focusAfter: true, selectionAfter: { nodeId: "p0", offset: 2 }, assetDigest: 0 });
    expect(measurement.texts[0]).toEqual(["甲乙中文 ABC𠀀 第 1 页", "建议中文 ABC𠀀 第 200 页", "中文 ABC𠀀 第 1000 页"]);
    expect(measurement.texts).toEqual(Array(3).fill(measurement.texts[0]));
    expect(measurement.final).toEqual(Array(3).fill(["甲乙" + "a".repeat(iterations) + "中文 ABC𠀀 第 1 页", "中文 ABC𠀀 第 1000 页"]));
    expect(measurement.finalSelection).toMatchObject({ nodeId: "p0", offset: 2 + iterations });
    const label = `Word ${pages} pages`;
    checkTiming(`${label} input rounds`, measurement.rounds.input.all, 50);
    checkTiming(`${label} last 16 inputs`, measurement.rounds.input.last16, measurement.rounds.input.first16 + 10);
    checkTiming(`${label} review rounds`, measurement.rounds.review.all, 30);
    checkTiming(`${label} revert rounds`, measurement.rounds.revert.all, 30);
    expect(new Set(measurement.reads)).toEqual(new Set(["s0.c9", "s0.c49"]));
    expect(measurement.resident).toBeLessThan(10);
    checkTiming(`${label} input`, measurement.inputMs, 50);
    checkTiming(`${label} review`, measurement.reviewMs, 30);
  } finally { await h.close(); }
});
