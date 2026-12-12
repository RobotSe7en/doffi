// Real Worker and Canvas on the same 10M fixture as the official acceptance.
import assert from "node:assert/strict";
import { createWorkbookUIBrowser } from "../../../scripts/phase3-2-workbook-ui-benchmark.mjs";

const harness = await createWorkbookUIBrowser({ conditional: true, nativeVisualRules: true });
const { page } = harness;
try {
  const cold = await page.evaluate(() => window.openWorkbook());
  const cdp = await page.context().newCDPSession(page);
  const samples = [], curve = [];
  for (let start = 0; start < 120; start += 10) {
    const batch = await page.evaluate(async start => {
      const editor = window.__workbookUIEditor, session = window.workbookSession;
      const surface = editor.surface, canvas = surface.gridCanvas, results = [];
      for (let i = start; i < start + 10; i++) {
        const row = 100 + i * 104729 % 499800, point = { row, column: 0 };
        const begin = performance.now();
        await surface.scrollToCell(row, 0, "start");
        await surface.settled();
        editor.select({ from: point, to: point });
        const original = (await session.getCell("s1", row, 0)).value;
        const jumped = performance.now();
        await editor.beginEdit(row, 0);
        const input = editor.floatingEditor.element, text = "编辑" + i;
        input.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
        input.value = text;
        input.dispatchEvent(new InputEvent("input", { bubbles: true, data: text, isComposing: true, inputType: "insertCompositionText" }));
        const remote = [15,16].map((r, a) => ({
          opId: { actor: "writer" + a, seq: i + 1 }, clock: 10000 + i * 100 + a,
          chunkId: "s1.t0.0", branchId: a ? "main" : "sug:edit" + i, actorKind: "agent",
          agentRunId: "edit" + a + "-" + i,
          payload: { kind: "map-set", nodeId: r + ".0", key: "cell",
            value: { sheetId: "s1", row: r, column: 0, cell: { value: -i - r } } }
        }));
        await session.applyRemoteOps(remote);
        const reviewStart = performance.now();
        await editor.reviewBranch(remote[0].branchId, true, "writer0:" + (i+1));
        const review = performance.now() - reviewStart;
        if (document.activeElement !== input || input !== editor.floatingEditor?.element ||
            !editor.floatingEditor.isComposing || input.value !== text) throw Error("Remote edit interrupted IME at " + i);
        for (const r of [15,16]) if ((await session.getCell("s1",r,0)).value !== -i-r) throw Error("Remote value lost at " + i);
        const entered = performance.now();
        input.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: text }));
        await editor.floatingEditor.commit();
        await surface.settled();
        const edit = performance.now() - entered;
        const read = async () => (await session.getCell("s1", row, 0)).value;
        if (await read() !== text) throw Error("Missing edit");
        await session.undo();
        if (await read() !== original) throw Error("Undo changed the wrong cell");
        await session.redo();
        if (await read() !== text) throw Error("Redo mismatch");
        editor.setMode("readonly");
        editor.setMode("edit");
        await surface.settled();
        if (canvas !== surface.gridCanvas || editor.element.querySelectorAll("canvas").length !== 2 ||
            editor.element.querySelectorAll("td,[role=gridcell]").length) throw Error("Unexpected grid replacement");
        results.push({ jump: jumped-begin, review, edit, round: performance.now()-begin,
          reads: window.__workbookReads, loaded: session.loadedChunkIds.length, dom: editor.element.querySelectorAll("*").length });
      }
      return results;
    }, start);
    samples.push(...batch);
    const heap = await cdp.send("Runtime.getHeapUsage");
    curve.push({ rounds: samples.length, ...batch.at(-1), rendererHeap: heap.usedSize, backing: heap.backingStorageSize });
  }
  const stats = name => {
    const values = samples.map(sample => sample[name]).sort((a,b) => a-b);
    return { p95: values[Math.ceil(values.length*0.95)-1], max: values.at(-1) };
  };
  const final = await page.evaluate(async () => {
    const digest = await window.workbookDigest(false) + window.__workbookUIDigestCalls;
    await window.__workbookUIEditor.dispose();
    await window.workbookSession.dispose();
    return { digest, errors: window.__workbookErrors, canvases: document.querySelectorAll("canvas").length };
  });
  const report = { cold, curve, ...Object.fromEntries(["jump","review","edit","round","reads","loaded","dom"].map(k => [k,stats(k)])), final };
  console.log(JSON.stringify(report));
  assert.deepEqual([...harness.errors,...final.errors], []);
  assert.equal(final.canvases, 0);
  assert.equal(final.digest, 0);
  assert(report.dom.max < 100 && report.loaded.max < 256);
  assert(report.edit.max < 50 && report.review.max < 30);
} finally { await harness.close(); }
