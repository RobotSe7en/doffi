import { resolve } from "node:path";
import { heap, workerHeap } from "../shared/browser.mjs";
import { checkSample } from "../shared/timing.mjs";
import { position, restore, resetSurface } from "./isolation.mjs";

// A late peer must not replay the slide-creation and deletion log from P-18.
const fresh = new Set(["W-02", "W-03", "W-04", "W-14", "P-03", "P-18"]);
export async function runRounds({
  name,
  tier,
  external,
  prefix,
  total,
  coldId,
  queue,
  interactions,
  page,
  cdp,
  errors,
  a,
  tasks,
  rounds,
  runs,
  quick,
  out,
  json,
  record,
  failure,
}) {
  const memory = async () => ({
    heap: await heap(cdp),
    worker: name === "excel" ? await workerHeap(cdp) : 0,
  });
  const start = () => page.evaluate((o) => daily.start(o), { format: name, tier });
  const coldBefore = await heap(cdp);
  const cold = await start();
  const first = await memory();
  cold.errors.push(...errors.splice(0));
  Object.assign(cold.resources, {
    heapStartBytes: coldBefore,
    heapEndBytes: first.heap,
    heapDeltaBytes: first.heap - coldBefore,
    workerHeapBytes: first.worker,
  });
  if (queue.includes(coldId)) record(coldId, 0, cold);
  else for (const error of cold.errors) failure(coldId, error);
  const validateLayout = name === "word" && interactions.includes("W-04");
  const count = interactions.length ? runs : 0;
  for (let round = 0; round <= count; round++) {
    const label = name + "-" + (round || "warmup");
    console.log(label);
    const raw = !round && queue.includes(coldId) ? { [coldId]: cold } : {};
    const stats = { peakDom: 0, hotAssetDigestCalls: 0, disposals: [] };
    rounds.push(stats);
    const dispose = async () => {
      const result = await page.evaluate(() => daily.dispose());
      stats.disposals.push(result);
      if (result.canvas || result.media) failure(label, "Residual canvases or media after disposal");
      for (const error of [...result.errors, ...errors.splice(0)]) failure(label, error);
    };
    if (round) await start();
    // Cold scenarios use a separate unmeasured layout each. The original
    // store is never modified. Normal editing retains one session per round.
    const cases = interactions
      .filter((id) => fresh.has(id))
      .concat(interactions.filter((id) => !fresh.has(id)));
    if (quick && !round && count) {
      try {
        await resetSurface(a, name);
        const target = {
          word: "[data-word-v3-canvas]",
          excel: '[data-workbook-layer="interaction"]',
          ppt: ".presentation-v3-thumbnails",
        }[name];
        await page.evaluate(() => daily.probe.begin("warmup"));
        try {
          await a.wheel(page.locator(target), 6, 50, 0, 3);
        } finally {
          const warm = await page.evaluate(() => daily.probe.finish(false));
          warm.errors.push(...errors.splice(0), ...checkSample(prefix + "-warmup", warm));
          raw.warmup = warm;
          record(prefix + "-warmup", 0, warm);
        }
      } finally {
        await dispose();
        await json(resolve(out, label + ".json"), raw);
      }
      continue;
    }
    const initial = await memory();
    let remount = false;
    for (const id of cases) {
      console.log(" ", id);
      if (remount) {
        await dispose();
        await start();
        remount = false;
      }
      let measuring = false,
        sample,
        setup,
        details;
      try {
        setup = await position(a, name, id);
        const before = id === prefix + "-" + total ? initial : await memory();
        await page.evaluate((id) => daily.probe.begin(id), id);
        measuring = true;
        try {
          details = await tasks[id]();
          const alerts = await page.locator('[role="dialog"] [role="alert"]:visible').allTextContents();
          if (alerts.length) throw Error(alerts.join(" "));
        } catch (e) {
          failure(label + " " + id, e);
          remount = true;
        } finally {
          sample = await page.evaluate(() => daily.probe.finish(false));
          measuring = false;
        }
        sample.errors.push(...errors.splice(0), ...checkSample(id, sample, external));
        const end = await memory();
        Object.assign(sample.resources, {
          heapStartBytes: before.heap,
          heapEndBytes: end.heap,
          heapDeltaBytes: end.heap - before.heap,
          workerHeapBytes: end.worker,
          workerHeapDeltaBytes: end.worker - before.worker,
        });
        stats.peakDom = Math.max(stats.peakDom, sample.resources.peakDom);
        stats.hotAssetDigestCalls += sample.resources.hotAssetDigestCalls;
        raw[id] = Object.assign(sample, { setup, details });
        record(id, round, sample);
        if (sample.errors.length) remount = true;
      } catch (e) {
        failure(label + " " + id, e);
        remount = true;
      } finally {
        try {
          if (measuring) await page.evaluate(() => daily.probe.abort());
          remount ||= fresh.has(id);
          if (remount) {
            const state = await resetSurface(a, name);
            if (sample) sample.cleanup = { state, remount: true };
          } else {
            const cleanup = await restore(a, name);
            if (sample) sample.cleanup = cleanup;
          }
        } catch (e) {
          failure(label + " " + id + " reset", e);
          remount = true;
        }
      }
    }
    const last = await memory();
    Object.assign(stats, {
      heapStartBytes: initial.heap,
      heapEndBytes: last.heap,
      heapDeltaBytes: last.heap - initial.heap,
      workerHeapDeltaBytes: last.worker - initial.worker,
    });
    await dispose();
    if (validateLayout) {
      // This separate mount cannot warm up the cold navigation or select-all cases.
      await start();
      try {
        await resetSurface(a, name);
        const layout = await page.evaluate(async () => {
          const c = daily.editor.canvas;
          await c.measureAll();
          await daily.idle();
          return { pages: c.layout.pageCount(), chunks: c.layout.chunkIds.length };
        });
        Object.assign(stats, layout);
        if (tier === "ultra" && !external && (layout.pages !== 3000 || layout.chunks !== 150))
          throw Error("Unexpected Word layout " + JSON.stringify(layout));
        const targets =
          tier === "ultra" && !external
            ? [1500, 2990, 1]
            : [Math.max(1, Math.floor(layout.pages / 2)), layout.pages, 1];
        await page.evaluate(() => daily.probe.begin("W-04-exact"));
        try {
          for (const n of targets) {
            await a.input(a.label("目标页码"), n);
            await a.frames();
            await page.waitForFunction(
              (n) =>
                daily.editor.getState().pageIndex === n - 1 &&
                Number(document.querySelector('[aria-label="目标页码"]').value) === n,
              n,
            );
          }
        } finally {
          const exact = await page.evaluate(() => daily.probe.finish(false));
          exact.targets = targets;
          exact.errors.push(...errors.splice(0), ...checkSample("W-04-exact", exact));
          raw["W-04-exact"] = exact;
          stats.hotAssetDigestCalls += exact.resources.hotAssetDigestCalls;
          record("W-04-exact", round, exact);
        }
      } catch (e) {
        failure(label + " W-04-exact", e);
      } finally {
        await dispose();
      }
    }
    await json(resolve(out, label + ".json"), raw);
  }
}
