// Run independently with node after building the browser and Worker bundles.
// This process never rewrites acceptance documents or changes phase4-2.
import {
  createPresentationV3Browser,
  presentationV3Fixture,
  presentationV3StoreData,
} from "../../fidelity/shared/presentation-v3-harness.mjs";
const fixture = await presentationV3Fixture(500, true),
  browser = await createPresentationV3Browser();
const errors = [];
browser.page.on("pageerror", (error) => errors.push(String(error)));
try {
  await browser.install(fixture.store);
  const data = await presentationV3StoreData(fixture.store);
  const report = await browser.page.evaluate(async (data) => {
    const p = window.presentationV3,
      relay = new p.InMemorySyncRelay();
    const reads = [[], [], []],
      faults = [],
      samples = [];
    const actors = [
      window.testStore,
      await window.presentationV3Store(data),
      await window.presentationV3Store(data),
    ].map((store, index) => {
      const read = store.readChunk.bind(store);
      store.readChunk = (id) => {
        reads[index].push(id);
        return read(id);
      };
      const actorId = ["foreground", "design", "review"][index];
      return p.createPresentationKernelSession({
        store,
        actorId,
        transport: relay.createTransport(),
        allowDirectCommit: true,
        ...(index
          ? {
              actorKind: "agent",
              agentRunId: actorId,
              allowDefinitionEdits: true,
              collaborationMode: index === 1 ? "direct_commit" : "suggestion_overlay",
            }
          : {}),
        clientOptions: { inlineFallback: true },
      });
    });
    const [human, design, review] = actors;
    const nextFrame = () => new Promise(requestAnimationFrame);
    const sync = async () => {
      await new Promise((resolve) => setTimeout(resolve, 0));
      for (const actor of actors) await actor.idle();
    };
    window.__presentationV3DigestCalls = 0;
    const start = performance.now();
    for (const actor of actors) await actor.open();
    await sync();
    const editor = p.mountPresentationV3Editor(document.getElementById("host"), human, {
      onError: (e) => faults.push(String(e)),
    });
    await editor.ready;
    await editor.stage.settled();
    await nextFrame();
    const coldOpenMs = performance.now() - start;
    const memory = () => ({
      elapsedMs: performance.now() - start,
      readCounts: reads.map((ids) => ids.length),
      distinctChunks: reads.map((ids) => new Set(ids).size),
      residentChunks: actors.map((a) => a.loadedChunkIds.length),
      mediaBytes: editor.stage.media.residentBytes,
      casBytes: human.assetCache.residentBytes,
      thumbnailBytes: editor.thumbnails.residentBytes,
      thumbnailCount: editor.thumbnails.mountedCount,
      mountedSlides: editor.stage.mountedSlideCount,
      heapBytes: performance.memory?.usedJSHeapSize ?? null,
    });
    let running = true,
      peakMediaBytes = 0,
      peakManagedBytes = 0,
      peakMountedSlides = 0;
    const frames = [];
    let last;
    const observe = (now) => {
      if (!running) return;
      if (last !== undefined) frames.push(now - last);
      last = now;
      const m = memory();
      // The media scheduler already includes the session's CAS cache.
      peakMediaBytes = Math.max(peakMediaBytes, m.mediaBytes);
      peakManagedBytes = Math.max(peakManagedBytes, m.mediaBytes + m.thumbnailBytes);
      peakMountedSlides = Math.max(peakMountedSlides, m.mountedSlides);
      requestAnimationFrame(observe);
    };
    requestAnimationFrame(observe);
    samples.push({ completed: 0, ...memory() });
    const cold = !human.getSlide("slide.449"),
      at = performance.now();
    await editor.showSlide(449);
    const coldJumpMs = performance.now() - at;
    await editor.stage.settled();
    await nextFrame();
    const visible = [...editor.thumbnails.element.querySelectorAll("[data-slide-chunk-id]")].map(
      (item) => item.dataset.slideChunkId,
    );
    const before = new Map(visible.map((id) => [id, editor.thumbnails.cache.get(id)]));
    const baseline = new Set(human.loadedChunkIds);
    const first = performance.now();
    await design.editDefinition("slide.0", {
      kind: "theme",
      themeId: "theme-default",
      colors: { accent1: "#556677" },
    });
    await design.editDefinition("slide.0", {
      kind: "placeholder",
      surface: "master",
      id: "master-default",
      type: "ftr",
      index: 17,
      x: 10,
      y: 495,
      width: 120,
      height: 30,
      text: "Review",
      visible: true,
    });
    await design.editDefinition("slide.0", {
      kind: "background",
      background: { kind: "solid", color: "#ddeecc" },
    });
    await sync();
    await nextFrame();
    await editor.thumbnails.refresh();
    await editor.stage.settled();
    const definitionsMs = performance.now() - first;
    const warmedByDefinitions = human.loadedChunkIds.filter((id) => !baseline.has(id));
    const updated = visible.filter(
      (id) => editor.thumbnails.cache.get(id) && editor.thumbnails.cache.get(id) !== before.get(id),
    );
    const activePaint = editor.stage.slide.style.backgroundColor;
    const masterVisible = editor.stage.slide.textContent.includes("Review");
    const add = performance.now();
    const newSlide = await human.addSlide();
    await sync();
    const addMs = performance.now() - add;
    const warmedByAdd = human.loadedChunkIds.filter((id) => !baseline.has(id) && id !== newSlide);
    const timings = [],
      approvalMs = [],
      targets = [449, 4, 374, 109, 0, 341, 117, 244, 317, 498, 128, 78];
    const measure = async (work) => {
      const t = performance.now();
      await work();
      return performance.now() - t;
    };
    let changes = 0,
      switches = 0,
      undone = 0,
      modeChanges = 0;
    for (let i = 0; i < 120; i++) {
      const index = targets[i % targets.length],
        chunkId = "slide." + index,
        nodeId = "shape-" + index;
      const designer =
        i % 12 === 0
          ? design.editDefinition("slide.0", {
              kind: "theme",
              themeId: "theme-default",
              colors: { accent1: i % 24 === 0 ? "#374261" : "#463752" },
            })
          : undefined;
      const other = i % 10 === 0 ? review.setNotes("slide.0", "Review " + i) : undefined;
      const switchMs = await measure(() => editor.showSlide(index));
      if (editor.stage.activeChunkId === chunkId) switches++;
      const priorX = human.getSlide(chunkId).nodes.get(nodeId).properties.x;
      const editStarted = performance.now();
      const editMs = await measure(() => human.setObjectProperties({ chunkId, nodeId }, { x: 31 + i, y: 100 }));
      await editor.stage.settled();
      await nextFrame();
      const editToFrameMs = performance.now() - editStarted;
      const undoMs = await measure(() => human.undo());
      if (human.getSlide(chunkId).nodes.get(nodeId).properties.x === priorX) undone++;
      const redoMs = await measure(() => human.redo());
      if (human.getSlide(chunkId).nodes.get(nodeId).properties.x === 31 + i) changes++;
      const modeMs = await measure(async () => {
        editor.setMode("readonly");
        const readonly = editor.element.dataset.mode === "readonly";
        editor.setMode("edit");
        if (readonly && editor.element.dataset.mode === "edit") modeChanges++;
      });
      await Promise.all([designer, other]);
      await sync();
      if (other) {
        const pending = human.getSlide("slide.0").suggestions.find((h) => h.status === "pending");
        if (!pending) throw new Error("Missing review suggestion");
        approvalMs.push(await measure(() => human.acceptHunk(pending.branchId, pending.hunkId)));
        await sync();
      }
      await editor.stage.settled();
      const feedbackMs = await measure(nextFrame);
      timings.push({ switchMs, editMs, editToFrameMs, undoMs, redoMs, modeMs, feedbackMs });
      if (i % 10 === 9) samples.push({ completed: i + 1, ...memory() });
    }
    await human.revertAgentRun("design");
    await sync();
    const reverted = !human.getStyles().backgrounds?.get("*");
    const count = actors.map((a) => a.getSlides().length);
    running = false;
    const p95 = (values) => [...values].sort((a, b) => a - b)[Math.max(0, Math.ceil(values.length * 0.95) - 1)];
    const summary = Object.fromEntries(Object.keys(timings[0]).map((k) => [k, p95(timings.map((t) => t[k]))]));
    const digestCalls = window.__presentationV3DigestCalls;
    editor.dispose();
    for (const actor of actors) await actor.dispose();
    return {
      coldOpenMs,
      cold,
      coldJumpMs,
      definitionsMs,
      warmedByDefinitions,
      visible,
      updated,
      activePaint,
      masterVisible,
      addMs,
      warmedByAdd,
      count,
      samples,
      timings,
      approvalMs,
      p95: { ...summary, approvalMs: p95(approvalMs) },
      frameP95: p95(frames),
      peakMediaBytes,
      peakManagedBytes,
      peakMountedSlides,
      digestCalls,
      changes,
      switches,
      undone,
      modeChanges,
      reverted,
      faults,
    };
  }, data);
  const checks = {
    cold: report.cold,
    coldJump: report.coldJumpMs < 16,
    media: report.peakMediaBytes < 150_000_000 && report.peakManagedBytes < 150_000_000,
    approvals: report.approvalMs.length === 12 && report.approvalMs.every((ms) => ms < 30),
    definitions: !report.warmedByDefinitions.length && !report.warmedByAdd.length,
    active: report.masterVisible && report.activePaint === "rgb(221, 238, 204)",
    thumbnails: report.visible.length > 0 && report.visible.length === report.updated.length,
    sequence: report.count.every((n) => n === 501),
    history: report.changes === 120 && report.reverted,
    longSession:
      report.switches === 120 &&
      report.undone === 120 &&
      report.modeChanges === 120 &&
      report.timings.length === 120 &&
      report.timings.every((t) => t.editToFrameMs >= t.editMs),
    memoryCurve:
      report.samples.length === 13 &&
      report.samples.every(
        (s, i) => s.completed === i * 10 && s.readCounts.length === 3 && s.residentChunks.length === 3,
      ),
    mounted: report.peakMountedSlides === 1,
    digests: report.digestCalls === 0,
    errors: !errors.length && !report.faults.length,
  };
  console.log(JSON.stringify({ ...report, errors, checks }, null, 2));
  if (!Object.values(checks).every(Boolean)) process.exitCode = 1;
} finally {
  await browser.close();
}
