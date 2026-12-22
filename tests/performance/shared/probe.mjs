import { measureInput, coldSweep } from "./timing.mjs";
// Browser clock only. Never put a Playwright round trip in a latency sample.
const frame = () => new Promise((resolve) => requestAnimationFrame(resolve));
export async function painted() {
  await frame();
  await frame();
}
export function installProbe(host) {
  let current, lastFrame, peak, observer;
  const pending = new Set();
  function capture(event) {
    const sample = current;
    // Chromium may dispatch an untrusted compositionend after CDP's
    // Input.insertText. Require a trusted candidate in this composition.
    if (!sample) return;
    if (event.type === "beforeinput" && event.isTrusted && event.inputType === "insertCompositionText")
      sample.candidate = true;
    if ((!event.isTrusted && !(event.type === "compositionend" && sample.candidate)) || event.isComposing)
      return;
    if (event.type === "compositionend") sample.candidate = false;
    if (event.type === "beforeinput" && event.inputType !== "insertText") return;
    // The corresponding keyup bounds the gesture even under a long task.
    if (event.type === "beforeinput" && sample.lastKey) return;
    if (event.type === "keydown") {
      if (["Control", "Meta", "Alt", "Shift", "Process", "Unidentified"].includes(event.key)) return;
      sample.lastKey = true;
    }
    if (event.type === "wheel") {
      sample.wheels.push({ start: event.timeStamp, dx: event.deltaX, dy: event.deltaY });
      return;
    }
    if (
      event.type === "keydown" &&
      sample.id === "W-14" &&
      (event.ctrlKey || event.metaKey) &&
      event.key.toLowerCase() === "a"
    ) {
      const loaded = new Set(host.session.loadedChunkIds);
      sample.selecting = host.editor.canvas.layout.chunkIds.filter((id) => !loaded.has(id));
      sample.selectionReads = new Set();
      sample.selectionBackground = new Set();
    }
    const work = measureInput(event, host.engineIdle, painted, undefined, undefined, () =>
      host.format === "excel" ? host.wb.settled() : undefined,
    )
      .then((input) => sample.inputs.push(input))
      .catch(host.error);
    pending.add(work);
    void work.finally(() => pending.delete(work));
  }
  addEventListener(
    "keyup",
    () => {
      if (current) current.lastKey = false;
    },
    true,
  );
  for (const event of ["keydown", "beforeinput", "pointerup", "compositionend", "wheel"])
    addEventListener(event, capture, true);
  const observers = ["longtask", "event"].map((type) => {
    const receive = (entries) => {
      if (!current) return;
      for (const e of entries)
        if (e.startTime >= current.start) {
          if (type === "longtask") current.tasks.push(e.duration);
          else
            current.events.push({
              type: e.name,
              start: e.startTime,
              duration: e.duration,
              interactionId: e.interactionId,
            });
        }
    };
    const obs = new PerformanceObserver((list) => receive(list.getEntries()));
    obs.observe({ type, buffered: true, durationThreshold: 16 });
    return () => receive(obs.takeRecords());
  });
  function tick(time) {
    if (!current) return;
    if (lastFrame !== undefined) current.frames.push(time - lastFrame);
    lastFrame = time;
    if (host.editor && host.format === "word" && !host.editor.canvas.stage.querySelector(".doffi-word-page"))
      current.blankFrames++;
    current.raf = requestAnimationFrame(tick);
  }
  function observeDom() {
    const roots = [document, host.editor?.canvas?.element.shadowRoot, host.editor?.stage?.root].filter(
      Boolean,
    );
    const count = () => {
      peak = Math.max(
        peak,
        roots.reduce((n, r) => n + r.querySelectorAll("*").length, 0),
      );
    };
    count();
    observer?.disconnect();
    observer = new MutationObserver(count);
    for (const root of roots) observer.observe(root, { childList: true, subtree: true });
  }
  return {
    read(id) {
      host.reads.add(id);
      current?.selectionReads?.add(id);
    },
    background(id) {
      host.background.add(id);
      current?.selectionBackground?.add(id);
    },
    endSelectAll() {
      if (!current?.selecting) throw Error("Select all keyboard event was not observed");
      const ids = host.editor.canvas.layout.chunkIds;
      const range = host.editor.selection.range;
      current.selectAll = coldSweep(
        current.selecting,
        current.selectionReads,
        current.selectionBackground,
        new Set(host.session.loadedChunkIds),
        ids.at(-1),
        range?.anchor.chunkId === ids[0] && range?.focus.chunkId === ids.at(-1),
      );
      delete current.selecting;
      delete current.selectionReads;
      delete current.selectionBackground;
    },
    begin(id) {
      const body = host.editor?.canvas?.layout.chunkIds;
      const resident = new Set(host.session?.loadedChunkIds);
      const coldBody = body?.filter((key) => !resident.has(key)) ?? [];
      lastFrame = undefined;
      peak = 0;
      host.reads.clear();
      host.background.clear();
      current = {
        id,
        coldBody,
        start: performance.now(),
        digest: window.dailyDigests ?? 0,
        frames: [],
        inputs: [],
        wheels: [],
        tasks: [],
        events: [],
        canvas: [],
        blankFrames: 0,
      };
      observeDom();
      current.raf = requestAnimationFrame(tick);
    },
    abort() {
      if (current) cancelAnimationFrame(current.raf);
      current = undefined;
      observer?.disconnect();
    },
    observeDom,
    paint(info) {
      current?.canvas.push(info.durationMs);
    },
    async finish(cold) {
      await host.idle();
      await Promise.all(pending);
      await painted();
      observers.forEach((drain) => drain());
      const sample = current;
      sample.end = performance.now();
      sample.inputs.sort((a, b) => a.start - b.start);
      current = undefined;
      cancelAnimationFrame(sample.raf);
      observer.disconnect();
      const { raf, lastKey, digest, id, coldBody, ...raw } = sample;
      const calls = (window.dailyDigests ?? 0) - digest;
      return {
        ...raw,
        errors: host.errors.splice(0),
        rebuilt: !host.sameSurface(),
        loadedAll:
          !cold &&
          ((host.chunkCount > 10 && host.reads.size >= host.chunkCount) ||
            (!["W-03", "W-19"].includes(id) &&
              coldBody.length > 0 &&
              coldBody.every((key) => host.reads.has(key) && !host.background.has(key)))),
        resources: {
          peakDom: peak,
          hotAssetDigestCalls: cold ? 0 : calls,
          importDigestCalls: cold ? calls : 0,
          coldBodyReads: coldBody.filter((key) => host.reads.has(key)).length,
          backgroundBodyReads: coldBody.filter((key) => host.reads.has(key) && host.background.has(key))
            .length,
          coldBodyChunks: coldBody.length,
          chunksRead: host.reads.size,
          totalChunks: host.chunkCount,
        },
      };
    },
  };
}
