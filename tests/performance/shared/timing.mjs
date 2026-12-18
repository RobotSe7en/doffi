// Ribbon and dialog commands can still be preparing an edit while the
// editor itself is idle. Include their queue before reading editor state.
export async function waitForEditor({ wb, editor, format }) {
  // Presentation exposes a public facade. Its settled() already awaits
  // registry.queue, editor.idle() and projection in that order.
  if (format === "ppt") return wb.settled();
  const queue = wb.registry.queue;
  if (queue.pending) await queue.settled();
  if (format === "excel") await editor.settled();
  else await editor.idle();
}

// All four timestamps are taken inside Chromium against the same time origin.
// The first frame pair is diagnostic. Only the post-commit pair satisfies the gate.
export async function measureInput(
  event,
  engineIdle,
  painted,
  now = () => performance.now(),
  afterDispatch = () => new Promise((resolve) => setTimeout(resolve, 0)),
  settleUi,
) {
  const { type, timeStamp: start } = event;
  const elapsed = () => now() - start;
  const first = painted().then(elapsed);
  // A capture listener runs before the editor has enqueued the corresponding operation.
  await afterDispatch();
  await engineIdle();
  const engine = elapsed();
  await settleUi?.();
  await painted();
  const paint = elapsed();
  return { type, start, engine, paint, firstFeedback: await first };
}

export const scrollScenarios = new Set(["W-02", "W-03", "X-02", "X-03", "X-04", "P-04"]);

export function checkSample(id, sample, external = false) {
  const errors = [];
  if (scrollScenarios.has(id) || id.endsWith("-warmup")) {
    if (!sample.wheels.length || !sample.frames.length) errors.push("Missing scroll events or frames");
  } else if (!sample.inputs.length) errors.push("No measured input");
  if (!external && ["W-02", "W-03", "W-04"].includes(id) && !sample.resources.coldBodyChunks)
    errors.push("Cold navigation started without cold body chunks");
  if (
    id === "W-14" &&
    (!sample.selectAll ||
      (!external && sample.selectAll.intermediateCold < 1) ||
      sample.selectAll.unexpected.length ||
      !sample.selectAll.complete)
  )
    errors.push("Select all must execute without waking intermediate cold chunks");
  return errors;
}

// Match word-editor-benchmark.mjs: logical selection needs the final
// endpoint, but it must leave every other cold chunk untouched.
export function coldSweep(body, reads, background, resident, last, complete) {
  const foreground = body.filter((key) => reads.has(key) && !background.has(key));
  const intermediate = body.filter((id) => id !== last);
  const unexpected = intermediate.filter((id) => !background.has(id) && (reads.has(id) || resident.has(id)));
  return {
    cold: body.length,
    intermediateCold: intermediate.length,
    foregroundReads: foreground.length,
    endpointRead: foreground.includes(last),
    unexpected,
    complete,
  };
}
