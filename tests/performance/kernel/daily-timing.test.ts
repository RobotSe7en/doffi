import { expect, it } from "vitest";
import { checkSample, coldSweep, measureInput, waitForEditor } from "../shared/timing.mjs";
import { summarize, violations } from "../shared/metrics.mjs";

it("waits for dispatch, the editor queue, UI settlement and a subsequent frame pair", async () => {
  let now = 0;
  const order: string[] = [];
  const frames = async () => {
    order.push("frames");
    now += 32;
  };
  const input = await measureInput(
    { type: "keydown", timeStamp: 0 },
    async () => {
      order.push("engine");
      now = 2100;
    },
    frames,
    () => now,
    async () => {
      await Promise.resolve();
      order.push("dispatch");
    },
    async () => {
      order.push("ui");
      now += 10;
    },
  );
  expect(order).toEqual(["frames", "dispatch", "engine", "ui", "frames"]);
  expect(input).toMatchObject({ engine: 2100, firstFeedback: 32, paint: 2142 });
  expect(violations({ errors: [], resources: {}, inputs: [input] })).toEqual([
    expect.stringContaining("2000 ms"),
  ]);
});

it("separates wheel traffic, discrete input and keyboard latency", () => {
  const sample = {
    start: 0,
    end: 100,
    frames: [17],
    tasks: [],
    events: [],
    canvas: [],
    inputs: [],
    wheels: [{ start: 15 }],
    resources: { coldBodyChunks: 1 },
  };
  expect(checkSample("W-02", sample)).toEqual([]);
  expect(checkSample("W-02", { ...sample, wheels: [] })).toHaveLength(1);
  expect(checkSample("W-03", { ...sample, resources: { coldBodyChunks: 0 } })).toHaveLength(1);
  expect(checkSample("W-08", sample)).toHaveLength(1);
  expect(summarize(sample)).toMatchObject({ wheelCount: 1, inputToPaintMs: { p95: null } });
  const key = { type: "keydown", start: 5, engine: 10, paint: 44, firstFeedback: 25 };
  expect(summarize({ ...sample, inputs: [key, { ...key, type: "pointerup", paint: 80 }] })).toMatchObject({
    keyboardToPaintMs: { p95: 44 },
    inputToPaintMs: { p95: 80 },
    drainMs: 85,
  });
});

it("permits only the terminal selection read in addition to background pagination", () => {
  const check = (
    reads: string[],
    resident: string[],
    complete = true,
    body = ["mid", "background", "end"],
  ) => {
    const selectAll = coldSweep(
      body,
      new Set(reads),
      new Set(["background"]),
      new Set(resident),
      "end",
      complete,
    );
    return checkSample("W-14", { inputs: [{}], selectAll });
  };
  expect(check(["end", "background"], ["end"])).toEqual([]);
  expect(check(["mid", "end"], [])).toHaveLength(1);
  expect(check([], ["mid"])).toHaveLength(1);
  expect(check([], [], false)).toHaveLength(1);
  expect(check([], [], true, ["end"])).toHaveLength(1);
});

it.each(["word", "excel"])("waits for pending %s commands before the editor", async (format) => {
  const order: string[] = [];
  const queue = {
    pending: 1,
    async settled() {
      order.push("command");
    },
  };
  const editor = {
    async idle() {
      order.push("idle");
    },
    async settled() {
      order.push("settled");
    },
  };
  await waitForEditor({ format, editor, wb: { registry: { queue } } });
  expect(order).toEqual(["command", format === "excel" ? "settled" : "idle"]);
});

it("uses the public Presentation workbench barrier without assuming a registry", async () => {
  let completed = false;
  const wb = {
    async settled() {
      await Promise.resolve();
      completed = true;
    },
  };
  await waitForEditor({ format: "ppt", editor: {}, wb });
  expect(completed).toBe(true);
});
