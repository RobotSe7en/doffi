import { expect, it, vi } from "vitest";
import { createWordKernelSession } from "../../../packages/core/src/index.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";

const drawing = {
  geometry: { x: 20, y: 30, width: 80, height: 50, rotation: 0, flipH: false, flipV: false },
  layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect" },
} as const;
const pages = (count: number) => Array.from({length: count}, (_,i) => `<p data-node-id="p${i}" style="break-before:page">Page ${i}</p>`).join("");

it("opens a 3000-page selection pane without reading pages and edits just the owner", async () => {
  const { session, store } = await dailyWord(pages(3000), 30);
  const left = await session.insertWordDrawing("p2999", 0, drawing);
  const right = await session.insertWordDrawing("p2999", 1, drawing);
  const group = await session.groupDrawings([left,right]);
  const other = await session.insertWordDrawing("p100", 0, drawing);
  await session.flush(); await session.dispose();
  const fresh = createWordKernelSession({ store, actorId: "reopen", clientOptions: {inlineFallback:true} });
  await fresh.open();
  const reads = vi.spyOn(store, "readChunk");
  try {
    await fresh.prepareDrawingDirectory();
    expect(fresh.getDrawingDirectory("main").map(entry => [entry.nodeId, entry.parentId]))
      .toEqual(expect.arrayContaining([[group,undefined],[left,group],[right,group],[other,undefined]]));
    expect(reads).not.toHaveBeenCalled();
    const paste = await fresh.copyDrawings([group]);
    const copy = await paste();
    await fresh.removeDrawings(copy);
    const ids = await fresh.ungroupDrawing(group);
    expect(ids).toEqual(expect.arrayContaining([left,right]));
    await fresh.removeDrawings(ids);
    await fresh.undo();
    expect(fresh.getDrawingDirectory("main").map(d => d.nodeId).sort()).toEqual([left,right,other].sort());
    expect(reads.mock.calls.map(call => call[0])).toEqual(["s0.c99"]);
    await expect(fresh.removeDrawing("absent")).rejects.toThrow();
    expect(reads.mock.calls).toHaveLength(1);
    await fresh.readDrawings();
    expect(reads.mock.calls.map(call => call[0])).toEqual(["s0.c99","s0.c3"]);
  } finally { reads.mockRestore(); await fresh.dispose(); }
}, 30000);

it("indexes an unflushed insertion without warming intervening chunks", async () => {
  const { session, store } = await dailyWord(pages(80), 4);
  const id = await session.insertWordDrawing("p79", 0, drawing);
  await session.dispose();
  const fresh = createWordKernelSession({ store, actorId: "reopen", clientOptions: {inlineFallback:true} });
  await fresh.open();
  const reads = vi.spyOn(store, "readChunk");
  try {
    await fresh.prepareDrawingDirectory();
    expect(fresh.getDrawingDirectory("main").map(entry => entry.nodeId)).toEqual([id]);
    expect(reads.mock.calls.map(call => call[0])).toEqual(["s0.c19"]);
  } finally { reads.mockRestore(); await fresh.dispose(); }
});
