import { expect, it } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { WordV3Find } from "../../../packages/editor/src/editors/word/find.js";

it("bounds cold find reads and rehydrates released chunks while preserving pinned and edited text", async () => {
  const { session } = await dailyWord(Array.from({length: 98}, (_,i) => `<p data-node-id="p${i}">word ${i}</p>`).join(""));
  const unpin = session.protectReadChunks(() => new Set(["s0.c10"]));
  try {
    await session.insertText("p20", 0, "EDIT ");
    const find = new WordV3Find(session);
    const all = await find.find("word", { loadColdChunks: true });
    expect(all.matches).toHaveLength(98);
    expect(session.loadedChunkIds).toEqual(expect.arrayContaining(["s0.c0", "s0.c10", "s0.c20"]));
    expect(session.loadedChunkIds.length).toBeLessThanOrEqual(19);
    expect(session.getChunk("s0.c12")).toBeUndefined();
    expect((await session.readParagraph("p12")).text).toBe("word 12");
    await session.undo();
    expect((await session.readParagraph("p20")).text).toBe("word 20");
    expect((await find.find("word", {loadColdChunks:true, maxMatches:25})).matches).toHaveLength(25);
    expect(session.loadedChunkIds.length).toBeLessThanOrEqual(20);
  } finally { unpin(); await session.dispose(); }
});
