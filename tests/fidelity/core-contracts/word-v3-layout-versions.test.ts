import { expect, it, vi } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";

const paragraphs = Array.from({ length: 20 }, (_, i) => '<p data-node-id="p' + i + '">Paragraph ' + i + "</p>").join(
  "",
);
const changed = (previous: readonly symbol[], next: readonly symbol[]) =>
  previous.flatMap((token, i) => (token === next[i] ? [] : [i]));

it("retains all touched positions across unpainted transactions, deletion and undo without reading siblings", async () => {
  const { session, store } = await dailyWord(paragraphs, 10);
  try {
    const read = vi.spyOn(store, "readChunk");
    const versions = () => session.layoutBlockVersions(session.getChunk("s0.c0")!);
    const start = versions();
    expect(start).toHaveLength(10);
    expect(new Set(start).size).toBe(10);
    expect(Object.isFrozen(start)).toBe(true);
    await session.insertText("p7", 0, "远");
    await session.insertText("p0", 0, "近");
    const inserted = versions();
    expect(changed(start, inserted)).toEqual([0, 7]);
    await session.deleteText("p7", 0, 1);
    const removed = versions();
    expect(changed(inserted, removed)).toEqual([7]);
    expect(await session.undo()).toBe(true);
    expect(changed(removed, versions())).toEqual([7]);
    expect(read).not.toHaveBeenCalled();
  } finally {
    await session.dispose();
  }
});

it("aligns unchanged ends across marks, split, merge and history, retiring global changes and rehydration", async () => {
  const { session } = await dailyWord(paragraphs, 10);
  try {
    const versions = (id = "s0.c0") => session.layoutBlockVersions(session.getChunk(id)!);
    const start = versions();
    await session.formatText("p3", 0, 2, { bold: true });
    const formatted = versions();
    expect(changed(start, formatted)).toEqual([3]);
    await session.splitParagraph("p3", 3);
    const checkEnds = (count: number) => {
      const value = versions();
      expect(value).toHaveLength(count);
      expect(value.slice(0, 3)).toEqual(start.slice(0, 3));
      expect(value[3]).not.toBe(formatted[3]);
      expect(value.slice(-6)).toEqual(start.slice(4));
      expect(new Set(value).size).toBe(count);
    };
    checkEnds(11);
    await session.undo();
    checkEnds(10);
    await session.redo();
    checkEnds(11);
    await session.undo();
    const merged = versions();
    await session.addAnnotation(await session.createTextAnchor("p3", 0, 2), "comment");
    expect(versions()).toEqual(merged);
    await session.setWordOptions({ theme: { minorLatin: "Georgia" } });
    const global = versions();
    expect(changed(merged, global)).toHaveLength(merged.length);
    await session.setWordOptions({ trackChanges: true });
    const tracked = versions();
    await session.insertText("p5", 0, "x");
    expect(changed(tracked, versions())).toEqual([5]);
    const sibling = "s0.c1";
    await session.ensureChunksLoaded([sibling]);
    const resident = versions(sibling);
    await session.releaseReadChunks([sibling]);
    expect(session.getChunk(sibling)).toBeUndefined();
    await session.ensureChunksLoaded([sibling]);
    expect(changed(resident, versions(sibling))).toHaveLength(resident.length);
  } finally {
    await session.dispose();
  }
});
