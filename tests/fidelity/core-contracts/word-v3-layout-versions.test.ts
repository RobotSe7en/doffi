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

it("retires the entire source on unknown formatting, structure changes or rehydration", async () => {
  const { session } = await dailyWord(paragraphs, 10);
  try {
    const versions = (id = "s0.c0") => session.layoutBlockVersions(session.getChunk(id)!);
    const start = versions();
    await session.formatText("p0", 0, 2, { bold: true });
    const formatted = versions();
    expect(changed(start, formatted)).toHaveLength(start.length);
    await session.splitParagraph("p0", 3);
    expect(changed(formatted, versions())).toHaveLength(formatted.length);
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
