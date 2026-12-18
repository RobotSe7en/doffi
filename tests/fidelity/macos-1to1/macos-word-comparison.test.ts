import { expect, it } from "vitest";
import { wordNodeHtml } from "../../../packages/core/src/index.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";

it("MAC-WORD-COMPARE refuses a stale comparison and commits its title, tracking and revisions as one reversible edit", async () => {
  const {session} = await dailyWord('<p data-node-id="p0">原文 old</p>');
  try {
    const expectedVersionVector = session.getVersionVector();
    await session.insertText("p0", 0, "当前");
    const before = wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!), metadata = session.getStyles().word.metadata, current = session.getVersionVector();
    await expect(session.compareText("对比 new", {title:"不应提交", expectedVersionVector})).rejects.toMatchObject({code:"RevisionConflict"});
    expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toBe(before);
    expect(session.getStyles().word.metadata).toEqual(metadata);
    expect(session.getVersionVector()).toEqual(current);
    expect(() => session.compareText("对比 new", {title:"x".repeat(1025)})).toThrow();
    expect(session.getVersionVector()).toEqual(current);
    await session.compareText("对比 new", {title:"原稿 vs 修改稿.docx", author:"文件比较", expectedVersionVector:current});
    expect(session.getStyles().word.metadata.title).toBe("原稿 vs 修改稿.docx");
    expect(session.getStyles().word.metadata.word?.trackChanges).toBe(true);
    expect(session.getChunk("s0.c0")!.records.some(record => record.field === "revisions")).toBe(true);
    await session.undo();
    expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toBe(before);
    expect(session.getStyles().word.metadata).toEqual(metadata);
    await session.undo();
    expect(session.canUndo).toBe(false);
    expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("原文 old");
  } finally { await session.dispose(); }
});
