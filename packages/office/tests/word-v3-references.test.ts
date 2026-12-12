import { expect, it, vi } from "vitest";
import { createWordKernelSession, InMemoryChunkStore, wordNativeText, wordNodeHtml } from "@doffi/core";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { dailyWord } from "../../core/tests/word-v3-parity-fixture.js";
import { strFromU8, unzipSync } from "../../../tests/office-parity-v3/word-zip.js";

const source = '<p data-node-id="p0">Title</p><p data-node-id="p1">Second</p><p data-node-id="p2">Last</p>';
async function reopen(bytes: Uint8Array) {
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId: "notes",
    kind: "document",
    chunkIndex: {},
    assetIndex: {},
    outline: [],
    versionVector: {},
  });
  await importDocxToChunkedPackage(bytes, store, { documentId: "notes", blocksPerChunk: 1 });
  const session = createWordKernelSession({ store, actorId: "reopen", clientOptions: { inlineFallback: true } });
  await session.open();
  return { session, store };
}
it("edits a note story and source reference once, preserves separators and native numbering with a cold owner", async () => {
  const { session, store } = await dailyWord(source, 1);
  try {
    const read = vi.spyOn(store, "readChunk");
    const end = await session.insertNote("p2", 2, "endnote", "尾注文本");
    const foot = await session.insertNote("p0", 1, "footnote", "原注");
    expect(session.getNotes().map((n) => n.noteId)).toEqual([foot.noteId, end.noteId]);
    await session.editNote(foot.noteId, "新注");
    expect((await session.readNote(foot.noteId)).text).toBe("新注");
    await session.undo();
    expect((await session.readNote(foot.noteId)).text).toBe("原注");
    await session.redo();
    expect(await session.noteReference(end.noteId)).toMatchObject({ chunkId: "s0.c2", nodeId: "p2", offset: 2 });
    await session.setNoteOptions("footnote", {
      format: "upperRoman",
      start: 3,
      restart: "eachSect",
      position: "pageBottom",
    });
    await session.setNoteOptions("endnote", { format: "lowerRoman", position: "docEnd" });
    await session.setNoteSeparator("footnote", "separator", "自定义分隔");
    await session.setNoteSeparator("footnote", "continuationSeparator");
    await expect(session.deleteText("p0", 1, 2)).rejects.toThrow();
    expect(read.mock.calls.map((c) => c[0])).toEqual(["s0.c2"]);
    await session.flush();
    const { bytes } = await exportChunkedPackageToDocx(store),
      parts = unzipSync(bytes);
    expect(strFromU8(parts["word/footnotes.xml"]!)).toContain("自定义分隔");
    expect(strFromU8(parts["word/footnotes.xml"]!)).toContain("新注");
    expect(strFromU8(parts["word/endnotes.xml"]!)).toContain("尾注文本");
    const { session: next, store: reloaded } = await reopen(bytes);
    try {
      const notes = next.getNotes();
      expect(notes.map((n) => n.kind)).toEqual(["footnote", "endnote"]);
      expect(next.getStyles().word.metadata.word?.footnoteOptions).toMatchObject({ format: "upperRoman", start: 3 });
      expect((await next.readNote(notes[0]!.noteId)).text).toContain("新注");
      await next.removeNote(notes[1]!.noteId);
      expect(next.getNotes()).toHaveLength(1);
      await next.undo();
      expect(next.getNotes()).toHaveLength(2);
      await next.redo();
      await next.flush();
      expect(
        strFromU8(unzipSync((await exportChunkedPackageToDocx(reloaded)).bytes)["word/document.xml"]!),
      ).not.toContain("<w:endnoteReference");
    } finally {
      await next.dispose();
    }
  } finally {
    await session.dispose();
  }
});

it("binds bookmark ranges, native cross-references, captions and TOC preferences without warming unrelated chunks", async () => {
  const { session, store } = await dailyWord(source, 1);
  try {
    await session.insertBookmark("p0", 1, 4, "名称");
    await session.renameBookmark("名称", "小节");
    expect(await session.bookmarkPosition("小节")).toMatchObject({ nodeId: "p0", offset: 2 });
    await session.insertCrossReference("p2", 0, "小节");
    await session.insertCrossReference("p2", 1, "小节", "PAGEREF", "4");
    expect(wordNativeText(await session.readParagraph("p2"))).toContain("itl4");
    const caption = await session.insertCaption("p2", "图", "测试");
    expect(wordNativeText(await session.readParagraph(caption))).toBe("图 1 测试");
    await session.setParagraphProperties("p0", { outlineLevel: 1 });
    const toc = await session.insertToc("p2", 2, { lastLevel: 2, leader: "line", showPageNumbers: false });
    const figure = await session.insertToc("p2", 3, { caption: "图", leader: "dashes" }, [
      { targetNodeId: caption, text: "图 1 测试", level: 1, pageLabel: "2" },
    ]);
    expect(session.loadedChunkIds).not.toContain("s0.c1");
    const html = wordNodeHtml(await session.readParagraph("p2"));
    // Native HTML strips display-only cache styles. Inspect the renderer source.
    const cached=(await session.readParagraph("p2")).runs!.find(run=>run.embed?.source.attributes["data-node-id"]===figure)!.embed!.source;
    const line=cached.children[0]!;
    const leader=line.kind==="element"&&line.children[1];
    expect(leader&&leader.kind==="element"&&leader.attributes.style).toContain("dashed currentColor");
    expect(html).toContain("Title");
    expect(session.getStyles().word.chunks.filter(c=>c.hasDirectoryFields).map(c=>c.chunkId)).toEqual(["s0.c2"]);
    await session.removeToc(toc);
    expect(wordNodeHtml(await session.readParagraph("p2"))).not.toContain('data-node-id="' + toc + '"');
    await session.undo();
    expect(wordNodeHtml(await session.readParagraph("p2"))).toContain('data-node-id="' + figure + '"');
    await session.flush();
    const bytes = (await exportChunkedPackageToDocx(store)).bytes,
      xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    for (const token of ["bookmarkStart", "bookmarkEnd", "小节", "PAGEREF", "SEQ", "TOC", "测试"])
      expect(xml).toContain(token);
    const { session: next, store: reopened } = await reopen(bytes);
    try {
      const read = vi.spyOn(reopened, "readChunk");
      await next.loadDirectoryFields();
      const docs = next.getStyles().word.chunks.filter(c=>c.hasDirectoryFields).map(c=>c.chunkId);
      expect(docs).toHaveLength(1);
      expect(read.mock.calls.map(([id]) => id)).toEqual(docs);
      const directories=next.getChunk(docs[0]!)!.records.filter(r=>r.field==="fields" && /^TOC/.test((r.value as {instruction:string}).instruction));
      expect(directories).toHaveLength(2);
      expect(next.getStyles().word.bookmarkTargets?.["小节"]).toBeTruthy();
      await next.removeBookmark("小节");
      expect(next.getStyles().word.bookmarkTargets?.["小节"]).toBeUndefined();
      await next.undo();
      expect(next.getStyles().word.bookmarkTargets?.["小节"]).toBeTruthy();
    } finally {
      await next.dispose();
    }
  } finally {
    await session.dispose();
  }
});
