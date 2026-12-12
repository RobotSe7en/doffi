import { expect, it } from "vitest";
import { createWordKernelSession, InMemoryChunkStore, wordNativeText } from "@doffi/core";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { dailyWord } from "../../core/tests/word-v3-parity-fixture.js";
import { strFromU8, unzipSync } from "../../../tests/office-parity-v3/word-zip.js";

const source = '<p data-node-id="p0">First</p><p data-node-id="p1">Middle</p><p data-node-id="p2">Last</p>';
export async function reopenPages(bytes: Uint8Array) {
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId: "reopen",
    kind: "document",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  await importDocxToChunkedPackage(bytes, store, { documentId: "reopen" });
  const session = createWordKernelSession({ store, actorId: "check", clientOptions: { inlineFallback: true } });
  await session.open();
  return session;
}

it.each(["nextPage", "continuous", "oddPage", "evenPage"] as const)(
  "inserts and removes %s boundaries in one undo step, preserving cold source and DOCX",
  async (kind) => {
    const { session, store } = await dailyWord(source, 2);
    try {
      const next = await session.insertSectionBreak("p1", 3, kind);
      expect(session.loadedChunkIds).toEqual(["s0.c0"]);
      expect(session.sectionAt(next.chunkId, next.nodeId)).toMatchObject({
        sectionId: next.sectionId,
        breakType: kind,
      });
      expect(session.sectionAt("s0.c1", "p2").sectionId).toBe(next.sectionId);
      await session.undo();
      expect(session.getStyles().word.metadata.sections).toHaveLength(1);
      expect((await session.readParagraph("p1")).text).toBe("Middle");
      await session.redo();
      await session.setWordOptions(
        { mirrorMargins: true },
        {
          sections: [
            {
              sectionId: next.sectionId,
              changes: {
                columns: { count: 2, gap: 20, widths: [180, 230], spaces: [20, 0], separator: true },
                gutter: 8,
                gutterPosition: "right",
                lineNumbers: { distance: 12, countBy: 2, start: 3, restart: "newSection" },
              },
            },
          ],
        },
      );
      await session.flush();
      const { bytes } = await exportChunkedPackageToDocx(store);
      const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
      expect(xml.match(/<w:sectPr[ >]/g)).toHaveLength(2);
      expect(xml).toContain('w:val="' + kind + '"');
      const reopened = await reopenPages(bytes);
      try {
        const shared = reopened.getStyles().word;
        expect(shared.metadata.word?.mirrorMargins).toBe(true);
        expect(shared.metadata.sections[1]).toMatchObject({
          breakType: kind,
          gutter: 8,
          columns: { count: 2, widths: [180, 230], separator: true },
          lineNumbers: { distance: 12, countBy: 2, start: 3, restart: "newSection" },
        });
        const views = await reopened.ensureChunksLoaded(shared.chunks.map((chunk) => chunk.chunkId));
        expect(views.flatMap((v) => v.blocks.map(wordNativeText)).join("")).toBe("FirstMiddleLast");
        await reopened.removeSectionBreak(shared.metadata.sections[1]!.sectionId);
        expect(reopened.getStyles().word.metadata.sections).toHaveLength(1);
        await reopened.undo();
        expect(reopened.getStyles().word.metadata.sections).toHaveLength(2);
      } finally {
        await reopened.dispose();
      }
      await session.removeSectionBreak(next.sectionId);
      expect(session.getStyles().word.metadata.sections).toHaveLength(1);
      expect((await session.readParagraph("p1")).text).toBe("Middle");
      await session.undo();
      expect(session.getStyles().word.metadata.sections).toHaveLength(2);
    } finally {
      await session.dispose();
    }
  },
);

it("round-trips column and text wrapping breaks and removes either adjacent break", async () => {
  const { session, store } = await dailyWord(source, 2);
  try {
    await session.insertWordBreak("p0", 1, "column");
    await session.insertWordBreak("p0", 3, "textWrapping");
    await session.flush();
    const xml = strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!);
    expect(xml).toContain('<w:br w:type="column"');
    expect(xml).toContain("<w:br/>");
    await session.removeWordBreak("p0", 4);
    await session.removeWordBreak("p0", 1);
    expect((await session.readParagraph("p0")).text).toBe("First");
    await session.undo();
    expect((await session.readParagraph("p0")).text).toBe("F\ufffcirst");
  } finally {
    await session.dispose();
  }
});

it("links header variants, detaches without losing text, numbers pages, and removes them across native reopen", async () => {
  const { session, store } = await dailyWord(source, 2);
  try {
    const sectionId = session.getStyles().word.metadata.sections[0]!.sectionId;
    const main = await session.insertWordStory(sectionId, "header", "default", "Main title");
    await session.insertWordStory(sectionId, "header", "first", "First page");
    await session.insertWordStory(sectionId, "header", "even", "Even page");
    const second = await session.insertSectionBreak("p1", 2, "nextPage");
    const target = { sectionId: second.sectionId, kind: "header", variant: "default" } as const;
    await session.linkWordStoryToPrevious(target, false);
    const id = session.getStyles().word.metadata.sections[1]!.headers!.default!;
    expect(id).not.toBe(main.storyId);
    const detached = session.getStyles().word.metadata.word!.stories.find((s) => s.storyId === id)!;
    expect(session.getChunk(main.chunkId)?.nodes.get(detached.rootNodeId)?.children[0]!.text).toBe("Main title");
    await session.linkWordStoryToPrevious(target, true);
    expect(session.getStyles().word.metadata.sections[1]!.headers!.default).toBe(main.storyId);
    await session.setWordSection(second.sectionId, { headerDistance: 18, footerDistance: 24 });
    await session.insertPageNumber({ ...target, kind: "footer", field: "PAGE", start: 4, format: "upperRoman" });
    await session.insertPageNumber({ ...target, kind: "footer", field: "NUMPAGES" });
    await session.flush();
    const { bytes } = await exportChunkedPackageToDocx(store);
    const files = unzipSync(bytes);
    const footer = Object.entries(files)
      .filter(([key]) => /^word\/footer.*xml$/.test(key))
      .map(([, b]) => strFromU8(b))
      .join("");
    expect(footer).toContain('w:instr="PAGE"');
    expect(footer).toContain('w:instr="NUMPAGES"');
    const reopened = await reopenPages(bytes);
    try {
      const { sections, word } = reopened.getStyles().word.metadata;
      expect(sections[1]).toMatchObject({
        differentFirstPage: true,
        headers: sections[0]!.headers,
        headerDistance: 18,
        footerDistance: 24,
        pageNumberFormat: "upperRoman",
        pageNumberStart: 4,
      });
      expect(word?.evenAndOddHeaders).toBe(true);
      expect(new Set(Object.values(sections[1]!.headers ?? {})).size).toBe(3);
      await reopened.removeWordStory({ ...target, sectionId: sections[1]!.sectionId, kind: "footer" });
      expect(reopened.getStyles().word.metadata.sections[1]!.footers?.default).toBeUndefined();
      await reopened.undo();
      expect(reopened.getStyles().word.metadata.sections[1]!.footers?.default).toBe(sections[1]!.footers!.default);
    } finally {
      await reopened.dispose();
    }
  } finally {
    await session.dispose();
  }
});
