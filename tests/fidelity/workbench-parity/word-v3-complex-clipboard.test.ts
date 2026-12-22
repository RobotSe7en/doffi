import { expect, it, vi } from "vitest";
import {
  createWordKernelSession,
  validateWordClipboardContent,
  wordNativeText,
  type WordClipboardContent,
} from "@doffi/core";
import { exportChunkedPackageToDocx } from "@doffi/office";
import { dailyWord as dailyFixture } from "../shared/word-v3-parity-fixture.js";
import { WordV3Selection } from "../../../packages/editor/src/editors/word/selection.js";
import { wordV3ClipboardContent, wordV3ClipboardHtml } from "../../../packages/editor/src/editors/word/clipboard.js";
import { strFromU8, unzipSync } from "../macos-1to1/word-zip.js";
import { tinyPng } from "../shared/tiny-png.js";

async function dailyWord() {
  const fixture = await dailyFixture();
  const store = fixture.store;
  await fixture.session.dispose();
  const session = createWordKernelSession({ actorId: "rich-copy", store, clientOptions: { inlineFallback: true } });
  await session.open();
  return { session, store };
}

const geometry = { x: 8, y: 16, width: 80, height: 40, flipH: false, flipV: false, rotation: 0 };
const layout = { mode: "floating", wrap: "square", horizontal: "page", vertical: "page" } as const;
const drawing = { geometry, layout, object: { kind: "shape" as const, preset: "rect" as const, text: "矩形" } };
const point = { chunkId: "s0.c0", nodeId: "p0", offset: 1 },
  range = { anchor: point, focus: point };
it("copies fields, notes, shapes and replies into one undoable destination without reading cold paragraphs", async () => {
  const source = await dailyWord(),
    target = await dailyWord();
  try {
    const s = source.session,
      t = target.session;
    const marker = await s.insertNote("p0", 2, "footnote", "脚注");
    await s.insertNote("p0", 3, "endnote", "尾注");
    await s.insertField("p0", 4, "PAGE", "3");
    await s.insertWordDrawing("p0", 5, drawing);
    const anchor = await s.createTextAnchor("p0", 0, 2),
      comment = await s.addAnnotation(anchor, "批注");
    await s.addAnnotation(anchor, "回复", { replyTo: comment });
    await s.resolveAnnotation(comment);
    const selection = new WordV3Selection(s);
    selection.set({ ...point, offset: 0 }, { ...point, offset: 6 });
    const reads = vi.spyOn(source.store, "readChunk"),
      assets = vi.spyOn(s, "loadAsset");
    const copied = wordV3ClipboardContent(s, selection)!;
    const p = copied.blocks[0]!;
    if (p.kind !== "paragraph") throw Error("No clipboard paragraph.");
    expect(p.comments).toEqual([{ body: "批注", replies: ["回复"], resolved: true, from: 0, to: 2 }]);
    expect(p.runs.filter((r) => r.note).map((r) => r.note)).toEqual([
      { kind: "footnote", text: "脚注" },
      { kind: "endnote", text: "尾注" },
    ]);
    expect(p.runs.find((r) => r.field)?.field).toEqual({ instruction: "PAGE", result: "3" });
    expect(p.runs.find((r) => r.drawing)?.drawing).toMatchObject(drawing);
    const html = wordV3ClipboardHtml(copied);
    expect(html).not.toContain(marker.noteId);
    expect(html).not.toContain(comment);
    expect(reads).not.toHaveBeenCalled();
    expect(assets).not.toHaveBeenCalled();
    const before = (await t.readParagraph("p0")).text!;
    const position = await t.pasteContent(range, copied);
    expect(position.offset).toBe(7);
    expect(t.getNotes().map((n) => n.kind)).toEqual(["footnote", "endnote"]);
    expect((await t.readNote(t.getNotes()[1]!.noteId)).text).toBe("尾注");
    expect(t.getAnnotations()).toHaveLength(2);
    expect(t.getAnnotations().find((a) => !a.replyTo)).toMatchObject({ status: "resolved", range: { from: 1, to: 3 } });
    expect(t.getDrawings()).toMatchObject([{ kind: "shape", layout, geometry }]);
    expect(wordNativeText(await t.readParagraph("p0"))).toContain("3");
    expect(t.loadedChunkIds).not.toContain("s0.c2");
    await t.undo();
    expect((await t.readParagraph("p0")).text).toBe(before);
    expect(t.getNotes()).toHaveLength(0);
    expect(t.getAnnotations()).toHaveLength(0);
    expect(t.getDrawings()).toHaveLength(0);
    await t.redo();
    await t.flush();
    const zip = unzipSync((await exportChunkedPackageToDocx(target.store)).bytes);
    const xml = strFromU8(zip["word/document.xml"]!);
    for (const needle of ["footnoteReference", "endnoteReference", "PAGE", "wp:anchor", "commentRangeStart"])
      expect(xml).toContain(needle);
    expect(strFromU8(zip["word/footnotes.xml"]!)).toContain("脚注");
    expect(strFromU8(zip["word/endnotes.xml"]!)).toContain("尾注");
    expect(strFromU8(zip["word/comments.xml"]!)).toContain("回复");
    await t.undo();
    await t.pasteContent(range, copied, { mode: "plainText" });
    expect((await t.readParagraph("p0")).text).toContain("ab脚注尾注3矩形");
    expect(t.getNotes()).toHaveLength(0);
    expect(t.getDrawings()).toHaveLength(0);
    expect(t.getAnnotations()).toHaveLength(0);
  } finally {
    await source.session.dispose();
    await target.session.dispose();
  }
});

it("keeps floating image geometry through merge-format using the source authorization and rejects hostile fields and broken UTF-16 ranges", async () => {
  const { session } = await dailyWord();
  try {
    const clipboard = (runs: unknown[], comments: unknown[] = []) => ({
      version: 2,
      blocks: [{ kind: "paragraph", runs, comments }],
    });
    for (const invalid of [
      clipboard([{ field: { instruction: "INCLUDETEXT external", result: "1" } }]),
      clipboard([{ field: { instruction: "PAGE", result: "ok" }, text: "overlap" }]),
      clipboard([{ text: "😀" }], [{ from: 1, to: 2, body: "bad" }]),
      clipboard([{ note: { kind: "footnote", text: "x", storyId: "alien" } }]),
      clipboard([{ drawing: { ...drawing, object: { kind: "image", assetPath: "alien", alt: "x" } } }]),
    ])
      expect(() => validateWordClipboardContent(invalid)).toThrow();
    const image: WordClipboardContent = {
      version: 2,
      blocks: [
        {
          kind: "paragraph",
          runs: [
            {
              image: { bytes: tinyPng(), mimeType: "image/png", width: 40, height: 24 },
              imagePlacement: { geometry, layout },
            },
          ],
        },
      ],
    };
    await session.pasteContent(range, image);
    const selection = new WordV3Selection(session);
    selection.set(point, { ...point, offset: 2 });
    const copied = wordV3ClipboardContent(session, selection)!;
    await session.pasteContent(range, copied, { mode: "mergeFormat" });
    expect(session.getDrawings()).toMatchObject([
      { kind: "image", geometry, layout },
      { kind: "image", geometry, layout },
    ]);
    await session.undo();
    expect(session.getDrawings()).toHaveLength(1);
  } finally {
    await session.dispose();
  }
});
