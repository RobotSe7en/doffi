import { expect, it, vi } from "vitest";
import { createWordKernelSession, InMemorySyncRelay, setWordStyles, wordCssMarks, wordNodeHtml } from "../../../packages/core/src/index.js";
import type { WordInlineOrigin } from "../../../packages/core/src/word-v3/types.js";
import * as tables from "../../../packages/core/src/word-v3/table-presence.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";

const plain = Array.from({ length: 30 }, (_, i) => '<p data-node-id="p' + i + '">text</p>').join("");

it("reuses the resolved theme and global metadata through typing and loading cold content", async () => {
  const { session } = await dailyWord();
  try {
    await session.setWordOptions({ theme: { minorLatin: "Aptos" } });
    await session.setWordSection(session.getStyles().word.metadata.sections[0]!.sectionId, { verticalAlign: "center" });
    const styled = session.getStyles();
    await session.ensureChunksLoaded(["s0.c1", "s0.c2"]);
    const check = vi.spyOn(tables, "wordTablePresence");
    try {
      await session.insertText("p0", 0, "z");
      await session.insertText("p2", 1, "字");
      expect(check).not.toHaveBeenCalled();
      expect(session.getStyles().word.metadata).toBe(styled.word.metadata);
      expect(session.getStyles().themeCss).toBe(styled.themeCss);
    } finally { check.mockRestore(); }
  } finally { await session.dispose(); }
});

it.each([false, true])("restores original theme and style rules on a cold peer after undo (layered %s)", async layered => {
  const { session, store } = await dailyWord(undefined, 1, files => {
    const metadata = JSON.parse(new TextDecoder().decode(files.get("metadata.json")));
    metadata.word.theme = { minorLatin: "Source", colors: { accent1: "888888" } };
    files.set("metadata.json", new TextEncoder().encode(JSON.stringify(metadata)));
  });
  await session.dispose();
  const relay = new InMemorySyncRelay();
  const peer = (actorId: string) => createWordKernelSession({ actorId, store, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
  const a = peer("author"), b = peer("peer");
  await a.open();
  const settle = async () => { await a.idle(); await b.idle(); };
  try {
    if (layered) {
      await a.defineWordStyle({ styleId: "Extra", kind: "paragraph", font: { color: "#123456" } });
      await a.flush();
    }
    const initial = a.getStyles();
    expect(initial.word.themeSource).toBeUndefined();
    await a.setWordOptions({ theme: { minorLatin: "Aptos", colors: { accent1: "111111" } } });
    const first = a.getStyles();
    if (layered) await a.setWordOptions({ theme: { majorLatin: "Georgia" } });
    await a.flush();
    await b.open({ initialChunkIds: ["s0.c2"] });
    expect(b.getStyles().themeCss).toContain("Aptos");
    const changed = b.getStyles().word.themeSource?.styles.map(style => style.styleId);
    expect(changed).toContain("Normal");
    expect(changed).not.toContain("Extra");
    await b.ensureChunksLoaded(["s0.c0"]);
    if (layered) {
      await a.undo(); await settle();
      expect(b.getStyles().themeCss).toBe(first.themeCss);
    }
    await a.undo(); await settle();
    for (const editor of [a, b]) {
      expect(editor.getStyles().word.themeSource).toBeUndefined();
      expect(editor.getStyles().word.metadata.word?.theme).toEqual(initial.word.metadata.word?.theme);
      expect(editor.getStyles().word.metadata.word?.styles).toEqual(initial.word.metadata.word?.styles);
      expect(editor.getStyles().themeCss).toBe(initial.themeCss);
    }
    await a.redo(); await settle();
    expect(b.getStyles().themeCss).toBe(a.getStyles().themeCss);
    expect(b.getStyles().themeCss.match(/\/\*doffi-word-parity-theme\*\//g)).toHaveLength(1);
  } finally { await b.dispose(); await a.dispose(); }
});

it.each(["revision", "paste"])("preserves source intervals when adding ruby after a %s", async mode => {
  const { session } = await dailyWord('<p data-node-id="p0"><span data-node-id="a" style="color:red">abc</span><span data-node-id="b" style="color:blue">def</span></p>');
  try {
    const at = mode === "revision" ? 1 : 3;
    if (mode === "revision") {
      await session.setWordOptions({ trackChanges: true });
      await session.insertText("p0", at, "Z");
    } else {
      const point = { chunkId: "s0.c0", nodeId: "p0", offset: at };
      await session.pasteContent({ anchor: point, focus: point }, { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "Z", marks: { italic: true } }] }] }, { mode: "keepSource" });
    }
    await session.insertRuby("p0", at, at + 1, "zee");
    const { view, index } = session.loadedChunk("s0.c0"), node = view.nodes.get("p0")!;
    const ranges = (node.properties.origins as unknown as WordInlineOrigin[]).map(origin => index.range(origin.start, origin.end)!);
    expect(ranges.map(range => range.from)).toEqual([node.from!, ...ranges.slice(0, -1).map(range => range.to)]);
    expect(ranges.at(-1)!.to).toBe(node.to);
    const html = wordNodeHtml(node);
    expect(html).toContain('data-word-ruby-text="zee"');
    expect(html).toContain(mode === "revision" ? 'data-word-revision="insert"' : 'font-style:italic');
    await session.undo();
    expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).not.toContain("data-word-ruby-text");
    await session.redo();
    expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toBe(html);
  } finally { await session.dispose(); }
});

it("appends compared paragraphs after a final body table and keeps its last cell intact", async () => {
  const { session } = await dailyWord('<p data-node-id="p0">first</p><table data-node-id="t"><tbody><tr data-node-id="r"><td data-node-id="cell"><p data-node-id="inside">cell</p></td></tr></tbody></table>');
  try {
    await session.compareText("first\ncell\nextra\nlast");
    const view = () => session.getChunk("s0.c1")!;
    expect(view().nodes.get("cell")!.children.map(node => node.text)).toEqual(["cell"]);
    expect(view().blocks.map(node => node.text ?? node.kind)).toEqual(["table", "extra", "last"]);
    await session.undo();
    expect(view().blocks).toHaveLength(1);
  } finally { await session.dispose(); }
});

const drawing = {
  geometry: { x: 20, y: 30, width: 80, height: 50, rotation: 0, flipH: false, flipV: false },
  layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect" },
} as const;

it("edits only the owning paragraph for a loaded or cold drawing and keeps unrelated chunks cold", async () => {
  const { session, store } = await dailyWord(plain, 10);
  const id = await session.insertWordDrawing("p25", 1, drawing);
  await session.flush(); await session.dispose();
  const editor = createWordKernelSession({ store, actorId: "edit", clientOptions: { inlineFallback: true } });
  await editor.open();
  const reads = vi.spyOn(store, "readChunk");
  try {
    for (const color of ["#123456", "#654321"]) {
      const seq = editor.getVersionVector().edit ?? 0;
      await editor.updateDrawing(id, { properties: { "background-color": color } });
      expect(editor.getVersionVector().edit! - seq).toBe(1);
      expect(wordNodeHtml(editor.getChunk("s0.c2")!.nodes.get("p25")!)).toContain(color);
    }
    expect(reads.mock.calls.map(args => args[0])).toEqual(["s0.c2"]);
    await editor.undo();
    expect(wordNodeHtml(editor.getChunk("s0.c2")!.nodes.get("p25")!)).toContain("#123456");
  } finally { reads.mockRestore(); await editor.dispose(); }
});

it("clears nested drawing records and text stories without losing undo", async () => {
  const { session } = await dailyWord(plain, 10);
  try {
    const ids = [];
    for (let i = 0; i < 4; i++) ids.push(await session.insertWordDrawing("p0", i, drawing));
    let root = ids[0]!;
    await session.ensureDrawingText(root);
    for (const sibling of ids.slice(1)) root = await session.groupDrawings([root, sibling]);
    const count = () => session.getChunk("s0.c0")!.records.filter(record => record.field === "drawings").length;
    const stories = () => session.getStyles().word.metadata.word!.stories.filter(story => story.kind === "textBox").length;
    expect(count()).toBe(7); expect(stories()).toBe(1);
    await session.removeDrawing(root);
    expect(count()).toBe(0); expect(stories()).toBe(0);
    await session.undo();
    expect(count()).toBe(7); expect(stories()).toBe(1);
    await session.redo();
    expect(count()).toBe(0); expect(stories()).toBe(0);
  } finally { await session.dispose(); }
});

it("does not rebuild absent legacy XE/TA hints until a directory entry exists", async () => {
  const { session, store, plan } = await dailyWord();
  await session.dispose();
  const { tokens, themeCss, word } = plan.styles;
  const legacy = setWordStyles(tokens, themeCss, { ...word, chunks: word.chunks.map(({ hasDirectoryEntries, ...rest }) => rest) });
  await store.writeStyles(legacy.tokens, themeCss);
  const editor = createWordKernelSession({ store, actorId: "legacy", clientOptions: { inlineFallback: true } });
  await editor.open();
  try {
    const before = editor.getStyles();
    await editor.ensureChunksLoaded(["s0.c1", "s0.c2"]);
    expect(editor.getStyles()).toBe(before);
    await editor.insertField("p2", 0, 'XE "Beta"');
    expect(editor.getStyles().word.chunks[2]?.hasDirectoryEntries).toBe(true);
    await editor.undo();
    expect(editor.getStyles().word.chunks[2]?.hasDirectoryEntries).toBe(false);
  } finally { await editor.dispose(); }
});

it("only projects valid fit widths to numeric marks", () => {
  expect(wordCssMarks({ "--word-fit-text": "invalid" })).not.toHaveProperty("fitText");
  expect(wordCssMarks({ "--word-fit-text": "3junk" })).not.toHaveProperty("fitText");
  expect(wordCssMarks({ "--word-fit-text": "32px" }).fitText).toBe(24);
  expect(wordCssMarks({ "--word-fit-text": "none" }).fitText).toBeNull();
});
