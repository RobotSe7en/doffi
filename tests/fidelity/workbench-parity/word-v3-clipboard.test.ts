import { describe, expect, it, vi } from "vitest";
import { createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot, validateWordClipboardContent, decodeChunkManifest } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import type { WordClipboardContent, ChunkPackageStore } from "@doffi/core";
import { WordV3Selection } from "../../../packages/editor/src/editors/word/selection.js";
import { wordV3ClipboardContent, wordV3ClipboardHtml } from "../../../packages/editor/src/editors/word/clipboard.js";
import * as digest from "../../../packages/core/src/document/assets.js";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
import { createWordV3EditorBrowser } from "../../performance/stress/word-editor-benchmark.mjs";
import { DetachedChunkStore } from "../../../packages/node/src/chunked/detached-store.js";
import { tinyPng } from "../shared/tiny-png.js";
async function fixture(html = '<p data-node-id="p0">prefix suffix</p><p data-node-id="p1">tail</p>') {
  const files = new Map(createWordDocumentSource({ documentId: "clipboard" })), encoder = new TextEncoder(), decoder = new TextDecoder();
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
  const metadata = JSON.parse(decoder.decode(files.get("metadata.json")!));
  metadata.word.numbering = [{ numberingId: "test-list", levels: [{ level: 0, start: 1, format: "decimal", text: "%1.", suffix: "tab", cssClass: "test-list" }] }]; files.set("metadata.json", encoder.encode(JSON.stringify(metadata)));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) {
    const linked = JSON.parse(JSON.stringify(snapshot));
    for (const op of linked.operations) if (op.payload.kind === "map-set" && op.payload.key === "origins") for (const origin of op.payload.value) for (const path of origin.path) if (path.attributes["data-node-id"] === "link") { path.tagName = "a"; path.attributes.href = "https://example.test"; }
    await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(linked), 0);
  }
  const session = createWordKernelSession({ actorId: "clipboard", store, clientOptions: { inlineFallback: true } }); await session.open(); return { session, store };
}
const range = (from = 7, to = from) => ({ anchor: { chunkId: "s0.c0", nodeId: "p0", offset: from }, focus: { chunkId: "s0.c0", nodeId: "p0", offset: to } });
const rich: WordClipboardContent = { version: 1, blocks: [
  { kind: "paragraph", runs: [{ text: "中文𠀀A", marks: { bold: true, italic: true, underline: true, color: "#123456", fontSize: "18pt", ascii: "Arial", hAnsi: "Liberation Serif", eastAsia: "FandolSong", cs: "Noto Sans", hyperlink: "https://example.test/doc" } }], properties: { "text-align": "center" } },
  { kind: "paragraph", runs: [{ text: "second", marks: { italic: true } }] },
] };
describe("Word v3 native rich clipboard", () => {
  it("pastes runs and ordered paragraphs in one undo/redo step and copies four roles without asset work", async () => {
    const { session } = await fixture();
    try {
      const before = session.getChunk("s0.c0")!.blocks.map(p => p.text), point = await session.pasteContent(range(), rich), view = session.getChunk("s0.c0")!, paragraphs = view.blocks;
      expect(paragraphs.map(p => p.text)).toEqual(["prefix 中文𠀀A", "secondsuffix", "tail"]);
      expect(paragraphs[0]!.runs!.find(r => r.text.includes("中文"))!.marks).toMatchObject(rich.blocks[0]!.kind === "paragraph" ? rich.blocks[0]!.runs[0]!.marks! : {});
      expect(point).toMatchObject({ nodeId: paragraphs[1]!.nodeId, offset: 6 });
      const selection = new WordV3Selection(session); selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 7 }, point);
      const hash = vi.spyOn(digest, "assetDigest"), asset = vi.spyOn(session, "loadAsset"), copied = wordV3ClipboardContent(session, selection)!;
      expect(copied.blocks).toHaveLength(2); expect(wordV3ClipboardHtml(copied)).toContain("data-doffi-word-v3-clipboard"); expect(hash).not.toHaveBeenCalled(); expect(asset).not.toHaveBeenCalled(); hash.mockRestore();
      await session.undo(); expect(session.getChunk("s0.c0")!.blocks.map(p => p.text)).toEqual(before);
      await session.redo(); expect(session.getChunk("s0.c0")!.blocks.map(p => p.text)).toEqual(["prefix 中文𠀀A", "secondsuffix", "tail"]);
      expect(session.getChunk("s0.c0")!.blocks[0]!.runs!.some(run => run.marks.eastAsia === "FandolSong")).toBe(true);
    } finally { await session.dispose(); }
  });
  it("creates editable table grid and image embeds atomically, reuses only authorized local assets", async () => {
    const { session } = await fixture();
    try {
      const image: WordClipboardContent = { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { bytes: tinyPng(), mimeType: "image/png", width: 24, height: 20, alt: "图" } }] }] };
      await session.pasteContent(range(), image); const refs = Object.values(session.getStyles().word.assets), ref = refs[0]!;
      await session.undo(); await session.redo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.some(r => r.embed?.kind === "img")).toBe(true);
      const beforeReplacement = session.getChunk("s0.c0")!.nodes.get("p0")!;
      await session.pasteContent(range(7, 8), { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "replaced" }] }] });
      expect(session.getChunk("s0.c0")!.nodes.get("p0")!.properties.embeds).toEqual([]); await session.undo();
      expect(session.getChunk("s0.c0")!.nodes.get("p0")!.properties.embeds).toEqual(beforeReplacement.properties.embeds);

      const table: WordClipboardContent = { version: 1, blocks: [{ kind: "table", widths: [40, 60], rows: [[{ paragraphs: [{ kind: "paragraph", runs: [{ text: "cell", marks: { bold: true } }] }] }, { paragraphs: [{ kind: "paragraph", runs: [{ image: { path: ref.path, sha256: ref.sha256, mimeType: ref.mimeType, width: 24, height: 20 } }] }] }]] }] };
      const before = session.getChunk("s0.c0")!.blocks.map(p => p.nodeId); await session.pasteContent(range(0), table);
      const inserted = session.getChunk("s0.c0")!.blocks.find(n => n.kind === "table")!; expect(inserted.properties.grid).toEqual([40, 60]); expect(inserted.children[0]!.children[0]!.children[0]!.runs![0]!.marks.bold).toBe(true);
      await session.undo(); expect(session.getChunk("s0.c0")!.blocks.map(p => p.nodeId)).toEqual(before); await session.redo(); expect(session.getChunk("s0.c0")!.blocks.some(n => n.kind === "table")).toBe(true);
      const forged: WordClipboardContent = { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { path: "assets/forged.png", sha256: ref.sha256, mimeType: "image/png", width: 1, height: 1 } }] }] };
      await expect(session.pasteContent(range(0), forged)).rejects.toThrow(/authorized/);
    } finally { await session.dispose(); }
  });
  it("handles all modes, list fallback, cross-parent ranges and explicit budget rejection", async () => {
    const { session } = await fixture();
    try {
      await session.formatText("p0", 0, 1, { color: "#ff0000" });
      await session.pasteContent(range(0), rich, { mode: "plainText" }); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.some(r => r.marks.hyperlink)).toBe(false); await session.undo();
      await session.pasteContent(range(0), rich, { mode: "mergeFormat" }); const run = session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.find(r => r.text.includes("中文"))!; expect(run.marks.bold).toBe(true); expect(run.marks.hyperlink).toBe("https://example.test/doc"); await session.undo();
      await session.pasteContent(range(0), { version: 1, blocks: [{ kind: "paragraph", numberingId: "foreign-list", level: 2, runs: [{ text: "list" }] }] }); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.attributes["data-word-numbering"]).toBeUndefined(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.properties["css:margin-left"]).toBe("54pt"); await session.undo();
      const table = await session.insertTable("p0", 1, 1), cellP = session.getChunk("s0.c0")!.nodes.get(table)!.children[0]!.children[0]!.children[0]!;
      await session.insertText(cellP.nodeId, 0, "cell"); const prior = session.getChunk("s0.c0")!;
      await session.pasteContent({ anchor: { chunkId: "s0.c0", nodeId: "p0", offset: 7 }, focus: { chunkId: "s0.c0", nodeId: cellP.nodeId, offset: 2 } }, { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "replacement" }] }] });
      expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("prefix replacement"); expect(session.getChunk("s0.c0")!.nodes.get(cellP.nodeId)!.text).toBe("ll"); await session.undo(); expect(session.getChunk("s0.c0")!.blocks).toEqual(prior.blocks);
      await expect(session.pasteContent(range(), { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "x".repeat(2000001) }] }] })).rejects.toThrow(/clipboard/i);
      await expect(session.pasteContent(range(), { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { bytes: new Uint8Array(16 * 1024 * 1024 + 1), mimeType: "image/png", width: 1, height: 1 } }] }] })).rejects.toThrow(/budget/);
      expect(() => validateWordClipboardContent({ version: 1, blocks: Array.from({ length: 10001 }, () => ({ kind: "paragraph", runs: [] })) })).toThrow(/budget/);
    } finally { await session.dispose(); }
  });
  it.each(["heading", "list"])("omits paragraph formatting when locally copying a %s at the target middle or start", async kind => {
    const { session } = await fixture();
    try {
      await session.setParagraphStyle("p0", "Heading1");
      if (kind === "list") {
        const numbering = session.getStyles().word.metadata.word!.numbering[0]!;
        await session.setListNumbering("p0", numbering.numberingId, 1);
      }
      const selection = new WordV3Selection(session); selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 1 }, { chunkId: "s0.c0", nodeId: "p0", offset: 4 });
      const copied = wordV3ClipboardContent(session, selection)!;
      expect(copied.blocks[0]).toEqual({ kind: "paragraph", runs: expect.any(Array) });
      for (const offset of [2, 0]) {
        const before = session.getChunk("s0.c0")!.nodes.get("p1")!;
        const point = { chunkId: "s0.c0", nodeId: "p1", offset };
        await session.pasteContent({ anchor: point, focus: point }, copied);
        const after = session.getChunk("s0.c0")!.nodes.get("p1")!;
        expect(after.tagName).toBe(before.tagName); expect(after.attributes).toEqual(before.attributes); expect(after.properties["css:margin-left"]).toBe(before.properties["css:margin-left"]);
        await session.undo();
      }
    } finally { await session.dispose(); }
  });
  it("keeps the host style for a whole heading pasted mid-paragraph and restores Normal tag and outline at the start", async () => {
    const { session } = await fixture();
    try {
      await session.setParagraphStyle("p0", "Heading1");
      const selection = new WordV3Selection(session); selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 13 });
      const heading = wordV3ClipboardContent(session, selection)!;
      const point = { chunkId: "s0.c0", nodeId: "p1", offset: 2 }; await session.pasteContent({ anchor: point, focus: point }, heading);
      expect(session.getChunk("s0.c0")!.nodes.get("p1")!.tagName).toBe("p"); expect(session.getChunk("s0.c0")!.nodes.get("p1")!.attributes["data-word-style"]).not.toBe("Heading1"); await session.undo();
      expect(session.readOutline().some(entry => entry.nodeId === "p0")).toBe(true);
      await session.pasteContent(range(0), { version: 1, blocks: [{ kind: "paragraph", styleId: "Normal", runs: [{ text: "normal" }] }] });
      expect(session.getChunk("s0.c0")!.nodes.get("p0")!.tagName).toBe("p"); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.attributes["data-word-style"]).toBe("Normal"); expect(session.readOutline().some(entry => entry.nodeId === "p0")).toBe(false);
      await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.tagName).toBe("h1");
    } finally { await session.dispose(); }
  });
  it("isolates every paragraph from a bold expanding cut mark using null tombstones", async () => {
    const { session, store } = await fixture();
    try {
      await session.formatText("p0", 0, 7, { bold: true });
      const writes = vi.spyOn(store, "writeChunkDelta");
      await session.pasteContent(range(), { version: 1, blocks: ["first", "second"].map(text => ({ kind: "paragraph", runs: [{ text }] })) });
      const blocks = session.getChunk("s0.c0")!.blocks;
      expect(blocks.slice(0, 2).flatMap(node => node.runs!).filter(run => /first|second/.test(run.text)).map(run => run.marks.bold)).toEqual([undefined, undefined]);
      const { decodeOpLogFrame } = await import("@doffi/core"), marks = writes.mock.calls.flatMap(call => decodeOpLogFrame(call[1])).filter(op => op.payload.kind === "mark" && op.payload.key === "bold");
      expect(marks).toHaveLength(2); expect(marks.every(op => op.payload.kind === "mark" && op.payload.value === null && op.payload.expand === "none")).toBe(true);
      await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks.bold).toBe(true);
    } finally { await session.dispose(); }
  });
  it.each(["keepSource", "mergeFormat"] as const)("isolates expanding and imported hyperlinks in %s without altering table marks", async mode => {
    const { session } = await fixture('<p data-node-id="p0"><span data-node-id="link">prefix suffix</span></p><p data-node-id="p1">tail</p>');
    try {
      await session.formatText("p0", 0, 7, { hyperlink: "https://example.test/active" });
      const content: WordClipboardContent = { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "first" }] }, { kind: "paragraph", runs: [{ text: "second" }] }, { kind: "table", rows: [[{ paragraphs: [{ kind: "paragraph", runs: [{ text: "cell", marks: { hyperlink: "https://cell.test" } }] }] }]] }] };
      await session.pasteContent(range(), content, { mode });
      const runs = session.getChunk("s0.c0")!.blocks.slice(0, 2).flatMap(node => node.runs!).filter(run => /first|second/.test(run.text));
      expect(runs).toHaveLength(2); expect(runs.every(run => !run.marks.hyperlink && !run.path.some(path => path.tagName === "a"))).toBe(true);
      const table = session.getChunk("s0.c0")!.blocks.find(node => node.kind === "table")!; expect(table.children[0]!.children[0]!.children[0]!.runs![0]!.marks.hyperlink).toBe("https://cell.test");
    } finally { await session.dispose(); }
  });
  it("keeps styles identity for text and existing assets and folds byte images before plain text authorization", async () => {
    const { session } = await fixture();
    try {
      const image: WordClipboardContent = { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { bytes: tinyPng(), mimeType: "image/png", width: 20, height: 18, alt: "plain image" } }] }] };
      const styles = session.getStyles(); await session.pasteContent(range(), image, { mode: "plainText" }); expect(session.getStyles()).toBe(styles); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toContain("plain image"); await session.undo();
      await session.pasteContent(range(), { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "text" }] }] }); expect(session.getStyles()).toBe(styles); await session.undo();
      await session.pasteContent(range(), image); const ref = Object.values(session.getStyles().word.assets)[0]!, assetStyles = session.getStyles();
      await session.pasteContent(range(), { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { path: ref.path, sha256: ref.sha256, mimeType: ref.mimeType, width: 20, height: 18 } }] }] }); expect(session.getStyles()).toBe(assetStyles);
    } finally { await session.dispose(); }
  });
  it("persists uploaded clipboard assets in a host-owned manifest without a managed index", async () => {
    const { session: original, store } = await fixture(); await original.dispose();
    const detached = new DetachedChunkStore(store); await detached.writeManifest(await store.readManifest());
    // This host authorizes media storage; DetachedChunkStore keeps its own manifest.
    const host = new Proxy(detached, { get(target, key) { if (key === "putAsset") return store.putAsset.bind(store); const value: unknown = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value; } }) as ChunkPackageStore;
    const session = createWordKernelSession({ actorId: "host-assets", store: host, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      await session.pasteContent(range(), { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { bytes: tinyPng(), mimeType: "image/png", width: 20, height: 18 } }] }] });
      const ref = Object.values(session.getStyles().word.assets)[0]!;
      expect(decodeChunkManifest(await detached.readManifest()).assetIndex[ref.sha256]).toEqual({ mimeType: "image/png", byteLength: tinyPng().length });
      await session.flush(); expect(decodeChunkManifest(await detached.readManifest()).assetIndex[ref.sha256]).toBeDefined();
    } finally { await session.dispose(); }
  });
  it("prunes deleted cross-parent image embeds and restores the complete source in one undo", async () => {
    const { session } = await fixture();
    try {
      const table = await session.insertTable("p0", 1, 1), cell = session.getChunk("s0.c0")!.nodes.get(table)!.children[0]!.children[0]!.children[0]!;
      await session.insertText(cell.nodeId, 0, "cell"); await session.insertImage(cell.nodeId, 0, tinyPng(), "image/png", { width: 20, height: 18 });
      const before = session.getChunk("s0.c0")!.blocks;
      await session.pasteContent({ anchor: { chunkId: "s0.c0", nodeId: "p0", offset: 7 }, focus: { chunkId: "s0.c0", nodeId: cell.nodeId, offset: 3 } }, { version: 1, blocks: [{ kind: "paragraph", runs: [{ text: "replacement" }] }] });
      expect(session.getChunk("s0.c0")!.nodes.get(cell.nodeId)!.properties.embeds).toEqual([]);
      await session.undo(); expect(session.getChunk("s0.c0")!.blocks).toEqual(before); await session.redo(); expect(session.getChunk("s0.c0")!.nodes.get(cell.nodeId)!.properties.embeds).toEqual([]);
    } finally { await session.dispose(); }
  });
  it("copies internal semantic HTML and pastes rich runs, tables and same-document image references losslessly", async () => {
    const { session, store } = await fixture();
    const content: WordClipboardContent = { version: 1, blocks: [...rich.blocks, { kind: "table", widths: [55], rows: [[{ paragraphs: [{ kind: "paragraph", runs: [{ text: "bold cell", marks: { bold: true } }, { image: { bytes: tinyPng(), mimeType: "image/png", width: 20, height: 18, alt: "local" } }] }] }]] }, { kind: "paragraph", runs: [{ text: "end" }] }] };
    const last = await session.pasteContent(range(0), content); await session.flush(); await session.dispose(); const harness = await createWordV3EditorBrowser();
    try {
      const result = await harness.page.evaluate(async ({ data, last }) => {
        const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "roundtrip", store: source, clientOptions: { inlineFallback: true } }); await session.open();
        const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready;
        editor.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, last);
        const copy = new DataTransfer(), assetsBefore = JSON.stringify(session.getStyles().word.assets); let reads = 0; const original = session.loadAsset; session.loadAsset = () => { reads++; throw new Error("Copy must not read media"); }; w.__wordV3DigestCalls = 0;
        editor.canvas.stage.dispatchEvent(new ClipboardEvent("copy", { clipboardData: copy, bubbles: true, cancelable: true })); const copyReads = reads, copyDigest = w.__wordV3DigestCalls, html = copy.getData("text/html"); session.loadAsset = original;
        const payload = JSON.parse(new DOMParser().parseFromString(html, "text/html").querySelector("[data-doffi-word-v3-clipboard]")!.getAttribute("data-doffi-word-v3-clipboard")!);
        const before = session.getChunk("s0.c0").blocks.map((n: any) => n.nodeId); editor.selection.set({ chunkId: "s0.c0", nodeId: "p1", offset: 0 }); await editor.paste({ html });
        const blocks = session.getChunk("s0.c0").blocks, at = blocks.findIndex((n: any) => n.nodeId === "p1"), pasted = blocks.slice(at), firstRun = pasted[0].runs.find((r: any) => r.text.includes("中文")), table = pasted.find((n: any) => n.kind === "table"), cell = table.children[0].children[0].children[0], image = cell.runs.find((r: any) => r.embed?.kind === "img");
        const preserved = firstRun.marks.ascii === "Arial" && firstRun.marks.hAnsi === "Liberation Serif" && firstRun.marks.eastAsia === "FandolSong" && firstRun.marks.cs === "Noto Sans" && firstRun.marks.hyperlink === "https://example.test/doc" && table.properties.grid[0] === 55 && cell.runs.some((r: any) => r.marks.bold) && image.embed.source.attributes.alt === "local" && assetsBefore === JSON.stringify(session.getStyles().word.assets);
        const ids = blocks.map((n: any) => n.nodeId); await editor.run(() => session.undo()); const undo = JSON.stringify(session.getChunk("s0.c0").blocks.map((n: any) => n.nodeId)) === JSON.stringify(before); await editor.run(() => session.redo()); const redo = JSON.stringify(session.getChunk("s0.c0").blocks.map((n: any) => n.nodeId)) === JSON.stringify(ids);
        const noBytes = !JSON.stringify(payload).includes('"bytes"'); await editor.dispose(); await session.dispose(); return { copyReads, copyDigest, noBytes, preserved, undo, redo };
      }, { data: await wordStoreData(store), last });
      expect(result).toEqual({ copyReads: 0, copyDigest: 0, noBytes: true, preserved: true, undo: true, redo: true });
    } finally { await harness.close(); }
  }, 120000);
  it("filters individual copied marks and dimensions while malformed external HTML remains pasteable", async () => {
    const { session, store } = await fixture();
    await session.pasteContent(range(0), { version: 1, blocks: [{ kind: "paragraph", runs: [{ image: { bytes: tinyPng(), mimeType: "image/png", width: 20, height: 18 } }] }] }); await session.flush(); await session.dispose();
    const harness = await createWordV3EditorBrowser();
    try {
      const result = await harness.page.evaluate(async data => {
        const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "clipboard-cleaning", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
        const api = w.WordEditorController, view = session.getChunk("s0.c0"), node = view.nodes.get("p0"), originalGetChunk = session.getChunk.bind(session), image = node.runs.find((run: any) => run.embed?.kind === "img");
        const marks = { ascii: "Arial", hAnsi: "Liberation Serif", eastAsia: "FandolSong", cs: "Noto Sans", color: "red;broken", hyperlink: "#bookmark" };
        const altered = { ...node, attributes: { ...node.attributes, "data-word-numbering": "foreign", "data-word-level": "99" }, runs: [{ ...node.runs.find((run: any) => !run.embed), from: 0, to: 1, text: "x", sourceMarks: marks, marks: {} }, { ...image, from: 1, to: 2, embed: { ...image.embed, source: { ...image.embed.source, attributes: { ...image.embed.source.attributes, width: "120px", height: "-20" } } } }, { ...image, from: 2, to: 3, embed: { ...image.embed, source: { ...image.embed.source, attributes: { ...image.embed.source.attributes, width: "-8", height: "120px" } } } }], text: "x\ufffc\ufffc" };
        session.getChunk = (id: string) => id === "s0.c0" ? { ...view, nodes: new Map([["p0", altered]]), blocks: [altered] } : originalGetChunk(id);
        const selection = new api.WordV3Selection(session); selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 3 });
        const copied = api.wordV3ClipboardContent(session, selection); session.getChunk = originalGetChunk;
        const htmls = ['<table></table><p>empty table</p>', '<table><tr></tr></table><p>empty row</p>', '<p><span style=\'font-family:"Semi;Colon";color:red;font-size:14pt;text-decoration-line:underline\'>safe style</span></p>', '<div data-doffi-word-v3-clipboard="{bad"><p><b>broken json</b></p></div>'];
        const cleaned: any[] = [];
        for (const html of htmls) {
          const content = api.parseWordV3Clipboard({ html }, document); cleaned.push(content);
          const point = { chunkId: "s0.c0", nodeId: "p1", offset: 0 }; await session.pasteContent({ anchor: point, focus: point }, content); await session.undo();
        }
        let invalidJson = false; try { api.parseWordV3Clipboard({ html: '<div data-doffi-word-v3-clipboard=\'{"version":3,"blocks":[]}\'><p>invalid</p></div>' }, document); } catch { invalidJson = true; }
        await session.dispose(); return { copied, cleaned, invalidJson };
      }, await wordStoreData(store));
      const block = result.copied.blocks[0]; expect(block.runs[0].marks).toEqual({ ascii: "Arial", hAnsi: "Liberation Serif", eastAsia: "FandolSong", cs: "Noto Sans" }); expect(block.runs[1].image).toMatchObject({ width: 120, height: 96 }); expect(block.runs[2].image).toMatchObject({ width: 96, height: 120 }); expect(block.level).toBe(8);
      expect(result.cleaned.map(content => content.blocks.map((block: any) => block.kind))).toEqual([["paragraph"], ["paragraph"], ["paragraph"], ["paragraph"]]);
      expect(result.cleaned[2].blocks[0].runs[0].marks).toMatchObject({ color: "red", fontSize: "14pt", underline: true }); expect(result.cleaned[2].blocks[0].runs[0].marks.ascii).toBeUndefined(); expect(result.invalidJson).toBe(true);
    } finally { await harness.close(); }
  }, 120000);
  it("sanitizes external HTML and native events, supports multiline host paste and rejects readonly cut/paste", async () => {
    const { session, store } = await fixture(); await session.dispose(); const harness = await createWordV3EditorBrowser();
    try {
      const result = await harness.page.evaluate(async data => {
        const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "paste-browser", store: source, clientOptions: { inlineFallback: true } }); await session.open();
        const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
        const point = { chunkId: "s0.c0", nodeId: "p0", offset: 0 }; editor.selection.set(point); await editor.paste({ html: '<script>window.evil=1</script><style>p{display:none}</style><p onclick="evil()"><b style="color:red;font-family:Arial">safe</b><a href="javascript:evil()">link</a><a href="https://example.test">ok</a><img src="https://evil.test/a.png"><iframe src="https://evil.test"></iframe>\u0000\ud800</p>' });
        const node = session.getChunk("s0.c0").nodes.get("p0"), sanitized = node.text.startsWith("safelinkok") && !node.text.includes("evil") && !node.text.includes("\ud800") && node.runs.some((r: any) => r.marks.bold) && !node.runs.some((r: any) => r.marks.hyperlink?.startsWith("javascript:")) && !node.runs.some((r: any) => r.embed);
        await editor.run(() => session.undo()); editor.selection.set(point); await editor.paste("line1\r\nline2\nline3"); const multiline = session.getChunk("s0.c0").blocks.slice(0, 3).map((p: any) => p.text).join("|") === "line1|line2|line3prefix suffix";
        await editor.run(() => session.undo()); editor.selection.set(point); const transfer = new DataTransfer(); transfer.setData("text/plain", "native\nnext"); const event = new ClipboardEvent("paste", { clipboardData: transfer, bubbles: true, cancelable: true }); editor.canvas.stage.dispatchEvent(event); const prevented = event.defaultPrevented; await editor.idle();
        const native = session.getChunk("s0.c0").blocks[0].text === "native"; editor.canvas.stage.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertFromPaste", data: "DUPLICATE", bubbles: true, cancelable: true })); await editor.idle(); const once = !session.getChunk("s0.c0").blocks.some((p: any) => p.text?.includes("DUPLICATE"));
        editor.setMode("readonly"); let readonly = false; try { await editor.paste("forbidden"); } catch { readonly = true; }
        const cut = new ClipboardEvent("cut", { clipboardData: new DataTransfer(), bubbles: true, cancelable: true }); editor.canvas.stage.dispatchEvent(cut); const readonlyCut = cut.defaultPrevented;
        await editor.dispose(); await session.dispose(); return { sanitized, multiline, prevented, native, once, readonly, readonlyCut, errors };
      }, await wordStoreData(store));
      expect(result).toEqual({ sanitized: true, multiline: true, prevented: true, native: true, once: true, readonly: true, readonlyCut: true, errors: [] });
    } finally { await harness.close(); }
  }, 120000);
});

it("carries all daily advanced marks and source style/numbering definitions in internal v2 clipboard",async()=>{const{session}=await fixture();try{await session.defineWordStyle({styleId:"ClipboardDaily",name:"Clipboard daily",kind:"paragraph",basedOn:"Normal",font:{color:"#123456"}});await session.setParagraphStyle("p0","ClipboardDaily");await session.defineWordNumbering({numberingId:"clipboard-list",preset:"lowerLetter"});await session.setListNumbering("p0","clipboard-list",2);await session.formatText("p0",0,2,{dstrike:true,underlineStyle:"wave",charScale:125,charPosition:-5,vanish:true,langEastAsia:"zh-CN",openTypeStylisticSet:"20"});const selection=new WordV3Selection(session);selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0},{chunkId:"s0.c0",nodeId:"p0",offset:13});const content=wordV3ClipboardContent(session,selection)!;expect(content.version).toBe(2);expect(content.styles?.some(s=>s.styleId==="ClipboardDaily")).toBe(true);expect(content.numbering?.some(n=>n.numberingId==="clipboard-list")).toBe(true);const point={chunkId:"s0.c0",nodeId:"p1",offset:0};await session.pasteContent({anchor:point,focus:point},content);expect(session.getChunk("s0.c0")!.nodes.get("p1")!.runs?.[0]?.marks).toMatchObject({dstrike:true,underlineStyle:"wave",charScale:125,charPosition:-5,vanish:true,langEastAsia:"zh-CN",openTypeStylisticSet:"20"});await session.undo();expect(session.getChunk("s0.c0")!.nodes.get("p1")!.text).toBe("tail");}finally{await session.dispose();}});

it("copies character style definitions, advanced run values, tab stops and paragraph mark formatting through v2", async () => {
  const source = await fixture(), target = await fixture('<p data-node-id="p0">target</p>');
  try {
    await source.session.defineWordStyle({ styleId: "ClipboardCharacter", kind: "character", font: { "font-weight": "bold", color: "#123456", "--word-run-native-w": "120" } });
    await source.session.applyStyle("p0", "ClipboardCharacter", { ranges: [{ target: "p0", from: 0, to: 6 }] });
    await source.session.setParagraphTabStops("p0", { defaultInterval: 48, stops: [{ position: 96, alignment: "decimal", leader: "dot" }] });
    await source.session.formatParagraphMark("p0", { fontSize: 24, italic: true });
    const selection = new WordV3Selection(source.session), p = source.session.getChunk("s0.c0")!.nodes.get("p0")!; selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: p.text!.length });
    const copied = wordV3ClipboardContent(source.session, selection)!; expect(copied.styles?.some(style => style.styleId === "ClipboardCharacter")).toBe(true); const block = copied.blocks[0]!; expect(block.kind).toBe("paragraph"); if (block.kind !== "paragraph") throw new Error("paragraph expected"); expect(block.runs[0]).toMatchObject({ styleId: "ClipboardCharacter", marks: { bold: true, color: "#123456", charScale: 120 } }); expect(block.tabs).toMatchObject({ defaultInterval: 48 }); expect(block.paragraphMark).toMatchObject({ "font-size": "24pt", "font-style": "italic" });
    await target.session.defineWordStyle({ styleId: "ClipboardCharacter", kind: "character", font: { color: "#abcdef" } }); await target.session.pasteContent(range(0, 6), copied); const pasted = target.session.getChunk("s0.c0")!.nodes.get("p0")!, run = pasted.runs!.find(run => run.text.includes("prefix"))!; expect(run.marks).toMatchObject({ bold: true, color: "#123456", charScale: 120 }); const mapped = run.path.find(path => path.attributes["data-word-style"])!.attributes["data-word-style"]; expect(mapped).not.toBe("ClipboardCharacter"); expect(target.session.getStyles().word.metadata.word!.styles.some(style => style.styleId === mapped)).toBe(true); expect(target.session.getStyles().word.metadata.word!.tabs.find(tab => tab.paragraphNodeId === "p0")).toMatchObject({ defaultInterval: 48 }); expect(pasted.runs!.find(run => run.embed?.kind === "paragraph-mark")?.embed?.source.attributes.style).toContain("font-size:24pt"); await target.session.undo(); expect(target.session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("target"); expect(target.session.getStyles().word.metadata.word!.tabs).toHaveLength(0); await target.session.redo(); expect(target.session.getChunk("s0.c0")!.nodes.get("p0")!.text).toContain("prefix suffix");
  } finally { await source.session.dispose(); await target.session.dispose(); }
});


it("copies table style flags, bands and five-component conditions across documents without media reads",async()=>{
 const {session}=await fixture('<table data-node-id="t"><tbody data-node-id="tb"><tr data-node-id="r"><td data-node-id="c"><p data-node-id="p0">cell</p></td></tr></tbody></table>'),{session:target}=await fixture();
 try{await session.defineWordStyle({styleId:"ClipboardTable",kind:"table",hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3,cell:{padding:"4pt"},row:{"--word-row-repeat-header":"1"},conditions:[{region:"firstRow",paragraph:{"margin-top":"2pt"},font:{color:"#123456"},table:{border:"1pt solid #000000"},cell:{"background-color":"#ddeeff"},row:{"break-inside":"avoid"}}]});await session.applyStyle("t","ClipboardTable");const selection=new WordV3Selection(session);selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0},{chunkId:"s0.c0",nodeId:"p0",offset:4});const asset=vi.spyOn(session,"loadAsset"),content=wordV3ClipboardContent(session,selection)!;validateWordClipboardContent(content);const style=content.styles!.find(s=>s.styleId==="ClipboardTable")!;expect(style).toMatchObject({hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3,cell:{"padding-left":"4pt"},row:{"--word-row-repeat-header":"1"}});for(const role of ["paragraph","font","table","cell","row"]as const)expect(Object.keys(style.conditions![0]![role]??{}).length).toBeGreaterThan(0);expect(asset).not.toHaveBeenCalled();await target.pasteContent(range(0),content);expect(target.getStyles().word.metadata.word!.styles.find(s=>s.styleId==="ClipboardTable")).toMatchObject({rowBandSize:2,columnBandSize:3,locked:true});await target.undo();expect(target.getStyles().word.metadata.word!.styles.some(s=>s.styleId==="ClipboardTable")).toBe(false);}finally{await session.dispose();await target.dispose();}
});

it("merges pasted complex-script size with the destination run defaults",async()=>{const{session}=await fixture();try{await session.defineWordStyle({styleId:"ComplexDefault",kind:"paragraph",font:{"--word-font-size-cs":"13pt"}});await session.applyStyle("p0","ComplexDefault");await session.pasteContent(range(0),{version:2,blocks:[{kind:"paragraph",runs:[{text:"merged",marks:{csFontSize:28,fontSize:28}}]}]},{mode:"mergeFormat"});const run=session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.find(r=>r.text.includes("merged"))!;expect(run.marks.csFontSize).toBe("13pt");}finally{await session.dispose();}});

it("W12 validates external raster HTML, native image blobs and CAS ownership before one paste transaction",async()=>{
 const {session,store}=await fixture();await session.dispose();
 const h=await createWordV3EditorBrowser();
 try{
   const result=await h.page.evaluate(async({data,png})=>{
     const w=window as any,store=await w.wordV3Store(data),s=w.wordV3.createWordKernelSession({actorId:"external-clipboard",store,clientOptions:{inlineFallback:true}});
     await s.open();
     const errors:string[]=[],e=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session:s,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts},onError:(error:unknown)=>errors.push(String(error))});
     await e.ready;
     const point={chunkId:"s0.c0",nodeId:"p0",offset:0},node=()=>s.getChunk(point.chunkId).nodes.get(point.nodeId);
     const start=node().text;
     e.selection.set(point);
     await e.paste({html:'<p>Before<img width="24" alt="diagram" src="data:image/png;base64,'+png+'">After</p>'});
     const text=node().text,source=node().runs.find((r:any)=>r.embed).embed.source.attributes;
     const sha=s.getStyles().word.assets[source.src].sha256;
     const size=(await s.loadAsset(sha)).bytes.length;
     await e.commands.undo();
     const undone=node().text===start;
     e.selection.set(point);
     const blob=new Blob([Uint8Array.from(atob(png),c=>c.charCodeAt(0))],{type:"image/png"});
     await e.paste({html:'<img src="file:///virtual/clipboard.png">',images:[blob]});
     const standalone=node().runs.find((r:any)=>r.embed).embed.source.attributes.src;
     const beforeBad=node().text;
     let rejected=false;
     try{await e.paste({html:'<p>unsafe<img src="data:image/png;base64,AAAA"></p>'});}catch{rejected=true;}
     const unchanged=node().text===beforeBad;
     await e.dispose();await s.dispose();
     return {text,source,sha,size,undone,standalone,rejected,unchanged,errors};
   },{data:await wordStoreData(store),png:Buffer.from(tinyPng()).toString("base64")});
   expect(result.text).toMatch(/^Before\ufffcAfter/);
   expect(result.source).toMatchObject({width:"24",height:"24",alt:"diagram",src:"assets/"+result.sha+".png"});
   expect(result).toMatchObject({size:tinyPng().length,undone:true,standalone:result.source.src,rejected:true,unchanged:true,errors:[]});
 }finally{await h.close();}
});
