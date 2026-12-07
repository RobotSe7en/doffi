import { describe, expect, it, vi } from "vitest";
import { createWordDocument, openDocument, createWordChunkPlan, createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot, validateWordClipboardContent } from "@doffi/core";
import type { WordClipboardContent } from "@doffi/core";
import { WordV3Selection } from "../src/word-v3/selection.js";
import { wordV3ClipboardContent, wordV3ClipboardHtml } from "../src/word-v3/clipboard.js";
import * as digest from "../../core/src/document/assets.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { createWordV3EditorBrowser } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import { tinyPng } from "../../../tests/tiny-png.js";
async function fixture() {
  const files = new Map(createWordDocument({ documentId: "clipboard" })), encoder = new TextEncoder(), decoder = new TextDecoder();
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="p0">prefix suffix</p><p data-node-id="p1">tail</p>')));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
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
      await session.pasteContent(range(0), rich, { mode: "mergeFormat" }); const run = session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.find(r => r.text.includes("中文"))!; expect(run.marks.bold).toBe(false); expect(run.marks.hyperlink).toBe("https://example.test/doc"); await session.undo();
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
  it("copies internal semantic HTML and pastes rich runs, tables and same-document image references losslessly", async () => {
    const { session, store } = await fixture();
    const content: WordClipboardContent = { version: 1, blocks: [...rich.blocks, { kind: "table", widths: [55], rows: [[{ paragraphs: [{ kind: "paragraph", runs: [{ text: "bold cell", marks: { bold: true } }, { image: { bytes: tinyPng(), mimeType: "image/png", width: 20, height: 18, alt: "local" } }] }] }]] }, { kind: "paragraph", runs: [{ text: "end" }] }] };
    const last = await session.pasteContent(range(0), content); await session.flush(); await session.dispose(); const harness = await createWordV3EditorBrowser();
    try {
      const result = await harness.page.evaluate(async ({ data, last }) => {
        const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "roundtrip", store: source, clientOptions: { inlineFallback: true } }); await session.open();
        const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready;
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
  it("sanitizes external HTML and native events, supports multiline host paste and rejects readonly cut/paste", async () => {
    const { session, store } = await fixture(); await session.dispose(); const harness = await createWordV3EditorBrowser();
    try {
      const result = await harness.page.evaluate(async data => {
        const w = window as unknown as Record<string, any>, source = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "paste-browser", store: source, clientOptions: { inlineFallback: true } }); await session.open();
        const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready;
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
