import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createPresentationKernelSession, InMemoryChunkStore } from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../src/pptx-chunk-codec.js";

// Microsoft PowerPoint 16.114.1 observations, 2026-11-25, 0c96afe3.
// Only the independent public source is used; no V1 model/session is loaded.
const original = async () => new Uint8Array(await readFile(new URL("../../../examples/pptx/01-rich-text.pptx", import.meta.url)));
const empty = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
async function session(bytes: Uint8Array) {
  const store = empty();
  await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt" });
  const kernel = createPresentationKernelSession({ store, actorId: "mac-parity", clientOptions: { inlineFallback: true } });
  await kernel.open();
  return { store, kernel };
}

describe("macOS PowerPoint parity through the current v3 Kernel and codec", () => {
  it.each(["10-notes", "13-multi-slide"])("gives the notes master an independent theme part across two exports of %s", async name => {
    let bytes: Uint8Array = await readFile(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url));
    for (let pass = 0; pass < 2; pass++) {
      const store = empty();
      await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt" });
      bytes = (await exportChunkedPackageToPptx(store, { verifyReopen: true })).bytes;
      const parts = unzipSync(bytes);
      const theme = (path: string) => strFromU8(parts[path]!).match(/Target="\.\.\/(theme\/theme\d+\.xml)"/)?.[1];
      const slide = theme("ppt/slideMasters/_rels/slideMaster1.xml.rels");
      const notes = theme("ppt/notesMasters/_rels/notesMaster1.xml.rels");
      expect(slide).toBeDefined();
      expect(notes).toBeDefined();
      expect(notes).not.toBe(slide);
      expect(Object.keys(parts).filter(key => /^ppt\/theme\/theme\d+\.xml$/.test(key))).toHaveLength(2);
      expect(strFromU8(parts["ppt/" + notes]!)).toBe(strFromU8(parts["ppt/" + slide]!));
      expect(parts["ppt/notesSlides/notesSlide1.xml"]).toBeDefined();
    }
  });
  it.each([0, 7, 9999])("MAC-PPT-NUM preserves firstSlideNum=%i across live editing, undo and two native reopens", async first => {
    const parts = unzipSync(await original());
    parts["ppt/presentation.xml"] = strToU8(strFromU8(parts["ppt/presentation.xml"]!).replace("<p:presentation ", `<p:presentation firstSlideNum="${first}" `));
    let bytes: Uint8Array = zipSync(parts);
    for (let pass = 0; pass < 2; pass++) {
      const { store, kernel } = await session(bytes);
      try {
        expect(kernel.getStyles().presentation.metadata.presentation.firstSlideNumber).toBe(first);
        const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
        await kernel.insertText(target, 0, "编辑𠀀");
        expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe("编辑𠀀" + before);
        await kernel.undo();
        expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
        expect(kernel.canUndo).toBe(false);
        await kernel.redo();
        await kernel.flush();
        bytes = (await exportChunkedPackageToPptx(store)).bytes;
        expect(strFromU8(unzipSync(bytes)["ppt/presentation.xml"]!)).toContain(`firstSlideNum="${first}"`);
      } finally { await kernel.dispose(); }
    }
  });

  it.each([-1, 10000, 1.5])("MAC-PPT-NUM rejects the original invalid firstSlideNum=%i before accepting a package", async first => {
    const parts = unzipSync(await original());
    parts["ppt/presentation.xml"] = strToU8(strFromU8(parts["ppt/presentation.xml"]!).replace("<p:presentation ", `<p:presentation firstSlideNum="${first}" `));
    await expect(importPptxToChunkedPackage(zipSync(parts), empty(), { documentId: "mac-ppt" })).rejects.toMatchObject({ code: "InvalidDocument" });
  });

  it("MAC-PPT-FONT preserves an out-of-order East Asian font as inactive and exports only the effective cascade", async () => {
    const parts = unzipSync(await original()), path = "ppt/slides/slide1.xml";
    const xml = strFromU8(parts[path]!);
    expect(xml).toContain('<a:ea typeface="Noto Sans CJK SC"/><a:cs typeface="Liberation Sans"/>');
    parts[path] = strToU8(xml.replace('<a:ea typeface="Noto Sans CJK SC"/><a:cs typeface="Liberation Sans"/>', '<a:cs typeface="Liberation Sans"/><a:ea typeface="Noto Serif CJK SC"/>'));
    const { store, kernel } = await session(zipSync(parts));
    try {
      const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, ignored = [...view.nodes.values()].find(node => node.attributes.style?.includes("--office-ignored-font-east-asia"));
      expect(ignored).toBeDefined();
      expect(ignored!.attributes.style).toContain('--office-ignored-font-east-asia:"Noto Serif CJK SC"');
      expect(ignored!.attributes.style).not.toMatch(/(?:^|;)--office-font-east-asia:/);
      const object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
      await kernel.insertText(target, 0, "原生字体 ");
      await kernel.flush();
      const output = (await exportChunkedPackageToPptx(store)).bytes;
      expect(strFromU8(unzipSync(output)[path]!)).not.toContain('typeface="Noto Serif CJK SC"');
      const again = await session(output);
      try { const slide = again.kernel.getSlide(again.kernel.loadedChunkIds[0]!)!; expect(slide.nodes.get(slide.objects.find(o => o.kind === "text")!.nodeId)!.text).toBe("原生字体 " + before); }
      finally { await again.kernel.dispose(); }
      await kernel.undo();
      expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
    } finally { await kernel.dispose(); }
  });

  it("MAC-PPT-CSS accepts repeated native formatting under the original CSS budget and preserves live edits on native reopen", async () => {
    const parts = unzipSync(await original()), path = "ppt/slides/slide1.xml", xml = strFromU8(parts[path]!), run = xml.match(/<a:r>[\s\S]*?<\/a:r>/)![0];
    parts[path] = strToU8(xml.replace(run, run.repeat(6000)));
    const bytes = zipSync(parts), untouched = bytes.slice(), { store, kernel } = await session(bytes);
    try {
      const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
      expect(before).toContain("中文与 Latin 😀，".repeat(6000));
      expect(bytes).toEqual(untouched);
      await kernel.insertText(target, 0, "新增");
      await kernel.flush();
      const again = await session((await exportChunkedPackageToPptx(store)).bytes);
      try { const slide = again.kernel.getSlide(again.kernel.loadedChunkIds[0]!)!; expect(slide.nodes.get(slide.objects.find(o => o.kind === "text")!.nodeId)!.text).toBe("新增" + before); }
      finally { await again.kernel.dispose(); }
      await kernel.undo();
      expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
      expect(kernel.canUndo).toBe(false);
      await expect(importPptxToChunkedPackage(bytes, empty(), { documentId: "mac-ppt", limits: { maxCssNodes: 6000 } })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    } finally { await kernel.dispose(); }
  });
});
