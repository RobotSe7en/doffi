import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot, slideNodeHtml } from "@doffi/core";
import { createPresentationSource, createPresentationChunkPlan, openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../../../packages/office/src/pptx-chunk-codec.js";
it("exports explicit underline and strike removal over retained native dotted and single-strike values", async () => {
  const plan = createPresentationChunkPlan(openDocument(createPresentationSource({ documentId: "clear-native" }), { kind: "presentation" })), store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createPresentationKernelSession({ store, actorId: "clear-native", clientOptions: { inlineFallback: true } }); await session.open();
  try {
    const chunkId = session.loadedChunkIds[0]!, nodeId = await session.insertTextBox(chunkId, "Native", { x: 10, y: 10, width: 200, height: 80 });
    await session.formatText({ chunkId, nodeId }, 0, 6, { underlineStyle: "dotted", strike: true }); await session.flush();
    const native = await exportChunkedPackageToPptx(store), original = strFromU8(unzipSync(native.bytes)["ppt/slides/slide1.xml"]!); expect(original).toContain('u="dotted"'); expect(original).toContain('strike="sngStrike"');
    const reopenedStore = new InMemoryChunkStore({ formatVersion: 2, documentId: "clear-native-reopen", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importPptxToChunkedPackage(native.bytes, reopenedStore, { documentId: "clear-native-reopen" });
    const reopened = createPresentationKernelSession({ store: reopenedStore, actorId: "clear", clientOptions: { inlineFallback: true } }); await reopened.open();
    try {
      const currentId = reopened.loadedChunkIds[0]!, view = reopened.getSlide(currentId)!, object = view.objects.find(object => object.kind === "text")!;
      await reopened.formatText({ chunkId: currentId, nodeId: object.nodeId }, 0, 6, { underline: false, strike: false }); await reopened.flush();
      const output = await exportChunkedPackageToPptx(reopenedStore), xml = strFromU8(unzipSync(output.bytes)["ppt/slides/slide1.xml"]!);
      expect(xml).toContain('u="none"'); expect(xml).toContain('strike="noStrike"'); expect(xml).not.toContain('u="dotted"'); expect(xml).not.toContain('strike="sngStrike"');
      await importPptxToChunkedPackage(output.bytes, new InMemoryChunkStore({ formatVersion: 2, documentId: "clear-final", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }), { documentId: "clear-final" });
    } finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});
it("reopens all five underline styles with strike, direct theme color overrides, native fonts, character effects and paragraph/list/text layout", async () => {
  const plan = createPresentationChunkPlan(openDocument(createPresentationSource({ documentId: "daily-output" }), { kind: "presentation" })), store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createPresentationKernelSession({ store, actorId: "daily-output", clientOptions: { inlineFallback: true } }); await session.open();
  try {
    const chunkId = session.loadedChunkIds[0]!;
    for (const [index, underlineStyle] of (["none", "solid", "double", "dotted", "dashed"] as const).entries()) {
      const target = { chunkId, nodeId: await session.insertTextBox(chunkId, underlineStyle + "𠀀", { x: 10, y: 10 + index * 60, width: 200, height: 50 }) };
      await session.formatText(target, 0, underlineStyle.length + 2, { ascii: '"Liberation Serif"', eastAsia: '"宋体"', fontSize: 23.5, underlineStyle, strike: true, color: "#123456", verticalAlign: "super", fontVariant: "small-caps", letterSpacing: 1.5 });
      await session.setParagraphProperties(target, "all", { textAlign: "justify", lineHeight: 1.5, marginTop: 6, marginBottom: 8 });
      await session.setTextBoxProperties(target, { autoFit: "normal", wrap: false, anchor: "ctr" });
      if (index === 3) { await session.splitParagraph(target, 2); await session.setParagraphList(target, "all", "number", 1); }
    }
    await session.flush();
    let current = store;
    for (let pass = 0; pass < 2; pass++) {
      const output = await exportChunkedPackageToPptx(current), xml = strFromU8(unzipSync(output.bytes)["ppt/slides/slide1.xml"]!);
      for (const value of ["none", "sng", "dbl", "dotted", "dash"]) expect(xml).toContain('u="' + value + '"');
      for (const value of ['strike="sngStrike"', 'sz="2350"', 'baseline="30000"', 'cap="small"', 'spc="150"', 'val="123456"', 'typeface="Liberation Serif"', 'algn="just"', '<a:buAutoNum', 'lvl="1"', 'anchor="ctr"', 'wrap="none"', '<a:normAutofit']) expect(xml).toContain(value);
      current = new InMemoryChunkStore({ formatVersion: 2, documentId: "daily-reopen", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importPptxToChunkedPackage(output.bytes, current, { documentId: "daily-reopen" });
      const again = createPresentationKernelSession({ store: current, actorId: "daily-reopen", clientOptions: { inlineFallback: true } }); await again.open();
      const slide = again.getSlide(again.loadedChunkIds[0]!)!, html = slide.roots.map(node => slideNodeHtml(node, slide.projection)).join(""); expect(slide.objects).toHaveLength(5); expect(html.toLowerCase()).toContain("#123456"); expect(html).toContain("Liberation Serif"); expect(html).toContain("small-caps"); expect(html).toContain("line-through"); await again.dispose();
    }
  } finally { await session.dispose(); }
});
