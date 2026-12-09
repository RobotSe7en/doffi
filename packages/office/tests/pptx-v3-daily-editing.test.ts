import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createPresentation, createPresentationChunkPlan, createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot, openDocument, slideNodeHtml } from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../src/pptx-chunk-codec.js";
it("reopens all five underline styles with strike, direct theme color overrides, native fonts, character effects and paragraph/list/text layout", async () => {
  const plan = createPresentationChunkPlan(openDocument(createPresentation({ documentId: "daily-output" }), { kind: "presentation" })), store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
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
