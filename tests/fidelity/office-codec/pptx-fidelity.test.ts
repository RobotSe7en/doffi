import { expect, it } from "vitest";
import { createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createPresentationSource, createPresentationChunkPlan, openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../../../packages/office/src/pptx-chunk-codec.js";
import { tinyPng } from "../shared/tiny-png.js";

it("reopens edited paint and atomically cloned live text, shape, table and image as native PPTX", async () => {
  const plan = createPresentationChunkPlan(openDocument(createPresentationSource({ documentId: "clones" }), { kind: "presentation" }));
  let store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const chunk of plan.snapshots) await store.commitChunkSnapshot(chunk.chunkId, encodeChunkSnapshot(chunk), 0);
  const s = createPresentationKernelSession({ store, actorId: "clone", clientOptions: { inlineFallback: true } }); await s.open();
  const chunk = s.loadedChunkIds[0]!, geometry = { x: 10, y: 20, width: 150, height: 70 };
  const text = await s.insertTextBox(chunk, "克隆文本𠀀", geometry);
  const shape = await s.insertObject(chunk, { object: { kind: "geometry", nodeId: "arrow", preset: "rightArrow" }, geometry });
  await s.setObjectProperties({ chunkId: chunk, nodeId: shape }, { fillColor: "#123456", fillOpacity: 0.4, strokeColor: "#ff0000", strokeWidth: 3 });
  const table = await s.insertTable(chunk, 2, 2, geometry), image = await s.insertImage(chunk, tinyPng(), "image/png", geometry);
  await s.cloneObjects(chunk, [text, shape, table, image], chunk, { x: 20, y: 30 });
  await s.flush(); await s.dispose();
  for (let pass = 0; pass < 2; pass++) {
    const bytes = (await exportChunkedPackageToPptx(store)).bytes;
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "reopen", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importPptxToChunkedPackage(bytes, store, { documentId: "reopen", mode: "compatible" });
    const again = createPresentationKernelSession({ store, actorId: "check", clientOptions: { inlineFallback: true } }); await again.open();
    const slide = again.getSlide(again.loadedChunkIds[0]!)!;
    for (const kind of ["text", "geometry", "table", "image"]) expect(slide.objects.filter(o => o.kind === kind)).toHaveLength(2);
    for (const object of slide.objects.filter(o => o.kind === "geometry")) {
      const style = slide.nodes.get(object.nodeId)!.attributes.style!;
      expect(style.toLowerCase()).toContain("#123456"); expect(style).toContain("--office-fill-alpha:0.4");
      expect(style.toLowerCase()).toContain("#ff0000");
    }
    await again.dispose();
  }
});

it("exports independent dotted/dashed underlines with strikes while retaining CSS-only semantics", async () => {
  const { runProperties } = await import("../../../packages/office/src/drawingml/text-export.js");
  for (const [underline, native] of [["single", "sng"], ["double", "dbl"], ["dotted", "dotted"], ["dashed", "dash"], ["none", "none"]]) {
    const css = { "text-decoration-line": "underline line-through", "text-decoration-style": underline === "dotted" ? "dotted" : "dashed", "--office-underline": underline!, "--office-strike": "single" };
    const result = runProperties(css, css);
    expect(result).toContain('u="' + native + '"'); expect(result).toContain('strike="sngStrike"');
  }
  expect(runProperties({ "text-decoration-line": "underline line-through", "text-decoration-style": "double" }, { "text-decoration-line": "underline line-through" })).toContain('strike="dblStrike"');
  expect(() => runProperties({ "text-decoration-line": "line-through", "text-decoration-style": "dotted" }, { "text-decoration-line": "line-through" })).toThrow();
});


it("re-exports native strike enums with independently dotted underlines after import", async () => {
  const { runProperties } = await import("../../../packages/office/src/drawingml/text-export.js");
  for (const strike of ["noStrike", "sngStrike", "dblStrike"]) {
    const css = { "text-decoration-line": strike === "noStrike" ? "underline" : "underline line-through", "text-decoration-style": "dotted", "--office-underline": "dotted", "--office-strike": strike };
    expect(runProperties(css, css)).toContain('strike="' + strike + '"');
  }
});
