import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createPresentation, createPresentationChunkPlan, createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot, openDocument } from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../src/pptx-chunk-codec.js";
async function create() {
  const plan = createPresentationChunkPlan(openDocument(createPresentation({ documentId: "advanced" }), { kind: "presentation" }));
  const store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createPresentationKernelSession({ store, actorId: "advanced", clientOptions: { inlineFallback: true } });
  await session.open();
  return { session, store, chunkId: session.loadedChunkIds[0]! };
}
async function reopen(store: InMemoryChunkStore) {
  const output = await exportChunkedPackageToPptx(store);
  const target = new InMemoryChunkStore({ formatVersion: 2, documentId: "advanced-reopen", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importPptxToChunkedPackage(output.bytes, target, { documentId: "advanced-reopen" });
  const files = unzipSync(output.bytes);
  return { target, xml: (path: string) => strFromU8(files["ppt/" + path + ".xml"]!) };
}
it("round trips shared dimensions, gradients, layouts, slide settings and positioned notes twice", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    await s.editDefinition(chunkId, { kind: "template", action: "clone", id: "copied", surface: "layout", sourceId: "layout-body", name: "Copied" });
    await s.setSlideOptions(chunkId, { layoutId: "copied", hidden: true });
    await expect(s.editDefinition(chunkId, { kind: "template", action: "delete", id: "copied", surface: "layout" })).rejects.toThrow();
    await s.editDefinition(chunkId, { kind: "placeholder", id: "copied", surface: "layout", type: "sldNum", visible: true, index: 11, text: "1", x: 648, y: 498, width: 50, height: 25 });
    await s.editDefinition(chunkId, { kind: "template", action: "create", id: "nm", surface: "notes-master" });
    await s.setNotes(chunkId, "Native notes");
    await s.setNotesPlacement(chunkId, { notesMasterId: "nm", geometry: { x: 12, y: 120, width: 200, height: 80 } });
    await s.editDefinition(chunkId, { kind: "size", size: { width: 720, height: 540, unit: "pt" } });
    await s.editDefinition(chunkId, { kind: "theme", themeId: "theme-default", colors: { accent1: "#c0ffee" }, fonts: { "major-ascii": "Georgia" } });
    await s.editDefinition(chunkId, { kind: "background", background: { kind: "gradient", angle: 24, from: "#ffaa44", to: "#223366" } });
    await s.flush();
    let current = store;
    for (let round = 0; round < 2; round++) {
      const { target, xml } = await reopen(current);
      expect(xml("presentation")).toContain('cx="9144000" cy="6858000"');
      expect(xml("slides/slide1")).toContain('show="0"');
      expect(xml("slides/slide1")).toContain('<a:gradFill');
      expect(xml("slides/slide1")).toMatch(/ffaa44/i);
      expect(xml("theme/theme1")).toMatch(/c0ffee/i);
      expect(xml("theme/theme1")).toContain("Georgia");
      expect(xml("notesSlides/notesSlide1")).toContain("Native notes");
      expect(xml("notesSlides/notesSlide1")).toContain('x="152400" y="1524000"');
      expect(xml("notesMasters/notesMaster1")).toContain("<p:notesMaster");
      current = target;
    }
  } finally { await s.dispose(); }
});
