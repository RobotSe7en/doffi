import { importDocx } from "../../../packages/office/src/docx-import.js";
import { expect, it, vi } from "vitest";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import * as digest from "../../../packages/core/dist/document/assets.js";
it("retains typography, notes, stories, table exceptions and 220 revisions through v3 edit/native reopen", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "complete", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const source = completeDocxV3Fixture({ headings: 24, revisions: 220, tableRows: 75, images: true });
  await importDocxToChunkedPackage(source, store, { documentId: "complete", blocksPerChunk: 16 });
  const session = createWordKernelSession({ actorId: "reviewer", store, clientOptions: { inlineFallback: true } }); await session.open();
  const spy = vi.spyOn(digest, "assetDigest");
  try {
    const headings = session.readOutline(); expect(headings).toHaveLength(24);
    const paragraph = await session.readParagraph(headings[0]!.nodeId), annotation = await session.addAnnotation(await session.createTextAnchor(paragraph.nodeId, 0, 2), "永久批注");
    const anchor = session.getAnnotations().find(value => value.annotationId === annotation)!.anchor;
    await session.insertText(paragraph.nodeId, 0, "前".repeat(1000));
    await session.deleteText(paragraph.nodeId, 0, 900);
    expect(session.getAnnotations().find(value => value.annotationId === annotation)!.anchor).toEqual(anchor);
    expect(session.getAnnotations().find(value => value.annotationId === annotation)!.range).toMatchObject({ from: 100, to: 102 });
    await session.reviewRevisions("all", "accept");
    expect(spy).not.toHaveBeenCalled();
    const output = await exportChunkedPackageToDocx(store), model = openDocument(importDocx(output.bytes, { documentId: "reopened" }), { kind: "document" }), snapshot = model.snapshot();
    expect(snapshot.metadata.word!.revisions).toHaveLength(0);
    expect(snapshot.manifest.assets.some(asset => asset.mimeType === "image/png")).toBe(true);
    expect(snapshot.metadata.word!.notes!.filter(value => (value.type ?? "normal") === "normal")).toHaveLength(2);
    expect(snapshot.metadata.word!.stories.map(value => value.kind)).toEqual(expect.arrayContaining(["main", "header", "footer", "footnote", "endnote"]));
    expect(snapshot.metadata.sections![0]!.grid?.type).toBe("linesAndChars");
    expect(snapshot.html + snapshot.styles.map(value => value.css).join("\n")).toContain("--word-contextual-spacing");
    expect(snapshot.annotations).toHaveLength(1); expect(snapshot.html).toContain("永久批注");
    expect(snapshot.html + snapshot.styles.map(value => value.css).join("\n")).toContain("--word-row-exception");
    await session.undo(); const reverted = openDocument(importDocx((await exportChunkedPackageToDocx(store)).bytes, { documentId: "undo" }), { kind: "document" });
    expect(reverted.snapshot().metadata.word!.revisions).toHaveLength(220);
  } finally { spy.mockRestore(); await session.dispose(); }
});
