import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { InMemoryChunkStore, openDocument } from "@doffi/core";
import { createPresentationKernelSession } from "../../core/src/presentation-v3/index.js";
import { importPptx } from "../src/pptx-import.js";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "../src/pptx-chunk-codec.js";
const directory = new URL("../../../examples/pptx/", import.meta.url);
const expected = JSON.parse(readFileSync(new URL("expected.json", directory), "utf8")) as { cases: { file: string }[] };
const empty = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "pptx-v3", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
for (const fixture of expected.cases) for (const producer of ["", "producer/"]) it(`roundtrips native slide chunks: ${producer}${fixture.file}`, async () => {
  const bytes = new Uint8Array(readFileSync(new URL(producer + fixture.file, directory))), source = openDocument(importPptx(bytes, { documentId: "pptx-v3" }), { kind: "presentation" }), target = empty();
  const result = await importPptxToChunkedPackage(bytes, target, { documentId: "pptx-v3" });
  expect(result.chunkIds).toHaveLength(source.snapshot().metadata.presentation!.slides.length);
  const output = await exportChunkedPackageToPptx(target), again = openDocument(importPptx(output.bytes, { documentId: "reopened" }), { kind: "presentation" }), p = source.snapshot().metadata.presentation!, next = again.snapshot().metadata.presentation!;
  expect(next.slides).toHaveLength(p.slides.length); expect(next.masters).toHaveLength(p.masters.length); expect(next.layouts).toHaveLength(p.layouts.length); expect(next.objects.map(o => o.kind).sort()).toEqual(p.objects.map(o => o.kind).sort()); expect(next.charts).toHaveLength(p.charts.length); expect(next.stories.map(s => s.kind).sort()).toEqual(p.stories.map(s => s.kind).sort()); expect(next.comments.map(c => c.format).sort()).toEqual(p.comments.map(c => c.format).sort());
  const text = next.slides.map(s => again.getNode(s.rootNodeId)!.text).join("\n"); for (const slide of p.slides) expect(text).toContain(source.getNode(slide.rootNodeId)!.text);
});
it("exports the current edited slide and fetches only referenced media", async () => {
  const target = empty(); await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))), target, { documentId: "pptx-v3" });
  const session = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }); await session.open(); const view = session.getSlide("slide.0")!, node = view.objects.find(o => o.kind === "text")!;
  await session.insertText({ chunkId: "slide.0", nodeId: node.nodeId }, 0, "编辑后的原生："); await session.moveObject({ chunkId: "slide.0", nodeId: node.nodeId }, 45, 70); await session.flush(); await session.dispose();
  const out = await exportChunkedPackageToPptx(target), model = openDocument(importPptx(out.bytes, { documentId: "edited" }), { kind: "presentation" }); expect(model.snapshot().metadata.presentation!.slides.map(s => model.getNode(s.rootNodeId)!.text).join("\n")).toContain("编辑后的原生：");
});

it("stores relationship-free native XML in CAS and replays transition/animation/theme defaults", async () => {
  const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
  const source = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
  const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
  source["ppt/slides/slide1.xml"] = strToU8(strFromU8(source["ppt/slides/slide1.xml"]!).replace("</p:sld>", '<p:transition><p:wipe dir="r"/></p:transition>' + timing + "</p:sld>"));
  source["ppt/theme/theme1.xml"] = strToU8(strFromU8(source["ppt/theme/theme1.xml"]!).replace(/<a:objectDefaults\s*\/>|<a:objectDefaults><\/a:objectDefaults>|(?=<\/a:theme>)/, '<a:objectDefaults><a:spDef><a:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:spPr><a:bodyPr/><a:lstStyle/></a:spDef></a:objectDefaults>'));
  const target = empty(); await importPptxToChunkedPackage(zipSync(source), target, { documentId: "pptx-v3", mode: "compatible" });
  const stored = await target.readChunk("slide.0"); expect(new TextDecoder().decode(stored.snapshot)).not.toContain("<p:timing");
  const output = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(output.bytes, { documentId: "residual", mode: "compatible" }), { kind: "presentation" });
  expect(reopened.snapshot().metadata.presentation!.nativePreview!.map(f => f.feature).sort()).toEqual(["animation", "theme-defaults", "transition"]);
});

it("roundtrips embedded audio as a poster plus CAS playback relationship", async () => {
  const { createPresentation } = await import("@doffi/core"), { createPresentationChunkPlan, encodeChunkSnapshot } = await import("../../core/src/presentation-v3/index.js").then(async m => ({ ...m, ...(await import("../../core/src/chunk-package/codec.js")) }));
  const source = createPresentationChunkPlan(openDocument(createPresentation({ documentId: "pptx-v3" }), { kind: "presentation" })), target = new InMemoryChunkStore(source.manifest); await target.writeStyles(source.styles.tokens, source.styles.themeCss); for (const snap of source.snapshots) await target.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), 0);
  const audio = new Uint8Array(46), v = new DataView(audio.buffer), put = (at: number, text: string) => audio.set([...text].map(c => c.charCodeAt(0)), at); put(0, "RIFF"); v.setUint32(4, 38, true); put(8, "WAVEfmt "); v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true); v.setUint32(24, 8000, true); v.setUint32(28, 8000, true); v.setUint16(32, 1, true); v.setUint16(34, 8, true); put(36, "data"); v.setUint32(40, 2, true); audio.set([128, 128], 44);
  const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }); await s.open(); const object = await s.insertMedia("slide.0", audio, "audio/wav", { x: 20, y: 20, width: 80, height: 60 }); await s.flush(); await s.dispose();
  const output = await exportChunkedPackageToPptx(target), reopened = empty(); await importPptxToChunkedPackage(output.bytes, reopened, { documentId: "pptx-v3" }); const session = createPresentationKernelSession({ actorId: "reader", store: reopened, clientOptions: { inlineFallback: true } }); await session.open();
  const media = [...session.getSlide("slide.0")!.nodes.values()].find(n => n.properties.media)!.properties.media as unknown as { sha256: string; byteLength: number }; expect(await reopened.readRange(media.sha256, 0, media.byteLength)).toEqual(audio); expect(object).toBeTruthy(); await session.dispose();
});
