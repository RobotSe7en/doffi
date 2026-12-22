import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { InMemoryChunkStore, readSlideTransition } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import { createPresentationKernelSession } from "../../../packages/core/src/presentation-v3/index.js";
import { importPptx } from "../../../packages/office/src/pptx-import.js";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "../../../packages/office/src/pptx-chunk-codec.js";
const directory = new URL("../../../examples/pptx/", import.meta.url);
const expected = JSON.parse(readFileSync(new URL("expected.json", directory), "utf8")) as {
    cases: {
        file: string;
    }[];
};
const empty = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "pptx-v3", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
for (const fixture of expected.cases)
    for (const producer of ["", "producer/"])
        it(`roundtrips native slide chunks: ${producer}${fixture.file}`, async () => {
            const bytes = new Uint8Array(readFileSync(new URL(producer + fixture.file, directory))), source = openDocument(importPptx(bytes, { documentId: "pptx-v3" }), { kind: "presentation" }), target = empty();
            const result = await importPptxToChunkedPackage(bytes, target, { documentId: "pptx-v3" });
            expect(result.chunkIds).toHaveLength(source.snapshot().metadata.presentation!.slides.length);
            const output = await exportChunkedPackageToPptx(target), again = openDocument(importPptx(output.bytes, { documentId: "reopened" }), { kind: "presentation" }), p = source.snapshot().metadata.presentation!, next = again.snapshot().metadata.presentation!;
            expect(next.slides).toHaveLength(p.slides.length);
            expect(next.masters).toHaveLength(p.masters.length);
            expect(next.layouts).toHaveLength(p.layouts.length);
            expect(next.objects.map(o => o.kind).sort()).toEqual(p.objects.map(o => o.kind).sort());
            expect(next.charts).toHaveLength(p.charts.length);
            expect(next.stories.map(s => s.kind).sort()).toEqual(p.stories.map(s => s.kind).sort());
            expect(next.comments.map(c => c.format).sort()).toEqual(p.comments.map(c => c.format).sort());
            const text = next.slides.map(s => again.getNode(s.rootNodeId)!.text).join("\n");
            for (const slide of p.slides)
                expect(text).toContain(source.getNode(slide.rootNodeId)!.text);
        });
it("exports the current edited slide and fetches only referenced media", async () => {
    const target = empty();
    await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))), target, { documentId: "pptx-v3" });
    const session = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    const view = session.getSlide("slide.0")!, node = view.objects.find(o => o.kind === "text")!;
    await session.insertText({ chunkId: "slide.0", nodeId: node.nodeId }, 0, "编辑后的原生：");
    await session.moveObject({ chunkId: "slide.0", nodeId: node.nodeId }, 45, 70);
    await session.flush();
    await session.dispose();
    const out = await exportChunkedPackageToPptx(target), model = openDocument(importPptx(out.bytes, { documentId: "edited" }), { kind: "presentation" });
    expect(model.snapshot().metadata.presentation!.slides.map(s => model.getNode(s.rootNodeId)!.text).join("\n")).toContain("编辑后的原生：");
});
it("stores relationship-free native XML in CAS and replays transition/animation/theme defaults", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
    const source = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
    const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>';
    source["ppt/slides/slide1.xml"] = strToU8(strFromU8(source["ppt/slides/slide1.xml"]!).replace("</p:sld>", '<p:transition><p:wipe dir="r"/></p:transition>' + timing + "</p:sld>"));
    source["ppt/theme/theme1.xml"] = strToU8(strFromU8(source["ppt/theme/theme1.xml"]!).replace(/<a:objectDefaults\s*\/>|<a:objectDefaults><\/a:objectDefaults>|(?=<\/a:theme>)/, '<a:objectDefaults><a:spDef><a:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:spPr><a:bodyPr/><a:lstStyle/></a:spDef></a:objectDefaults>'));
    const target = empty();
    await importPptxToChunkedPackage(zipSync(source), target, { documentId: "pptx-v3", mode: "compatible" });
    const stored = await target.readChunk("slide.0");
    expect(new TextDecoder().decode(stored.snapshot)).not.toContain("<p:timing");
    expect(new TextDecoder().decode(stored.snapshot)).toContain("data-office-wipe");
    const output = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(output.bytes, { documentId: "residual", mode: "compatible" }), { kind: "presentation" });
    expect(reopened.snapshot().metadata.presentation!.nativePreview!.map(f => f.feature).sort()).toEqual(["animation", "theme-defaults", "transition"]);
});
it("roundtrips embedded audio as a poster plus CAS playback relationship", async () => {
    const { createPresentationSource } = await import("@doffi/core/internal"), { createPresentationChunkPlan, encodeChunkSnapshot } = await import("../../../packages/core/src/presentation-v3/index.js").then(async (m) => ({ ...m, ...(await import("../../../packages/core/src/chunk-package/codec.js")) }));
    const source = createPresentationChunkPlan(openDocument(createPresentationSource({ documentId: "pptx-v3" }), { kind: "presentation" })), target = new InMemoryChunkStore(source.manifest);
    await target.writeStyles(source.styles.tokens, source.styles.themeCss);
    for (const snap of source.snapshots)
        await target.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), 0);
    const audio = new Uint8Array(46), v = new DataView(audio.buffer), put = (at: number, text: string) => audio.set([...text].map(c => c.charCodeAt(0)), at);
    put(0, "RIFF");
    v.setUint32(4, 38, true);
    put(8, "WAVEfmt ");
    v.setUint32(16, 16, true);
    v.setUint16(20, 1, true);
    v.setUint16(22, 1, true);
    v.setUint32(24, 8000, true);
    v.setUint32(28, 8000, true);
    v.setUint16(32, 1, true);
    v.setUint16(34, 8, true);
    put(36, "data");
    v.setUint32(40, 2, true);
    audio.set([128, 128], 44);
    const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await s.open();
    const object = await s.insertMedia("slide.0", audio, "audio/wav", { x: 20, y: 20, width: 80, height: 60 });
    await s.flush();
    await s.dispose();
    const output = await exportChunkedPackageToPptx(target), reopened = empty();
    await importPptxToChunkedPackage(output.bytes, reopened, { documentId: "pptx-v3" });
    const session = createPresentationKernelSession({ actorId: "reader", store: reopened, clientOptions: { inlineFallback: true } });
    await session.open();
    const media = [...session.getSlide("slide.0")!.nodes.values()].find(n => n.properties.media)!.properties.media as unknown as {
        sha256: string;
        byteLength: number;
    };
    expect(await reopened.readRange(media.sha256, 0, media.byteLength)).toEqual(audio);
    expect(object).toBeTruthy();
    await session.dispose();
});
it("exports all four font roles into DrawingML and restores the role CSS on v3 reopen", async () => {
    const { unzipSync, strFromU8 } = await import("fflate"), target = empty();
    await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))), target, { documentId: "pptx-v3" });
    const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await s.open();
    const object = s.getSlide("slide.0")!.objects.find(o => o.kind === "text")!, node = s.getSlide("slide.0")!.nodes.get(object.nodeId)!;
    await s.formatText({ chunkId: "slide.0", nodeId: object.nodeId }, 0, node.text!.length, { ascii: '"Arial"', hAnsi: '"Arial"', eastAsia: '"宋体"', cs: '"Arial Unicode MS"' });
    await s.flush();
    await s.dispose();
    const result = await exportChunkedPackageToPptx(target), xml = strFromU8(unzipSync(result.bytes)["ppt/slides/slide1.xml"]!);
    expect(xml).toContain('<a:latin typeface="Arial"');
    expect(xml).toContain('<a:ea typeface="宋体"');
    expect(xml).toContain('<a:cs typeface="Arial Unicode MS"');
    const next = empty();
    await importPptxToChunkedPackage(result.bytes, next, { documentId: "pptx-v3" });
    const again = createPresentationKernelSession({ actorId: "again", store: next, clientOptions: { inlineFallback: true } });
    await again.open();
    const styles = [...again.getSlide("slide.0")!.nodes.values()].map(n => n.attributes.style ?? "").join(";");
    expect(styles).toContain('--office-font-ascii:"Arial"');
    expect(styles).toContain('--office-font-h-ansi:"Arial"');
    expect(styles).toContain('--office-font-east-asia:"宋体"');
    expect(styles).toContain('--office-font-complex-script:"Arial Unicode MS"');
    await again.dispose();
});
it("accepts PowerPoint's local namespace on modern comment monikers but rejects payload attributes", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
    const source = unzipSync(readFileSync(new URL("12-modern-comments.pptx", directory)));
    const path = Object.keys(source).find(key => key.startsWith("ppt/comments/") && strFromU8(source[key]!).includes("<ac:txMkLst"))!;
    const local = strFromU8(source[path]!).replace("<pc:docMk/>", '<pc:docMk xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"/>');
    source[path] = strToU8(local);
    const target = empty();
    await importPptxToChunkedPackage(zipSync(source), target, { documentId: "pptx-v3" });
    const result = await exportChunkedPackageToPptx(target);
    const annotations = openDocument(importPptx(result.bytes, { documentId: "review" }), { kind: "presentation" }).snapshot().annotations;
    expect(annotations).toHaveLength(3);
    expect(annotations.every(a => a.replies?.length === 1)).toBe(true);
    expect(annotations.some(a => a.anchor.kind === "text" && a.anchor.quote === "𠀀😀")).toBe(true);
    source[path] = strToU8(local.replace("<pc:docMk ", '<pc:docMk other="1" '));
    await expect(importPptxToChunkedPackage(zipSync(source), empty(), { documentId: "pptx-v3" })).rejects.toThrow(/attribute/);
});
it("remaps an imported permanent UTF-16 comment after text insertion and native reopening", async () => {
    const target = empty();
    await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("12-modern-comments.pptx", directory))), target, { documentId: "pptx-v3" });
    const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await s.open();
    await s.ensureChunksLoaded(s.getStyles().presentation.slides.map(slide => slide.chunkId));
    const view = s.loadedChunkIds.map(id => s.getSlide(id)!).find(v => v.annotations.some(a => a.anchor.kind === "item-range"))!, annotation = view.annotations.find(a => a.anchor.kind === "item-range")!, range = annotation.range!;
    expect(range).toMatchObject({ from: 2, to: 6 });
    await s.insertText({ chunkId: view.chunkId, nodeId: range.nodeId }, 0, "前");
    expect(s.getSlide(view.chunkId)!.annotations.find(a => a.annotationId === annotation.annotationId)!.range).toMatchObject({ from: 3, to: 7 });
    await s.flush();
    await s.dispose();
    const result = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(result.bytes, { documentId: "review" }), { kind: "presentation" });
    expect(reopened.snapshot().annotations.some(a => a.anchor.kind === "text" && a.anchor.quote === "𠀀😀")).toBe(true);
});
it("rejects unequal Latin roles explicitly instead of dropping HANSI", async () => {
    const target = empty();
    await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))), target, { documentId: "pptx-v3" });
    const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await s.open();
    const object = s.getSlide("slide.0")!.objects.find(o => o.kind === "text")!;
    await s.formatText({ chunkId: "slide.0", nodeId: object.nodeId }, 0, 1, { ascii: '"Arial"', hAnsi: '"Times New Roman"' });
    await s.formatText({ chunkId: "slide.0", nodeId: object.nodeId }, 0, 1, { hAnsi: '"Times New Roman"' });
    await s.flush();
    await s.dispose();
    await expect(exportChunkedPackageToPptx(target)).rejects.toThrow(/one Latin font slot/);
});
it("reopens newly created table/chart/notes and their duplicated slide natively", async () => {
    const target = empty();
    await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))), target, { documentId: "pptx-v3" });
    const s = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await s.open();
    const id = await s.insertTable("slide.0", 2, 2, { x: 20, y: 100, width: 200, height: 100 });
    await s.setTableCellText({ chunkId: "slide.0", nodeId: id }, 0, 0, "表格编辑");
    await s.insertChart("slide.0", "column", { categories: ["box-0"], series: [{ seriesId: "series-1", name: "系列", values: [2] }] }, { x: 300, y: 100, width: 200, height: 100 });
    await s.setNotes("slide.0", "新增演讲者备注");
    await s.duplicateSlide("slide.0");
    await s.flush();
    await s.dispose();
    const output = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(output.bytes, { documentId: "native" }), { kind: "presentation" });
    expect(reopened.snapshot().metadata.presentation!.slides).toHaveLength(2);
    expect(reopened.snapshot().metadata.presentation!.charts).toHaveLength(2);
    expect(reopened.snapshot().metadata.presentation!.stories.filter(story => story.kind === "notes")).toHaveLength(2);
    expect(reopened.snapshot().metadata.presentation!.dataSets.map(d => d.categories[0])).toEqual(["box-0", "box-0"]);
});
it("replays built-in table style and opaque object tags from CAS", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate"), source = unzipSync(new Uint8Array(readFileSync(new URL("08-table-merges.pptx", directory))));
    source["ppt/slides/slide1.xml"] = strToU8(strFromU8(source["ppt/slides/slide1.xml"]!).replace(/<a:tblPr(?: [^>]*)?\/>|<a:tblPr(?: [^>]*)?>.*?<\/a:tblPr>/s, '<a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>'));
    const tagged = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
    tagged["ppt/slides/_rels/slide1.xml.rels"] = strToU8(strFromU8(tagged["ppt/slides/_rels/slide1.xml.rels"]!).replace("</Relationships>", '<Relationship Id="opaque-tags" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags" Target="../tags/opaque.xml"/></Relationships>'));
    tagged["[Content_Types].xml"] = strToU8(strFromU8(tagged["[Content_Types].xml"]!).replace("</Types>", '<Override PartName="/ppt/tags/opaque.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/></Types>'));
    tagged["ppt/tags/opaque.xml"] = strToU8('<p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tag name="opaque" val="original"/></p:tagLst>');
    tagged["ppt/slides/slide1.xml"] = strToU8(strFromU8(tagged["ppt/slides/slide1.xml"]!).replace(/<p:nvSpPr>.*?<\/p:nvSpPr>/s, xml => xml.replace(/<p:nvPr\s*\/>|<p:nvPr><\/p:nvPr>/, '<p:nvPr><p:custDataLst><p:tags r:id="opaque-tags"/></p:custDataLst></p:nvPr>')));
    for (const [bytes, feature] of [[zipSync(source), "table-style"], [zipSync(tagged), "tags"]] as const) {
        const target = empty();
        await importPptxToChunkedPackage(bytes, target, { documentId: "pptx-v3", mode: "compatible" });
        const output = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(output.bytes, { documentId: "native", mode: "compatible" }), { kind: "presentation" });
        expect(reopened.snapshot().metadata.presentation!.nativePreview!.some(f => f.feature === feature)).toBe(true);
    }
});
it("replays unused theme formats and linked handout master/theme with valid native relationships", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate"), source = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
    const P = "http://schemas.openxmlformats.org/presentationml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    source["ppt/presentation.xml"] = strToU8(strFromU8(source["ppt/presentation.xml"]!).replace("<p:sldIdLst>", '<p:handoutMasterIdLst><p:handoutMasterId r:id="print"/></p:handoutMasterIdLst><p:sldIdLst>'));
    source["ppt/_rels/presentation.xml.rels"] = strToU8(strFromU8(source["ppt/_rels/presentation.xml.rels"]!).replace("</Relationships>", `<Relationship Id="print" Type="${R}/handoutMaster" Target="print/print.xml"/></Relationships>`));
    source["[Content_Types].xml"] = strToU8(strFromU8(source["[Content_Types].xml"]!).replace("</Types>", '<Override PartName="/ppt/print/print.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml"/></Types>'));
    source["ppt/print/print.xml"] = strToU8(`<p:handoutMaster xmlns:p="${P}"><p:cSld><p:spTree/></p:cSld></p:handoutMaster>`);
    source["ppt/print/_rels/print.xml.rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="theme" Type="${R}/theme" Target="../theme/theme1.xml"/></Relationships>`);
    source["ppt/theme/theme1.xml"] = strToU8(strFromU8(source["ppt/theme/theme1.xml"]!).replace("<a:bgFillStyleLst>", '<a:bgFillStyleLst><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>'));
    const target = empty();
    await importPptxToChunkedPackage(zipSync(source), target, { documentId: "pptx-v3", mode: "compatible" });
    const output = await exportChunkedPackageToPptx(target), reopened = openDocument(importPptx(output.bytes, { documentId: "native", mode: "compatible" }), { kind: "presentation" });
    expect(reopened.snapshot().metadata.presentation!.nativePreview!.map(f => f.feature).sort()).toEqual(["handout-master", "handout-theme", "theme-format"]);
});


it("exports with one model open, no implicit reimport and no second round of media digests", async () => {
    const target = empty(), source = new Uint8Array(readFileSync(new URL("07-images.pptx", directory)));
    await importPptxToChunkedPackage(source, target, { documentId: "pptx-v3" });
    const importer = await import("../../../packages/office/src/pptx-import.js"), internal = await import("@doffi/core/internal"), digest = await import("../../../packages/core/dist/document/assets.js");
    const imported = vi.spyOn(importer, "importPptxFromOpc"), opened = vi.spyOn(internal, "openContentModelFromCas"), sha = vi.spyOn(digest, "assetDigest");
    try {
        const output = await exportChunkedPackageToPptx(target);
        expect(imported).not.toHaveBeenCalled(); expect(opened).toHaveBeenCalledTimes(1);
        expect(sha).not.toHaveBeenCalled();
        imported.mockClear(); opened.mockClear(); sha.mockClear();
        const checked = await exportChunkedPackageToPptx(target, { verifyReopen: true });
        expect(imported).toHaveBeenCalledTimes(1); expect(opened).toHaveBeenCalledTimes(1); expect(sha).toHaveBeenCalledTimes(imported.mock.results[0]!.value.snapshot().manifest.assets.length);
        const reopened = openDocument(importPptx(output.bytes, { documentId: "reopened" }), { kind: "presentation" });
        expect(reopened.snapshot().metadata.presentation!.slides.length).toBeGreaterThan(0); expect(checked.bytes.length).toBeGreaterThan(0);
    } finally { vi.restoreAllMocks(); }
});

it("commits original slide snapshots without replaying every page when no audio/video was detached", async () => {
    const core = await import("@doffi/core"), kernel = vi.spyOn(core, "createDocumentKernel"), target = empty();
    try {
        const result = await importPptxToChunkedPackage(new Uint8Array(readFileSync(new URL("07-images.pptx", directory))), target, { documentId: "pptx-v3" });
        expect(result.chunkIds.length).toBeGreaterThan(0); expect(kernel).not.toHaveBeenCalled();
        expect((await target.readChunk(result.chunkIds[0]!)).snapshot!.length).toBeGreaterThan(0);
    } finally { kernel.mockRestore(); }
});

it("overrides a retained wipe atomically and exports explicit none over a layout transition", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
    const source = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
    const slide = "ppt/slides/slide1.xml", layout = "ppt/slideLayouts/slideLayout1.xml";
    for (const [part, end, dir] of [[slide, "</p:sld>", "r"], [layout, "</p:sldLayout>", "l"]] as const)
        source[part] = strToU8(strFromU8(source[part]!).replace(end, '<p:transition><p:wipe dir="' + dir + '"/></p:transition>' + end));
    const target = empty();
    await importPptxToChunkedPackage(zipSync(source), target, { documentId: "pptx-v3", mode: "compatible" });
    const session = createPresentationKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    const current = () => session.getSlide("slide.0")!.roots[0]!.attributes["data-office-wipe"];
    const exportSlide = async () => {
        await session.flush();
        const output = await exportChunkedPackageToPptx(target);
        const xml = strFromU8(unzipSync(output.bytes)[slide]!);
        expect(xml.match(/<p:transition\b/g)).toHaveLength(1);
        const model = openDocument(importPptx(output.bytes, { documentId: "effect", mode: "compatible" }), { kind: "presentation" });
        return model.getNode(model.snapshot().metadata.presentation!.slides[0]!.rootNodeId)!.attributes;
    };
    try {
        const effect = { wipe: "d", advanceOnClick: false, speed: "med" } as const;
        await expect(session.setSlideTransition("slide.0", { ...effect, wipe: "other" as "d" })).rejects.toThrow(/Invalid slide transition/);
        await session.setSlideTransition("slide.0", effect);
        expect(current()).toBe("d");
        await session.undo(); expect(current()).toBe("r");
        await session.redo(); expect(current()).toBe("d");
        expect(await exportSlide()).toMatchObject({ "data-office-wipe": "d", "data-office-advance-click": "false", "data-office-transition-speed": "med" });
        await session.setSlideTransition("slide.0", { ...effect, wipe: "none" });
        expect(await exportSlide()).toMatchObject({ "data-office-wipe": "none", "data-office-advance-click": "false" });
    } finally { await session.dispose(); }
});

it("roundtrips typed effects, custom durations and zero-delay advance through one native transition", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
    const part = "ppt/slides/slide1.xml";
    const files = unzipSync(new Uint8Array(readFileSync(new URL("01-rich-text.pptx", directory))));
    const raw = strFromU8(files[part]!);
    function input(effects: string) {
        files[part] = strToU8(raw.replace("</p:sld>", '<p:transition advTm="0" advClick="0">' + effects + '</p:transition></p:sld>'));
        return zipSync(files);
    }
    for (const content of ['<p:push dir="lu"/>', '<p:fade/><p:cut/>', '<p:split orient="diagonal"/>'])
        expect(() => importPptx(input(content), { documentId:"invalid", mode:"compatible" })).toThrow();
    const source = input('<p:split orient="vert" dir="in"/>');
    expect(() => importPptx(source, { documentId:"strict" })).toThrow();
    const store = empty();
    await importPptxToChunkedPackage(source, store, { documentId:"pptx-v3",mode:"compatible" });
    const session = createPresentationKernelSession({ actorId:"editor",store,clientOptions:{inlineFallback:true} });
    await session.open();
    try {
        const root = () => session.getSlide("slide.0")!.roots[0]!.attributes;
        expect(root()).toMatchObject({"data-office-transition-effect":"split","data-office-transition-orient":"vert",
            "data-office-transition-dir":"in","data-office-transition-after":"0","data-office-advance-click":"false"});
        const base = { wipe:"none", speed:"med", advanceOnClick:true } as const;
        await expect(session.setSlideTransition("slide.0", {...base, advanceAfterMs:-1})).rejects.toThrow();
        await expect(session.setSlideTransition("slide.0", {...base, wipe:"l", effect:{kind:"push",dir:"u"}})).rejects.toThrow();
        for (const effect of [{kind:"fade",thruBlk:true},{kind:"cover",dir:"ru"},{kind:"push",dir:"d"},
            {kind:"blinds",dir:"vert"},{kind:"plus"},{kind:"split",orient:"horz",dir:"out"}] as const) {
            const value = {...base, effect, durationMs:1250, advanceAfterMs:2430};
            await session.setSlideTransition("slide.0", value);
            await session.flush();
            const output = await exportChunkedPackageToPptx(store);
            const xml = strFromU8(unzipSync(output.bytes)[part]!);
            expect(xml.match(/<p:transition\b/g)).toHaveLength(1);
            expect(xml).toContain("<p:"+effect.kind);
            const model = openDocument(importPptx(output.bytes,{documentId:"reopen",mode:"compatible"}),{kind:"presentation"});
            const attrs = model.getNode(model.snapshot().metadata.presentation!.slides[0]!.rootNodeId)!.attributes;
            expect(readSlideTransition(attrs)).toEqual(value);
        }
        await session.setSlideTransition("slide.0", base);
        expect(Object.keys(root()).filter(k=>k.startsWith("data-office-transition-")).sort())
            .toEqual(["data-office-transition-edited","data-office-transition-speed"]);
        await session.undo();
        expect(readSlideTransition(root()).effect).toEqual({kind:"split",orient:"horz",dir:"out"});
    } finally { await session.dispose(); }
});

it("keeps band options beneath explicit native fills without assuming colors for unstylized cells", async () => {
    const { unzipSync, zipSync, strFromU8, strToU8 } = await import("fflate");
    const source = unzipSync(new Uint8Array(readFileSync(new URL("08-table-merges.pptx", directory))));
    const slide = "ppt/slides/slide1.xml";
    const xml = strFromU8(source[slide]!).replace(/<a:tblPr[^>]*\/>/, '<a:tblPr bandRow="1" bandCol="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>');
    source[slide] = strToU8(xml);
    const target = empty(), options = { documentId: "pptx-v3", mode: "compatible" as const };
    await importPptxToChunkedPackage(zipSync(source), target, options);
    const result = await exportChunkedPackageToPptx(target);
    const output = strFromU8(unzipSync(result.bytes)[slide]!);
    expect(output).toContain('bandRow="1"');
    expect(output).toContain('bandCol="1"');
    source[slide] = strToU8(xml.replace(/<a:solidFill><a:srgbClr val="FFFFFF"><\/a:srgbClr><\/a:solidFill>/, ""));
    await expect(importPptxToChunkedPackage(zipSync(source), empty(), options)).rejects.toThrow(/explicit cell fills/);
});
