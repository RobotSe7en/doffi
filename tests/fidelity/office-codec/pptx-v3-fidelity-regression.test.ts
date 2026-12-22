import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { InMemoryChunkStore, createPresentationKernelSession } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import type { PresentationKernelSession } from "@doffi/core";
import { importPptx } from "../../../packages/office/src/pptx-import.js";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "../../../packages/office/src/pptx-chunk-codec.js";
const source = (name: string) => new Uint8Array(readFileSync(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url)));
const empty = (id: string) => new InMemoryChunkStore({ formatVersion: 2, documentId: id, kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
const model = (bytes: Uint8Array) => openDocument(importPptx(bytes, { documentId: "pptx-fidelity", mode: "compatible" }), { kind: "presentation" });
const xml = (bytes: Uint8Array, part = "ppt/slides/slide1.xml") => strFromU8(unzipSync(bytes)[part]!);
async function twice(bytes: Uint8Array, check: (bytes: Uint8Array) => void, edit?: (s: PresentationKernelSession) => Promise<void>): Promise<void> {
  for (let pass = 0; pass < 2; pass++) {
    const store = empty("pptx-fidelity-" + pass); await importPptxToChunkedPackage(bytes, store, { documentId: "pptx-fidelity-" + pass, mode: "compatible" });
    const s = createPresentationKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await s.open();
    try {
      await s.ensureChunksLoaded(s.getStyles().presentation.slides.map(slide => slide.chunkId));
      if (pass === 0) {
        const view = s.loadedChunkIds.map(id => s.getSlide(id)!).find(v => v.objects.some(o => v.nodes.get(o.nodeId)?.text));
        if (view) { const object = view.objects.find(o => view.nodes.get(o.nodeId)?.text)!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, text = view.nodes.get(object.nodeId)!.text!; await s.insertText(target, 0, "邻文𠀀"); expect(s.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe("邻文𠀀" + text); await s.undo(); expect(s.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(text); await s.redo(); }
        else { const nodeId = await s.insertTextBox(s.getSlides()[0]!.chunkId, "邻文𠀀", { x: 2, y: 2, width: 30, height: 20 }); await s.undo(); expect(s.getSlide(s.getSlides()[0]!.chunkId)!.nodes.has(nodeId)).toBe(false); await s.redo(); }
        await edit?.(s);
      }
      await s.flush(); bytes = (await exportChunkedPackageToPptx(store)).bytes; model(bytes); check(bytes);
    } finally { await s.dispose(); }
  }
}

describe("Presentation v3 editable native fidelity, two codec reopens", () => {
  it.each(["02-theme-placeholders", "03-masters-layouts", "04-shapes", "05-groups", "06-connectors", "07-images", "08-table-merges", "09-charts", "10-notes", "11-classic-comments", "12-modern-comments"])("retains independent native definitions and objects: %s", async name => {
    const bytes = source(name), before = model(bytes), p = before.snapshot().metadata.presentation!;
    await twice(bytes, output => { const next = model(output).snapshot().metadata.presentation!; expect(next.slides).toHaveLength(p.slides.length); expect(next.masters).toHaveLength(p.masters.length); expect(next.layouts).toHaveLength(p.layouts.length); for (const kind of new Set(p.objects.map(o => o.kind))) expect(next.objects.filter(o => o.kind === kind).length).toBeGreaterThanOrEqual(p.objects.filter(o => o.kind === kind).length); expect(next.charts.map(c => c.kind)).toEqual(p.charts.map(c => c.kind)); expect(next.stories.map(s => s.kind).sort()).toEqual(p.stories.map(s => s.kind).sort()); expect(next.comments.map(c => c.format)).toEqual(p.comments.map(c => c.format));
      if (name === "02-theme-placeholders") { expect(next.objects.some(o => o.placeholder)).toBe(true); expect(next.masters.length).toBeGreaterThan(0); }
      if (name === "06-connectors") expect(xml(output)).toContain("<a:stCxn");
      if (name === "07-images") expect(xml(output)).toContain("<p:pic>");
      if (name === "10-notes") expect(Object.keys(unzipSync(output)).some(path => /notesMasters\/.*\.xml$/.test(path))).toBe(true);
    });
  });
  it("retains a custom path, rotated gradient and image transforms while grouping, scaling and reordering", async () => {
    const files = unzipSync(source("04-shapes")), key = "ppt/slides/slide1.xml", custom = '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="100" y="0"/></a:lnTo><a:lnTo><a:pt x="50" y="100"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>';
    files[key] = strToU8(strFromU8(files[key]!).replace(/<a:prstGeom[\s\S]*?<\/a:prstGeom>/, custom));
    await twice(zipSync(files), bytes => { const doc = xml(bytes); expect(doc).toContain("<a:custGeom>"); expect(doc).toContain('rotWithShape="1"'); expect(doc).toContain('rot="1800000"'); }, async s => { const view = s.getSlide("slide.0")!, ids = view.objects.filter(o => o.kind === "text" || o.kind === "geometry").slice(0, 2).map(o => o.nodeId); expect(ids).toHaveLength(2); const group = await s.groupObjects("slide.0", ids); expect(s.getSlide("slide.0")!.objects.some(o => o.nodeId === group && o.kind === "group")).toBe(true); await s.ungroupObject({ chunkId: "slide.0", nodeId: group }); await s.undo(); expect(s.getSlide("slide.0")!.objects.some(o => o.nodeId === group)).toBe(true); await s.redo(); await s.rotateObject({ chunkId: "slide.0", nodeId: ids[1]! }, 30); await s.resizeObject({ chunkId: "slide.0", nodeId: ids[0]! }, 160, 80); await s.reorderObject({ chunkId: "slide.0", nodeId: ids[1]! }, ids[0]); });
    await twice(source("07-images"), bytes => expect(xml(bytes)).toContain('rot="2700000"'), async s => { const image = s.getSlide("slide.0")!.objects.find(o => o.kind === "image")!; await s.rotateObject({ chunkId: "slide.0", nodeId: image.nodeId }, 45); });
  });
  it("retains four fonts, hanging punctuation, autofit and text box margins", async () => {
    const files = unzipSync(source("01-rich-text")), key = "ppt/slides/slide1.xml";
    files[key] = strToU8(strFromU8(files[key]!).replace('lIns="0" tIns="0" rIns="0" bIns="0"', 'lIns="91440" tIns="45720" rIns="137160" bIns="182880"').replace("<a:noAutofit/>", '<a:normAutofit fontScale="85000" lnSpcReduction="10000"/>').replace("<a:pPr>", '<a:pPr hangingPunct="1">'));
    await twice(zipSync(files), bytes => { const doc = xml(bytes); for (const token of ['typeface="Arial"', 'typeface="宋体"', 'typeface="Arial Unicode MS"', 'hangingPunct="1"', '<a:normAutofit', 'lIns="91440"', 'bIns="182880"']) expect(doc).toContain(token); }, async s => { const object = s.getSlide("slide.0")!.objects.find(o => o.kind === "text")!, text = s.getSlide("slide.0")!.nodes.get(object.nodeId)!.text!; await s.formatText({ chunkId: "slide.0", nodeId: object.nodeId }, 0, text.length, { ascii: '"Arial"', hAnsi: '"Arial"', eastAsia: '"宋体"', cs: '"Arial Unicode MS"' }); });
    const store = empty("bad-fonts"); await importPptxToChunkedPackage(source("01-rich-text"), store, { documentId: "bad-fonts" }); const s = createPresentationKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await s.open(); try { const o = s.getSlide("slide.0")!.objects[0]!; await s.formatText({ chunkId: "slide.0", nodeId: o.nodeId }, 0, 1, { ascii: '"Arial"', hAnsi: '"Calibri"' });
      expect(s.getSlide("slide.0")!.projection.marks.find(mark => mark.key === "hAnsi")?.value).toBe('"Arial"'); await s.flush(); expect(xml((await exportChunkedPackageToPptx(store)).bytes)).toContain('typeface="Arial"');
      // A standalone HANSI override still creates an unrepresentable Latin pair.
      await s.formatText({ chunkId: "slide.0", nodeId: o.nodeId }, 0, 1, { hAnsi: '"Calibri"' }); await s.flush(); await expect(exportChunkedPackageToPptx(store)).rejects.toThrow(/one Latin font slot/); } finally { await s.dispose(); }
  });
  it("edits column/line/pie data while retaining native axes, markers, labels and finite scales", async () => {
    const files = unzipSync(source("09-charts"));
    for (const key of Object.keys(files).filter(k => /^ppt\/charts\/chart\d+\.xml$/.test(k))) files[key] = strToU8(strFromU8(files[key]!).replace(/<c:marker>[\s\S]*?<\/c:marker>/g, "").replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/g, "").replace(/(<c:lineChart>[\s\S]*?<c:ser>)/, '$1<c:marker><c:symbol val="diamond"/><c:size val="8"/></c:marker>').replace(/(<c:(?:barChart|lineChart|pieChart)>[\s\S]*?<c:ser>)/, '$1<c:dLbls><c:showVal val="1"/><c:showCatName val="1"/></c:dLbls>').replace(/<c:crosses val="autoZero"\/>/g, '<c:crossesAt val="1"/>').replace(/<c:axPos val="b"\/>/g, '<c:axPos val="t"/>').replace(/<c:axPos val="l"\/>/g, '<c:axPos val="r"/>').replace(/<c:scaling>/g, '<c:scaling><c:min val="-10"/><c:max val="20"/>'));
    await twice(zipSync(files), bytes => { const p = model(bytes).snapshot().metadata.presentation!; expect(p.dataSets).toHaveLength(3); for (const chart of p.charts) { const data = p.dataSets.find(d => d.dataSetId === chart.dataSetId)!; expect(data.series[0]!.values).toEqual(chart.kind === "pie" ? [3, 0, 7] : [-3, 0, 7]); } const charts = Object.keys(unzipSync(bytes)).filter(k => /^ppt\/charts\/chart\d+\.xml$/.test(k)).map(k => xml(bytes, k)).join(""); for (const token of ['<c:crossesAt val="1"', '<c:axPos val="t"', '<c:axPos val="r"', '<c:min val="-10"', '<c:max val="20"', '<c:symbol val="diamond"', '<c:showVal val="1"', '<c:showCatName val="1"']) expect(charts).toContain(token); }, async s => { for (const chunkId of s.loadedChunkIds) { const view = s.getSlide(chunkId)!, charts = view.records.charts as unknown as { chartId: string; dataSetId: string; kind: string }[], data = view.records.dataSets as unknown as { dataSetId: string; categories: string[]; series: { seriesId: string; name: string; values: (number | null)[] }[] }[]; for (const chart of charts) { const set = data.find(d => d.dataSetId === chart.dataSetId)!; await s.setChartData(chunkId, chart.chartId, { categories: ["甲", "乙", "丙"], series: set.series.map(series => ({ ...series, values: [chart.kind === "pie" ? 3 : -3, 0, 7] })) }); } } await s.undo(); await s.redo(); });
  });
  it("retains table merges through row/column edits and notes changes", async () => {
    await twice(source("08-table-merges"), bytes => { const doc = xml(bytes); expect(doc).toContain("<a:tbl>"); expect(doc).toContain('gridSpan="2"'); const p = model(bytes).snapshot().metadata.presentation!; expect(p.stories.some(story => story.kind === "notes")).toBe(true); }, async s => { const table = s.getSlide("slide.0")!.objects.find(o => o.kind === "table")!, target = { chunkId: "slide.0", nodeId: table.nodeId }; await s.splitTableCell(target, 0, 0); await s.mergeTableCells(target, 0, 0, 0, 1); await s.insertTableRow(target, 1); await s.undo(); await s.redo(); await s.deleteTableRow(target, 1); await s.insertTableColumn(target, 1); await s.deleteTableColumn(target, 1); await s.setNotes("slide.0", "演讲备注𠀀"); });
  });
  it.each(["11-classic-comments", "12-modern-comments"])("retains comment format and UTF-16 anchor after insertion/undo: %s", async name => {
    await twice(source(name), bytes => { const snap = model(bytes).snapshot(); expect(snap.annotations.length).toBeGreaterThan(0); if (name.includes("modern")) expect(snap.annotations.some(a => a.anchor.kind === "text" && a.anchor.quote === "𠀀😀")).toBe(true); }, async s => { const views = s.loadedChunkIds.map(id => s.getSlide(id)!); const view = views.find(v => v.annotations.some(a => a.range)) ?? views.find(v => v.annotations.length)!; const a = view.annotations.find(a => a.range); if (!a) { expect(view.annotations.every(a => a.anchor.kind === "node-item")).toBe(true); return; } const range = a.range!; await s.insertText({ chunkId: view.chunkId, nodeId: range.nodeId }, 0, "前😀"); expect(s.getSlide(view.chunkId)!.annotations.find(c => c.annotationId === a.annotationId)!.range).toMatchObject({ from: range.from + 3, to: range.to + 3 }); await s.undo(); expect(s.getSlide(view.chunkId)!.annotations.find(c => c.annotationId === a.annotationId)!.range).toEqual(range); await s.redo(); });
  });
  it("preserves unused theme formats, handout masters and transition/animation CAS residues after edits", async () => {
    const files = unzipSync(source("01-rich-text")), P = "http://schemas.openxmlformats.org/presentationml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const timing = '<p:timing><p:tnLst><p:par><p:cTn id="1"><p:childTnLst><p:set><p:cBhvr><p:cTn id="2"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>', transition = '<p:transition><p:wipe dir="r"/></p:transition>';
    files["ppt/slides/slide1.xml"] = strToU8(strFromU8(files["ppt/slides/slide1.xml"]!).replace("</p:sld>", transition + timing + "</p:sld>"));
    files["ppt/presentation.xml"] = strToU8(strFromU8(files["ppt/presentation.xml"]!).replace("<p:sldIdLst>", '<p:handoutMasterIdLst><p:handoutMasterId r:id="print"/></p:handoutMasterIdLst><p:sldIdLst>'));
    files["ppt/_rels/presentation.xml.rels"] = strToU8(strFromU8(files["ppt/_rels/presentation.xml.rels"]!).replace("</Relationships>", `<Relationship Id="print" Type="${R}/handoutMaster" Target="print/print.xml"/></Relationships>`));
    files["[Content_Types].xml"] = strToU8(strFromU8(files["[Content_Types].xml"]!).replace("</Types>", '<Override PartName="/ppt/print/print.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml"/></Types>'));
    const handout = `<p:handoutMaster xmlns:p="${P}"><p:cSld><p:spTree/></p:cSld></p:handoutMaster>`; files["ppt/print/print.xml"] = strToU8(handout); files["ppt/print/_rels/print.xml.rels"] = strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="theme" Type="${R}/theme" Target="../theme/theme1.xml"/></Relationships>`);
    const format = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>'; files["ppt/theme/theme1.xml"] = strToU8(strFromU8(files["ppt/theme/theme1.xml"]!).replace("<a:bgFillStyleLst>", "<a:bgFillStyleLst>" + format));
    await twice(zipSync(files), bytes => { const residues = model(bytes).snapshot().metadata.presentation!.nativePreview!.map(f => f.feature); expect(residues).toEqual(expect.arrayContaining(["handout-master", "handout-theme", "theme-format", "transition", "animation"])); expect(xml(bytes)).toContain(transition.replace(/<([\w:]+)([^<>]*?)\/>/g, "<$1$2></$1>")); expect(xml(bytes)).toContain(timing.replace(/<([\w:]+)([^<>]*?)\/>/g, "<$1$2></$1>")); expect(Object.values(unzipSync(bytes)).some(b => strFromU8(b) === handout.replace(/<([\w:]+)([^<>]*?)\/>/g, "<$1$2></$1>"))).toBe(true); expect(Object.values(unzipSync(bytes)).some(b => strFromU8(b).includes(format.replace(/<([\w:]+)([^<>]*?)\/>/g, "<$1$2></$1>")))).toBe(true); });
  });
});
