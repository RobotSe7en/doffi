import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import type { WordKernelSession } from "@doffi/core";
import { importDocx } from "../../../packages/office/src/docx-import.js";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../../packages/office/src/docx-chunk-codec.js";
import { body, complexField, mutateDocx, styles } from "../shared/regression-fixtures.js";
import { nativeThreadDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import { nativePropertyContentFixture, wordNativeContentFixture } from "../shared/word-native-content-fixture.js";
import { rowGapFixture } from "../shared/row-gap-fixture.js";
import { rowExceptionFixture } from "../shared/row-exception-fixture.js";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const baseStyles = styles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>');
const empty = (id: string) => new InMemoryChunkStore({ formatVersion: 2, documentId: id, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
const native = (bytes: Uint8Array, strict = true) => openDocument(importDocx(bytes, { documentId: "fidelity-reopen", ...(strict ? { unsupportedContent: "reject" as const } : {}) }), { kind: "document" });
/** Every case crosses the v3 codec twice; the first pass proves edits and one-step history. */
async function roundtrip(source: Uint8Array, check: (bytes: Uint8Array, pass: number) => void, strict = true, edit?: (session: WordKernelSession, store: InMemoryChunkStore) => Promise<void>): Promise<void> {
  let bytes = source;
  for (let pass = 0; pass < 2; pass++) {
    const store = empty("docx-fidelity-" + pass);
    await importDocxToChunkedPackage(bytes, store, { documentId: "docx-fidelity-" + pass, blocksPerChunk: 2, ...(strict ? { unsupportedContent: "reject" as const } : {}) });
    const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
    await session.open();
    try {
      await session.ensureChunksLoaded(session.getStyles().word.chunks.map(c => c.chunkId));
      const paragraph = session.loadedChunkIds.flatMap(id => [...session.getChunk(id)!.nodes.values()]).find(n => n.text !== undefined && n.text.length > 0 && n.kind === "paragraph")!;
      expect(paragraph).toBeDefined();
      if (pass === 0) {
        const before = paragraph.text!;
        await session.insertText(paragraph.nodeId, 0, "邻文编辑𠀀");
        expect((await session.readParagraph(paragraph.nodeId)).text).toBe("邻文编辑𠀀" + before);
        await session.undo(); expect((await session.readParagraph(paragraph.nodeId)).text).toBe(before);
        await session.redo(); expect((await session.readParagraph(paragraph.nodeId)).text).toBe("邻文编辑𠀀" + before);
        await edit?.(session, store);
      }
      await session.flush();
      bytes = (await exportChunkedPackageToDocx(store)).bytes;
      native(bytes, strict); check(bytes, pass);
    } finally { await session.dispose(); }
  }
}
const xml = (bytes: Uint8Array, part = "word/document.xml") => strFromU8(unzipSync(bytes)[part]!);
function fixture(content: string, extras: Record<string, (source: string) => string> = {}): Uint8Array {
  return mutateDocx("01-text-numbering.docx", { "word/styles.xml": () => baseStyles, "word/document.xml": source => body(source, p("相邻正文") + p("分片边界") + content), ...extras });
}

describe("Word v3 native fidelity across two strict reopens", () => {
  it.each([true, false])("retains single/double byte tracking = %s through edits and native reopen", async enabled => {
    const flag = enabled ? "<w:balanceSingleByteDoubleByteWidth/>" : '<w:balanceSingleByteDoubleByteWidth w:val="0"/>';
    const text = '<w:p><w:r><w:rPr><w:rFonts w:eastAsia="SimHei"/><w:b/><w:spacing w:val="-10"/><w:w w:val="80"/></w:rPr><w:t>字距</w:t></w:r></w:p>';
    const source = fixture(text, {
      "word/settings.xml": () => `<w:settings xmlns:w="${W}"><w:compat>${flag}</w:compat></w:settings>`,
    });
    await roundtrip(source, bytes => {
      expect(native(bytes).snapshot().metadata.word?.balanceSingleByteDoubleByteWidth).toBe(enabled);
      expect(xml(bytes, "word/settings.xml").match(/<w:balanceSingleByteDoubleByteWidth\b/g)).toHaveLength(1);
      expect(xml(bytes)).toContain('w:spacing w:val="-10"');
      expect(xml(bytes)).not.toContain("text-stroke");
    });
  });

  it("retains page background, vertical alignment, line numbers, borders, unequal columns, properties and protection", async () => {
    const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:vAlign w:val="center"/><w:lnNumType w:countBy="2" w:start="1" w:restart="newPage"/><w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="8" w:space="12" w:color="4472C4"/></w:pgBorders><w:cols w:equalWidth="0" w:sep="1"><w:col w:w="2400" w:space="360"/><w:col w:w="4800"/></w:cols></w:sectPr>';
    const source = fixture(p("两栏正文") + section, {
      "word/document.xml": source => body(source.replace("<w:body>", '<w:background w:color="FFF8E7"/><w:body>'), p("相邻正文") + p("分片边界") + p("两栏正文") + section),
      "word/settings.xml": () => `<w:settings xmlns:w="${W}"><w:documentProtection w:edit="trackedChanges" w:enforcement="1"/><w:autoHyphenation/></w:settings>`,
      "_rels/.rels": s => s.replace("</Relationships>", '<Relationship Id="core" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'),
      "[Content_Types].xml": s => s.replace("</Types>", '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'),
      "docProps/core.xml": () => '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>季度总结</dc:title><dc:creator>王明</dc:creator><dc:subject>规划</dc:subject><cp:keywords>Word,排版</cp:keywords></cp:coreProperties>',
    });
    await roundtrip(source, bytes => {
      const meta = native(bytes).snapshot().metadata;
      expect(meta.title).toBe("季度总结"); expect(meta.word!.properties).toMatchObject({ creator: "王明", subject: "规划", keywords: "Word,排版" });
      expect(meta.word!.pageBackground).toMatchObject({ color: "FFF8E7" }); expect(meta.word!.protection).toMatchObject({ edit: "trackedChanges", enforcement: true });
      expect(meta.sections![0]).toMatchObject({ verticalAlign: "center", lineNumbers: { countBy: 2, start: 1, restart: "newPage" } });
      const doc = xml(bytes); for (const token of ['w:equalWidth="0"', 'w:sep="1"', 'w:w="2400"', 'w:w="4800"', "<w:pgBorders"]) expect(doc).toContain(token);
    });
  });
  it("retains four font roles, ruby, drop caps, classic/modern effects and East Asian layout", async () => {
    const run = '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Calibri" w:eastAsia="宋体" w:cs="Times New Roman"/><w:outline/><w:shadow/><w:eastAsianLayout w:id="1" w:combine="1" w:combineBrackets="round"/><w:fitText w:id="1" w:val="1200"/><w14:glow w14:rad="76200"><w14:srgbClr w14:val="4472C4"/></w14:glow><w14:textOutline w14:w="12700"><w14:solidFill><w14:srgbClr w14:val="2F5496"/></w14:solidFill></w14:textOutline><w14:shadow w14:blurRad="25400" w14:dist="25400" w14:dir="2700000"><w14:srgbClr w14:val="44546A"/></w14:shadow><w14:reflection w14:blurRad="0" w14:stA="50000" w14:endA="0" w14:endPos="100000" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sy="-100000" w14:kx="0" w14:k y="0"/></w:rPr><w:t>四字体𠀀</w:t></w:r>'.replace(' w14:k y="0"', ' w14:ky="0"');
    const ruby = '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="zh-CN"/></w:rubyPr><w:rt><w:r><w:t>pīn yīn</w:t></w:r></w:rt><w:rubyBase><w:r><w:t>拼音</w:t></w:r></w:rubyBase></w:ruby></w:r>';
    const source = fixture('<w:p xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:pPr><w:framePr w:dropCap="drop" w:lines="3" w:hSpace="120"/><w:contextualSpacing/></w:pPr>' + run + ruby + '<w:r><w:rPr><w:eastAsianLayout w:id="2" w:vert="1" w:vertCompress="1"/></w:rPr><w:t>2026</w:t></w:r></w:p>');
    await roundtrip(source, bytes => { const doc = xml(bytes); for (const token of ["<w:ruby>", "pīn yīn", "<w:framePr", "<w:contextualSpacing", "<w:outline", "<w:shadow", "<w14:glow", "<w14:textOutline", "<w14:shadow", "<w14:reflection", 'w:combine="1"', 'w:vert="1"', "<w:fitText", 'w:ascii="Arial"', 'w:hAnsi="Calibri"', 'w:eastAsia="宋体"', 'w:cs="Times New Roman"']) expect(doc).toContain(token); });
  });
  it.each(["floating-continuation", "row-exceptions", "grid-gaps"])("retains native table geometry and formatting: %s", async kind => {
    let source: Uint8Array;
    if (kind === "row-exceptions") source = rowExceptionFixture(3, true);
    else if (kind === "grid-gaps") source = rowGapFixture();
    else {
      const cell = (merge: string, text: string, color: string) => `<w:tc><w:tcPr><w:vMerge${merge ? ` w:val="${merge}"` : ""}/><w:tcBorders><w:tl2br w:val="single" w:sz="8"/><w:bottom w:val="double" w:sz="16" w:color="${color}"/></w:tcBorders><w:shd w:val="clear" w:fill="${color}"/></w:tcPr>${p(text)}</w:tc>`;
      source = fixture('<w:tbl><w:tblPr><w:tblStyle w:val="ParityTable"/><w:tblpPr w:horzAnchor="margin" w:vertAnchor="page" w:tblpX="480" w:tblpY="720" w:leftFromText="120" w:rightFromText="120"/><w:bidiVisual/><w:tblLook w:val="04A0" w:firstRow="1" w:noHBand="0"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr>' + cell("restart", "MERGED", "DDEEFF") + '<w:tc>' + p("右1") + '</w:tc></w:tr><w:tr><w:trPr><w:trHeight w:val="600" w:hRule="atLeast"/></w:trPr>' + cell("", "", "FFFF88") + '<w:tc>' + p("右2") + '</w:tc></w:tr></w:tbl>', { "word/styles.xml": () => baseStyles.replace("</w:styles>", '<w:style w:type="table" w:styleId="ParityTable"><w:name w:val="Parity"/><w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr></w:tblStylePr></w:style></w:styles>') });
    }
    // Ensure an ordinary adjacent block is available even when the fixture contains only a table.
    const parts = unzipSync(source); parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:body>", "<w:body>" + p("相邻正文") + p("分片边界"))); source = zipSync(parts);
    await roundtrip(source, bytes => {
      const tables = native(bytes).snapshot().metadata.word!.tables, doc = xml(bytes); expect(tables).toHaveLength(1);
      if (kind === "floating-continuation") { expect(tables[0]!.continuationFormats?.length).toBeGreaterThan(0); for (const token of ["<w:tblpPr", "<w:bidiVisual", "<w:tl2br", 'w:hRule="exact"', 'w:hRule="atLeast"', 'w:tblStyle w:val="ParityTable"']) expect(doc).toContain(token); expect(xml(bytes, "word/styles.xml")).toContain('w:type="firstRow"'); }
      if (kind === "row-exceptions") expect(doc.match(/<w:tblPrEx>/g)).toHaveLength(3);
      if (kind === "grid-gaps") for (const token of ["<w:gridBefore", "<w:gridAfter"]) expect(doc).toContain(token);
    });
  });
  it("retains OMML, all content-control types, bookmarks and complex fields across chunks", async () => {
    const instructions = [' IF 2 = 2 "是" "否" ', ' DATE \\@ "yyyy-MM-dd" ', ' =SUM(ABOVE) \\# "0.00" ', ' XE "索引词" ', ' TA \\l "案例" \\c 1 ', ' CITATION Ref2026 '];
    const controls = ['<w:text/>', '<w:dropDownList><w:listItem w:displayText="选项甲" w:value="A"/></w:dropDownList>', '<w:date w:fullDate="2026-12-07T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="zh-CN"/></w:date>', '<w14:checkbox><w14:checked w14:val="1"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>'];
    const source = fixture('<w:p xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></w:p>' + '<w:p><w:bookmarkStart w:id="1" w:name="ParityMark"/><w:r><w:t>书签𠀀</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' + instructions.map(instruction => '<w:p>' + complexField(instruction.replace(/"/g, "&quot;"), '<w:r><w:t>缓存</w:t></w:r>') + '</w:p>').join("") + controls.map((pr, i) => '<w:sdt xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:sdtPr><w:id w:val="' + (40 + i) + '"/>' + pr + '</w:sdtPr><w:sdtContent>' + p("控件" + i) + '</w:sdtContent></w:sdt>').join(""));
    await roundtrip(source, bytes => { const snap = native(bytes).snapshot(), doc = xml(bytes); expect(snap.metadata.word!.fields.map(f => f.instruction.trim())).toEqual(instructions.map(s => s.trim())); expect(snap.metadata.word!.bookmarks.map(b => b.name)).toContain("ParityMark"); for (const token of ["<m:oMath", "<m:f>", "<w:dropDownList", "<w:date", "<w14:checkbox", "<w:text"]) expect(doc).toContain(token); });
  });
  it("retains three native chart families and floating picture geometry after adjacent edits", async () => {
    const parts = unzipSync(fixture(p("图表相邻正文"))), pptx = unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/pptx/09-charts.pptx", import.meta.url))));
    let document = xml(zipSync(parts)), rels = strFromU8(parts["word/_rels/document.xml.rels"]!), types = strFromU8(parts["[Content_Types].xml"]!);
    const drawings: string[] = [];
    for (let i = 1; i <= 3; i++) {
      const original = strFromU8(pptx[`ppt/charts/chart${i}.xml`]!).replace(/<c:externalData[\s\S]*?<\/c:externalData>/, "");
      parts[`word/charts/chart${i}.xml`] = strToU8(original);
      rels = rels.replace("</Relationships>", `<Relationship Id="chart${i}" Type="${R}/chart" Target="charts/chart${i}.xml"/></Relationships>`);
      types = types.replace("</Types>", `<Override PartName="/word/charts/chart${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`);
      drawings.push(`<w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:inline><wp:extent cx="3810000" cy="2540000"/><wp:docPr id="${i}" name="chart${i}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="chart${i}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`);
    }
    const image = unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url))));
    let drawing = strFromU8(image["word/document.xml"]!).match(/<w:drawing[\s\S]*?<\/w:drawing>/)![0];
    const oldId = /r:embed="([^"]+)"/.exec(drawing)![1]!, imageRel = strFromU8(image["word/_rels/document.xml.rels"]!).match(new RegExp('<Relationship[^>]*Id="' + oldId + '"[^>]*/>'))![0], imageTarget = /Target="([^"]+)"/.exec(imageRel)![1]!;
    parts["word/media/fidelity.png"] = image["word/" + imageTarget]!;
    rels = rels.replace("</Relationships>", `<Relationship Id="fidelityImage" Type="${R}/image" Target="media/fidelity.png"/></Relationships>`);
    if (!types.includes('Extension="png"')) types = types.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>');
    drawing = drawing.replace('r:embed="' + oldId + '"', 'r:embed="fidelityImage"').replace(/<wp:inline[^>]*>/, '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>381000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>762000</wp:posOffset></wp:positionV>').replace('</wp:inline>', '</wp:anchor>').replace(/(<wp:docPr)/, '<wp:wrapSquare wrapText="bothSides"/>$1').replace(/(<wp:docPr[^>]*id=")[^"]+/, '$199').replace('<w:drawing>', '<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">');
    document = document.replace('</w:body>', drawings.join("") + '<w:p><w:r>' + drawing + '</w:r></w:p></w:body>'); parts["word/document.xml"] = strToU8(document); parts["word/_rels/document.xml.rels"] = strToU8(rels); parts["[Content_Types].xml"] = strToU8(types);
    await roundtrip(zipSync(parts), bytes => { const drawings = native(bytes).snapshot().metadata.word!.drawings!; expect(drawings.filter(d => d.kind === "chart").map(d => d.kind === "chart" ? d.chart.kind : "").sort()).toEqual(["column", "line", "pie"]); const picture = drawings.find(d => d.kind === "image")!; expect(picture.layout).toMatchObject({ mode: "floating", wrap: "square", behindText: true }); const doc = xml(bytes); for (const token of ['relativeFrom="margin"', 'relativeFrom="page"', '<wp:posOffset>381000</wp:posOffset>', '<wp:posOffset>762000</wp:posOffset>']) expect(doc).toContain(token); });
  });
  it.each(["accept", "reject"] as const)("reviews inline/row/cell/grid revisions atomically with undo: %s", async decision => {
    const cell = (text: string, mark = "") => '<w:tc><w:tcPr>' + mark + '</w:tcPr>' + p(text) + '</w:tc>';
    const rev = '<w:p><w:ins w:id="1" w:author="甲"><w:r><w:t>新增</w:t></w:r></w:ins><w:del w:id="2" w:author="乙"><w:r><w:delText>删除</w:delText></w:r></w:del></w:p>';
    const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/><w:tblGridChange w:id="3" w:author="甲"><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid></w:tblGridChange></w:tblGrid><w:tr><w:trPr><w:ins w:id="4" w:author="甲"/></w:trPr>' + cell("行新增", '<w:cellIns w:id="7" w:author="甲"/>') + cell("B") + '</w:tr><w:tr>' + cell("C", '<w:cellIns w:id="5" w:author="甲"/>') + cell("D", '<w:cellDel w:id="6" w:author="乙"/>') + '</w:tr></w:tbl>';
    const source = fixture(rev + table), count = native(source).snapshot().metadata.word!.revisions.length;
    await roundtrip(source, bytes => { expect(native(bytes).snapshot().metadata.word!.revisions).toHaveLength(0); expect(xml(bytes)).toContain(decision === "accept" ? "新增" : "删除"); }, true, async (session, store) => { await session.reviewRevisions("all", decision); expect(native((await exportChunkedPackageToDocx(store)).bytes).snapshot().metadata.word!.revisions).toHaveLength(0); await session.undo(); expect(native((await exportChunkedPackageToDocx(store)).bytes).snapshot().metadata.word!.revisions).toHaveLength(count); await session.redo(); });
  });
  it.each(["accept", "reject"] as const)("reviews a native deleted row and restores it in one undo: %s", async decision => {
    const cell = (value: string) => '<w:tc>' + p(value) + '</w:tc>';
    const source = fixture('<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid><w:tr><w:trPr><w:del w:id="20" w:author="乙"/></w:trPr>' + cell("删除行") + cell("B") + '</w:tr><w:tr>' + cell("存活行") + cell("D") + '</w:tr></w:tbl>');
    await roundtrip(source, bytes => { expect(native(bytes).snapshot().metadata.word!.revisions).toHaveLength(0); expect(xml(bytes).includes("删除行")).toBe(decision === "reject"); }, true, async (session, store) => { await session.reviewRevisions("all", decision); await session.undo(); expect(native((await exportChunkedPackageToDocx(store)).bytes).snapshot().metadata.word!.revisions).toHaveLength(1); await session.redo(); });
  });
  it("retains independent classic comment ranges after editing and double strict reopening", async () => {
    const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/08-comments-revisions.docx", import.meta.url))), original = native(bytes).snapshot().annotations;
    await roundtrip(bytes, bytes => { const next = native(bytes).snapshot().annotations; expect(next.map(a => [a.status, a.anchor.kind === "text" ? a.anchor.quote : a.anchor.kind])).toEqual(original.map(a => [a.status, a.anchor.kind === "text" ? a.anchor.quote : a.anchor.kind])); expect(xml(bytes, "word/comments.xml")).toContain("<w:comment"); });
  });
  it("preserves classic and modern comments with precise UTF-16 text after edit/undo", async () => {
    await roundtrip(nativeThreadDocxV3Fixture(), bytes => { const snap = native(bytes).snapshot(); expect(snap.annotations).toHaveLength(1); expect(snap.annotations[0]!.anchor).toMatchObject({ kind: "text", quote: "😀" }); expect(xml(bytes, "word/comments.xml")).toContain("第二段漢𠀀"); expect(Object.keys(unzipSync(bytes))).toContain("word/commentsExtended.xml"); });
  });
  it.each(["passive-properties", "opaque-custom-xml"])("preserves compatible native residues byte-for-byte: %s", async kind => {
    const source = kind === "passive-properties" ? nativePropertyContentFixture() : wordNativeContentFixture(true), parts = unzipSync(source);
    await roundtrip(source, bytes => {
      const result = xml(bytes), meta = native(bytes, false).snapshot().metadata.word!; expect(meta.nativeContent!.fragments.length).toBeGreaterThan(0);
      if (kind === "passive-properties") for (const token of ['selected-property', 'selected-run']) expect(result).toContain(token);
      else { const files = unzipSync(bytes); for (const path of ["customXml/item1.xml", "customXml/item2.xml"]) expect(Object.values(files).some(value => strFromU8(value) === strFromU8(parts[path]!))).toBe(true); expect(result).toContain('w:xpath="/data/value"'); }
      // Passive properties reopen strictly; a data-bound control retains its explicit compatible-mode boundary.
      if (kind === "passive-properties") native(bytes); else expect(() => native(bytes)).toThrow(/preserved natively/);
    }, false);
  });
});
