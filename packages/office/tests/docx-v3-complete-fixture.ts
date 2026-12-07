import { readFileSync } from "node:fs";
import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import type { DocumentOperation } from "@doffi/core";
import { exportDocx } from "@doffi/office";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
/** Synthetic public regression source. Native notes/headers are seeded through
 * existing document operations; typography/table/revision XML is authored here. */
export function completeDocxV3Fixture(options: { headings?: number; revisions?: number; tableRows?: number; pages?: number; complexToc?: boolean; tocRows?: number; tocSharedText?: boolean; images?: boolean; preface?: boolean } = {}): Uint8Array {
  const session = createDocumentSession(openDocument(createWordDocument({ documentId: "v3-complete" }), { kind: "document" }));
  const apply = (operations: DocumentOperation[]): void => { session.commit(session.prepare({ protocolVersion: 1, documentId: "v3-complete", baseRevision: session.snapshot().manifest.revision, operations })); };
  apply([
    { op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "正文脚注尾注𠀀" },
    { op: "insertWordNote", nodeId: "paragraph-1", offset: 2, kind: "footnote", text: "脚注内容𠀀" },
    { op: "insertWordNote", nodeId: "paragraph-1", offset: 0, kind: "endnote", text: "尾注内容" },
    { op: "insertWordStory", nodeId: "section-root-1", kind: "header", variant: "default", html: "<p>固定页眉𠀀</p>" },
    { op: "insertWordStory", nodeId: "section-root-1", kind: "footer", variant: "default", html: "<p>固定页脚</p>" },
  ]);
  const files = unzipSync(exportDocx(session).bytes); session.dispose();
  const original = strFromU8(files["word/document.xml"]!), section = original.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/)![0].replace(/<w:docGrid[^>]*\/>/, "").replace("</w:sectPr>", '<w:docGrid w:type="linesAndChars" w:linePitch="360" w:charSpace="0"/></w:sectPr>');
  const first = original.match(/<w:body>([\s\S]*?)<w:sectPr/)![1]!;
  const run = (text: string): string => '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Calibri" w:eastAsia="SimSun" w:cs="Times New Roman"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/></w:rPr><w:t>' + text + '</w:t></w:r>';
  const typography = '<w:p><w:pPr><w:contextualSpacing/><w:spacing w:before="240" w:after="240"/><w:kinsoku/><w:overflowPunct/><w:topLinePunct/><w:snapToGrid/></w:pPr>' + run('中文（标点），句号。ABCéمرحبا𠀀') + '</w:p>';
  const headingCount = options.headings ?? 12, paragraphs = Math.max(headingCount, options.pages ?? headingCount);
  const content = Array.from({ length: paragraphs }, (_, index) => '<w:p><w:pPr>' + (index < headingCount ? '<w:pStyle w:val="V3Heading"/>' : '') + (options.pages ? '<w:pageBreakBefore/>' : '') + '</w:pPr>' + run('章节 ' + (index + 1) + ' 中文𠀀') + '</w:p>').join('');
  const revisions = Array.from({ length: options.revisions ?? 8 }, (_, index) => '<w:p><w:' + (index % 2 ? 'del' : 'ins') + ' w:id="' + (index + 1) + '" w:author="V3 Review" w:date="2026-12-04T00:00:00Z"><w:r><w:' + (index % 2 ? 'delText' : 't') + '>修订 ' + index + '</w:' + (index % 2 ? 'delText' : 't') + '></w:r></w:' + (index % 2 ? 'del' : 'ins') + '></w:p>').join('');
  const rows = Array.from({ length: options.tableRows ?? 90 }, (_, index) => '<w:tr>' + (index ? '<w:tblPrEx><w:tblW w:w="4800" w:type="dxa"/><w:jc w:val="center"/></w:tblPrEx>' : '') + '<w:trPr>' + (index === 0 ? '<w:tblHeader/>' : '<w:gridBefore w:val="1"/><w:wBefore w:w="1200" w:type="dxa"/>') + '</w:trPr>' + Array.from({ length: index ? 2 : 3 }, (_, column) => '<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p>' + run((index === 0 ? '重复表头' : '表格行 ' + index) + '-' + column) + '</w:p></w:tc>').join('') + '</w:tr>').join('');
  const table = '<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' + rows + '</w:tbl>';
  let toc = '<w:p><w:fldSimple w:instr=" TOC \\o &quot;1-3&quot; \\h "><w:r><w:t>目录缓存</w:t></w:r></w:fldSimple></w:p>';
  if (options.complexToc) {
    const count = Math.max(2, options.tocRows ?? headingCount), textRun = (text: string): string => '<w:r><w:t>' + text + '</w:t></w:r>';
    const cached = Array.from({ length: count }, (_, i) => textRun('旧目录缓存 ' + i) + '<w:fldSimple w:instr=" PAGEREF _Toc' + i + ' "><w:r><w:t>' + (i + 1) + '</w:t></w:r></w:fldSimple>');
    toc = '<w:p>' + (options.tocSharedText ? textRun('目录前同段正文') : '') + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + cached[0] + '</w:p>'
      + cached.slice(1, -1).map(row => '<w:p>' + row + '</w:p>').join('') + '<w:p>' + cached[count - 1] + '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + (options.tocSharedText ? textRun('目录后同段正文') : '') + '</w:p>';
  }
  let picture = "";
  if (options.images) {
    const source = unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url)))), xml = strFromU8(source["word/document.xml"]!);
    let drawing = xml.match(/<w:drawing[\s\S]*?<\/w:drawing>/)![0];
    const relationshipId = /r:embed="([^"]+)"/.exec(drawing)![1]!, relation = strFromU8(source["word/_rels/document.xml.rels"]!).match(new RegExp('<Relationship[^>]*Id="' + relationshipId + '"[^>]*/>'))![0], target = /Target="([^"]+)"/.exec(relation)![1]!;
    files["word/media/v3-image.png"] = source["word/" + target]!;
    files["word/_rels/document.xml.rels"] = strToU8(strFromU8(files["word/_rels/document.xml.rels"]!).replace("</Relationships>", '<Relationship Id="rIdV3Image" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/v3-image.png"/></Relationships>'));
    const types = strFromU8(files["[Content_Types].xml"]!); if (!types.includes('Extension="png"')) files["[Content_Types].xml"] = strToU8(types.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'));
    drawing = drawing.replace('r:embed="' + relationshipId + '"', 'r:embed="rIdV3Image"').replace("<w:drawing>", '<w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">');
    picture = '<w:p>' + drawing + '</w:p>';
  }
  files["word/document.xml"] = strToU8(original.replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body>' + (options.preface ? '<w:p><w:r><w:t>Word v3 正文压力验收𠀀</w:t></w:r></w:p>' : '') + toc + first + typography + typography + content + revisions + picture + table + section + '</w:body>'));
  files["word/styles.xml"] = strToU8(strFromU8(files["word/styles.xml"]!).replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="V3Heading"><w:name w:val="V3 Heading"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>'));
  return zipSync(files);
}

export function multiSectionEndnoteDocxV3Fixture(position: "docEnd" | "sectEnd", suppressed: readonly number[] = []): Uint8Array {
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocument({ documentId: "v3-endnote-sections" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: 3 }, (_, i) => `<p data-node-id="p${i}">正文第${i + 1}节</p>` + Array.from({ length: 5 }, (_, j) => `<p data-node-id="p${i}-f${j + 1}" style="break-before:page">第${i + 1}节后续页 ${j + 1}</p>`).join("")).join(""))));
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const apply = (operations: DocumentOperation[]): void => { session.commit(session.prepare({ protocolVersion: 1, documentId: "v3-endnote-sections", baseRevision: session.snapshot().manifest.revision, operations })); };
  apply([{ op: "splitWordSection", nodeId: "p0-f5", breakType: "nextPage" }, { op: "splitWordSection", nodeId: "p1-f5", breakType: "nextPage" }]);
  apply([{ op: "setWordNoteOptions", nodeId: "document-root", kind: "endnote", options: { position, format: "decimal", start: 1, restart: "continuous" } },
    ...Array.from({ length: 3 }, (_, i) => ({ op: "insertWordNote" as const, nodeId: "p" + i, offset: 2, kind: "endnote" as const, text: "尾注正文 " + ["A", "B", "C"][i] }))]);
  if (suppressed.length) apply(suppressed.map(i => ({ op: "setWordSection", nodeId: session.snapshot().metadata.sections![i]!.rootNodeId, changes: { noEndnote: true } })));
  const bytes = exportDocx(session).bytes; session.dispose(); return bytes;
}

export function nativeThreadDocxV3Fixture(): Uint8Array {
  const encoder = new TextEncoder(), decoder = new TextDecoder(), files = new Map(createWordDocument({ documentId: "v3-native-thread" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="paragraph-1">正文😀漢字</p>' + Array.from({ length: 29 }, (_, i) => `<p data-node-id="later${i}" style="break-before:page">后续第${i + 2}页</p>`).join(""))));
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const apply = (operations: DocumentOperation[]): void => { session.commit(session.prepare({ protocolVersion: 1, documentId: "v3-native-thread", baseRevision: session.snapshot().manifest.revision, operations })); };
  apply([{ op: "addAnnotation", annotation: { annotationId: "original", documentId: "v3-native-thread", baseRevision: 0, status: "open", anchor: { kind: "text", nodeId: "paragraph-1", from: 2, to: 4, quote: "😀" }, instruction: "原意见", author: { name: "甲" }, date: "2026-12-04T00:00:00Z" } }]);
  apply([{ op: "addWordCommentReply", nodeId: "paragraph-1", annotationId: "original", html: "<p><strong>第一回复</strong></p><p>第二段漢𠀀</p>", author: { name: "乙" }, date: "2026-12-04T01:00:00Z" }]);
  const bytes = exportDocx(session).bytes; session.dispose(); return bytes;
}
