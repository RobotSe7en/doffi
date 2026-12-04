import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import type { DocumentOperation } from "@doffi/core";
import { exportDocx } from "@doffi/office";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
/** Synthetic public regression source. Native notes/headers are seeded through
 * existing document operations; typography/table/revision XML is authored here. */
export function completeDocxV3Fixture(options: { headings?: number; revisions?: number; tableRows?: number; pages?: number } = {}): Uint8Array {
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
  const toc = '<w:p><w:fldSimple w:instr=" TOC \\o &quot;1-3&quot; \\h "><w:r><w:t>目录缓存</w:t></w:r></w:fldSimple></w:p>';
  files["word/document.xml"] = strToU8(original.replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body>' + toc + first + typography + typography + content + revisions + table + section + '</w:body>'));
  files["word/styles.xml"] = strToU8(strFromU8(files["word/styles.xml"]!).replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="V3Heading"><w:name w:val="V3 Heading"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>'));
  return zipSync(files);
}
