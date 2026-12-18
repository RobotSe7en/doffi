import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const wrapper = (tag: string, content: string): string => `<w:${tag} xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">${content}</w:${tag}>`;
const paragraph = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const nativeSection = (extra = ""): string => `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${extra}</w:sectPr>`;
/** Independent native ZIP/XML source; no editor or native exporter seeds it. */
function nativeParts(body: string, additions: Record<string, string> = {}): Record<string, Uint8Array> {
  const parts: Record<string, string> = {
    "word/document.xml": wrapper("document", `<w:body>${body}</w:body>`),
    "word/styles.xml": wrapper("styles", '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Noto Sans CJK SC" w:hAnsi="Noto Sans CJK SC" w:eastAsia="Noto Sans CJK SC"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif" w:eastAsia="Noto Serif CJK SC"/></w:rPr></w:style>'),
    "word/settings.xml": wrapper("settings", '<w:defaultTabStop w:val="720"/>'),
    ...additions,
  };
  const type = (name: string): string => name === "document" ? "document.main" : name.startsWith("header") ? "header" : name.startsWith("footer") ? "footer" : name;
  parts["[Content_Types].xml"] = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' + Object.keys(parts).map(path => `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type(path.slice(5,-4))}+xml"/>`).join("") + '</Types>';
  parts["_rels/.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
  parts["word/_rels/document.xml.rels"] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + Object.keys(parts).filter(path => path.startsWith("word/") && path !== "word/document.xml").map(path => { const name = path.slice(5,-4), kind = name.startsWith("header") ? "header" : name.startsWith("footer") ? "footer" : name; return `<Relationship Id="${name}" Type="${R}/${kind}" Target="${path.slice(5)}"/>`; }).join("") + '</Relationships>';
  return Object.fromEntries(Object.entries(parts).map(([path, xml]) => [path, strToU8(xml)]));
}
export function completeDocxV3Fixture(options: { headings?: number; revisions?: number; tableRows?: number; pages?: number; complexToc?: boolean; tocRows?: number; tocSharedText?: boolean; images?: boolean; preface?: boolean } = {}): Uint8Array {
  const files = nativeParts('<w:p><w:r><w:endnoteReference w:id="1"/></w:r><w:r><w:t>正文</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t>脚注尾注𠀀</w:t></w:r></w:p>' + nativeSection('<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>'), {
    "word/header1.xml": wrapper("hdr", paragraph("固定页眉𠀀")),
    "word/footer1.xml": wrapper("ftr", paragraph("固定页脚")),
    "word/footnotes.xml": wrapper("footnotes", '<w:footnote w:id="1">' + paragraph("脚注内容𠀀") + '</w:footnote>'),
    "word/endnotes.xml": wrapper("endnotes", '<w:endnote w:id="1">' + paragraph("尾注内容") + '</w:endnote>'),
  });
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
  const sections = Array.from({ length: 3 }, (_, i) => {
    const props = nativeSection(suppressed.includes(i) ? '<w:noEndnote/>' : '');
    return '<w:p><w:r><w:t>正文</w:t></w:r><w:r><w:endnoteReference w:id="' + (i+1) + '"/></w:r><w:r><w:t>第' + (i+1) + '节</w:t></w:r></w:p>'
      + Array.from({ length: 5 }, (_, j) => '<w:p><w:pPr><w:pageBreakBefore/>' + (i < 2 && j === 4 ? props : '') + '</w:pPr><w:r><w:t>第' + (i+1) + '节后续页 ' + (j+1) + '</w:t></w:r></w:p>').join('') + (i === 2 ? props : '');
  }).join('');
  return zipSync(nativeParts(sections, {
    "word/endnotes.xml": wrapper("endnotes", ["A", "B", "C"].map((label,i) => '<w:endnote w:id="' + (i+1) + '">' + paragraph('尾注正文 ' + label) + '</w:endnote>').join('')),
    "word/settings.xml": wrapper("settings", '<w:endnotePr><w:pos w:val="' + position + '"/><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="continuous"/></w:endnotePr>'),
  }));
}

export function nativeThreadDocxV3Fixture(): Uint8Array {
  const body = '<w:p><w:r><w:t>正文</w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>😀</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t>漢字</w:t></w:r></w:p>'
    + Array.from({ length: 29 }, (_, i) => '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>后续第' + (i+2) + '页</w:t></w:r></w:p>').join('') + nativeSection();
  const files = nativeParts(body, {
    "word/comments.xml": wrapper("comments", '<w:comment w:id="0" w:author="甲" w:date="2026-12-04T00:00:00Z"><w:p w14:paraId="00000001"><w:r><w:t>原意见</w:t></w:r></w:p></w:comment><w:comment w:id="1" w:author="乙" w:date="2026-12-04T01:00:00Z"><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>第一回复</w:t></w:r></w:p>' + '<w:p w14:paraId="00000002"><w:r><w:t>第二段漢𠀀</w:t></w:r></w:p>' + '</w:comment>'),
  });
  files["word/commentsExtended.xml"] = strToU8('<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="00000001" w15:done="0"/><w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="0"/></w15:commentsEx>');
  files["word/_rels/document.xml.rels"] = strToU8(strFromU8(files["word/_rels/document.xml.rels"]!).replace('</Relationships>', '<Relationship Id="commentsExtended" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>'));
  files["[Content_Types].xml"] = strToU8(strFromU8(files["[Content_Types].xml"]!).replace('</Types>', '<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.ms-word.commentsExtended+xml"/></Types>'));
  return zipSync(files);
}
