import { drawingWrapFixture } from "./word-drawing-wrap-fixture.js";
import { readFileSync } from "node:fs";
import { floatingTableFixture } from "./word-floating-table-fixture.js";
import { strFromU8, strToU8, unzipSync, zipSync } from "./word-zip.js";
export type MacosWrapVariant = "center" | "right" | "snapToChars" | "linesAndChars" | "long" | "multi";
export const centerWrapText = "中英协作 ABCdef 𠀀\u{e0100} 😀 文字沿对象两侧排列，保留同一段落和准确选区。 ";
/** Native inputs for the six macOS centered-object scenarios. Image bytes and
 * its independent DrawingML come from the existing public producer fixture. */
export function macosCenteredObjectFixture(kind: "drawing" | "table" | "image", repeat = 36): Uint8Array {
  if (kind === "table") {
    const parts = unzipSync(floatingTableFixture('<w:tblpPr w:horzAnchor="text" w:vertAnchor="text" w:tblpXSpec="center" w:tblpY="1" w:leftFromText="120" w:rightFromText="120" w:bottomFromText="120"/>', 1));
    parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:tr>", '<w:tr><w:trPr><w:trHeight w:val="1400" w:hRule="exact"/></w:trPr>').replace("AFTER text wraps beside the table. ", centerWrapText.repeat(repeat)));
    return zipSync(parts);
  }
  const parts = unzipSync(macosCenteredWrapFixture("center"));
  let xml = strFromU8(parts["word/document.xml"]!).replace('<w:jc w:val="center"/>', "").replace(/<w:t xml:space="preserve">[\s\S]*?<\/w:t>/, '<w:t xml:space="preserve">' + centerWrapText.repeat(repeat) + '</w:t>');
  if (kind === "image") {
    const media = unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url)))), image = Object.keys(media).find(path => path.startsWith("word/media/") && path.endsWith(".png"))!;
    const graphic = strFromU8(media["word/document.xml"]!).match(/<a:graphic>[\s\S]*?<\/a:graphic>/)![0].replace(/r:embed="[^"]+"/g, 'r:embed="centerImage"');
    xml = xml.replace("<w:drawing ", '<w:drawing xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" ').replace(/<a:graphic>[\s\S]*?<\/a:graphic>/, graphic);
    parts["word/media/center.png"] = media[image]!;
    parts["word/_rels/document.xml.rels"] = strToU8(strFromU8(parts["word/_rels/document.xml.rels"]!).replace("</Relationships>", '<Relationship Id="centerImage" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/center.png"/></Relationships>'));
    let types = strFromU8(parts["[Content_Types].xml"]!); if (!types.includes('Extension="png"')) types = types.replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'); parts["[Content_Types].xml"] = strToU8(types);
  }
  parts["word/document.xml"] = strToU8(xml); return zipSync(parts);
}
/** The macOS centered-wrap observations expressed as native OOXML, without an editing model. */
export function macosCenteredWrapFixture(variant: MacosWrapVariant): Uint8Array {
  const files = unzipSync(drawingWrapFixture({ count: variant === "multi" ? 2 : 1 }));
  let xml = strFromU8(files["word/document.xml"]!);
  const drawings = [...xml.matchAll(/<w:drawing[\s\S]*?<\/w:drawing>/g)].map((match, index) => {
    let drawing = match[0].replaceAll('cx="2032000"', 'cx="1270000"').replaceAll('cy="1270000"', 'cy="914400"').replaceAll('distL="12700"', 'distL="76200"').replaceAll('distR="12700"', 'distR="76200"').replaceAll('distL="38100"', 'distL="76200"').replaceAll('distR="50800"', 'distR="76200"').replaceAll('distT="25400"', 'distT="38100"').replaceAll('distB="38100"', 'distB="63500"');
    if (variant === "multi") drawing = drawing.replaceAll('cx="1270000"', 'cx="635000"').replace('<wp:align>center</wp:align>', '<wp:posOffset>' + (100 + index * 50) * 12700 + '</wp:posOffset>');
    return '<w:r>' + drawing + '</w:r>';
  }).join("");
  const value = variant === "long" ? 'A'.repeat(2000) : '中英协作 ABCdef 𠀀\u{e0100} 😀 文字沿对象两侧排列，保留同一段落和准确选区。 '.repeat(5);
  const properties = '<w:spacing w:before="0" w:after="0" w:line="320" w:lineRule="exact"/>' + (variant === "center" || variant === "right" ? '<w:jc w:val="' + variant + '"/>' : '');
  const grid = variant === "snapToChars" || variant === "linesAndChars" ? '<w:docGrid w:type="' + variant + '" w:linePitch="320" w:charSpace="0"/>' : '';
  xml = xml.replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body><w:p><w:pPr>' + properties + '</w:pPr>' + drawings + '<w:r><w:t xml:space="preserve">' + value + '</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="8400" w:h="10000"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>' + grid + '</w:sectPr></w:body>');
  files["word/document.xml"] = strToU8(xml); return zipSync(files);
}
