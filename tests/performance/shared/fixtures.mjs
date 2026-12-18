import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { completeDocxV3Fixture } from "../../fidelity/shared/docx-v3-complete-fixture.ts";
import { presentationV3Png } from "../../fidelity/shared/presentation-v3-harness.mjs";
import { complexWorkbook } from "../stress/large-xlsx.mjs";

export const seed = 0x5eed1234;
export const sizes = {
  standard: { word: 40, excel: 5000, ppt: 30 },
  heavy: { word: 150, excel: 50000, ppt: 100 },
  ultra: { word: 3000, excel: 500000, ppt: 300 },
};
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const repeat = (count, fn) => Array.from({ length: count }, (_, i) => fn(i + 1)).join("");
function example(name) {
  return unzipSync(readFileSync(new URL("../../../examples/" + name, import.meta.url)));
}
function xml(parts, path) {
  return strFromU8(parts[path]);
}
function update(parts, path, find, replacement) {
  const old = xml(parts, path);
  if (typeof find === "string" ? !old.includes(find) : !find.test(old))
    throw Error("Missing fixture element in " + path);
  parts[path] = strToU8(old.replace(find, replacement));
}
function append(parts, path, tag, value) {
  update(parts, path, "</" + tag + ">", value + "</" + tag + ">");
}
function relation(id, kind, target) {
  return '<Relationship Id="' + id + '" Type="' + rel + "/" + kind + '" Target="' + target + '"/>';
}
function type(parts, path, kind) {
  append(
    parts,
    "[Content_Types].xml",
    "Types",
    '<Override PartName="/' +
      path +
      '" ContentType="application/vnd.openxmlformats-officedocument.' +
      kind +
      '+xml"/>',
  );
}
function word(pages) {
  const light = pages === 40,
    headings = light ? 12 : pages === 150 ? 60 : 150;
  const threads = light ? 15 : pages === 150 ? 60 : 150;
  const parts = unzipSync(
    completeDocxV3Fixture({
      headings,
      revisions: light ? 20 : 80,
      tableRows: light ? 48 : 120,
      images: true,
    }),
  );
  const path = "word/document.xml",
    source = xml(parts, path);
  const table = source
    .match(/<w:tbl>.*?<\/w:tbl>/s)[0]
    .replaceAll('<w:gridBefore w:val="1"/>', "")
    .replaceAll(/<w:tr>(.*?)<\/w:tr>/gs, (row, body) => {
      if (body.includes("tblHeader")) return row;
      return row.replace(
        "<w:tc>",
        '<w:tc><w:tcPr><w:vMerge w:val="' +
          (body.includes("表格行 1-") ? "restart" : "continue") +
          '"/></w:tcPr><w:p/></w:tc><w:tc>',
      );
    });
  const image = source.match(/<w:drawing.*?<\/w:drawing>/s)[0];
  const revisions = source.match(/<w:p><w:(?:del|ins) .*?<\/w:p>/gs);
  const toc = source.match(/<w:p><w:fldSimple.*?<\/w:p>/s)[0];
  const section = source.match(/<w:sectPr>.*?<\/w:sectPr>/s)[0];
  const text = (t) => "<w:r><w:t>" + t + "</w:t></w:r>";
  const images = light ? 6 : 24,
    tables = light ? 2 : pages === 150 ? 4 : 15;
  const count = pages - tables * (light ? 2 : 6);
  // Keep a small navigation cluster at the front, with the remaining
  // destinations and annotation anchors spaced through the document.
  const titles = new Set(
    Array.from({ length: headings }, (_, i) =>
      i < 11 ? i + 1 : 11 + Math.round(((count - 11) * (i - 10)) / (headings - 11)),
    ),
  );
  const marks = new Map(
    Array.from({ length: threads }, (_, i) => [1 + Math.floor((i * count) / threads), i + 1]),
  );
  let state = seed;
  const body = repeat(count, (i) => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    const title = titles.has(i);
    const mark = marks.get(i);
    let page =
      "<w:p><w:pPr>" +
      (title ? '<w:pStyle w:val="V3Heading"/>' : "") +
      (i > 1 ? "<w:pageBreakBefore/>" : "") +
      "</w:pPr>" +
      text("章节 " + i + " Daily report " + state) +
      "</w:p>";
    page +=
      "<w:p>" +
      (mark ? '<w:commentRangeStart w:id="' + mark + '"/>' : "") +
      text("项目进度 Project plan #" + i + "# ") +
      (mark
        ? '<w:commentRangeEnd w:id="' + mark + '"/><w:r><w:commentReference w:id="' + mark + '"/></w:r>'
        : "") +
      "<w:r><w:rPr><w:b/></w:rPr><w:t>工作台性能</w:t></w:r>" +
      text(
        " 数据分析和日常协同编辑。The quarterly review covers product design, delivery and feedback. ".repeat(
          4,
        ),
      ) +
      "</w:p>";
    if (i === 1) page += toc;
    if (pages === 3000 && i % 48 === 0) page += "<w:p>" + text("分节小结 Section " + i) + "</w:p>";
    if (i <= revisions.length) page += revisions[i - 1];
    if (i <= images) {
      let drawing = image.replace('id="1"', 'id="' + i + '"');
      if (i % 2)
        drawing = drawing
          .replace(
            "<wp:inline>",
            '<wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>1800000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
          )
          .replace("<wp:docPr", '<wp:wrapSquare wrapText="bothSides"/><wp:docPr')
          .replace("</wp:inline>", "</wp:anchor>");
      page += "<w:p><w:r>" + drawing + "</w:r>" + text("图表说明 Report " + i) + "</w:p>";
    }
    if ((i - 2) % Math.ceil(count / tables) === 0) page += table;
    return page;
  });
  update(parts, path, /<w:body>.*?<\/w:body>/s, "<w:body>" + body + section + "</w:body>");
  update(
    parts,
    "word/footer1.xml",
    "</w:ftr>",
    '<w:p><w:fldSimple w:instr=" PAGE ">' + text("1") + "</w:fldSimple></w:p></w:ftr>",
  );
  parts["word/comments.xml"] = strToU8(
    '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      repeat(
        threads,
        (i) =>
          '<w:comment w:id="' +
          i +
          '" w:author="Review" w:date="2026-01-01T00:00:00Z"><w:p>' +
          text("批注 " + i) +
          "</w:p></w:comment>",
      ) +
      "</w:comments>",
  );
  type(parts, "word/comments.xml", "wordprocessingml.comments");
  append(
    parts,
    "word/_rels/document.xml.rels",
    "Relationships",
    relation("comments", "comments", "comments.xml"),
  );
  return parts;
}

function excel(rows) {
  const parts = example("xlsx/07-three-charts.xlsx"),
    pics = example("xlsx/08-images-shapes.xlsx"),
    notes = example("xlsx/09-classic-notes.xlsx");
  const sheet = "xl/worksheets/sheet1.xml",
    drawing = "xl/drawings/drawing1.xml";
  const sheets = rows === 5000 ? 3 : 4,
    formulas = rows / 5;
  const headers =
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + rel + '">';
  const rowXml = repeat(
    rows,
    (r) =>
      '<row r="' +
      r +
      '">' +
      repeat(20, (c) => {
        const ref = String.fromCharCode(64 + c) + r,
          open = '<c r="' + ref + '"';
        if (c === 3) return open + ' t="inlineStr"><is><t>项目' + (r % 32) + "</t></is></c>";
        if (c === 4 && r < 100)
          return open + ' t="inlineStr"><is><r><rPr><b/></rPr><t>Sales</t></r><r><t>业绩</t></r></is></c>';
        const f =
          c === 20 && r <= formulas ? (r === 1 ? "A1+Sheet2!A1" : "T" + (r - 1) + "+B" + r) : undefined;
        return (
          open +
          (c === 5 ? ' s="3"' : "") +
          ">" +
          (f ? "<f>" + f + "</f>" : "") +
          "<v>" +
          (c === 5 ? 45000 + (r % 300) : (seed + r * c) % 9999) +
          "</v></c>"
        );
      }) +
      "</row>",
  );
  const rules = [
    '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFF00"/><color rgb="FF00FF00"/></colorScale>',
    '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF5482DE"/></dataBar>',
    '<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>',
  ]
    .map(
      (rule, i) =>
        '<conditionalFormatting sqref="' +
        "FGH"[i] +
        "2:" +
        "FGH"[i] +
        rows +
        '"><cfRule type="' +
        ["colorScale", "dataBar", "iconSet"][i] +
        '" priority="' +
        (i + 1) +
        '">' +
        rule +
        "</cfRule></conditionalFormatting>",
    )
    .join("");
  parts[sheet] = strToU8(
    headers +
      '<dimension ref="A1:T' +
      rows +
      '"/><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetData>' +
      rowXml +
      '</sheetData><mergeCells count="1"><mergeCell ref="Q4:R4"/></mergeCells>' +
      rules +
      '<drawing r:id="drawing"/><legacyDrawing r:id="legacy"/></worksheet>',
  );
  for (let s = 2; s <= sheets; s++) {
    const path = "xl/worksheets/sheet" + s + ".xml";
    parts[path] = strToU8(
      headers + '<sheetData><row r="1"><c r="A1"><v>' + s + "</v></c></row></sheetData></worksheet>",
    );
    type(parts, path, "spreadsheetml.worksheet");
    append(
      parts,
      "xl/workbook.xml",
      "sheets",
      '<sheet name="Sheet' + s + '" sheetId="' + s + '" r:id="sheet' + s + '"/>',
    );
    append(
      parts,
      "xl/_rels/workbook.xml.rels",
      "Relationships",
      relation("sheet" + s, "worksheet", "worksheets/sheet" + s + ".xml"),
    );
  }
  const anchors = xml(parts, drawing).match(/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/gs);
  if (rows === 5000) {
    delete parts["xl/charts/chart3.xml"];
    update(parts, "[Content_Types].xml", /<Override [^>]+chart3.xml[^>]*>/, "");
    update(parts, "xl/drawings/_rels/drawing1.xml.rels", /<Relationship Id="chart3"[^>]*>/, "");
  }
  const picture = xml(pics, drawing).match(/<xdr:oneCellAnchor>.*?<\/xdr:oneCellAnchor>/s)[0];
  update(
    parts,
    drawing,
    /<xdr:oneCellAnchor>.*<\/xdr:oneCellAnchor>/s,
    anchors.slice(0, rows === 5000 ? 2 : 3).join("") +
      repeat(2, (i) =>
        picture.replace('id="1"', 'id="' + (10 + i) + '"').replace("<xdr:row>2", "<xdr:row>" + (14 * i + 6)),
      ),
  );
  parts["xl/media/blue.png"] = pics["xl/media/blue.png"];
  append(
    parts,
    "xl/drawings/_rels/drawing1.xml.rels",
    "Relationships",
    relation("image", "image", "../media/blue.png"),
  );
  for (const path of ["xl/comments/comment1.xml", "xl/drawings/comments.vml"]) parts[path] = notes[path];
  append(
    parts,
    "xl/worksheets/_rels/sheet1.xml.rels",
    "Relationships",
    relation("legacy", "vmlDrawing", "../drawings/comments.vml") +
      relation("notes", "comments", "../comments/comment1.xml"),
  );
  type(parts, "xl/comments/comment1.xml", "spreadsheetml.comments");
  append(
    parts,
    "[Content_Types].xml",
    "Types",
    '<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
  );
  return parts;
}

function ppt(count) {
  const parts = example("pptx/10-notes.pptx"),
    comments = example("pptx/11-classic-comments.pptx");
  const [rich, placeholders, shapes, groups, connectors, pictures, tables, charts] = [
    "01-rich-text",
    "02-theme-placeholders",
    "04-shapes",
    "05-groups",
    "06-connectors",
    "07-images",
    "08-table-merges",
    "09-charts",
  ].map((name) => example("pptx/" + name + ".pptx"));
  const mainRels = "ppt/_rels/presentation.xml.rels",
    master = "ppt/slideMasters/slideMaster1.xml";
  const layout = "ppt/slideLayouts/slideLayout1.xml",
    layoutRels = "ppt/slideLayouts/_rels/slideLayout1.xml.rels";
  const notes = xml(parts, "ppt/notesSlides/notesSlide1.xml"),
    notesRel = xml(parts, "ppt/notesSlides/_rels/notesSlide1.xml.rels");
  for (let n = 2; n <= 4; n++) {
    const target = layout.replace("1.xml", n + ".xml");
    parts[target] = strToU8(
      (n === 2 ? xml(placeholders, target) : xml(parts, layout)).replace("Layout 1", "Layout " + n),
    );
    parts[layoutRels.replace("1.xml", n + ".xml")] = parts[layoutRels];
    type(parts, target, "presentationml.slideLayout");
    append(
      parts,
      master,
      "p:sldLayoutIdLst",
      '<p:sldLayoutId id="' + (2147483648 + n) + '" r:id="layout' + n + '"/>',
    );
    append(
      parts,
      "ppt/slideMasters/_rels/slideMaster1.xml.rels",
      "Relationships",
      relation("layout" + n, "slideLayout", "../slideLayouts/slideLayout" + n + ".xml"),
    );
  }
  parts["ppt/commentAuthors.xml"] = comments["ppt/commentAuthors.xml"];
  type(parts, "ppt/commentAuthors.xml", "presentationml.commentAuthors");
  append(parts, mainRels, "Relationships", relation("authors", "commentAuthors", "commentAuthors.xml"));
  for (const path of Object.keys(pictures).filter((p) => p.startsWith("ppt/media/")))
    parts[path] = pictures[path];
  parts["ppt/media/sample.png"] = presentationV3Png(1920, 1080);
  append(
    parts,
    "[Content_Types].xml",
    "Types",
    xml(pictures, "[Content_Types].xml")
      .match(/<Override [^>]+media[^>]+>/g)
      .join(""),
  );
  const order = [
    rich,
    shapes,
    tables,
    charts,
    groups,
    connectors,
    pictures,
    placeholders,
    pictures,
    tables,
    pictures,
    charts,
    tables,
    pictures,
    charts,
    tables,
    pictures,
    pictures,
    tables,
    charts,
    tables,
    pictures,
    pictures,
    charts,
    tables,
    pictures,
    tables,
    pictures,
    charts,
    rich,
  ];
  for (let n = 1; n <= count; n++) {
    const source = order[(n - 1) % order.length],
      path = "ppt/slides/slide" + n + ".xml",
      rels = "ppt/slides/_rels/slide" + n + ".xml.rels";
    const note = "ppt/notesSlides/notesSlide" + n + ".xml";
    parts[path] = strToU8(
      xml(source, "ppt/slides/slide1.xml")
        .replace("Slide 1", "Slide " + n)
        .replace("</p:sld>", '<p:transition spd="fast"><p:fade/></p:transition></p:sld>'),
    );
    parts[rels] = strToU8(
      xml(source, "ppt/slides/_rels/slide1.xml.rels").replace(
        "slideLayout1.xml",
        "slideLayout" + (((n - 1) % 4) + 1) + ".xml",
      ),
    );
    parts[note] = strToU8(notes.replace("<a:t>", "<a:t>第 " + n + " 页 "));
    parts["ppt/notesSlides/_rels/notesSlide" + n + ".xml.rels"] = strToU8(
      notesRel.replace("slide1.xml", "slide" + n + ".xml"),
    );
    append(
      parts,
      rels,
      "Relationships",
      relation("notes", "notesSlide", "../notesSlides/notesSlide" + n + ".xml"),
    );
    if (n > 1) {
      type(parts, path, "presentationml.slide");
      type(parts, note, "presentationml.notesSlide");
      append(
        parts,
        "ppt/presentation.xml",
        "p:sldIdLst",
        '<p:sldId id="' + (255 + n) + '" r:id="slide' + n + '"/>',
      );
      append(parts, mainRels, "Relationships", relation("slide" + n, "slide", "slides/slide" + n + ".xml"));
    }
    if (source === charts) {
      const chart = "ppt/charts/chart" + n + ".xml";
      parts[chart] = charts["ppt/charts/chart1.xml"];
      const data = "ppt/embeddings/data" + n + ".xlsx";
      parts[data] = charts["ppt/embeddings/data1.xlsx"];
      parts["ppt/charts/_rels/chart" + n + ".xml.rels"] = strToU8(
        xml(charts, "ppt/charts/_rels/chart1.xml.rels").replace("data1.xlsx", "data" + n + ".xlsx"),
      );
      append(
        parts,
        "[Content_Types].xml",
        "Types",
        '<Override PartName="/' +
          data +
          '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
      );
      type(parts, chart, "drawingml.chart");
      update(parts, rels, "chart1.xml", "chart" + n + ".xml");
    }
    if (count > 30 || n <= 10) {
      const comment = "ppt/comments/comment" + n + ".xml";
      parts[comment] = strToU8(
        xml(comments, "ppt/comments/comment1.xml").replace('idx="1"', 'idx="' + n + '"'),
      );
      type(parts, comment, "presentationml.comments");
      append(
        parts,
        rels,
        "Relationships",
        relation("comment", "comments", "../comments/comment" + n + ".xml"),
      );
    }
  }
  return parts;
}

export function externalPath(format) {
  return process.env["DOFFI_BENCH_" + { word: "DOCX", excel: "XLSX", ppt: "PPTX" }[format]];
}
export function fixture(format, tier) {
  const external = externalPath(format);
  const size = sizes[tier][format];
  const bytes = external
    ? readFileSync(external)
    : format === "excel" && tier === "ultra"
      ? complexWorkbook(size)
      : zipSync({ word, excel, ppt }[format](size), { level: 1, mtime: new Date(2000, 0, 1) });
  return { bytes, external: Boolean(external), size };
}
