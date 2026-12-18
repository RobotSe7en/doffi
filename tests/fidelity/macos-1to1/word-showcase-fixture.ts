import { strToU8, zipSync } from "./word-zip.js";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const esc = (s: string): string => s.replaceAll("&", "&amp;").replaceAll('"', "&quot;").replaceAll("<", "&lt;");
export const wordRun = (text: string, properties = ""): string => `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ""}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`;
export const wordParagraph = (contents: string, properties = ""): string => `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ""}${contents}</w:p>`;
export const wordField = (instruction: string, cached = "cache"): string => `<w:fldSimple w:instr="${esc(instruction)}">${wordRun(cached)}</w:fldSimple>`;
/** Independent Transitional OOXML; no SDK document model or exporter builds this input. */
export function macosWordDocx(body: string, options: { section?: string; background?: string; settings?: string; additions?: Record<string, string | Uint8Array> } = {}): Uint8Array {
  const wrap = (tag: string, value: string): string => `<w:${tag} xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="${W14}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">${value}</w:${tag}>`;
  const parts: Record<string, string | Uint8Array> = {
    "word/document.xml": wrap("document", (options.background ? `<w:background w:color="${options.background}"/>` : "") + `<w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>${options.section ?? ""}</w:sectPr></w:body>`),
    "word/styles.xml": wrap("styles", '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Doffi Sans SC" w:hAnsi="Doffi Sans SC" w:eastAsia="Doffi Sans SC"/><w:sz w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'),
    "word/settings.xml": wrap("settings", options.settings ?? ""),
    ...options.additions,
  };
  const types = Object.keys(parts).filter(path => !path.endsWith(".rels")).map(path => {
    const part = path.slice(5, -4), type = path.startsWith("customXml/") ? "application/xml" : path.endsWith(".png") ? "image/png" : "application/vnd.openxmlformats-officedocument.wordprocessingml." + (part === "document" ? "document.main" : part) + "+xml";
    return `<Override PartName="/${path}" ContentType="${type}"/>`;
  }).join("");
  parts["[Content_Types].xml"] = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${types}</Types>`;
  parts["_rels/.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
  parts["word/_rels/document.xml.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + Object.keys(parts).filter(path => path !== "word/document.xml" && (path === "word/styles.xml" || path === "word/settings.xml" || path === "word/numbering.xml" || path === "word/header.xml" || path === "word/footer.xml" || path.startsWith("customXml/"))).map((path, index) => `<Relationship Id="part${index}" Type="${R}/${path.startsWith("customXml/") ? "customXml" : path.slice(5, -4)}" Target="${path.startsWith("word/") ? path.slice(5) : "../" + path}"/>`).join("") + `</Relationships>`;
  return zipSync(Object.fromEntries(Object.entries(parts).map(([path, value]) => [path, typeof value === "string" ? strToU8(value) : value])));
}
export function macosWordShowcase(): Uint8Array {
  const ruby = '<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="zh-CN"/></w:rubyPr><w:rt>' + wordRun("pīn yīn zhǐ nán") + '</w:rt><w:rubyBase>' + wordRun("拼音指南") + '</w:rubyBase></w:ruby></w:r>';
  const main = wordParagraph(wordRun("首"), '<w:framePr w:dropCap="drop" w:lines="3" w:hSpace="120"/>') + wordParagraph(wordRun("字下沉与") + ruby + wordField(" EQ \\o\\ac(○,甲) ", "甲") + wordRun("发光效果", '<w:shadow/><w14:glow w14:rad="76200"><w14:srgbClr w14:val="4472C4"/></w14:glow><w14:reflection/>') + wordRun("示例段落", '<w:eastAsianLayout w:combine="1" w:combineBrackets="round"/>') + wordRun("用于验证多行文字环绕首字下沉的视觉布局效果。"));
  const rows = [["项目", "金额"], ["第一季度", "120"], ["第二季度", "380"], ["合计", ""]].map((cells, row) => '<w:tr>' + cells.map((text, column) => '<w:tc><w:tcPr>' + (!row && !column ? '<w:tcBorders><w:tl2br w:val="single" w:sz="8" w:color="185ABD"/></w:tcBorders>' : '') + '</w:tcPr>' + wordParagraph(row === 3 && column === 1 ? wordField(' =SUM(ABOVE) ', '0') : wordRun(text)) + '</w:tc>').join('') + '</w:tr>').join('');
  return macosWordDocx(main + wordParagraph(wordRun("独立正文第二段落用于行号和页面纵向对齐。")) + '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' + rows + '</w:tbl>', { background: 'FFF8E7', section: '<w:vAlign w:val="center"/><w:lnNumType w:countBy="1" w:start="1" w:distance="360" w:restart="newPage"/>' });
}
export function macosWordWave2(): Uint8Array {
  const art = wordRun("三维渐变艺术字标题", '<w:sz w:val="48"/><w14:textFill><w14:gradFill><w14:gsLst><w14:gs w14:pos="0"><w14:srgbClr w14:val="FFC000"/></w14:gs><w14:gs w14:pos="100000"><w14:srgbClr w14:val="C00000"/></w14:gs></w14:gsLst><w14:lin w14:ang="8100000"/></w14:gradFill></w14:textFill><w14:props3d><w14:bevelT w14:prst="circle" w14:w="38100" w14:h="38100"/></w14:props3d><w14:scene3d><w14:camera w14:prst="orthographicFront"/></w14:scene3d>');
  const fields = [wordField(' CITATION Zha2025 ', '[cache]'), wordField(' BIBLIOGRAPHY ', 'bibliography cache'), wordField(' XE "排版引擎:分页算法" ', ''), wordField(' INDEX \\c "2" \\h "A" ', 'index cache'), wordField(' TA \\l "民法典第577条" \\s "民法典" \\c 2 ', ''), wordField(' TOA \\h \\c 2 ', 'toa cache'), wordField(' IF 9 > 3 "达标" "未达标" '), wordField(' SYMBOL 9733 \\u '), wordField(' = 2026 \\* CHINESENUM3 ', '0'), wordField(' TEMPLATE ', 'tpl')].map(value => wordParagraph(value)).join('');
  const border = ['top','left','bottom','right'].map(side => `<w:${side} w:val="stars" w:sz="16" w:space="18" w:color="2F5496"/>`).join('');
  const bib = '<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="\\GB.XSL"><b:Source><b:Tag>Zha2025</b:Tag><b:SourceType>JournalArticle</b:SourceType><b:Title>浏览器端高保真文档布局引擎</b:Title><b:Year>2025</b:Year><b:JournalName>软件学报</b:JournalName><b:Author><b:Author><b:NameList><b:Person><b:Last>张</b:Last><b:First>伟</b:First></b:Person></b:NameList></b:Author></b:Author></b:Source></b:Sources>';
  const numbering = `<w:numbering xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml"><w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape style="width:11pt;height:11pt"><v:imagedata r:id="bullet"/></v:shape></w:pict></w:numPicBullet><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlPicBulletId w:val="0"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const bullet = new Uint8Array([137,80,78,71,13,10,26,10,0,0,0,13,73,72,68,82,0,0,0,1,0,0,0,1,8,4,0,0,0,181,28,12,2,0,0,0,11,73,68,65,84,120,218,99,252,255,31,0,3,3,2,0,239,154,67,105,0,0,0,0,73,69,78,68,174,66,96,130]);
  return macosWordDocx(wordParagraph(art) + wordParagraph(wordRun("图片项目符号条目"), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + fields + '<w:tbl><w:tblPr><w:tblLayout w:type="autofit"/></w:tblPr><w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="2400"/><w:gridCol w:w="1800"/></w:tblGrid><w:tr>' + ['A','Long content','B'].map(text => '<w:tc>' + wordParagraph(wordRun(text)) + '</w:tc>').join('') + '</w:tr></w:tbl>', { section: '<w:pgBorders w:offsetFrom="page">' + border + '</w:pgBorders>', settings: '<w:attachedTemplate r:id="template"/>', additions: { 'word/_rels/settings.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="template" Type="${R}/attachedTemplate" TargetMode="External" Target="CorpTemplate.dotx"/></Relationships>`, 'customXml/item1.xml': bib, 'word/numbering.xml': numbering, 'word/media/bullet.png': bullet, 'word/_rels/numbering.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="bullet" Type="${R}/image" Target="media/bullet.png"/></Relationships>` } });
}
export function macosWordTypography(): Uint8Array {
  return macosWordDocx(wordParagraph(
    wordRun('DoubleStrike', '<w:dstrike/><w:u w:val="single" w:color="CC0000"/>')
    + wordRun('HiddenSecret', '<w:vanish/>') + wordRun('Raised', '<w:position w:val="12"/>') + wordRun('Base')
    + wordRun('着重点', '<w:em w:val="dot"/>') + wordRun('Boxed', '<w:bdr w:val="single" w:sz="6" w:space="0" w:color="224466"/>')
    + wordRun('Alpha Beta', '<w:u w:val="words"/>') + wordRun('fi 123', '<w14:ligatures w14:val="standardContextual"/><w14:numForm w14:val="oldStyle"/>')));
}
