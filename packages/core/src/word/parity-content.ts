import { parseFragment } from "parse5";
import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import { DocumentError } from "../errors.js";
import { expandSourceCssProperty } from "../document/source-css.js";
import { wordCssProperties } from "./chunk-model.js";
import { wordCssMarks, wordNativeMarkProperties } from "./mark-css.js";
import { builtinWordStyle, validateWordFormat, validateWordProperties } from "./daily-format.js";
import type { WordClipboardContent, WordClipboardParagraph, WordClipboardRun, WordClipboardTable } from "./types.js";
import type { WordFormat, WordStyleInput } from "./word-session.js";

const unsupported = (message: string): never => { throw new DocumentError("UnsupportedFeature", message); };
const invalid = (message: string): never => { throw new DocumentError("InvalidOperation", message); };
const element = (node: Tree.ChildNode): node is Tree.Element => "tagName" in node;
const attribute = (node: Tree.Element, name: string): string | undefined => node.attrs.find(attr => attr.name === name)?.value;
const paragraphTags = new Set("p h1 h2 h3 h4 h5 h6".split(" "));
const containers = new Set(["div", "section"]);
const blockTags = new Set([...paragraphTags, ...containers, "table"]);
const inlineTags = new Set("span strong b em i u s sub sup br".split(" "));
const inlineProperties = new Set([...Object.values(wordNativeMarkProperties), "background-color", "color", "font-size", "font-family", "font-weight", "font-style", "text-decoration-line", "text-decoration-color", "text-decoration-style", "vertical-align", "font-variant", "text-transform", "letter-spacing"]);

/** Parse inert Quick Parts into current typed content. Unrepresentable source
 * semantics fail before the caller starts its single Kernel paste transaction. */
export function wordBuildingBlockContent(html: string): WordClipboardContent {
  if (!html || html.length > 65536) invalid("Invalid building block content.");
  const root = parseFragment(html), allowed = new Set([...blockTags, ...inlineTags, "tbody", "thead", "tfoot", "tr", "td", "th"]);
  const styles = new Map<string, WordStyleInput>();
  let count = 0;
  const css = (node: Tree.Element): Record<string, string> => wordCssProperties(attribute(node, "style") ?? "");
  const styleId = (node: Tree.Element): string | undefined => {
    const value = attribute(node, "data-word-style");
    if (value !== undefined && (!value.trim() || value.length > 1024 || /[\u0000-\u001f]/.test(value))) invalid("Invalid building block style identifier.");
    return value;
  };
  const check = (node: Tree.ChildNode, depth: number): void => {
    if (++count > 10000 || depth > 128) throw new DocumentError("ResourceLimitExceeded", "Building block node/depth budget exceeded.");
    if (!element(node)) return;
    if (!allowed.has(node.tagName)) unsupported("Unsupported building block element: " + node.tagName);
    for (const attr of node.attrs) {
      if (!["style", "class", "colspan", "rowspan", "data-node-id", "data-word-style"].includes(attr.name)) invalid("Unsafe building block attribute.");
      if (attr.name === "class" && attr.value.trim()) unsupported("Building block CSS classes require a document style definition; use data-word-style or inline properties.");
      if (["colspan", "rowspan"].includes(attr.name) && !["td", "th"].includes(node.tagName)) invalid("Cell spans require a table cell.");
    }
    validateWordProperties(css(node)); styleId(node);
    for (const child of node.childNodes) check(child, depth + 1);
  };
  root.childNodes.forEach(node => check(node, 0));

  const paragraph = (children: readonly Tree.ChildNode[], properties: Readonly<Record<string, string>> = {}, paragraphStyle?: string): WordClipboardParagraph => {
    const runs: WordClipboardRun[] = [];
    const visit = (node: Tree.ChildNode, inherited: WordFormat, inheritedStyle?: string): void => {
      if (node.nodeName === "#text") { runs.push({text: (node as Tree.TextNode).value, marks: inherited, ...(inheritedStyle ? {styleId: inheritedStyle} : {})}); return; }
      if (!element(node)) return;
      if (!inlineTags.has(node.tagName)) unsupported("Block elements cannot be flattened into a building block run.");
      const own = {...inherited} as {-readonly [K in keyof WordFormat]: WordFormat[K]};
      if (["strong", "b"].includes(node.tagName)) own.bold = true;
      if (["em", "i"].includes(node.tagName)) own.italic = true;
      if (node.tagName === "u") own.underline = true;
      if (node.tagName === "s") own.strike = true;
      if (node.tagName === "sub" || node.tagName === "sup") own.verticalAlign = node.tagName === "sub" ? "sub" : "super";
      const values = Object.fromEntries(Object.entries(css(node)).flatMap(([property, value]) => expandSourceCssProperty(property, value)));
      for (const property of Object.keys(values)) if (!inlineProperties.has(property)) unsupported("Building block inline property has no current character representation: " + property);
      Object.assign(own, wordCssMarks(values));
      if (values["font-weight"]) {
        const weight=values["font-weight"];
        if (!["inherit","unset","initial","normal","bold","400","600","700","800","900"].includes(weight)) unsupported("Unsupported building block character weight.");
        own.bold=["inherit","unset"].includes(weight)?inherited.bold??false:/^(?:bold|[6-9]00)$/.test(weight);
      }
      if (values["font-style"]) {
        const style=values["font-style"];
        if(!["inherit","unset","initial","normal","italic"].includes(style))unsupported("Unsupported building block character slant.");
        own.italic=["inherit","unset"].includes(style)?inherited.italic??false:style==="italic";
      }
      if (values["font-family"]) for (const role of ["ascii", "hAnsi", "eastAsia", "cs"] as const) if (values["--word-font-" + role] === undefined) own[role] = values["font-family"];
      if (values["text-decoration-line"]) {
        if (values["text-decoration-line"].includes("overline")) unsupported("Building block overline has no current character representation.");
        own.underline = values["text-decoration-line"].includes("underline"); own.strike = values["text-decoration-line"].includes("line-through");
      }
      if (values["text-decoration-style"]) own.underlineStyle = ({solid:"single", double:"double", dotted:"dotted", dashed:"dash", wavy:"wave"} as Record<string,string>)[values["text-decoration-style"]] ?? unsupported("Unsupported building block underline style.");
      validateWordFormat(own);
      const characterStyle = styleId(node) ?? inheritedStyle;
      if (node.tagName === "br") runs.push({text:"\n",marks:own,...characterStyle ? {styleId:characterStyle} : {}});
      else node.childNodes.forEach(child => visit(child, own, characterStyle));
    };
    children.forEach(child => visit(child, {}));
    const breaks=runs.some(run=>run.text?.includes("\n"));
    if(breaks&&properties["white-space"]&&!["pre","pre-wrap","break-spaces"].includes(properties["white-space"]))unsupported("Explicit building block line breaks require a preserved-whitespace paragraph.");
    return {kind:"paragraph",runs,properties:{...breaks?{"white-space":"pre-wrap"}:{},...properties},...paragraphStyle ? {styleId:paragraphStyle} : {}};
  };
  type Block = WordClipboardParagraph | WordClipboardTable;
  const flow = (children: readonly Tree.ChildNode[], inCell = false): Block[] => {
    const result: Block[] = []; let pending: Tree.ChildNode[] = [];
    const flush = (): void => { if (pending.some(node => element(node) || node.nodeName === "#text" && (node as Tree.TextNode).value.trim())) result.push(paragraph(pending)); pending = []; };
    for (const node of children) {
      if (!element(node) || inlineTags.has(node.tagName)) { pending.push(node); continue; }
      flush();
      if (paragraphTags.has(node.tagName)) {
        let id = styleId(node);
        if (!id && node.tagName !== "p") {
          const level = Number(node.tagName[1]); id = "QuickPartHeading" + level;
          styles.set(id, {...builtinWordStyle("Heading" + level),styleId:id});
        }
        result.push(paragraph(node.childNodes,css(node),id));
      } else if (containers.has(node.tagName)) {
        const nested = node.childNodes.some(child => element(child) && blockTags.has(child.tagName));
        if (nested) {
          if (Object.keys(css(node)).length || styleId(node)) unsupported("Styled building block wrappers need a current structural container representation.");
          result.push(...flow(node.childNodes,inCell));
        } else result.push(paragraph(node.childNodes,css(node),styleId(node)));
      } else if (node.tagName === "table") {
        if (inCell) unsupported("Nested building block tables are not represented by the current clipboard contract.");
        result.push(table(node));
      } else unsupported("Table structure occurs outside a building block table.");
    }
    flush(); return result;
  };
  const table = (node: Tree.Element): WordClipboardTable => {
    const rows: Tree.Element[] = [];
    for (const child of node.childNodes) {
      if (!element(child)) { if (child.nodeName === "#text" && (child as Tree.TextNode).value.trim()) unsupported("Text outside building block table cells."); continue; }
      if (child.tagName === "tr") rows.push(child);
      else if (child.tagName === "tbody") {
        if (Object.keys(css(child)).length || styleId(child)) unsupported("Table row-group formatting has no current clipboard representation.");
        for (const row of child.childNodes) { if (element(row) && row.tagName === "tr") rows.push(row); else if (element(row) || row.nodeName === "#text" && (row as Tree.TextNode).value.trim()) unsupported("Invalid building block row group."); }
      } else unsupported("Table header/footer groups need native row properties and cannot be flattened.");
    }
    if (!rows.length) invalid("A building block table needs rows.");
    const occupied = new Map<number, Set<number>>(); let columns = 0;
    const data = rows.map((row,index) => {
      if (Object.keys(css(row)).length || styleId(row)) unsupported("Table row formatting has no current clipboard representation.");
      let column = 0;
      const cells = row.childNodes.filter((child): child is Tree.Element => element(child) && ["td","th"].includes(child.tagName));
      if (!cells.length || row.childNodes.some(child => element(child) && !cells.includes(child) || child.nodeName === "#text" && (child as Tree.TextNode).value.trim())) unsupported("A building block row needs representable cells.");
      return cells.map(cell => {
        if (styleId(cell)) unsupported("Named cell styles have no current clipboard representation; use inline cell properties.");
        const span = (name: string): number => { const raw=attribute(cell,name)?.trim(); if(raw===undefined)return 1; const value=Number(raw); if(!/^\d+$/.test(raw)||!Number.isSafeInteger(value)||value<1||value>10000)invalid("Invalid building block cell span."); return value; };
        const colspan=span("colspan"),rowspan=span("rowspan");
        while (occupied.get(index)?.has(column)) column++;
        if(index+rowspan>rows.length||column+colspan>10000)invalid("Building block cell span exceeds its table.");
        if(Math.max(columns,column+colspan)*rows.length>10000)throw new DocumentError("ResourceLimitExceeded","Building block table grid exceeds its budget.");
        for(let r=index;r<index+rowspan;r++){const used=occupied.get(r)??new Set<number>();for(let c=column;c<column+colspan;c++){if(used.has(c))invalid("Overlapping building block cell spans.");used.add(c);}occupied.set(r,used);}
        column+=colspan;columns=Math.max(columns,column);
        if(columns*rows.length>10000)throw new DocumentError("ResourceLimitExceeded","Building block table grid exceeds its budget.");
        const contents=flow(cell.childNodes,true) as WordClipboardParagraph[];
        return {paragraphs:contents.length?contents:[paragraph([])],properties:{...cell.tagName==="th"?{"font-weight":"bold"}:{},...css(cell)},...colspan>1?{colspan}:{},...rowspan>1?{rowspan}:{}};
      });
    });
    return {kind:"table",rows:data,widths:Array(columns).fill(72),properties:css(node),...styleId(node)?{styleId:styleId(node)!}:{}};
  };
  const content = flow(root.childNodes);
  if (!content.length) invalid("The building block is empty.");
  return {version:2,blocks:content,...styles.size?{styles:[...styles.values()]}:{}};
}
