import {ClipboardSemantics} from "./clipboard-semantics.js";
import { wordClipboardRunText, cleanWordClipboardText, wordParagraphContentEnd, validateWordClipboardContent, wordStage3MarkKeys, wordCssMarks, wordCssProperties, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { htmlClipboardImage } from "./clipboard-images.js";
import type { WordClipboardImage, WordClipboardContent, WordClipboardParagraph, WordClipboardRun, WordClipboardTable, WordKernelSession, WordNodeView } from "@doffi/core";
import type { WordV3Selection } from "./selection.js";
export interface WordV3PasteData { readonly images?: readonly Blob[]; readonly text?: string; readonly html?: string; readonly content?: WordClipboardContent }
const escape = (text: string): string => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const markKeys = wordStage3MarkKeys;
/** Bounded synchronous source projection. No asset bytes are read or hashed here. */
export function wordV3ClipboardContent(session: WordKernelSession, selection: WordV3Selection): WordClipboardContent | undefined {
  const ordered = selection.ordered(); if (!ordered) return undefined;
  const [start, end] = ordered, descriptors = session.getStyles().word.chunks, a = descriptors.findIndex(d => d.chunkId === start.chunkId), b = descriptors.findIndex(d => d.chunkId === end.chunkId);
  if (a < 0 || b < a || b - a >= 4) return undefined;
  const shared=session.getStyles(),resolver=new SourceStyleResolver([shared.themeCss],DEFAULT_DOCUMENT_READ_LIMITS),usedStyles=new Set<string>(),usedNumbering=new Set<string>();
  const blocks: (WordClipboardParagraph | WordClipboardTable)[] = []; let count = 0;
  const selected = (chunkId: string, node: WordNodeView): { from: number; to: number } | undefined => {
    const point = { chunkId, nodeId: node.nodeId, offset: 0 };
    if (selection.compare({ ...point, offset: node.text!.length }, start) < 0 || selection.compare(point, end) > 0) return undefined;
    return { from: chunkId === start.chunkId && node.nodeId === start.nodeId ? start.offset : 0, to: chunkId === end.chunkId && node.nodeId === end.nodeId ? end.offset : node.text!.length };
  };
  let semantics:ClipboardSemantics;
  const paragraph = (node: WordNodeView, range: { from: number; to: number }): WordClipboardParagraph => {
    const runs: WordClipboardRun[] = [];
    for (const run of node.runs ?? []) {
      const from = Math.max(range.from, run.from), to = Math.min(range.to, run.to); if (to <= from) continue;
      const css:Record<string,string>={}; for(const path of run.path) { for(const name of (path.attributes.class??"").split(/\s+/))Object.assign(css,resolver.specifiedClass(name));Object.assign(css,wordCssProperties(path.attributes.style??"")); } const characterStyle = [...run.path].reverse().map(path=>path.attributes["data-word-style"]).find(id=>shared.word.metadata.word!.styles.some(style=>style.styleId===id&&style.kind==="character"));if(characterStyle)usedStyles.add(characterStyle);
      const values: Record<string, import("@doffi/core").KernelValue> = { ...wordCssMarks(css), ...(css["font-weight"]!==undefined?{bold:/bold|^[6-9]00$/.test(css["font-weight"])}:{}), ...(css["font-style"]!==undefined?{italic:css["font-style"]==="italic"}:{}), ...(css["text-decoration-line"]!==undefined?{underline:css["text-decoration-line"].includes("underline"),strike:css["--word-dstrike"]!=="1"&&css["text-decoration-line"].includes("line-through")}:{}), ...Object.fromEntries(["ascii","hAnsi","eastAsia","cs"].filter(role=>css["--word-font-"+role]!==undefined).map(role=>[role,css["--word-font-"+role]])),...run.sourceMarks, ...run.marks }, marks = Object.fromEntries(markKeys.filter(key => values[key] !== undefined && values[key] !== null && (typeof values[key] !== "string" || !/[;{}]|url\s*\(|expression\s*\(/i.test(values[key] as string)) && (key !== "hyperlink" || typeof values[key] === "string" && /^(?:https?:|mailto:)/i.test(values[key] as string))).map(key => [key, values[key]]));
      if (run.embed?.kind === "img") {
        const attrs = run.embed.source.attributes, ref = session.getStyles().word.assets[attrs.src ?? ""];
        if (ref) runs.push({ ...semantics.project(run.embed), ...(characterStyle?{styleId:characterStyle}:{}), image: { path: ref.path, sha256: ref.sha256, mimeType: ref.mimeType, width: dimension(attrs.width), height: dimension(attrs.height), ...(attrs.alt ? { alt: attrs.alt } : {}) }, marks });
      } else if(run.embed?.kind==="field"||run.embed?.kind==="note-ref"||run.embed?.kind==="drawing"){
        const embedded=semantics.project(run.embed);if(embedded)runs.push({...embedded,marks});
      } else if (!run.embed) runs.push({ ...(characterStyle?{styleId:characterStyle}:{}), text: cleanWordClipboardText(run.text.slice(from - run.from, to - run.from)), marks });
      else if (run.embed.kind === "tab" || run.embed.kind === "br") runs.push({ text: run.embed.kind === "tab" ? "\t" : "\n", marks });
    }
    const span=runs.reduce((size,run)=>size+(run.text?.length??1),0);
    const comments=semantics.comments(node.nodeId,range.from,Math.min(range.to,wordParagraphContentEnd(node)),span);
    if (start.chunkId === end.chunkId && start.nodeId === end.nodeId && (start.offset > 0 || end.offset < wordParagraphContentEnd(node))) return { kind: "paragraph", runs, ...(comments.length?{comments}:{}) };
    const properties: Record<string, string> = {};
    for (const [key, val] of Object.entries(node.properties)) if (key.startsWith("css:") && /^(?:text-align|line-height|text-indent|margin-|padding-|direction|border|background-color|break-|widows|orphans|--word-)/.test(key.slice(4)) && typeof val === "string") properties[key.slice(4)] = val;
    const tabs=shared.word.metadata.word!.tabs.find(tab=>tab.paragraphNodeId===node.nodeId), paragraphMark=node.runs?.find(run=>run.embed?.kind==="paragraph-mark")?.embed?.source.attributes.style;
    return { kind: "paragraph", runs, ...(comments.length?{comments}:{}), ...(tabs?{tabs:{defaultInterval:tabs.defaultInterval,stops:tabs.stops}}:{}), ...(paragraphMark?{paragraphMark:wordCssProperties(paragraphMark)}:{}), ...(node.attributes["data-word-style"] ? { styleId: node.attributes["data-word-style"] } : {}), ...(Object.keys(properties).length ? { properties } : {}), ...(node.attributes["data-word-numbering"] ? { numberingId: node.attributes["data-word-numbering"], level: Number.isInteger(Number(node.attributes["data-word-level"])) ? Math.min(8, Math.max(0, Number(node.attributes["data-word-level"]))) : 0 } : {}) };
  };
  for (let i = a; i <= b; i++) {
    const descriptor = descriptors[i]!; if (descriptor.sectionIndex === undefined) continue;
    const view = session.getChunk(descriptor.chunkId); if (!view) return undefined;
    semantics=new ClipboardSemantics(session,view);
    const visit = (node: WordNodeView): void => {
      if (++count > 500) return;
      if (node.text !== undefined) { const range = selected(view.chunkId, node); if (range) blocks.push(paragraph(node, range)); return; }
      if (node.kind === "table") {
        const rows = node.children.flatMap(n => n.kind === "row" ? [n] : n.children.filter(n => n.kind === "row")), paras: WordNodeView[] = [];
        const collect = (n: WordNodeView): void => { if (n.text !== undefined) paras.push(n); else n.children.forEach(collect); }; collect(node);
        if (paras.length && paras.every(p => { const r = selected(view.chunkId, p); return r?.from === 0 && r.to >= wordParagraphContentEnd(p); })) {
          count += paras.length;
          blocks.push({ kind: "table",...(node.attributes["data-word-style"]?{styleId:node.attributes["data-word-style"]}:{}),properties:Object.fromEntries(Object.entries(node.properties).filter(([key,value])=>key.startsWith("css:")&&typeof value==="string").map(([key,value])=>[key.slice(4),value as string])), ...(Array.isArray(node.properties.grid) ? { widths: node.properties.grid as readonly number[] } : {}), rows: rows.map(row => row.children.filter(n => n.kind === "cell").map(cell => {
            const children: WordNodeView[] = []; const collectCell = (n: WordNodeView): void => { if (n.text !== undefined) children.push(n); else n.children.forEach(collectCell); }; collectCell(cell);
            return { properties:Object.fromEntries(Object.entries(cell.properties).filter(([key,value])=>key.startsWith("css:")&&typeof value==="string").map(([key,value])=>[key.slice(4),value as string])), paragraphs: children.map(p => paragraph(p, { from: 0, to: p.text!.length })), ...(cell.attributes.colspan ? { colspan: Number(cell.attributes.colspan) } : {}), ...(cell.attributes.rowspan ? { rowspan: Number(cell.attributes.rowspan) } : {}) };
          })) }); return;
        }
      }
      node.children.forEach(visit);
    };
    view.blocks.forEach(visit); if (count > 500) return undefined;
  }
  const collect=(paragraph:WordClipboardParagraph):void=>{if(paragraph.styleId)usedStyles.add(paragraph.styleId);if(paragraph.numberingId)usedNumbering.add(paragraph.numberingId);};for(const block of blocks)if(block.kind==="paragraph")collect(block);else {if(block.styleId)usedStyles.add(block.styleId);for(const row of block.rows)for(const cell of row)cell.paragraphs.forEach(collect);}
  const definitions=shared.word.metadata.word!.styles,queue=[...usedStyles];for(let index=0;index<queue.length;index++){const definition=definitions.find(style=>style.styleId===queue[index]);for(const ref of[definition?.basedOn,definition?.nextStyleId,definition?.linkedStyleId])if(ref&&!usedStyles.has(ref)){usedStyles.add(ref);queue.push(ref);}}
  const runKey=(key:string):boolean=>/^(?:font-|color$|background-color$|text-(?:decoration|transform)|vertical-align$|letter-spacing$|word-spacing$|--word-(?:font|run|kerning|language|bold|italic|opentype|dstrike|underline)|--office-)/.test(key);
  const styles=definitions.filter(style=>usedStyles.has(style.styleId)&&style.kind!=="numbering").map(style=>{const css=resolver.specifiedClass(style.cssClass),font=resolver.specifiedClass(style.components?.r??style.runCssClass??style.cssClass);return{styleId:style.styleId,kind:style.kind as "paragraph"|"character"|"table",...Object.fromEntries(["name","aliases","basedOn","nextStyleId","linkedStyleId","outlineLevel","qFormat","uiPriority","hidden","semiHidden","unhideWhenUsed","locked","rowBandSize","columnBandSize"].filter(key=>(style as Record<string,unknown>)[key]!==undefined).map(key=>[key,(style as Record<string,unknown>)[key]])),...Object.fromEntries(["table","cell","row"].filter(role=>style.components?.[role as "table"|"cell"|"row"]).map(role=>[role,resolver.specifiedClass(style.components![role as "table"|"cell"|"row"]!)])),font:Object.fromEntries(Object.entries(font).filter(([key])=>runKey(key))),paragraph:style.components?.p?resolver.specifiedClass(style.components.p):Object.fromEntries(Object.entries(css).filter(([key])=>!runKey(key)&&(style.kind!=="table"||!/^(?:padding|border|table-|width$|vertical-align$|break-inside$|--word-(?:row|table|border))/.test(key)))),...(style.conditions?{conditions:style.conditions.map(condition=>({region:condition.region,...(!condition.components?{properties:resolver.specifiedClass(condition.cssClass)}:{}),...Object.fromEntries(Object.entries(condition.components??{}).map(([role,name])=>[role==="p"?"paragraph":role==="r"?"font":role,resolver.specifiedClass(name!)]))}))}:{})};});
  const result = { version: 2 as const, blocks, ...(styles.length?{styles}:{}),...(usedNumbering.size?{numbering:shared.word.metadata.word!.numbering.filter(n=>usedNumbering.has(n.numberingId)).map(n=>({...n,css:n.levels.map(l=>`.${l.cssClass}{${Object.entries(resolver.specifiedClass(l.cssClass)).map(([k,v])=>k+":"+v).join(";")}}`).join("\n")}))}:{}) }; try { validateWordClipboardContent(result); return result; } catch { return undefined; }
}
/** Explicit copy boundary: source projection above remains synchronous and never reads media. */
export async function authorizeWordV3ClipboardImages(session: WordKernelSession, content: WordClipboardContent): Promise<WordClipboardContent> {
  const assets = new Map<string, Uint8Array>(); let total = 0;
  const paragraph = async (p: WordClipboardParagraph): Promise<WordClipboardParagraph> => { const runs: WordClipboardRun[] = []; for (const run of p.runs) { if (!run.image || run.image.bytes) { runs.push(run); continue; } const image = run.image, ref = session.getStyles().word.assets[image.path ?? ""]; if (!ref || ref.sha256 !== image.sha256) throw new Error("Clipboard image is not authorized by this document."); let bytes = assets.get(ref.sha256); if (!bytes) { if (ref.byteLength + total > 64 * 1024 * 1024) throw new Error("Word clipboard media exceeds 64 MiB."); bytes = new Uint8Array((await session.loadAsset(ref.sha256)).bytes); total += bytes.length; assets.set(ref.sha256, bytes); } runs.push({ ...run, image: { ...image, bytes } }); } return { ...p, runs }; };
  const blocks: (WordClipboardParagraph | WordClipboardTable)[] = []; for (const block of content.blocks) { if (block.kind === "paragraph") blocks.push(await paragraph(block)); else { const rows: Array<Array<WordClipboardTable["rows"][number][number]>> = []; for (const row of block.rows) { const cells: Array<WordClipboardTable["rows"][number][number]> = []; for (const cell of row) { const paragraphs: WordClipboardParagraph[] = []; for (const p of cell.paragraphs) paragraphs.push(await paragraph(p)); cells.push({ ...cell, paragraphs }); } rows.push(cells); } blocks.push({ ...block, rows }); } } const result = { ...content, blocks }; validateWordClipboardContent(result); return result;
}
function clipboardJson(content: WordClipboardContent): string { return JSON.stringify(content, (_key, value: unknown) => { if (!(value instanceof Uint8Array)) return value; let binary = ""; for (let offset = 0; offset < value.length; offset += 8192) binary += String.fromCharCode(...Array.from(value.subarray(offset,offset+8192))); return { wordBytes: btoa(binary) }; }); }
function clipboardJsonRevive(key: string, value: unknown): unknown { if (key !== "bytes" || !value || typeof value !== "object" || Array.isArray(value) || Object.keys(value).length !== 1 || typeof (value as {wordBytes?:unknown}).wordBytes !== "string") return value; const encoded = (value as {wordBytes:string}).wordBytes; if (encoded.length > 16 * 1024 * 1024 || encoded.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/.test(encoded)) throw new Error("Invalid Word clipboard media encoding."); const binary = atob(encoded), bytes = new Uint8Array(binary.length); for(let index=0;index<bytes.length;index++) bytes[index]=binary.charCodeAt(index); return bytes; }
/** Semantic HTML is useful to other apps; the escaped data attribute preserves all four font roles internally. */
export function wordV3ClipboardHtml(content: WordClipboardContent): string {
  const p = (paragraph: WordClipboardParagraph): string => "<p>" + paragraph.runs.map(run => {
    if (run.image) return escape(run.image.alt ?? "[Image]");
    const m = run.marks ?? {}, styles = [m.background ? `background-color:${m.background}` : "",m.color ? `color:${m.color}` : "", m.fontSize ? `font-size:${typeof m.fontSize === "number" ? m.fontSize + "pt" : m.fontSize}` : "", m.ascii ? `font-family:${m.ascii}` : ""].filter(Boolean).join(";");
    let value = escape(cleanWordClipboardText(wordClipboardRunText(run))).replace(/\n/g, "<br>"); if (m.bold) value = "<strong>" + value + "</strong>"; if (m.italic) value = "<em>" + value + "</em>"; if (m.underline) value = "<u>" + value + "</u>"; if (m.strike) value = "<s>" + value + "</s>";
    if (styles) value = '<span style="' + escape(styles) + '">' + value + "</span>"; if (m.hyperlink) value = '<a href="' + escape(m.hyperlink) + '">' + value + "</a>"; return value;
  }).join("") + "</p>";
  return '<div data-doffi-word-v3-clipboard="' + escape(clipboardJson(content)) + '">' + content.blocks.map(block => block.kind === "paragraph" ? p(block) : "<table>" + block.rows.map(row => "<tr>" + row.map(cell => '<td colspan="' + (cell.colspan ?? 1) + '" rowspan="' + (cell.rowspan ?? 1) + '">' + cell.paragraphs.map(p).join("") + "</td>").join("") + "</tr>").join("") + "</table>").join("") + "</div>";
}
export function parseWordV3Clipboard(data: WordV3PasteData | WordClipboardContent | string, document: Document, images:readonly WordClipboardImage[]=[]): WordClipboardContent {
  if (typeof data === "string") data = { text: data };
  if ("version" in data) { validateWordClipboardContent(data); return data; }
  if (data.content) { validateWordClipboardContent(data.content); return data.content; }
  if (data.html) {
    if (data.html.length > 16 * 1024 * 1024) throw new Error("Word clipboard HTML exceeds its budget.");
    // An inert template keeps every external HTML resource disconnected,
    // including srcset and nested frames before the allow-list walk.
    const template = document.createElement("template");
    template.innerHTML=data.html;
    const parsed = template.content, internal = parsed.querySelector("[data-doffi-word-v3-clipboard]");
    let nextImage=0;
    if (internal) {
      let value: unknown;
      try { value = JSON.parse(internal.getAttribute("data-doffi-word-v3-clipboard")!, clipboardJsonRevive); }
      catch (error) { if (!(error instanceof SyntaxError)) throw error; }
      if (value !== undefined) { validateWordClipboardContent(value); return value; }
    }
    parsed.querySelectorAll("script,style,iframe,object,embed,svg,math,link,meta,template,noscript").forEach(node => node.remove());
    const blocks: (WordClipboardParagraph | WordClipboardTable)[] = [];
    const inline = (root: Node, inherited: NonNullable<WordClipboardRun["marks"]> = {}): WordClipboardRun[] => {
      if (root.nodeType === 3) return [{ text: cleanWordClipboardText(root.textContent ?? ""), marks: inherited }];
      if (root.nodeType !== 1) return [];
      const e = root as HTMLElement, tag = e.tagName.toLowerCase();
      if (tag==="img") {
        const image=htmlClipboardImage(e,()=>images[nextImage++]);
        return image?[{image}]:[];
      }
      if (["script", "style", "iframe", "object", "embed"].includes(tag)) return [];
      if (tag === "br") return [{ text: "\n", marks: inherited }];
      const marks: Record<string, any> = { ...inherited };
      if (["b", "strong"].includes(tag)) marks.bold = true; if (["i", "em"].includes(tag)) marks.italic = true; if (tag === "u") marks.underline = true; if (["s", "del", "strike"].includes(tag)) marks.strike = true;
      const style = e.style;
      const values:Record<string,string>={}; for(let index=0;index<style.length;index++){const key=style.item(index);values[key]=style.getPropertyValue(key);} Object.assign(marks,wordCssMarks(Object.fromEntries(Object.entries(values).filter(([key,value])=>key!=="background-color"||!/^(?:transparent|rgba\(0,\s*0,\s*0,\s*0\))$/i.test(value)))));
      if (!/url\s*\(|expression\s*\(|javascript:|vbscript:/i.test(e.getAttribute("style") ?? "")) {
        if (/bold|^[6-9]00$/.test(style.fontWeight)) marks.bold = true; if (style.fontStyle === "italic") marks.italic = true; if ((style.textDecoration.includes("underline") || style.textDecorationLine.includes("underline"))) marks.underline = true;
        if (style.textDecoration.includes("line-through") || style.textDecorationLine.includes("line-through")) marks.strike = true;
        if (style.backgroundColor && !/^(?:transparent|rgba\(0,\s*0,\s*0,\s*0\))$/i.test(style.backgroundColor) && !/[;{}]|url\s*\(|expression\s*\(/i.test(style.backgroundColor)) marks.background = style.backgroundColor;
        if (style.color && !/[;{}]|url\s*\(|expression\s*\(/i.test(style.color)) marks.color = style.color; if (style.fontSize && !/[;{}]|url\s*\(|expression\s*\(/i.test(style.fontSize)) marks.fontSize = style.fontSize;
        if (style.fontFamily && !/[;{}]|url\s*\(|expression\s*\(/i.test(style.fontFamily)) for (const role of ["ascii", "hAnsi", "eastAsia", "cs"]) marks[role] = style.fontFamily;
      }
      const href = e.getAttribute("href"); if (tag === "a" && href && /^(?:https?:|mailto:)/i.test(href.trim())) marks.hyperlink = href.trim();
      return [...root.childNodes].flatMap(child => inline(child, marks));
    };
    const paragraph = (e: HTMLElement): WordClipboardParagraph => {
      const properties: Record<string, string> = {};
      for (const key of ["text-align", "line-height", "text-indent", "margin-left", "margin-right", "margin-top", "margin-bottom", "padding-left", "direction"]) { const value = e.style.getPropertyValue(key); if (value && !/[;{}]|url\s*\(|expression\s*\(/i.test(value)) properties[key] = value; }
      const level = Math.min(8, Math.max(0, [...ancestors(e)].filter(n => /^(OL|UL)$/.test(n.tagName)).length - 1));
      if (e.tagName === "LI") properties["margin-left"] = `${18 * (level + 1)}pt`;
      return { kind: "paragraph", runs: inline(e), ...(Object.keys(properties).length ? { properties } : {}), ...(/^H[1-6]$/.test(e.tagName) ? { styleId: "Heading" + e.tagName.slice(1) } : {}) };
    };
    const visit = (root: HTMLElement|DocumentFragment): void => {
      let pending: Node[] = []; const flush = (): void => { if (pending.length) { const runs = pending.flatMap(node => inline(node)); if (runs.some(run => run.image || run.text?.trim())) blocks.push({ kind: "paragraph", runs }); pending = []; } };
      for (const child of root.childNodes) {
        if (child.nodeType !== 1) { pending.push(child); continue; }
        const e = child as HTMLElement;
        if (e.tagName === "TABLE") {
          flush();
          const rows = [...(e as HTMLTableElement).rows].filter(row => row.cells.length > 0).map(row => [...row.cells].map(cell => {
            const cellParagraphs = [...cell.children].filter(child => /^(P|H[1-6]|LI|BLOCKQUOTE)$/.test(child.tagName)).map(child => paragraph(child as HTMLElement));
            return { paragraphs: cellParagraphs.length ? cellParagraphs : [paragraph(cell)], ...(cell.colSpan > 1 ? { colspan: cell.colSpan } : {}), ...(cell.rowSpan > 1 ? { rowspan: cell.rowSpan } : {}) };
          }));
          if (rows.length) blocks.push({ kind: "table", rows });
        }
        else if (/^(P|H[1-6]|LI|BLOCKQUOTE|PRE)$/.test(e.tagName)) { flush(); blocks.push(paragraph(e)); }
        else if (/^(DIV|SECTION|ARTICLE|UL|OL)$/.test(e.tagName)) { flush(); visit(e); }
        else pending.push(e);
      }
      flush();
    };
    visit(parsed); const result = { version: 1 as const, blocks }; validateWordClipboardContent(result); if (blocks.length) return result;
  }
  if(images.length) {
    const result:WordClipboardContent={version:1,blocks:[{kind:"paragraph",runs:images.map(image=>({image}))}]};
    validateWordClipboardContent(result);return result;
  }
  const result = { version: 1 as const, blocks: cleanWordClipboardText(data.text ?? "").split(/\r\n|\n/).map(text => ({ kind: "paragraph" as const, runs: [{ text }] })) }; validateWordClipboardContent(result); return result;
}
function* ancestors(element: HTMLElement): Iterable<HTMLElement> { for (let parent = element.parentElement; parent; parent = parent.parentElement) yield parent; }

function dimension(raw: string | undefined): number { const n = Number.parseFloat(raw ?? ""); return Number.isFinite(n) && n > 0 ? n : 96; }
