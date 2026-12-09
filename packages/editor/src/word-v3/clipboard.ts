import { cleanWordClipboardText, validateWordClipboardContent } from "@doffi/core";
import type { WordClipboardContent, WordClipboardParagraph, WordClipboardRun, WordClipboardTable, WordKernelSession, WordNodeView } from "@doffi/core";
import type { WordV3Selection } from "./selection.js";
export interface WordV3PasteData { readonly text?: string; readonly html?: string; readonly content?: WordClipboardContent }
const escape = (text: string): string => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const markKeys = ["bold", "italic", "underline", "strike", "background", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink"] as const;
/** Bounded synchronous source projection. No asset bytes are read or hashed here. */
export function wordV3ClipboardContent(session: WordKernelSession, selection: WordV3Selection): WordClipboardContent | undefined {
  const ordered = selection.ordered(); if (!ordered) return undefined;
  const [start, end] = ordered, descriptors = session.getStyles().word.chunks, a = descriptors.findIndex(d => d.chunkId === start.chunkId), b = descriptors.findIndex(d => d.chunkId === end.chunkId);
  if (a < 0 || b < a || b - a >= 4) return undefined;
  const blocks: (WordClipboardParagraph | WordClipboardTable)[] = []; let count = 0;
  const selected = (chunkId: string, node: WordNodeView): { from: number; to: number } | undefined => {
    const point = { chunkId, nodeId: node.nodeId, offset: 0 };
    if (selection.compare({ ...point, offset: node.text!.length }, start) < 0 || selection.compare(point, end) > 0) return undefined;
    return { from: chunkId === start.chunkId && node.nodeId === start.nodeId ? start.offset : 0, to: chunkId === end.chunkId && node.nodeId === end.nodeId ? end.offset : node.text!.length };
  };
  const paragraph = (node: WordNodeView, range: { from: number; to: number }): WordClipboardParagraph => {
    const runs: WordClipboardRun[] = [];
    for (const run of node.runs ?? []) {
      const from = Math.max(range.from, run.from), to = Math.min(range.to, run.to); if (to <= from) continue;
      const values = { ...run.sourceMarks, ...run.marks }, marks = Object.fromEntries(markKeys.filter(key => values[key] !== undefined && values[key] !== null && (typeof values[key] !== "string" || !/[;{}]|url\s*\(|expression\s*\(/i.test(values[key] as string)) && (key !== "hyperlink" || typeof values[key] === "string" && /^(?:https?:|mailto:)/i.test(values[key] as string))).map(key => [key, values[key]]));
      if (run.embed?.kind === "img") {
        const attrs = run.embed.source.attributes, ref = session.getStyles().word.assets[attrs.src ?? ""];
        if (ref) runs.push({ image: { path: ref.path, sha256: ref.sha256, mimeType: ref.mimeType, width: dimension(attrs.width), height: dimension(attrs.height), ...(attrs.alt ? { alt: attrs.alt } : {}) }, marks });
      } else if (!run.embed) runs.push({ text: cleanWordClipboardText(run.text.slice(from - run.from, to - run.from)), marks });
      else if (run.embed.kind === "tab" || run.embed.kind === "br") runs.push({ text: run.embed.kind === "tab" ? "\t" : "\n", marks });
    }
    if (start.chunkId === end.chunkId && start.nodeId === end.nodeId && (start.offset > 0 || end.offset < node.text!.length)) return { kind: "paragraph", runs };
    const properties: Record<string, string> = {};
    for (const [key, val] of Object.entries(node.properties)) if (key.startsWith("css:") && ["text-align", "line-height", "text-indent", "margin-left", "margin-right", "margin-top", "margin-bottom", "padding-left", "direction"].includes(key.slice(4)) && typeof val === "string") properties[key.slice(4)] = val;
    return { kind: "paragraph", runs, ...(node.attributes["data-word-style"] ? { styleId: node.attributes["data-word-style"] } : {}), ...(Object.keys(properties).length ? { properties } : {}), ...(node.attributes["data-word-numbering"] ? { numberingId: node.attributes["data-word-numbering"], level: Number.isInteger(Number(node.attributes["data-word-level"])) ? Math.min(8, Math.max(0, Number(node.attributes["data-word-level"]))) : 0 } : {}) };
  };
  for (let i = a; i <= b; i++) {
    const descriptor = descriptors[i]!; if (descriptor.sectionIndex === undefined) continue;
    const view = session.getChunk(descriptor.chunkId); if (!view) return undefined;
    const visit = (node: WordNodeView): void => {
      if (++count > 500) return;
      if (node.text !== undefined) { const range = selected(view.chunkId, node); if (range) blocks.push(paragraph(node, range)); return; }
      if (node.kind === "table") {
        const rows = node.children.flatMap(n => n.kind === "row" ? [n] : n.children.filter(n => n.kind === "row")), paras: WordNodeView[] = [];
        const collect = (n: WordNodeView): void => { if (n.text !== undefined) paras.push(n); else n.children.forEach(collect); }; collect(node);
        if (paras.length && paras.every(p => { const r = selected(view.chunkId, p); return r?.from === 0 && r.to === p.text!.length; })) {
          count += paras.length;
          blocks.push({ kind: "table", ...(Array.isArray(node.properties.grid) ? { widths: node.properties.grid as readonly number[] } : {}), rows: rows.map(row => row.children.filter(n => n.kind === "cell").map(cell => {
            const children: WordNodeView[] = []; const collectCell = (n: WordNodeView): void => { if (n.text !== undefined) children.push(n); else n.children.forEach(collectCell); }; collectCell(cell);
            return { paragraphs: children.map(p => paragraph(p, { from: 0, to: p.text!.length })), ...(cell.attributes.colspan ? { colspan: Number(cell.attributes.colspan) } : {}), ...(cell.attributes.rowspan ? { rowspan: Number(cell.attributes.rowspan) } : {}) };
          })) }); return;
        }
      }
      node.children.forEach(visit);
    };
    view.blocks.forEach(visit); if (count > 500) return undefined;
  }
  const result = { version: 1 as const, blocks }; try { validateWordClipboardContent(result); return result; } catch { return undefined; }
}
/** Semantic HTML is useful to other apps; the escaped data attribute preserves all four font roles internally. */
export function wordV3ClipboardHtml(content: WordClipboardContent): string {
  const p = (paragraph: WordClipboardParagraph): string => "<p>" + paragraph.runs.map(run => {
    if (run.image) return escape(run.image.alt ?? "[Image]");
    const m = run.marks ?? {}, styles = [m.background ? `background-color:${m.background}` : "",m.color ? `color:${m.color}` : "", m.fontSize ? `font-size:${typeof m.fontSize === "number" ? m.fontSize + "pt" : m.fontSize}` : "", m.ascii ? `font-family:${m.ascii}` : ""].filter(Boolean).join(";");
    let value = escape(cleanWordClipboardText(run.text ?? "")).replace(/\n/g, "<br>"); if (m.bold) value = "<strong>" + value + "</strong>"; if (m.italic) value = "<em>" + value + "</em>"; if (m.underline) value = "<u>" + value + "</u>"; if (m.strike) value = "<s>" + value + "</s>";
    if (styles) value = '<span style="' + escape(styles) + '">' + value + "</span>"; if (m.hyperlink) value = '<a href="' + escape(m.hyperlink) + '">' + value + "</a>"; return value;
  }).join("") + "</p>";
  return '<div data-doffi-word-v3-clipboard="' + escape(JSON.stringify(content)) + '">' + content.blocks.map(block => block.kind === "paragraph" ? p(block) : "<table>" + block.rows.map(row => "<tr>" + row.map(cell => '<td colspan="' + (cell.colspan ?? 1) + '" rowspan="' + (cell.rowspan ?? 1) + '">' + cell.paragraphs.map(p).join("") + "</td>").join("") + "</tr>").join("") + "</table>").join("") + "</div>";
}
export function parseWordV3Clipboard(data: WordV3PasteData | WordClipboardContent | string, document: Document): WordClipboardContent {
  if (typeof data === "string") data = { text: data };
  if ("version" in data) { validateWordClipboardContent(data); return data; }
  if (data.content) { validateWordClipboardContent(data.content); return data.content; }
  if (data.html) {
    if (data.html.length > 16 * 1024 * 1024) throw new Error("Word clipboard HTML exceeds its budget.");
    const parsed = new document.defaultView!.DOMParser().parseFromString(data.html, "text/html"), internal = parsed.querySelector("[data-doffi-word-v3-clipboard]");
    if (internal) {
      let value: unknown;
      try { value = JSON.parse(internal.getAttribute("data-doffi-word-v3-clipboard")!); }
      catch (error) { if (!(error instanceof SyntaxError)) throw error; }
      if (value !== undefined) { validateWordClipboardContent(value); return value; }
    }
    parsed.querySelectorAll("script,style,iframe,object,embed,svg,math,link,meta,template,noscript").forEach(node => node.remove());
    const blocks: (WordClipboardParagraph | WordClipboardTable)[] = [];
    const inline = (root: Node, inherited: NonNullable<WordClipboardRun["marks"]> = {}): WordClipboardRun[] => {
      if (root.nodeType === 3) return [{ text: cleanWordClipboardText(root.textContent ?? ""), marks: inherited }];
      if (root.nodeType !== 1) return [];
      const e = root as HTMLElement, tag = e.tagName.toLowerCase();
      if (["img", "script", "style", "iframe", "object", "embed"].includes(tag)) return [];
      if (tag === "br") return [{ text: "\n", marks: inherited }];
      const marks: Record<string, any> = { ...inherited };
      if (["b", "strong"].includes(tag)) marks.bold = true; if (["i", "em"].includes(tag)) marks.italic = true; if (tag === "u") marks.underline = true; if (["s", "del", "strike"].includes(tag)) marks.strike = true;
      const style = e.style;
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
    const visit = (root: HTMLElement): void => {
      let pending: Node[] = []; const flush = (): void => { if (pending.length) { const runs = pending.flatMap(node => inline(node)); if (runs.some(run => run.text?.trim())) blocks.push({ kind: "paragraph", runs }); pending = []; } };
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
    visit(parsed.body); const result = { version: 1 as const, blocks }; validateWordClipboardContent(result); if (blocks.length) return result;
  }
  const result = { version: 1 as const, blocks: cleanWordClipboardText(data.text ?? "").split(/\r\n|\n/).map(text => ({ kind: "paragraph" as const, runs: [{ text }] })) }; validateWordClipboardContent(result); return result;
}
function* ancestors(element: HTMLElement): Iterable<HTMLElement> { for (let parent = element.parentElement; parent; parent = parent.parentElement) yield parent; }

function dimension(raw: string | undefined): number { const n = Number.parseFloat(raw ?? ""); return Number.isFinite(n) && n > 0 ? n : 96; }
