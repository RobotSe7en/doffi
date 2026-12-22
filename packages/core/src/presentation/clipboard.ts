import { parseFragment, type DefaultTreeAdapterTypes as Tree } from "parse5";
import type { PresentationTextFormat } from "./presentation-session.js";

export interface PresentationTextRun {
  readonly text: string;
  readonly format: PresentationTextFormat;
}
type Layout = { -readonly [Key in keyof PresentationTextFormat]: PresentationTextFormat[Key] };
/** Read only the bounded text and supported inline marks. No live HTML nodes,
 * links, network requests, external CSS, source ids or active attributes. */
export function presentationClipboardRuns(html: string): PresentationTextRun[] {
  if (typeof html !== "string" || html.length > 1_000_000) return [];
  const root = parseFragment(html),
    result: PresentationTextRun[] = [];
  let block = false,
    nodes = 0,
    limited = false;
  const visit = (node: Tree.ChildNode, format: Layout, depth: number): void => {
    if (++nodes > 50000 || result.length >= 4096 || depth > 80) {
      limited = true;
      return;
    }
    if ("value" in node) {
      const text = node.value.replace(/\r\n?/g, "\n");
      if (text) {
        result.push({ text: block && result.length ? "\n" + text : text, format });
        block = false;
      }
      return;
    }
    if (
      !("tagName" in node) ||
      [
        "style",
        "script",
        "svg",
        "math",
        "iframe",
        "img",
        "object",
        "embed",
        "template",
        "noscript",
        "head",
      ].includes(node.tagName)
    )
      return;
    if (node.tagName === "br") {
      result.push({ text: "\n", format });
      block = false;
      return;
    }
    const next: Layout = { ...format },
      tag = node.tagName;
    if (tag === "b" || tag === "strong") next.bold = true;
    if (tag === "i" || tag === "em") next.italic = true;
    if (tag === "s" || tag === "strike" || tag === "del") next.strike = true;
    if (tag === "u") next.underline = true;
    if (tag === "sup" || tag === "sub") next.verticalAlign = tag === "sup" ? "super" : "sub";
    const raw = node.attrs.find((a) => a.name === "style")?.value ?? "";
    for (const field of raw.split(";")) {
      const at = field.indexOf(":"),
        key = field.slice(0, at).trim().toLowerCase(),
        value = field.slice(at + 1).trim();
      if (key === "font-weight" && /^(?:normal|bold|[1-9]00)$/.test(value))
        next.bold = value === "bold" || Number(value) >= 600;
      if (key === "font-style" && /^(?:italic|normal)$/.test(value)) next.italic = value === "italic";
      if ((key === "color" || key === "--office-text-color") && /^#[a-f0-9]{6}$/i.test(value)) next.color = value;
      const rgb = /^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/i.exec(value);
      if (key === "color" && rgb && rgb.slice(1).every((v) => Number(v) <= 255))
        next.color =
          "#" +
          rgb
            .slice(1)
            .map((v) => Number(v).toString(16).padStart(2, "0"))
            .join("");
      if (key === "text-decoration-line" || key === "text-decoration") {
        if (value.includes("underline")) next.underline = true;
        if (value.includes("line-through")) next.strike = true;
      }
      if (key === "font-size" && /^\d+(?:\.\d+)?(pt|px)$/.test(value)) {
        const size = parseFloat(value) * (value.endsWith("px") ? 0.75 : 1);
        if (size >= 1 && size <= 400) next.fontSize = Math.round(size * 10) / 10;
      }
      if (key === "font-family") {
        const family = value
          .split(",")[0]
          ?.trim()
          .replace(/^["']|["']$/g, "");
        if (family && /^[\p{Letter}\p{Number} ._-]{1,96}$/u.test(family))
          next.ascii = next.hAnsi = next.eastAsia = '"' + family + '"';
      }
    }
    const paragraph = ["p", "div", "li", "h1", "h2", "h3", "h4", "h5", "h6"].includes(tag);
    if (paragraph && result.length) block = true;
    for (const child of node.childNodes) visit(child, next, depth + 1);
    if (paragraph) block = true;
  };
  for (const node of root.childNodes) visit(node, {}, 0);
  return limited ? [] : result;
}
