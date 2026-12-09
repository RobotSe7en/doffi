import { DocumentError } from "@doffi/core";
import { markViewNode, ownViewStyle } from "../view-nodes.js";
import { property, resolvedColor } from "./appearance.js";
import { resolvePreviewDefaultFont } from "../fonts.js";
import { pageLabel } from "../page-label.js";

function numberLabel(value: number, format: string): string {
  let label: string;
  if (format.startsWith("alpha")) {
    label = pageLabel(value, format.startsWith("alphaLc") ? "lowerLetter" : "upperLetter");
  } else if (format.startsWith("roman")) {
    if (value > 1_000_000)
      throw new DocumentError("ResourceLimitExceeded", "A presentation list label exceeds its budget.");
    label = pageLabel(value, format.startsWith("romanLc") ? "lowerRoman" : "upperRoman");
  } else {
    label = String(value);
  }
  return format.endsWith("ParenBoth")
    ? "(" + label + ")"
    : format.endsWith("ParenR")
      ? label + ")"
      : format.endsWith("Plain")
        ? label
        : label + ".";
}

/** Lists shared by independently anchored DrawingML text bodies. */
export function decorateDrawingLists(box: HTMLElement, account: (n: number) => void): void {
  const document = box.ownerDocument;
  const view = document.defaultView!;
  const counters = new Map<string, number>();
  const bulletFonts = new Map<string, string>();
  const paragraphs = [...box.querySelectorAll<HTMLElement>("p,li")];
  const prepared: {
    paragraph: HTMLElement;
    marker: HTMLElement;
    margin: number;
  }[] = [];
  // Phase 1 (READ): Compute list markers and styles before mutating paragraph DOM.
  for (const paragraph of paragraphs) {
    const s = view.getComputedStyle(paragraph),
      kind = paragraph.hasAttribute("data-office-list-none")
        ? "none"
        : paragraph.dataset.officeBullet
          ? "bullet"
          : paragraph.dataset.officeNumbering
            ? "number"
            : property(s, "--office-list-kind");
    if (kind !== "bullet" && kind !== "number") {
      counters.clear();
      continue;
    }
    account(2); // Marker element and its generated label text.
    const marker = markViewNode(document.createElement("span"));
    marker.className = "sdk-ppt-marker";
    marker.contentEditable = "false";
    const character = paragraph.dataset.officeBullet ?? property(s, "--office-list-character", "•").replace(/^"|"$/g, "");
    const format = paragraph.dataset.officeNumbering ?? property(s, "--office-list-numbering", "arabicPeriod"),
      key = (paragraph.dataset.officeLevel ?? "0") + ":" + format;
    const value = counters.get(key) ?? Number(paragraph.dataset.officeNumberingStart ?? property(s, "--office-list-start", "1"));
    counters.set(key, value + 1);
    marker.textContent = kind === "bullet" ? character : numberLabel(value, format);
    const sourceIndent = parseFloat(s.textIndent),
      sourceMargin = parseFloat(s.marginLeft);
    const indent = Number.isFinite(sourceIndent) ? sourceIndent : -24,
      margin = Number.isFinite(sourceMargin) ? sourceMargin : 24;
    const sourceFont = property(s, "--office-bullet-font", s.fontFamily);
    let bulletFont = sourceFont;
    if (character === "▪") {
      bulletFont = bulletFonts.get(sourceFont) ?? resolvePreviewDefaultFont(document, '"Apple Color Emoji",' + sourceFont);
      bulletFonts.set(sourceFont, bulletFont);
    }
    marker.style.cssText = `position:absolute;pointer-events:none;white-space:pre;left:${indent}px;width:${Math.abs(indent)}px;font-family:${bulletFont};font-size:${property(s, "--office-bullet-size", "1em")};color:${resolvedColor(document, s, "--office-bullet", s.color)}`;
    prepared.push({ paragraph, marker, margin });
  }
  // Phase 2 (WRITE): Apply all list markers and paragraph margins in one pass.
  for (const { paragraph, marker, margin } of prepared) {
    ownViewStyle(paragraph, "position", "text-indent", "margin-left");
    paragraph.style.position = "relative";
    paragraph.style.textIndent = "0";
    paragraph.style.marginLeft = margin + "px";
    paragraph.prepend(marker);
  }
}
