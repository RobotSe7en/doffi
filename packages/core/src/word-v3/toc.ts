import { DocumentError } from "../errors.js";
import type { WordSourceElement } from "./types.js";
export interface WordTocEntry {
  readonly targetNodeId: string;
  readonly text: string;
  readonly level: number;
  readonly pageLabel: string;
}
/** Cached field result data, shared by candidate measurement and atomic commit. */
export function createWordTocResult(field: WordSourceElement, entries: readonly WordTocEntry[]): WordSourceElement {
  if (!Array.isArray(entries) || entries.length > 10000) throw new DocumentError("InvalidOperation", "TOC entry budget exceeded.");
  const span = (className: string, style: string, text: string, attributes: Readonly<Record<string, string>> = {}): WordSourceElement => ({ kind: "element", tagName: "span", attributes: { class: className, style, ...attributes }, children: [{ kind: "text", text }] });
  return { ...field, attributes: { ...field.attributes, "data-word-field": "simple", class: [...new Set((field.attributes.class ?? "").split(/\s+/).filter(Boolean).concat(["sdk-field-display", "sdk-field-lines"]))].join(" ") }, children: entries.map(entry => {
    if (!entry || typeof entry.targetNodeId !== "string" || !entry.targetNodeId || typeof entry.text !== "string" || entry.text.length > 32767 || !Number.isInteger(entry.level) || entry.level < 1 || entry.level > 9 || typeof entry.pageLabel !== "string" || entry.pageLabel.length > 64 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(entry.text + entry.pageLabel)) throw new DocumentError("InvalidOperation", "Invalid TOC entry.");
    return { kind: "element", tagName: "span", attributes: { class: "sdk-field-line", "data-word-toc-target": entry.targetNodeId, style: "width:100%;min-height:1em;padding-left:" + ((entry.level - 1) * 12) + "pt" }, children: [span("sdk-field-line-label", "min-width:0", entry.text), span("sdk-field-line-leader", "min-width:12pt;border-bottom:1pt dotted currentColor;margin:0 4pt;font-size:0;line-height:0", "\t", { "aria-hidden": "true" }), span("sdk-field-line-page", "white-space:nowrap", entry.pageLabel)] };
  }) };
}
