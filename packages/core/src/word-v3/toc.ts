import { DocumentError } from "../errors.js";
import type { WordSourceElement } from "./types.js";
export interface WordTocOptions {
  readonly firstLevel?:number;
  readonly lastLevel?:number;
  readonly showPageNumbers?:boolean;
  readonly leader?:"dots"|"dashes"|"line"|"none";
  readonly caption?:string;
}
export function tocInstruction(options:WordTocOptions):string {
  const {firstLevel=1,lastLevel=3,leader="dots",caption}=options;
  if(!Number.isInteger(firstLevel)||!Number.isInteger(lastLevel)||firstLevel<1||lastLevel>9||firstLevel>lastLevel||
    !["dots","dashes","line","none"].includes(leader)||caption!==undefined&&!/^[\p{L}_][\p{L}\p{N}_ -]{0,39}$/u.test(caption))
    throw new DocumentError("InvalidOperation","目录级别、前导符或题注标签无效。");
  const range=caption?'\\c "'+caption+'"':'\\o "'+firstLevel+'-'+lastLevel+'" \\u';
  const separator=leader==="dots"?"":' \\p "'+(leader==="none"?" ":leader==="line"?"—":"-")+'"';
  return "TOC "+range+" \\h"+(options.showPageNumbers===false?" \\n":separator);
}
export function tocOptions(instruction:string):WordTocOptions {
  const levels=/\\o\s+"?(\d+)-(\d+)/i.exec(instruction);
  const leader=/\\p\s+"([^"]*)"/i.exec(instruction)?.[1];
  return {firstLevel:Number(levels?.[1]??1),lastLevel:Number(levels?.[2]??9),
    showPageNumbers:!(/\\n(?:\s|$)/i.test(instruction)),
    leader:leader==="-"?"dashes":leader==="—"?"line":leader===" "?"none":"dots"};
}
function leaderStyle(leader:WordTocOptions["leader"]):string {
  return "min-width:12pt;border-bottom:"+(leader==="none"?"none":"1pt "+(leader==="line"?"solid":leader==="dashes"?"dashed":"dotted")+" currentColor")+";margin:0 4pt;font-size:0;line-height:0";
}
export interface WordTocEntry {
  readonly leader?:WordTocOptions["leader"];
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
    return { kind: "element", tagName: "span", attributes: { class: "sdk-field-line", "data-word-toc-target": entry.targetNodeId, style: "width:100%;min-height:1em;padding-left:" + ((entry.level - 1) * 12) + "pt" }, children: [span("sdk-field-line-label", "min-width:0", entry.text), ...(entry.pageLabel===""?[]:[span("sdk-field-line-leader", leaderStyle(entry.leader), "\t", { "aria-hidden": "true" }), span("sdk-field-line-page", "white-space:nowrap", entry.pageLabel)])] };
  }) };
}

/** An index/bibliography line may have no navigation target or page label. */
export interface WordDirectoryLine {
  readonly text: string;
  readonly targetNodeId?: string;
  readonly level?: number;
  readonly leader?:WordTocOptions["leader"];
  readonly pageLabel?: string;
}
export function createWordFieldLinesResult(field: WordSourceElement, lines: readonly WordDirectoryLine[]): WordSourceElement {
  if (!Array.isArray(lines) || lines.length > 10000) throw new DocumentError("InvalidOperation", "Directory line budget exceeded.");
  const span = (className: string, style: string, text: string, attributes: Readonly<Record<string, string>> = {}): WordSourceElement => ({ kind: "element", tagName: "span", attributes: { class: className, style, ...attributes }, children: [{ kind: "text", text }] });
  return { ...field, attributes: { ...field.attributes, "data-word-field": "simple", class: [...new Set((field.attributes.class ?? "").split(/\s+/).filter(Boolean).concat(["sdk-field-display", "sdk-field-lines"]))].join(" ") }, children: lines.map(line => {
    const level = line?.level ?? 1;
    if (!line || typeof line.text !== "string" || line.text.length > 32767 || !Number.isInteger(level) || level < 1 || level > 9 || line.targetNodeId !== undefined && (typeof line.targetNodeId !== "string" || !line.targetNodeId || line.targetNodeId.length > 1024) || line.pageLabel !== undefined && (typeof line.pageLabel !== "string" || line.pageLabel.length > 64) || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(line.text + (line.pageLabel ?? ""))) throw new DocumentError("InvalidOperation", "Invalid directory line.");
    return { kind: "element", tagName: "span", attributes: { class: "sdk-field-line", ...(line.targetNodeId ? { "data-word-toc-target": line.targetNodeId } : {}), style: "width:100%;min-height:1em;padding-left:" + ((level - 1) * 12) + "pt" }, children: [span("sdk-field-line-label", "min-width:0", line.text), ...(line.pageLabel === undefined ? [] : [span("sdk-field-line-leader", leaderStyle(line.leader), "\t", { "aria-hidden": "true" }), span("sdk-field-line-page", "white-space:nowrap", line.pageLabel)])] };
  }) };
}
