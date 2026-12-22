import { WordControlSchema, type WordControl } from "../contracts/word-control.js";
import { DocumentError } from "../errors.js";
import type { KernelValue } from "../kernel/types.js";
import type { DeepReadonly } from "../runtime.js";
import { validateWordFormat } from "./daily-format.js";
import { wordMarkCssEntries } from "./mark-css.js";
import type { WordSourceElement, WordSourceNode, WordNodeView } from "./types.js";
import type { WordFormat } from "./word-session.js";

export type WordControlInput = DeepReadonly<
  Omit<WordControl, "level" | "kind" | "nodeId" | "sourceId"> & {
    kind: "text" | "richText" | "checkBox" | "date" | "dropDown";
  }
>;
export type WordControlChanges = Partial<Omit<WordControlInput, "kind">>;

function invalid(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}
function xmlText(value: string): void {
  if (value.length > 100000 || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffc\ufffe\uffff]/u.test(value))
    invalid("内容控件的文字过长或包含无效字符。");
}
export function controlDefinition(input: unknown): WordControl {
  const control = WordControlSchema.parse(input);
  if (!["text", "richText", "date", "dropDown", "checkBox"].includes(control.kind) || control.level !== "inline")
    invalid("此控件不支持行内填写。");
  for (const field of Object.values(control)) if (typeof field === "string") xmlText(field);
  for (const code of [control.checkedSymbol, control.uncheckedSymbol])
    if (code !== undefined && (!code || (code >= 0xd800 && code <= 0xdfff) || code >= 0xfffe))
      invalid("复选框符号无效。");
  if (control.kind === "dropDown") {
    const items = control.items;
    if (!items?.length || items.length > 1024 || new Set(items.map((item) => item.value)).size !== items.length)
      invalid("请提供 1～1024 个值唯一的下拉项。");
    for (const item of items) {
      xmlText(item.displayText);
      xmlText(item.value);
    }
  }
  return control;
}

export function controlText(source: WordSourceNode): string {
  return source.kind === "text"
    ? source.text
    : source.kind === "element"
      ? source.children.map(controlText).join("")
      : "";
}
/** An inline SDT has one permanent atomic position. Content and native properties
 * change together. No editable DOM descendants become a second source. */
export function fillControl(
  control: WordControl,
  input?: string | boolean,
  format?: WordFormat,
  original?: WordSourceElement,
): WordSourceElement {
  let text: string;
  if (control.kind === "checkBox") {
    if (input !== undefined && typeof input !== "boolean") invalid("复选框需要布尔值。");
    control.checked = input ?? control.checked ?? false;
    text = String.fromCharCode(
      control.checked ? (control.checkedSymbol ?? 0x2612) : (control.uncheckedSymbol ?? 0x2610),
    );
  } else {
    if (input !== undefined && typeof input !== "string") invalid("控件需要文字值。");
    text = input ?? "";
    if (control.kind === "dropDown") {
      const value = input ?? control.value;
      if (value !== undefined) {
        const item = control.items!.find((item) => item.value === value) ?? invalid("请选择已有下拉项。");
        control.value = item.value;
        text = item.displayText;
      }
    } else if (control.kind === "date") {
      const date = input ?? control.fullDate?.slice(0, 10);
      if (date !== undefined) {
        if (
          !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
          !Number.isFinite(Date.parse(date)) ||
          new Date(date).toISOString().slice(0, 10) !== date
        )
          invalid("请输入有效日期。");
        control.fullDate = date + "T00:00:00Z";
        const parts: Record<string, string> = {
          yyyy: date.slice(0, 4),
          yy: date.slice(2, 4),
          MM: date.slice(5, 7),
          M: String(Number(date.slice(5, 7))),
          dd: date.slice(8),
          d: String(Number(date.slice(8))),
        };
        text = (control.dateFormat || "yyyy-MM-dd").replace(/yyyy|yy|MM|M|dd|d/g, (key) => parts[key]!);
      }
    } else if (control.kind === "text" && !control.multiline && /[\r\n]/.test(text)) invalid("纯文本控件未开启多行。");
  }
  xmlText(text);
  control.showingPlaceholder = !text;
  if (!text)
    text =
      control.placeholder ||
      (control.kind === "date" ? "选择日期" : control.kind === "dropDown" ? "选择一项" : "点击此处输入文字");
  const child = { kind: "text" as const, text };
  let children: readonly WordSourceNode[] = [child];
  if (format) {
    if (control.kind !== "richText") invalid("仅富文本控件支持文字格式。");
    validateWordFormat(format);
    const style = wordMarkCssEntries(format as Readonly<Record<string, KernelValue>>)
      .map(([name, value]) => name + ":" + value)
      .join(";");
    if (style)
      children = [
        { kind: "element", tagName: "span", attributes: { "data-node-id": control.nodeId + "-run", style }, children },
      ];
  }
  return {
    kind: "element",
    tagName: "span",
    attributes: { ...original?.attributes, "data-node-id": control.nodeId, "data-word-content-control": control.kind },
    children,
  };
}

export function protectInlineBoundaries(node: WordNodeView, from: number, to: number): void {
  if (from >= to || !node.text?.includes("\ufffc", from)) return;
  for (const run of node.runs ?? [])
    if (run.embed && run.from < to && run.to > from) {
      const a = run.embed.source.attributes;
      if (a["data-word-content-control"]) invalid("请使用内容控件命令填写或删除控件。");
      if (a["data-word-note-reference"] || a["data-word-note-number"]) invalid("请通过脚注或尾注命令修改引用。");
    }
}
