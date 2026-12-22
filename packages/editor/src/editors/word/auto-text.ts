import { DocumentError, WordBuildingBlockSchema } from "@doffi/core";
import type { WordBuildingBlock } from "@doffi/core";
import type { WordTemplateStorage } from "./default-template.js";

export const WORD_AUTOTEXT_KEY = "doffi.word.autoText.v3";
export interface WordAutoTextEntry { readonly id: string; readonly name: string; readonly text: string }
function invalid(): never { throw new DocumentError("InvalidOperation", "本地自动图文集无效；只支持最多 64 项经过验证的纯文本条目。"); }
const escape = (value: string): string => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
export function wordAutoTextBuildingBlock(input: WordAutoTextEntry): WordBuildingBlock {
  if (!input || typeof input !== "object" || Array.isArray(input) || Object.keys(input).some(key => !["id", "name", "text"].includes(key)) || typeof input.text !== "string" || typeof input.name !== "string" || !input.text.trim() || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff]/u.test(input.text + input.name)) invalid();
  const block = WordBuildingBlockSchema.safeParse({ id: input.id, name: input.name, gallery: "autoText", category: "自定义自动图文集", description: Array.from(input.text).slice(0, 40).join(""), html: '<p style="white-space:pre-wrap">' + escape(input.text) + "</p>" });
  if (!block.success || !block.data.name.trim()) invalid();
  return block.data;
}
function validated(input: unknown): readonly WordAutoTextEntry[] {
  if (!Array.isArray(input) || input.length > 64) invalid();
  const ids = new Set<string>();
  return input.map((entry: WordAutoTextEntry) => { const block = wordAutoTextBuildingBlock(entry); if (ids.has(block.id)) invalid(); ids.add(block.id); return { id: block.id, name: block.name, text: entry.text }; });
}
/** Stored entries are plain text, never executable/clipboard HTML or document node IDs. */
export function loadWordAutoText(storage: Pick<WordTemplateStorage, "getItem">): readonly WordAutoTextEntry[] {
  let raw: string | null;
  try { raw = storage.getItem(WORD_AUTOTEXT_KEY); } catch { throw new DocumentError("InvalidOperation", "无法读取本地自动图文集。"); }
  if (raw === null) return [];
  if (raw.length > 9 * 1024 * 1024) invalid();
  let value: unknown; try { value = JSON.parse(raw); } catch { invalid(); }
  return validated(value);
}
export function saveWordAutoText(storage: Pick<WordTemplateStorage, "setItem">, entries: readonly WordAutoTextEntry[]): void {
  const checked = validated(entries);
  try { storage.setItem(WORD_AUTOTEXT_KEY, JSON.stringify(checked)); } catch { throw new DocumentError("InvalidOperation", "无法保存本地自动图文集。"); }
}
export function resetWordAutoText(storage: Pick<WordTemplateStorage, "removeItem">): void {
  try { storage.removeItem(WORD_AUTOTEXT_KEY); } catch { throw new DocumentError("InvalidOperation", "无法清除本地自动图文集。"); }
}
