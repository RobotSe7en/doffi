import { DocumentError, PageSetupSchema, WordThemeSchema } from "@doffi/core";
import type { DeepReadonly, PageSetup, WordTheme } from "@doffi/core";

export const WORD_DEFAULT_TEMPLATE_KEY = "doffi.word.defaultTemplate.v3";
export interface WordDefaultTemplate {
  readonly pageSetup: DeepReadonly<PageSetup>;
  readonly theme?: DeepReadonly<WordTheme>;
}
export interface WordTemplateStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}
function invalid(): never { throw new DocumentError("InvalidOperation", "默认模板仅支持有效的主题与页面设置，请恢复出厂默认模板。"); }
function validated(input: unknown): WordDefaultTemplate {
  if (!input || typeof input !== "object" || Array.isArray(input)) invalid();
  const value = input as Record<string, unknown>;
  if (Object.keys(value).some(key => key !== "theme" && key !== "pageSetup")) invalid();
  const page = PageSetupSchema.safeParse(value.pageSetup);
  const theme = value.theme === undefined ? undefined : WordThemeSchema.safeParse(value.theme);
  if (!page.success || theme && !theme.success) invalid();
  return { pageSetup: page.data, ...(theme?.success ? { theme: theme.data } : {}) };
}
/** Hosts choose their own preference storage. No document/session or React state is retained. */
export function loadWordDefaultTemplate(storage: Pick<WordTemplateStorage, "getItem">): WordDefaultTemplate | undefined {
  let raw: string | null;
  try { raw = storage.getItem(WORD_DEFAULT_TEMPLATE_KEY); }
  catch { throw new DocumentError("InvalidOperation", "无法读取本地默认模板。"); }
  if (raw === null) return undefined;
  if (raw.length > 16 * 1024) invalid();
  let value: unknown;
  try { value = JSON.parse(raw); } catch { invalid(); }
  return validated(value);
}
export function saveWordDefaultTemplate(storage: Pick<WordTemplateStorage, "setItem">, input: WordDefaultTemplate): void {
  const value = validated(input);
  try { storage.setItem(WORD_DEFAULT_TEMPLATE_KEY, JSON.stringify(value)); }
  catch { throw new DocumentError("InvalidOperation", "无法保存本地默认模板。"); }
}
export function resetWordDefaultTemplate(storage: Pick<WordTemplateStorage, "removeItem">): void {
  try { storage.removeItem(WORD_DEFAULT_TEMPLATE_KEY); }
  catch { throw new DocumentError("InvalidOperation", "无法恢复出厂默认模板。"); }
}
