import { color as workbookColor } from "../document/css-values.js";
import { SourceStyleResolver } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { encodeThemeCss } from "../chunk-package/codec.js";
import { DocumentError } from "../errors.js";
import { compileNumberFormat } from "../workbook/number-format.js";
import type { KernelValue } from "../kernel/types.js";
import type { WorkbookStyleApplication, WorkbookCellStyles } from "../contracts/workbook-cell-styles.js";
import type { WorkbookV3SharedData } from "./types.js";
export type WorkbookV3StyleGroup = keyof WorkbookStyleApplication;
export type WorkbookNamedCellStyleDefinition = WorkbookCellStyles["definitions"][number];
export type WorkbookNamedCellStyleName = WorkbookCellStyles["names"][number];
export interface WorkbookV3FormatOptions { readonly numberFormatCode?: string; readonly numberFormatBuiltinId?: number; readonly numberFormatId?: string; readonly maxCells?: number; readonly borderPreset?: "none" | "all" | "outside" | "thickOutside" | "top" | "bottom" | "left" | "right" | "diagonal" }
export function workbookStyleGroup(property: string): WorkbookV3StyleGroup {
  if (/^(font-|color$|text-decoration|vertical-align$|--office-font-|--office-cell-foreground)/.test(property)) return "font";
  if (/^(background-color$|--office-cell-(fill|gradient))/.test(property)) return "fill";
  if (/^(border(?:-|$)|--office-cell-border-)/.test(property)) return "border";
  if (/^(text-align$|text-indent$|white-space$|overflow-wrap$|line-height$|letter-spacing$|word-spacing$|--office-cell-(horizontal|vertical|indent|relative-indent|justify-last-line|reading-order|shrink-to-fit|text-rotation|wrap)$)/.test(property)) return "alignment";
  if (/^--office-cell-(locked|formula-hidden)$/.test(property)) return "protection";
  throw new DocumentError("InvalidOperation", "The property is outside workbook appearance groups.");
}
export const workbookStyleApply = (value = false): WorkbookStyleApplication => ({ font: value, fill: value, border: value, alignment: value, numberFormat: value, protection: value });
export function normalizeWorkbookProperties(input: Readonly<Record<string, string>>): Record<string, string> {
  const properties: Record<string, string> = {};
  for (const [key, raw] of Object.entries(input)) {
    const property = key.startsWith("--") ? key : key.toLowerCase();
    if (!/^[-a-zA-Z0-9]+$/.test(property) || typeof raw !== "string" || /[{};]/.test(raw) || /!\s*important/i.test(raw)) throw new DocumentError("InvalidOperation", "Invalid workbook appearance property.");
    workbookStyleGroup(property); properties[property] = raw.trim();
  }
  const paint = (prefix: string, value: string): void => { if (value.includes(prefix + "-color")) return; properties[prefix + "-color"] ??= value; properties[prefix + "-tint"] ??= "0"; properties[prefix + "-native-alpha"] ??= "initial"; };
  if (properties.color !== undefined) paint("--office-cell-foreground", properties.color);
  if (properties["background-color"] !== undefined) { properties["--office-cell-fill-kind"] ??= "solid"; paint("--office-cell-fill", properties["background-color"]); }
  if (properties["font-family"] !== undefined) for (const role of ["ascii", "h-ansi", "east-asia", "complex-script"]) properties["--office-font-" + role] ??= properties["font-family"];
  const decoration = properties["text-decoration-line"] ?? properties["text-decoration"];
  if (decoration !== undefined) { properties["--office-font-underline"] ??= /underline/.test(decoration) ? "single" : "none"; properties["--office-font-strike"] ??= String(/line-through/.test(decoration)); }
  if (properties["--office-font-underline"] !== undefined || properties["--office-font-strike"] !== undefined) {
    const lines = [properties["--office-font-underline"] !== undefined && properties["--office-font-underline"] !== "none" ? "underline" : "", properties["--office-font-strike"] === "true" ? "line-through" : ""].filter(Boolean);
    // Native scalar flags are independently authoritative; callers that edit one decoration preserve the other flag.
    if (properties["--office-font-underline"] !== undefined && properties["--office-font-strike"] !== undefined) properties["text-decoration-line"] = lines.join(" ") || "none";
  }
  const enums: [string, readonly string[]][] = [
    ["--office-font-underline", ["none", "single", "double", "singleAccounting", "doubleAccounting"]],
    ["--office-cell-horizontal", ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"]],
    ["--office-cell-vertical", ["top", "center", "bottom", "justify", "distributed"]],
    ["--office-cell-reading-order", ["context", "ltr", "rtl"]],
    ["--office-cell-fill-kind", ["none", "solid", "gradient", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"]],
    ["--office-cell-gradient-kind", ["linear", "path"]],
  ];
  for (const [key, value] of Object.entries(properties)) {
    if (["initial", "inherit", "unset"].includes(value) || /\bvar\(/i.test(value)) continue;
    if (key === "color" || key === "background-color" || key.endsWith("-color")) workbookColor(value);
    for (const [name, values] of enums) if (key === name && !values.includes(value)) throw new DocumentError("InvalidOperation", "Invalid native workbook appearance token.");
    if (/^--office-(?:font-strike|cell-(?:wrap|shrink-to-fit|justify-last-line|locked|formula-hidden|border-(?:diagonal-up|diagonal-down|outline)))$/.test(key) && !["true", "false"].includes(value)) throw new DocumentError("InvalidOperation", "Invalid native Boolean appearance.");
    if (/^--office-cell-border-.*-kind$/.test(key) && !["none", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"].includes(value)) throw new DocumentError("InvalidOperation", "Invalid native border kind.");
    const bounded = (min: number, max: number, integer = false): void => { const n = Number(value); if (!value || !Number.isFinite(n) || n < min || n > max || integer && !Number.isInteger(n)) throw new DocumentError("InvalidOperation", "Workbook appearance value is outside its bounds."); };
    if (key === "font-size") { const n = Number(value.replace(/pt$/, "")); if (!/^[\d.]+pt$/.test(value) || n < 1 || n > 409 || !Number.isInteger(n * 2)) throw new DocumentError("InvalidOperation", "字号须为 1～409 磅，步长 0.5 磅。"); }
    if (key === "--office-cell-text-rotation") { bounded(0, 255, true); if (Number(value) > 180 && value !== "255") throw new DocumentError("InvalidOperation", "Invalid native rotation."); }
    if (key === "--office-cell-indent") bounded(0, 250, true);
    if (key === "--office-cell-relative-indent") bounded(-15, 15, true);
    if (key.endsWith("-tint")) bounded(-1, 1);
    if (key.endsWith("-native-alpha")) bounded(0, 255, true);
    if (/^--office-cell-gradient-(?:left|right|top|bottom|stop-\d+-position)$/.test(key)) bounded(0, 1);
    if (key === "--office-cell-gradient-stops") bounded(0, 4096, true);
  }
  encodeThemeCss(".doffi-format-check{" + workbookCssDeclarations(properties) + "}");
  return properties;
}
export const workbookCssDeclarations = (properties: Readonly<Record<string, string>>): string => Object.entries(properties).map(([key, value]) => key + ":" + value).join(";");
export function workbookRawStyle(shared: WorkbookV3SharedData, themeCss: string, styleId: number): Record<string, string> {
  const raw = shared.styles[styleId], entry = raw && typeof raw === "object" && !Array.isArray(raw) ? raw as { cssClass?: string; css?: string } : {};
  const resolver = new SourceStyleResolver([themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set());
  return { ...resolver.specified({ tag: "td", attrs: { class: entry.cssClass ?? "", style: entry.css ?? "" }, parent: undefined }) };
}
export function workbookStyleRecord(value: KernelValue): { cssClass?: string; css?: string; numberFormatId?: string } { return value && typeof value === "object" && !Array.isArray(value) ? value as { cssClass?: string; css?: string; numberFormatId?: string } : {}; }
/** Only unquoted numeric placeholders change. Conditions, currencies, text and negative sections retain their spelling. */
export function adjustWorkbookDecimalCode(input: string, delta: 1 | -1): string {
  const code = input.toLowerCase() === "general" ? "0" : input;
  compileNumberFormat(code);
  let quote = false, escape = false, bracket = 0, section = "", sections: string[] = [];
  for (const char of code) { if (!escape && char === '"') quote = !quote; if (!quote && !escape) { if (char === "[") bracket++; if (char === "]") bracket--; } if (char === ";" && !quote && !escape && !bracket) { sections.push(section); section = ""; } else section += char; escape = !escape && char === "\\"; }
  sections.push(section);
  const output = sections.map(part => {
    let literal = false, escaped = false, depth = 0, start = -1, end = -1;
    for (let i = 0; i < part.length; i++) { const c = part[i]!; if (!escaped && c === '"') literal = !literal; if (!literal && !escaped) { if (c === "[") depth++; else if (c === "]") depth--; else if (!depth && /[0#?]/.test(c)) { if (start < 0) start = i; end = i + 1; } else if (!depth && /[Ee]/.test(c) && /^[Ee][+-]/.test(part.slice(i))) break; } if (!literal && !depth && !escaped && (c === "_" || c === "*")) { i++; continue; } escaped = !escaped && c === "\\"; }
    if (start < 0 || /[ymdhs]/i.test(part.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, ""))) return part;
    const field = part.slice(start, end), decimal = field.lastIndexOf(".");
    if (field.includes("/")) return part;
    if (delta === 1) return part.slice(0, end) + (decimal < 0 ? ".0" : "0") + part.slice(end);
    if (decimal < 0) return part;
    const tail = field.slice(decimal + 1); if (!/^[0#?]+$/.test(tail)) return part;
    const replacement = tail.length === 1 ? field.slice(0, decimal) : field.slice(0, -1);
    return part.slice(0, start) + replacement + part.slice(end);
  }).join(";");
  compileNumberFormat(output); return output;
}
/** Updating either native decoration must not retain a stale combined CSS line. */
export function workbookDecorationProperties(patch: Readonly<Record<string, string>>, baseline: Readonly<Record<string, string>>): Readonly<Record<string, string>> {
  if (patch["--office-font-underline"] === undefined && patch["--office-font-strike"] === undefined) return patch;
  const previous = baseline["text-decoration-line"] ?? "", underline = patch["--office-font-underline"] ?? baseline["--office-font-underline"] ?? (/underline/.test(previous) ? "single" : "none"), strike = patch["--office-font-strike"] ?? baseline["--office-font-strike"] ?? String(/line-through/.test(previous));
  return { ...patch, "--office-font-underline": underline, "--office-font-strike": strike, "text-decoration-line": [underline !== "none" ? "underline" : "", strike === "true" ? "line-through" : ""].filter(Boolean).join(" ") || "none" };
}
