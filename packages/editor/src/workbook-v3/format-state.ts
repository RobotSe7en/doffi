import { createWorkbookNumberFormatter } from "@doffi/core";
import type { SourceStyleMap, WorkbookV3SharedData, WorkbookCellValue } from "@doffi/core";
export interface WorkbookV3SelectionFormat {
  readonly sampleValue?: WorkbookCellValue;
  readonly fontFamily?: string; readonly ascii?: string; readonly eastAsia?: string; readonly fontSize?: number;
  readonly bold?: boolean; readonly italic?: boolean; readonly underline?: string; readonly strike?: boolean;
  readonly color?: string; readonly fillColor?: string; readonly horizontal?: string; readonly vertical?: string;
  readonly indent?: number; readonly wrap?: boolean; readonly rotation?: number; readonly shrinkToFit?: boolean;
  readonly numberFormatId?: string; readonly numberFormatCode?: string; readonly numberFormatBuiltinId?: number; readonly numberPreview?: string;
  readonly namedCellStyleId?: string; readonly themeColors?: readonly string[];
  readonly properties: Readonly<Record<string, string>>; readonly mixed: readonly string[]; readonly truncated?: boolean;
}
export function readWorkbookV3SelectionFormat(cells: readonly { readonly styleId: number; readonly value: WorkbookCellValue; readonly style: SourceStyleMap }[], shared: WorkbookV3SharedData, hostLocale?: string): WorkbookV3SelectionFormat {
  const styles = cells.map(cell => {
    const style = cell.style, record = shared.styles[cell.styleId] as { numberFormatId?: string; cssClass?: string } | undefined, formatId = record?.numberFormatId;
    const format = (Array.isArray(shared.numberFormats) ? shared.numberFormats : []).find(value => !!value && typeof value === "object" && !Array.isArray(value) && value.formatId === formatId) as { code?: string; builtinId?: number } | undefined;
    const tokens = (record?.cssClass ?? "").split(/\s+/), named = tokens.map(token => shared.cellStyles?.bindings.find(binding => binding.cssClass === token) ?? shared.cellStyles?.definitions.find(definition => definition.cssClass === token)).find(Boolean);
    const nativeUnderline = style["--office-font-underline"];
    return { fontFamily: style["font-family"], ascii: style["--office-font-ascii"], eastAsia: style["--office-font-east-asia"], fontSize: style["font-size"] ? Number.parseFloat(style["font-size"]!) * (style["font-size"]!.endsWith("px") ? .75 : 1) : 11,
      bold: style["font-weight"] === "bold" || Number(style["font-weight"]) >= 600, italic: /italic|oblique/.test(style["font-style"] ?? ""), underline: nativeUnderline ?? (/underline/.test(style["text-decoration-line"] ?? "") ? "single" : "none"), strike: style["--office-font-strike"] !== undefined ? style["--office-font-strike"] === "true" : /line-through/.test(style["text-decoration-line"] ?? ""),
      color: style["--office-cell-foreground-color"] ?? style.color, fillColor: style["--office-cell-fill-color"] ?? style["background-color"], horizontal: style["--office-cell-horizontal"] ?? style["text-align"] ?? "general", vertical: style["--office-cell-vertical"] ?? "bottom", indent: Number(style["--office-cell-indent"] ?? 0), wrap: (style["--office-cell-wrap"] ?? style["--office-cell-wrap-text"]) === "true", rotation: Number(style["--office-cell-text-rotation"] ?? 0), shrinkToFit: style["--office-cell-shrink-to-fit"] === "true", numberFormatId: formatId, numberFormatCode: format?.code, numberFormatBuiltinId: format?.builtinId ?? (formatId ? undefined : 0), namedCellStyleId: named?.styleId };
  });
  const first = styles[0] ?? {} as typeof styles[number], mixed = Object.keys(first).filter(key => styles.some(style => style[key as keyof typeof style] !== first[key as keyof typeof first]));
  const common = Object.fromEntries(Object.entries(first).filter(([key, value]) => value !== undefined && !mixed.includes(key)));
  const properties = { ...cells[0]?.style }; for (const key of Object.keys(properties)) if (cells.some(cell => cell.style[key] !== properties[key])) delete properties[key];
  const themeColors = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"].map(slot => cells[0]?.style["--office-theme-" + slot] ?? "");
  const formatter = createWorkbookNumberFormatter({ dateSystem: shared.dateSystem, ...(shared.locale ? { documentLocale: shared.locale } : {}), ...(hostLocale ? { hostLocale } : {}) }); let numberPreview = "";
  try { const value = cells[0]?.value; if (typeof value === "number" || typeof value === "string") { const shown = formatter.format(value, first.numberFormatCode !== undefined ? { code: first.numberFormatCode } : { builtinId: first.numberFormatBuiltinId ?? 0 }); numberPreview = shown.kind === "overflow" ? "####" : shown.parts.map(part => part.kind === "text" ? part.text : part.kind === "space" ? " " : part.character).join(""); } } finally { formatter.dispose(); }
  return { ...common, properties, mixed, numberPreview, sampleValue: cells[0]?.value ?? null, ...(themeColors.every(Boolean) ? { themeColors } : {}) };
}
