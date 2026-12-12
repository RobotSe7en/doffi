/** Chinese Word labels and the native application's numeric menu presets. */
export const wordSizeNames: Readonly<Record<string, number>> = {
  初号: 42,
  小初: 36,
  一号: 26,
  小一: 24,
  二号: 22,
  小二: 18,
  三号: 16,
  小三: 15,
  四号: 14,
  小四: 12,
  五号: 10.5,
  小五: 9,
  六号: 7.5,
  小六: 6.5,
  七号: 5.5,
  八号: 5,
};
export const officeSizePresets: Readonly<
  Record<"document" | "presentation" | "workbook", readonly number[]>
> = {
  document: [
    5, 5.5, 6.5, 7.5, 8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28,
    36, 48, 72,
  ],
  presentation: [
    8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60,
    66, 72, 80, 88, 96,
  ],
  workbook: [6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72],
};
export function officeSizeLabel(
  kind: "document" | "presentation" | "workbook",
  size?: number,
): string {
  if (size === undefined) return "";
  return (
    (kind === "document"
      ? Object.keys(wordSizeNames).find((name) => wordSizeNames[name] === size)
      : undefined) ?? String(size)
  );
}

/** Surface-specific native ranges; input must be an exact representable step. */
export function parseOfficeFontSize(
  kind: "document" | "presentation" | "workbook",
  raw: string,
  surface: "ribbon" | "dialog" = "ribbon",
): number | undefined {
  const text = raw.trim();
  if (
    kind === "document" &&
    Object.prototype.hasOwnProperty.call(wordSizeNames, text)
  )
    return wordSizeNames[text];
  if (!/^(?:\d+(?:\.\d*)?|\.\d+)$/.test(text)) return undefined;
  const size = Number(text),
    fraction = text.split(".")[1] ?? "";
  const exactStep =
    kind === "presentation"
      ? /^\d?0*$/.test(fraction)
      : /^(?:[05]0*)?$/.test(fraction);
  const max =
    kind === "document"
      ? 1638
      : kind === "workbook"
        ? 409
        : surface === "dialog"
          ? 4000
          : 3600;
  return Number.isFinite(size) && size >= 1 && size <= max && exactStep
    ? size
    : undefined;
}
export interface OfficeNumberFormatState {
  readonly numberFormatBuiltinId?: number;
  readonly numberFormatCode?: string;
}
export const officeNumberPresets = [
  ["常规", "numberGeneral"],
  ["数字", "numberNumber"],
  ["货币", "numberCurrency"],
  ["会计专用", "numberAccounting"],
  ["短日期", "numberShortDate"],
  ["长日期", "numberLongDate"],
  ["时间", "numberTime"],
  ["百分比", "numberPercent"],
  ["分数", "numberFraction"],
  ["科学记数", "numberScientific"],
  ["文本", "numberText"],
] as const;
export function officeNumberLabel(format: OfficeNumberFormatState): string {
  const id = format.numberFormatBuiltinId,
    code = (format.numberFormatCode ?? "").replace(
      /"[^"]*"|\\.|\[[^\]]*\]/g,
      "",
    );
  if (id === 0 || format.numberFormatCode?.toLowerCase() === "general")
    return "常规";
  if (id === 49 || code === "@") return "文本";
  if (id === 9 || id === 10 || code.includes("%")) return "百分比";
  if (id === 11 || id === 48 || /e[+-]0/i.test(code)) return "科学记数";
  if (id === 12 || id === 13 || /\?+\//.test(code)) return "分数";
  if ((id !== undefined && id >= 14 && id <= 17) || /y|d/i.test(code))
    return /年|dddd/.test(format.numberFormatCode ?? "") ? "长日期" : "短日期";
  if (
    (id !== undefined && ((id >= 18 && id <= 22) || (id >= 45 && id <= 47))) ||
    /h|s/i.test(code)
  )
    return "时间";
  if (code.includes("*")) return "会计专用";
  if (/[$¥€£]/.test(code)) return "货币";
  return (id !== undefined && id >= 1 && id <= 4) || code ? "数字" : "常规";
}
export const CJK_FONTS = [
  "等线",
  "宋体",
  "黑体",
  "楷体",
  "仿宋",
  "微软雅黑",
  "PingFang SC",
  "Noto Sans CJK SC",
  "Noto Serif CJK SC",
  "FandolSong",
  "FandolHei",
  "FandolKai",
  "FandolFang",
  "LXGW WenKai",
] as const;
export const defaultThemeColors: readonly string[] = [
  "#ffffff",
  "#000000",
  "#e7e6e6",
  "#44546a",
  "#4472c4",
  "#ed7d31",
  "#a5a5a5",
  "#ffc000",
  "#5b9bd5",
  "#70ad47",
];
export const standardColors: readonly string[] = [
  "#c00000",
  "#ff0000",
  "#ffc000",
  "#ffff00",
  "#92d050",
  "#00b050",
  "#00b0f0",
  "#0070c0",
  "#002060",
  "#7030a0",
];
export const wordHighlightColors: readonly (readonly [
  hex: string,
  name: string,
])[] = [
  ["#ffff00", "黄色"],
  ["#00ff00", "鲜绿"],
  ["#00ffff", "青绿"],
  ["#ff00ff", "粉红"],
  ["#0000ff", "蓝色"],
  ["#ff0000", "红色"],
  ["#000080", "深蓝"],
  ["#008080", "深青"],
  ["#008000", "绿色"],
  ["#800080", "紫罗兰"],
  ["#800000", "深红"],
  ["#808000", "深黄"],
  ["#808080", "深灰 50%"],
  ["#c0c0c0", "浅灰 25%"],
  ["#000000", "黑色"],
];
