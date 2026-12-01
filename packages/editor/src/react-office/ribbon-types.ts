import type { TextFormatState } from "../index.js";

export type OfficeActions = Partial<
  Record<string, { run(): void; disabled?: boolean; reason?: string }>
>;

const PAINT_PARAGRAPH_KEYS = [
  "text-align",
  "line-height",
  "--word-line-rule",
  "margin-left",
  "margin-right",
  "text-indent",
  "margin-top",
  "margin-bottom",
] as const;

export function captureFormatPainterSnapshot(format: TextFormatState): {
  readonly run: Record<string, string>;
  readonly paragraph: Record<string, string>;
} {
  const charProps = format.characterProperties ?? {};
  const paraProps = format.paragraphProperties ?? {};
  const run: Record<string, string> = {
    "font-weight": format.bold ? "700" : "400",
    "font-style": format.italic ? "italic" : "normal",
    "text-decoration-line":
      [format.underline ? "underline" : "", format.strikethrough ? "line-through" : ""]
        .filter(Boolean)
        .join(" ") || "none",
    ...(format.fontSize ? { "font-size": format.fontSize + "pt" } : {}),
    ...(format.fontFamily ? { "font-family": format.fontFamily } : {}),
    ...(format.color ? { color: format.color } : {}),
    ...(format.backgroundColor && format.backgroundColor !== "rgba(0, 0, 0, 0)"
      ? { "background-color": format.backgroundColor }
      : {}),
    ...(format.verticalAlign &&
    (format.verticalAlign === "sub" ||
      format.verticalAlign === "super" ||
      format.verticalAlign === "baseline")
      ? { "vertical-align": format.verticalAlign }
      : {}),
    ...(charProps["text-decoration-style"]
      ? { "text-decoration-style": charProps["text-decoration-style"] }
      : {}),
    ...(charProps["text-decoration-color"]
      ? { "text-decoration-color": charProps["text-decoration-color"] }
      : {}),
    ...(charProps["--word-underline-style"]
      ? { "--word-underline-style": charProps["--word-underline-style"] }
      : {}),
    ...(charProps["--word-dstrike"] ? { "--word-dstrike": charProps["--word-dstrike"] } : {}),
    ...(charProps["--word-run-border"]
      ? { "--word-run-border": charProps["--word-run-border"] }
      : {}),
  };
  const paragraph: Record<string, string> = {};
  for (const key of PAINT_PARAGRAPH_KEYS) {
    if (paraProps[key]) paragraph[key] = paraProps[key]!;
  }
  return { run, paragraph };
}
