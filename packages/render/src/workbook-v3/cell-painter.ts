import { singleWeightCjkFamily } from "../font-scripts.js";
import { FontProbeCache } from "../font-probe-cache.js";
import type { FontResolution } from "../contracts.js";
import { resolvePreviewFontFamily } from "../fonts.js";
import { createWorkbookNumberFormatter, DEFAULT_DOCUMENT_READ_LIMITS, DEFAULT_WORKBOOK_INDEXED_COLORS, SourceStyleResolver } from "@doffi/core";
import type { SourceStyleMap, WorkbookDisplayFormat, WorkbookNumberFormatter, WorkbookRange, WorkbookSharedData } from "@doffi/core";
import { drawingGradientLine } from "../drawing-gradient.js";
import { parseStrictCssColor } from "../drawing/color.js";
import { tintWorkbookColor } from "../workbook/color.js";
import { workbookBorderStrokes } from "../workbook/border-style.js";
import type { WorkbookBorderKind } from "../workbook/border-style.js";
import { workbookFillPattern, isWorkbookFillPattern } from "../workbook/fill-pattern.js";
import type { WorkbookViewportCell } from "./viewport-decoder.js";
export interface WorkbookCanvasRect { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
interface CanvasTextEntry {
  readonly text: string; readonly color: string | undefined;
  bounds?: { readonly font: string; readonly width: number; readonly left: number; readonly right: number; readonly ascent: number; readonly descent: number };
}
interface CanvasTextStyle {
  readonly size: number; readonly base: string; readonly ascii: string; readonly eastAsia: string;
  readonly rotation: number; readonly wrap: boolean; readonly outlineBase: boolean; readonly outlineAscii: boolean; readonly outlineEastAsia: boolean;
}
interface VisualRuleBase { readonly ruleId: string; readonly sheetId: string; readonly ranges: readonly WorkbookRange[]; readonly priority: number; readonly showValue?: boolean }
export type WorkbookCanvasVisualRule = VisualRuleBase & (
  | { readonly kind: "dataBar"; readonly minimum: number; readonly maximum: number; readonly color: string; readonly negativeColor?: string }
  | { readonly kind: "iconSet"; readonly thresholds: readonly number[]; readonly icons: readonly ("up" | "right" | "down" | "check" | "cross" | "circle")[]; readonly colors?: readonly string[]; readonly reverse?: boolean }
);
export const inWorkbookRange = (row: number, column: number, range: WorkbookRange): boolean => row >= range.from.row && row <= range.to.row && column >= range.from.column && column <= range.to.column;
const sizePx = (source: string | undefined, fallback: number): number => { if (!source) return fallback; const n = Number.parseFloat(source); return Number.isFinite(n) ? n * (source.endsWith("pt") ? 4 / 3 : 1) : fallback; };
const unquote = (source: string): string => source.replace(/^['"]|['"]$/g, "");
export class WorkbookCanvasCellPainter {
  private readonly resolver: SourceStyleResolver;
  private readonly theme: SourceStyleMap;
  private readonly styles = new Map<string, SourceStyleMap>();
  private readonly formatter: WorkbookNumberFormatter;
  private readonly formats = new Map<string, WorkbookDisplayFormat>();
  private readonly textCache = new Map<string, CanvasTextEntry>();
  private textCacheUnits = 0;
  private readonly patterns = new Map<string, CanvasPattern>();
  private textStyles = new WeakMap<SourceStyleMap, CanvasTextStyle>();
  private readonly resolvedFamilies = new Map<string,string>();
  private readonly fontResults = new Map<string, FontResolution>();
  private readonly canvasFonts = new Map<string, string>();
  private paintFont: { readonly context: CanvasRenderingContext2D; font: string } | undefined;
  /** One synchronous painter owns the context during a cell batch. Reading the
   * native font for every cell otherwise repeatedly synchronizes Canvas state. */
  paintTextBatch(ctx: CanvasRenderingContext2D, paint: () => void): void {
    const previous = this.paintFont; this.paintFont = { context: ctx, font: ctx.font };
    try { paint(); } finally { this.paintFont = previous; }
  }
  private useFont(ctx: CanvasRenderingContext2D, source: string): void {
    const canonical = this.canvasFonts.get(source);
    if (canonical === undefined) {
      ctx.font = source;
      if (this.canvasFonts.size >= 512) this.canvasFonts.clear();
      const font = ctx.font; this.canvasFonts.set(source, font);
      if (this.paintFont?.context === ctx) this.paintFont.font = font;
    } else {
      const active = this.paintFont?.context === ctx ? this.paintFont : undefined;
      if ((active ? active.font : ctx.font) !== canonical) ctx.font = canonical;
      if (active) active.font = canonical;
    }
  }
  private textStyle(style: SourceStyleMap): CanvasTextStyle {
    const cached = this.textStyles.get(style);
    if (cached) return cached;
    const size = sizePx(style["font-size"], 14.667),
      sourceFamily =
        style["font-family"] ??
        '"Liberation Sans","Noto Sans CJK SC",sans-serif';
    const family = this.resolvedFamily(sourceFamily);
    const weight = style["font-weight"] ?? "normal";
    const synthetic = this.macPointScale && (weight === "bold" || Number(weight) >= 600);
    const outline = (stack: string): boolean => {
      const primary = unquote(stack.split(",")[0]!.trim()).toLowerCase();
      if (!singleWeightCjkFamily(primary)) return false;
      for (const face of this.document.fonts) if (unquote(face.family).toLowerCase() === primary) return false;
      return true;
    };
    const firstFamily = unquote(sourceFamily.split(",")[0]!.trim());
    const stack = (role: string | undefined): string => role && unquote(role) !== firstFamily ? this.resolvedFamily(JSON.stringify(unquote(role))) : family;
    const ascii = stack(style["--office-font-ascii"]), eastAsia = stack(style["--office-font-east-asia"]);
    const outlineBase = synthetic && outline(family);
    const outlineAscii = ascii === family ? outlineBase : synthetic && outline(ascii);
    const outlineEastAsia = eastAsia === family ? outlineBase : synthetic && outline(eastAsia);
    const font = (name: string, stroke: boolean) =>
      `${style["font-style"] ?? "normal"} ${stroke ? "normal" : weight} ${size}px ${name}`;
    const result = {
      size,
      base: font(family, outlineBase),
      ascii: font(ascii, outlineAscii),
      eastAsia: font(eastAsia, outlineEastAsia),
      outlineBase, outlineAscii, outlineEastAsia,
      rotation: Number(style["--office-cell-text-rotation"] ?? 0),
      wrap:
        (style["--office-cell-wrap"] ?? style["--office-cell-wrap-text"]) !==
        undefined
          ? (style["--office-cell-wrap"] ??
              style["--office-cell-wrap-text"]) === "true"
          : style["white-space"] === "normal",
    };
    this.textStyles.set(style, result);
    return result;
  }
  private resolvedFamily(family: string): string {
    const cached = this.resolvedFamilies.get(family);
    if (cached)
      return cached;
    const result = resolvePreviewFontFamily(this.document, family, this.fontProbes);
    this.resolvedFamilies.set(family, result.stack);
    this.fontResults.set(result.resolution.requestedFamily, result.resolution);
    return result.stack;
  }
  get fontDiagnostics(): readonly FontResolution[] { return [...this.fontResults.values()]; }
  resolveFont(family: string): readonly FontResolution[] { this.resolvedFamily(JSON.stringify(family)); return this.fontDiagnostics; }
  layoutMetrics(sheetClass: string): {
    maximumDigitWidthPx: number;
    minimumRowHeightPx: number;
  } {
    const style = this.style(0, sheetClass), face = this.textStyle(style), ctx = this.fontProbes.canvas(() => this.document.createElement("canvas").getContext("2d")!);
    const native = this.shared.nativeMetadata as unknown as {
      columnWidthFontCssClass?: string;
      themeCssClass?: string;
    } | undefined;
    if (native?.columnWidthFontCssClass) {
      const root = { tag: "div", attrs: { class: native.themeCssClass ?? "" }, parent: undefined };
      const source = { tag: "span", attrs: { class: native.columnWidthFontCssClass }, parent: root };
      ctx.font = this.textStyle(this.resolver.get(source)).base;
    } else {
      ctx.font = face.base;
    }
    const digit = Math.max(...[..."0123456789"].map(value => ctx.measureText(value).width));
    ctx.font = face.ascii;
    const metrics = ctx.measureText("M"), height = (metrics.fontBoundingBoxAscent ?? face.size * .8) + (metrics.fontBoundingBoxDescent ?? face.size * .2);
    return { maximumDigitWidthPx: digit, minimumRowHeightPx: Math.ceil(height + 2) };
  }
  layoutFontKey(sheetClass: string): string {
    const style = this.style(0, sheetClass), native = this.shared.nativeMetadata as unknown as {
      columnWidthFontCssClass?: string;
      themeCssClass?: string;
    } | undefined;
    const root = { tag: "div", attrs: { class: native?.themeCssClass ?? "" }, parent: undefined };
    const widthStyle = native?.columnWidthFontCssClass ? this.resolver.get({ tag: "span", attrs: { class: native.columnWidthFontCssClass }, parent: root }) : style;
    return JSON.stringify([style, widthStyle].map(face => ["font-family", "font-size", "font-weight", "font-style", "--office-font-ascii", "--office-font-east-asia"].map(key => face[key])));
  }
  constructor(readonly document: Document, readonly shared: WorkbookSharedData, readonly themeCss: string, hostLocale?: string, private readonly fontProbes: FontProbeCache = new FontProbeCache(), private readonly macPointScale = false) {
    // Spreadsheet cells are single-line unless wrapping is authored. The
    // HTML resolver's normal white-space default otherwise measures every
    // character and wraps cells which have no native wrapText instruction.
    this.resolver = new SourceStyleResolver([themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set(), { initial: { "white-space": "nowrap" } });
    this.theme = this.resolver.classStyle("xlsx-theme", this.resolver.get({ tag: "html", attrs: {}, parent: undefined }));
    this.formatter = createWorkbookNumberFormatter({ dateSystem: shared.dateSystem, ...(hostLocale ? { hostLocale } : {}), ...(shared.locale ? { documentLocale: shared.locale } : {}) });
    for (const value of Array.isArray(shared.numberFormats) ? shared.numberFormats : []) {
      if (value && typeof value === "object" && !Array.isArray(value)) {
        const entry = value as { formatId?: string; code?: string; builtinId?: number };
        if (entry.formatId && entry.code !== undefined) this.formats.set(entry.formatId, { code: entry.code });
        else if (entry.formatId && entry.builtinId !== undefined) this.formats.set(entry.formatId, { builtinId: entry.builtinId });
      }
    }
  }
  style(styleId: number, sheetClass = "", extraClass = ""): SourceStyleMap {
    const key = `${styleId}/${sheetClass}/${extraClass}`; let style = this.styles.get(key);
    if (!style) {
      const raw = this.shared.styles[styleId], entry = raw && typeof raw === "object" && !Array.isArray(raw) ? raw as { cssClass?: string; css?: string } : {};
      const html = { tag: "html", attrs: {}, parent: undefined }, root = { tag: "article", attrs: { "data-office-kind": "workbook", class: "xlsx-theme" }, parent: html }, sheet = { tag: "table", attrs: { class: sheetClass }, parent: root };
      const node = { tag: "td", attrs: { class: [entry.cssClass ?? "", extraClass].filter(Boolean).join(" "), ...(entry.css ? { style: entry.css } : {}) }, parent: sheet };
      style = this.resolver.get(node);
      if ([node, sheet, root].some(element => ![undefined, "inherit", "initial", "unset"].includes(this.resolver.specified(element)["text-align"]))) style = { ...style, "--doffi-explicit-text-align": "true" };
      this.styles.set(key, style);
    }
    return style;
  }
  classStyle(cssClass: string): SourceStyleMap {
    const values = this.resolver.classStyle(cssClass, this.theme), authored = this.resolver.specifiedClass(cssClass);
    return Object.fromEntries(Object.keys(authored).map(name => [name, values[name] ?? authored[name]!]));
  }
  color(style: SourceStyleMap, prefix: string, fallback: string): string {
    let source = style[prefix + "-color"] ?? style[prefix] ?? fallback;
    if (source === "currentColor" || source === "currentcolor") source = style.color ?? fallback;
    const tint = Number(style[prefix + "-tint"] ?? 0);
    if (Number.isFinite(tint) && tint !== 0) { const color = parseStrictCssColor(this.document, source), rgb = tintWorkbookColor([color.r, color.g, color.b], tint); return `rgba(${rgb.join(",")},${color.a})`; }
    return source;
  }
  fill(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, style: SourceStyleMap): void {
    const { x, y, width, height } = box, kind = style["--office-cell-fill-kind"];
    if (kind === "gradient") {
      const stops = Math.min(4096, Number(style["--office-cell-gradient-stops"] ?? 0));
      if (!Number.isSafeInteger(stops) || stops < 0) throw new Error("Invalid gradient stop budget.");
      const colors = Array.from({ length: stops }, (_, i) => ({ position: Number(style[`--office-cell-gradient-stop-${i}-position`]), color: this.color(style, `--office-cell-gradient-stop-${i}`, "#fff") })).sort((a, b) => a.position - b.position);
      const makeGradient = (line: { x1: number; y1: number; x2: number; y2: number }): CanvasGradient => { const gradient = ctx.createLinearGradient(line.x1, line.y1, line.x2, line.y2); for (const stop of colors) gradient.addColorStop(stop.position, stop.color); return gradient; };
      if (style["--office-cell-gradient-kind"] === "path") {
        if (!colors.length) return;
        const l = Number(style["--office-cell-gradient-left"] ?? 0), r = Number(style["--office-cell-gradient-right"] ?? 0), t = Number(style["--office-cell-gradient-top"] ?? 0), b = Number(style["--office-cell-gradient-bottom"] ?? 0);
        if (![l, r, t, b].every(value => Number.isFinite(value) && value >= 0 && value <= 1)) throw new Error("Invalid path-gradient bounds.");
        const left = x + Math.min(l, r) * width, right = x + Math.max(l, r) * width, top = y + Math.min(t, b) * height, bottom = y + Math.max(t, b) * height;
        ctx.fillStyle = colors[colors.length - 1]!.color; ctx.fillRect(x, y, width, height);
        const pieces = [
          { points: [[x, y], [left, top], [left, bottom], [x, y + height]], line: { x1: left, y1: y, x2: x, y2: y }, size: left - x },
          { points: [[right, top], [x + width, y], [x + width, y + height], [right, bottom]], line: { x1: right, y1: y, x2: x + width, y2: y }, size: x + width - right },
          { points: [[x, y], [x + width, y], [right, top], [left, top]], line: { x1: x, y1: top, x2: x, y2: y }, size: top - y },
          { points: [[left, bottom], [right, bottom], [x + width, y + height], [x, y + height]], line: { x1: x, y1: bottom, x2: x, y2: y + height }, size: y + height - bottom },
        ];
        for (const piece of pieces) if (piece.size > 0) { ctx.fillStyle = makeGradient(piece.line); ctx.beginPath(); piece.points.forEach((point, index) => index ? ctx.lineTo(point[0]!, point[1]!) : ctx.moveTo(point[0]!, point[1]!)); ctx.closePath(); ctx.fill(); }
        ctx.fillStyle = colors[0]!.color; if (right > left && bottom > top) ctx.fillRect(left, top, right - left, bottom - top); return;
      }
      const gradient = makeGradient(drawingGradientLine({ x, y, width, height }, Number(style["--office-cell-gradient-degree"] ?? 0), false));
      ctx.fillStyle = gradient;
    } else if (kind && isWorkbookFillPattern(kind)) {
      const fg = this.color(style, "--office-cell-fill", "#000"), bg = this.color(style, "--office-cell-fill-background", "#fff"), key = kind + fg + bg;
      let pattern = this.patterns.get(key);
      if (!pattern) {
        const bits = workbookFillPattern(kind), tile = this.document.createElement("canvas"); tile.width = bits[0]!.length; tile.height = bits.length;
        const paint = tile.getContext("2d")!; paint.fillStyle = bg; paint.fillRect(0, 0, tile.width, tile.height); paint.fillStyle = fg;
        bits.forEach((line, yy) => { for (let xx = 0; xx < line.length; xx++) if (line[xx] === "1") paint.fillRect(xx, yy, 1, 1); });
        pattern = ctx.createPattern(tile, "repeat") ?? undefined; tile.width = 0; tile.height = 0;
        if (pattern) { if (this.patterns.size >= 128) this.patterns.delete(this.patterns.keys().next().value!); this.patterns.set(key, pattern); }
      }
      ctx.fillStyle = pattern ?? bg; ctx.save(); ctx.translate(x, y); ctx.fillRect(0, 0, width, height); ctx.restore(); return;
    } else ctx.fillStyle = kind === "solid" ? this.color(style, "--office-cell-fill", "transparent") : style["background-color"] ?? "transparent";
    ctx.fillRect(x, y, width, height);
  }
  text(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, cell: WorkbookViewportCell, style: SourceStyleMap, clip: WorkbookCanvasRect = box): void {
    if (cell.value === null) return;
    let face = this.textStyle(style), fontSize = face.size; const baseFont = face.base, rotation = face.rotation, wrap = face.wrap, shrinkToFit = style["--office-cell-shrink-to-fit"] === "true";
    const raw = this.shared.styles[cell.styleId], entry = raw && typeof raw === "object" && !Array.isArray(raw) ? raw as { numberFormatId?: string } : {};
    let text: string, displayColor: string | undefined;
    const cacheKey = `${typeof cell.value}:${String(cell.value)}\0${cell.styleId}\0${style["--doffi-number-format-id"] ?? ""}\0${box.width}\0${baseFont}\0${shrinkToFit ? "shrink" : "normal"}`; let cached = this.textCache.get(cacheKey);
    if (cached) { text = cached.text; displayColor = cached.color; this.textCache.delete(cacheKey); this.textCache.set(cacheKey, cached); }
    else {
    this.useFont(ctx, baseFont);
    if (typeof cell.value === "number" || typeof cell.value === "string") {
      const display = this.formatter.format(cell.value, (style["--doffi-number-format-id"] ?? entry.numberFormatId) ? this.formats.get((style["--doffi-number-format-id"] ?? entry.numberFormatId)!) : undefined, { availableWidth: shrinkToFit ? 1e9 : Math.max(0, box.width - 6), measure: value => ctx.measureText(value).width });
      text = display.kind === "overflow" ? "#".repeat(Math.max(1, Math.floor((box.width - 4) / Math.max(1, ctx.measureText("#").width)))) : display.parts.map(part => part.kind === "text" ? part.text : part.kind === "space" ? " " : part.character.repeat(Math.min(100, Math.max(1, Math.floor(box.width / Math.max(1, ctx.measureText(part.character).width)))))).join("");
      if (display.color) displayColor = display.color.kind === "named" ? display.color.name : DEFAULT_WORKBOOK_INDEXED_COLORS[display.color.index];
    } else text = cell.value ? "TRUE" : "FALSE";
    const units = cacheKey.length + text.length;
    if (units <= 4 * 1024 * 1024) { while (this.textCache.size >= 8192 || this.textCacheUnits + units > 4 * 1024 * 1024) { const key = this.textCache.keys().next().value!; this.textCacheUnits -= key.length + this.textCache.get(key)!.text.length; this.textCache.delete(key); } cached = { text, color: displayColor }; this.textCache.set(cacheKey, cached); this.textCacheUnits += units; }
    }
    // Cache hits need no formatting measurement. Keep the drawing face across
    // cells instead of parsing a base face, saving it, then restoring it after
    // every role-font draw. Wrapping and rotated text retain their base metrics.
    this.useFont(ctx, wrap || rotation && rotation !== 255 ? baseFont : /[\u2e80-\u9fff\uf900-\ufaff]/.test(text) ? face.eastAsia : face.ascii);
    if (shrinkToFit && !wrap && !rotation) {
      const width = ctx.measureText(text).width, available = Math.max(1, box.width - 6);
      if (width > available) { const scale = Math.max(1 / fontSize, available / width); fontSize *= scale; const scaled = (font: string): string => font.replace(/[\d.]+px /, fontSize + "px "); face = { ...face, size: fontSize, base: scaled(face.base), ascii: scaled(face.ascii), eastAsia: scaled(face.eastAsia) }; this.useFont(ctx, /[\u2e80-\u9fff\uf900-\ufaff]/.test(text) ? face.eastAsia : face.ascii); }
    }
    const general = typeof cell.value === "number" ? "right" : typeof cell.value === "boolean" ? "center" : "left";
    const native = style["--office-cell-horizontal"], css = style["text-align"];
    const horizontal = native === "general" ? general : native ?? (style["--doffi-explicit-text-align"] === "true" && css && !["start", "initial", "inherit"].includes(css) ? css : general);
    const alignment = horizontal === "right" ? "right" : horizontal === "center" || horizontal === "centerContinuous" ? "center" : "left";
    const indent = Number(style["--office-cell-indent"] ?? 0) * fontSize * .8, xx = alignment === "right" ? box.x + box.width - 3 - indent : alignment === "center" ? box.x + box.width / 2 : box.x + 3 + indent;
    const vertical = style["--office-cell-vertical"] ?? "bottom", lineHeight = fontSize * 1.2;
    // Canvas top is the top of the em box. Center the leading around that
    // box instead of putting the entire leading below a centered line.
    const leading = this.macPointScale && vertical === "center" ? (lineHeight - fontSize) / 2 : 0;
    const hasUnderline = style["--office-font-underline"] !== undefined ? style["--office-font-underline"] !== "none" : /underline/.test(style["text-decoration-line"] ?? "");
    const hasStrike = style["--office-font-strike"] !== undefined ? style["--office-font-strike"] === "true" : /line-through/.test(style["text-decoration-line"] ?? "");
    const fillStyle = displayColor ?? this.color(style, "--office-cell-foreground", style.color ?? "#20252d");
    // Plain scalar glyphs whose measured ink fits the cell need no per-cell
    // Canvas save/clip stack. Other cells retain the complete clipping path.
    if (this.paintFont?.context === ctx && typeof cell.value !== "string" && !wrap && !rotation && !text.includes("\n")
      && !face.outlineAscii && !face.outlineEastAsia && !hasUnderline && !hasStrike && !shrinkToFit && !["fill", "justify", "distributed"].includes(horizontal)) {
      const yy = vertical === "top" ? box.y + 2 : vertical === "center" ? box.y + Math.max(0, (box.height - lineHeight) / 2 + leading) : box.y + Math.max(2, box.height - lineHeight - 2);
      let bounds = cached?.bounds;
      if (!bounds || bounds.font !== this.paintFont.font) {
        ctx.textAlign = "left"; ctx.textBaseline = "top";
        const measured = ctx.measureText(text); bounds = { font: this.paintFont.font, width: measured.width, left: measured.actualBoundingBoxLeft, right: measured.actualBoundingBoxRight, ascent: measured.actualBoundingBoxAscent, descent: measured.actualBoundingBoxDescent };
        if (cached) cached.bounds = bounds;
      }
      const origin = xx - (alignment === "right" ? bounds.width : alignment === "center" ? bounds.width / 2 : 0);
      if (origin - bounds.left >= clip.x + 1 && origin + bounds.right <= clip.x + clip.width - 1 && yy - bounds.ascent >= clip.y + 1 && yy + bounds.descent <= clip.y + clip.height - 1) {
        ctx.textAlign = alignment; ctx.textBaseline = "top"; ctx.fillStyle = fillStyle; ctx.fillText(text, xx, yy); return;
      }
    }
    const savedFont = this.paintFont?.font;
    ctx.save(); ctx.beginPath(); ctx.rect(clip.x, clip.y, clip.width, clip.height); ctx.clip();
    ctx.fillStyle = fillStyle; ctx.textAlign = alignment; ctx.textBaseline = "top";
    if (horizontal === "fill" && text && !rotation) { const width = ctx.measureText(text).width; if (width > 0) text = text.repeat(Math.min(2048, Math.max(1, Math.ceil((box.width - 6) / width)))); }
    const lines: string[] = [];
    if (rotation === 255) lines.push(...Array.from(text));
    else for (const source of text.split("\n")) {
      if (!wrap) { lines.push(source); continue; }
      let line = "";
      for (const char of Array.from(source)) { if (line && ctx.measureText(line + char).width > box.width - 6) { lines.push(line); line = ""; } line += char; } lines.push(line);
    }
    const yy = vertical === "top" ? box.y + 2 : vertical === "center" ? box.y + Math.max(0, (box.height - lines.length * lineHeight) / 2 + leading) : box.y + Math.max(2, box.height - lines.length * lineHeight - 2);
    // The native Mac renderer strokes single-weight CJK faces, including
    // digits set in that face. Keep the original advances for wrapping.
    const draw = (value: string, x: number, y: number, outline: boolean): void => {
      ctx.fillText(value, x, y);
      if (outline) {
        ctx.strokeStyle = ctx.fillStyle;
        ctx.lineJoin = "round";
        ctx.lineWidth = fontSize * .04;
        ctx.strokeText(value, x, y);
      }
    };
    if (rotation && rotation !== 255) { ctx.translate(box.x + box.width / 2, box.y + box.height / 2); ctx.rotate(-(rotation <= 90 ? rotation : 90 - rotation) * Math.PI / 180); ctx.textAlign = "center"; lines.forEach((line, i) => draw(line, 0, (i - lines.length / 2) * lineHeight, face.outlineBase)); }
    else lines.forEach((line, i) => {
      const px = rotation === 255 ? box.x + box.width / 2 : xx; if (rotation === 255) ctx.textAlign = "center";
      // Choose the native east-Asian role for CJK runs while preserving source
      // font names. The shared formatter owns date/locale semantics.
      const eastAsian = /[\u2e80-\u9fff\uf900-\ufaff]/.test(line);
      const outline = eastAsian ? face.outlineEastAsia : face.outlineAscii;
      this.useFont(ctx, eastAsian ? face.eastAsia : face.ascii);
      const spacing = horizontal === "distributed" ? Array.from(line) : horizontal === "justify" && /\s/.test(line) ? line.split(/(?<=\s)/) : undefined;
      let paintedWidth = hasUnderline || hasStrike || spacing ? ctx.measureText(line).width : 0;
      if (spacing && spacing.length > 1 && paintedWidth < box.width - 6) { const gap = (box.width - 6 - paintedWidth) / (spacing.length - 1); let position = box.x + 3; for (const part of spacing) { draw(part, position, yy + i * lineHeight, outline); position += ctx.measureText(part).width + gap; } paintedWidth = box.width - 6; }
      else draw(line, px, yy + i * lineHeight, outline);
      if (hasStrike) { const start = ctx.textAlign === "right" ? px - paintedWidth : ctx.textAlign === "center" ? px - paintedWidth / 2 : px; ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(start, yy + i * lineHeight + fontSize * .5); ctx.lineTo(start + paintedWidth, yy + i * lineHeight + fontSize * .5); ctx.stroke(); }
      if (hasUnderline) {
        const accounting = /Accounting/.test(style["--office-font-underline"] ?? ""), width = accounting ? box.width - 6 : paintedWidth, start = accounting ? box.x + 3 : ctx.textAlign === "right" ? px - width : ctx.textAlign === "center" ? px - width / 2 : px;
        ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(start, yy + (i + 1) * lineHeight - 1); ctx.lineTo(start + width, yy + (i + 1) * lineHeight - 1); ctx.stroke();
        if (["double", "doubleAccounting"].includes(style["--office-font-underline"] ?? "")) { ctx.beginPath(); ctx.moveTo(start, yy + (i + 1) * lineHeight + 1); ctx.lineTo(start + width, yy + (i + 1) * lineHeight + 1); ctx.stroke(); }
      }
    });
    ctx.restore(); if (this.paintFont?.context === ctx && savedFont !== undefined) this.paintFont.font = savedFont;
  }
  richText(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, runs: readonly { readonly text: string; readonly cssClass?: string }[], base: SourceStyleMap, clip: WorkbookCanvasRect = box): void {
    const wrap = (base["--office-cell-wrap"] ?? base["--office-cell-wrap-text"]) === "true", lines: { text: string; style: SourceStyleMap; width: number; size: number }[][] = [[]];
    let width = 0;
    const font = (style: SourceStyleMap, char: string): string => {
      const code = char.codePointAt(0) ?? 0, role = code < 128 ? "ascii" : code >= 0x2e80 && code <= 0xa4cf || code >= 0xac00 && code <= 0xd7af || code >= 0x20000 && code <= 0x323af ? "east-asia" : code >= 0x590 && code <= 0xdff ? "complex-script" : "h-ansi";
      return `${style["font-style"] ?? "normal"} ${style["font-weight"] ?? "normal"} ${sizePx(style["font-size"], 14.667)}px ${style["--office-font-" + role] ?? style["font-family"] ?? "sans-serif"}`;
    };
    for (const run of runs) {
      const style = run.cssClass ? { ...base, ...this.classStyle(run.cssClass) } : base;
      const units: string[] = []; for (const char of Array.from(run.text)) { if (units.length && /^[\p{M}\uFE00-\uFE0F\u{E0100}-\u{E01EF}]$/u.test(char)) units[units.length - 1] += char; else units.push(char); }
      for (const char of units) {
        if (char === "\n") { lines.push([]); width = 0; continue; }
        this.useFont(ctx, font(style, char)); const size = sizePx(style["font-size"], 14.667), measured = ctx.measureText(char).width;
        if (wrap && width && width + measured > box.width - 6) { lines.push([]); width = 0; }
        lines[lines.length - 1]!.push({ text: char, style, width: measured, size }); width += measured;
      }
    }
    const heights = lines.map(line => Math.max(sizePx(base["font-size"], 14.667), ...line.map(unit => unit.size)) * 1.2), total = heights.reduce((a, b) => a + b, 0), vertical = base["--office-cell-vertical"] ?? "bottom", horizontal = base["--office-cell-horizontal"] ?? base["text-align"] ?? "left";
    let yy = vertical === "top" ? box.y + 2 : vertical === "center" ? box.y + Math.max(0, (box.height - total) / 2) : box.y + Math.max(2, box.height - total - 2);
    const savedFont = this.paintFont?.font;
    ctx.save(); ctx.beginPath(); ctx.rect(clip.x, clip.y, clip.width, clip.height); ctx.clip(); ctx.textBaseline = "alphabetic"; ctx.textAlign = "left";
    for (const [index, line] of lines.entries()) {
      const lineWidth = line.reduce((sum, unit) => sum + unit.width, 0), height = heights[index]!; let xx = horizontal === "right" ? box.x + box.width - lineWidth - 3 : horizontal === "center" ? box.x + (box.width - lineWidth) / 2 : box.x + 3;
      for (const unit of line) {
        this.useFont(ctx, font(unit.style, unit.text)); ctx.fillStyle = this.color(unit.style, "--office-cell-foreground", unit.style.color ?? "#20252d"); ctx.fillText(unit.text, xx, yy + height - 3);
        const underline = unit.style["--office-font-underline"], hasUnderline = underline !== undefined ? underline !== "none" : /underline/.test(unit.style["text-decoration-line"] ?? ""), strike = unit.style["--office-font-strike"] !== undefined ? unit.style["--office-font-strike"] === "true" : /line-through/.test(unit.style["text-decoration-line"] ?? "");
        const stroke = (y: number, start: number, width: number): void => { ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(start, y); ctx.lineTo(start + width, y); ctx.stroke(); };
        if (hasUnderline) { const accounting = /Accounting/.test(underline ?? ""), start = accounting ? box.x + 3 : xx, width = accounting ? box.width - 6 : unit.width; stroke(yy + height - 1, start, width); if (["double", "doubleAccounting"].includes(underline ?? "")) stroke(yy + height + 1, start, width); }
        if (strike) stroke(yy + height - 3 - unit.size * .35, xx, unit.width); xx += unit.width;
      }
      yy += height;
    }
    ctx.restore(); if (this.paintFont?.context === ctx && savedFont !== undefined) this.paintFont.font = savedFont;
  }
  border(ctx: CanvasRenderingContext2D, style: SourceStyleMap, side: string, x1: number, y1: number, x2: number, y2: number): number {
    const kind = style[`--office-cell-border-${side}-kind`] as WorkbookBorderKind | undefined;
    if (!kind || kind === "none") return 0;
    const profiles = workbookBorderStrokes({ kind }); ctx.save(); ctx.strokeStyle = this.color(style, `--office-cell-border-${side}`, style.color ?? "#000");
    for (const stroke of profiles) { ctx.lineWidth = stroke.width * 4 / 3; ctx.lineCap = stroke.cap ?? "butt"; ctx.setLineDash(stroke.dash?.map(value => value * 4 / 3) ?? []); ctx.lineDashOffset = (stroke.phasePt ?? 0) * 4 / 3; const offset = stroke.offset * 4 / 3; ctx.beginPath(); ctx.moveTo(x1 + (x1 === x2 ? offset : 0), y1 + (y1 === y2 ? offset : 0)); ctx.lineTo(x2 + (x1 === x2 ? offset : 0), y2 + (y1 === y2 ? offset : 0)); ctx.stroke(); }
    ctx.restore(); return Math.max(0, ...profiles.map(profile => profile.width));
  }
  visual(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, value: number, rule: WorkbookCanvasVisualRule): void {
    if (rule.kind === "dataBar") {
      const range = rule.maximum - rule.minimum, ratio = range > 0 ? Math.max(0, Math.min(1, (value - rule.minimum) / range)) : 1, zero = range > 0 ? Math.max(0, Math.min(1, -rule.minimum / range)) : 0;
      const from = box.x + 2 + (box.width - 4) * Math.min(zero, ratio), width = (box.width - 4) * Math.abs(ratio - zero);
      ctx.fillStyle = value < 0 ? rule.negativeColor ?? "#d95656" : rule.color; ctx.fillRect(from, box.y + 3, width, Math.max(0, box.height - 6));
    } else {
      let index = rule.thresholds.filter(threshold => value >= threshold).length; index = Math.min(rule.icons.length - 1, index); if (rule.reverse) index = rule.icons.length - 1 - index;
      const icon = rule.icons[index], color = rule.colors?.[index] ?? ["#d44", "#da2", "#299453"][Math.min(2, index)]!;
      ctx.save(); ctx.fillStyle = color; ctx.strokeStyle = color; ctx.lineWidth = 2; const x = box.x + 10, y = box.y + box.height / 2;
      if (icon === "circle") { ctx.beginPath(); ctx.arc(x, y, 5, 0, Math.PI * 2); ctx.fill(); }
      else if (icon === "check" || icon === "cross") { ctx.beginPath(); ctx.moveTo(x - 4, y - (icon === "cross" ? 4 : 0)); ctx.lineTo(x, y + 4); ctx.lineTo(x + 5, y - 5); if (icon === "cross") { ctx.moveTo(x - 4, y + 4); ctx.lineTo(x + 4, y - 4); } ctx.stroke(); }
      else { ctx.translate(x, y); ctx.rotate(icon === "down" ? Math.PI : icon === "right" ? Math.PI / 2 : 0); ctx.beginPath(); ctx.moveTo(0, -6); ctx.lineTo(6, 1); ctx.lineTo(2, 1); ctx.lineTo(2, 6); ctx.lineTo(-2, 6); ctx.lineTo(-2, 1); ctx.lineTo(-6, 1); ctx.closePath(); ctx.fill(); } ctx.restore();
    }
  }
  clearTextCache(): void { this.resolvedFamilies.clear(); this.fontResults.clear(); this.textStyles = new WeakMap(); this.textCache.clear(); this.textCacheUnits = 0; }
  dispose(): void { this.clearTextCache(); this.formatter.dispose(); this.styles.clear(); this.patterns.clear(); this.canvasFonts.clear(); }
}
