import { createWorkbookNumberFormatter, DEFAULT_DOCUMENT_READ_LIMITS, DEFAULT_WORKBOOK_INDEXED_COLORS, SourceStyleResolver } from "@doffi/core";
import type { SourceStyleMap, WorkbookDisplayFormat, WorkbookNumberFormatter, WorkbookRange, WorkbookV3SharedData } from "@doffi/core";
import { drawingGradientLine } from "../drawing-gradient.js";
import { parseStrictCssColor } from "../drawing/color.js";
import { tintWorkbookColor } from "../workbook/color.js";
import { workbookBorderStrokes } from "../workbook/border-style.js";
import type { WorkbookBorderKind } from "../workbook/border-style.js";
import { workbookFillPattern, isWorkbookFillPattern } from "../workbook/fill-pattern.js";
import type { WorkbookViewportCell } from "./viewport-decoder.js";
export interface WorkbookCanvasRect { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
interface VisualRuleBase { readonly ruleId: string; readonly sheetId: string; readonly ranges: readonly WorkbookRange[]; readonly priority: number; readonly showValue?: boolean }
export type WorkbookV3VisualRule = VisualRuleBase & (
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
  private readonly textCache = new Map<string, { text: string; color: string | undefined }>();
  private textCacheUnits = 0;
  private readonly patterns = new Map<string, CanvasPattern>();
  constructor(readonly document: Document, readonly shared: WorkbookV3SharedData, themeCss: string, hostLocale?: string) {
    this.resolver = new SourceStyleResolver([themeCss], DEFAULT_DOCUMENT_READ_LIMITS);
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
    const fontSize = sizePx(style["font-size"], 14.667), family = style["font-family"] ?? '"Liberation Sans","Noto Sans CJK SC",sans-serif';
    ctx.font = `${style["font-style"] ?? "normal"} ${style["font-weight"] ?? "normal"} ${fontSize}px ${family}`;
    const raw = this.shared.styles[cell.styleId], entry = raw && typeof raw === "object" && !Array.isArray(raw) ? raw as { numberFormatId?: string } : {};
    let text: string, displayColor: string | undefined;
    const cacheKey = `${typeof cell.value}:${String(cell.value)}\0${cell.styleId}\0${style["--doffi-number-format-id"] ?? ""}\0${box.width}\0${ctx.font}`, cached = this.textCache.get(cacheKey);
    if (cached) { text = cached.text; displayColor = cached.color; this.textCache.delete(cacheKey); this.textCache.set(cacheKey, cached); }
    else {
    if (typeof cell.value === "number" || typeof cell.value === "string") {
      const display = this.formatter.format(cell.value, (style["--doffi-number-format-id"] ?? entry.numberFormatId) ? this.formats.get((style["--doffi-number-format-id"] ?? entry.numberFormatId)!) : undefined, { availableWidth: Math.max(0, box.width - 6), measure: value => ctx.measureText(value).width });
      text = display.kind === "overflow" ? "#".repeat(Math.max(1, Math.floor((box.width - 4) / Math.max(1, ctx.measureText("#").width)))) : display.parts.map(part => part.kind === "text" ? part.text : part.kind === "space" ? " " : part.character.repeat(Math.min(100, Math.max(1, Math.floor(box.width / Math.max(1, ctx.measureText(part.character).width)))))).join("");
      if (display.color) displayColor = display.color.kind === "named" ? display.color.name : DEFAULT_WORKBOOK_INDEXED_COLORS[display.color.index];
    } else text = cell.value ? "TRUE" : "FALSE";
    const units = cacheKey.length + text.length;
    if (units <= 4 * 1024 * 1024) { while (this.textCache.size >= 8192 || this.textCacheUnits + units > 4 * 1024 * 1024) { const key = this.textCache.keys().next().value!; this.textCacheUnits -= key.length + this.textCache.get(key)!.text.length; this.textCache.delete(key); } this.textCache.set(cacheKey, { text, color: displayColor }); this.textCacheUnits += units; }
    }
    ctx.save(); ctx.beginPath(); ctx.rect(clip.x, clip.y, clip.width, clip.height); ctx.clip();
    ctx.fillStyle = displayColor ?? this.color(style, "--office-cell-foreground", style.color ?? "#20252d");
    const nativeAlignment = style["--office-cell-horizontal"], cssAlignment = style["text-align"], generalAlignment = typeof cell.value === "number" ? "right" : typeof cell.value === "boolean" ? "center" : "left";
    const horizontal = nativeAlignment === "general" ? generalAlignment : nativeAlignment ?? (style["--doffi-explicit-text-align"] === "true" && cssAlignment && !["start", "initial", "inherit"].includes(cssAlignment) ? cssAlignment : generalAlignment), vertical = style["--office-cell-vertical"] ?? "bottom";
    ctx.textAlign = horizontal === "right" ? "right" : horizontal === "center" || horizontal === "centerContinuous" ? "center" : "left"; ctx.textBaseline = "top";
    const indent = Number(style["--office-cell-indent"] ?? 0) * fontSize * .8, xx = ctx.textAlign === "right" ? box.x + box.width - 3 - indent : ctx.textAlign === "center" ? box.x + box.width / 2 : box.x + 3 + indent;
    const rotation = Number(style["--office-cell-text-rotation"] ?? 0), wrap = style["--office-cell-wrap-text"] === "true" || style["white-space"] === "normal";
    const lines: string[] = [];
    if (rotation === 255) lines.push(...Array.from(text));
    else for (const source of text.split("\n")) {
      if (!wrap) { lines.push(source); continue; }
      let line = "";
      for (const char of Array.from(source)) { if (line && ctx.measureText(line + char).width > box.width - 6) { lines.push(line); line = ""; } line += char; } lines.push(line);
    }
    const lineHeight = fontSize * 1.2, yy = vertical === "top" ? box.y + 2 : vertical === "center" ? box.y + Math.max(0, (box.height - lines.length * lineHeight) / 2) : box.y + Math.max(2, box.height - lines.length * lineHeight - 2), baseFont = ctx.font;
    if (rotation && rotation !== 255) { ctx.translate(box.x + box.width / 2, box.y + box.height / 2); ctx.rotate(-(rotation <= 90 ? rotation : 90 - rotation) * Math.PI / 180); ctx.textAlign = "center"; lines.forEach((line, i) => ctx.fillText(line, 0, (i - lines.length / 2) * lineHeight)); }
    else lines.forEach((line, i) => {
      const px = rotation === 255 ? box.x + box.width / 2 : xx; if (rotation === 255) ctx.textAlign = "center";
      // Choose the native east-Asian role for CJK runs while preserving source
      // font names. The shared formatter owns date/locale semantics.
      const role = /[\u2e80-\u9fff\uf900-\ufaff]/.test(line) ? style["--office-font-east-asia"] : style["--office-font-ascii"];
      ctx.font = role ? `${style["font-style"] ?? "normal"} ${style["font-weight"] ?? "normal"} ${fontSize}px "${unquote(role)}",${family}` : baseFont;
      ctx.fillText(line, px, yy + i * lineHeight);
      if (/underline/.test(style["text-decoration-line"] ?? "") || !["none", undefined].includes(style["--office-font-underline"])) {
        const accounting = /Accounting/.test(style["--office-font-underline"] ?? ""), width = accounting ? box.width - 6 : ctx.measureText(line).width, start = accounting ? box.x + 3 : ctx.textAlign === "right" ? px - width : ctx.textAlign === "center" ? px - width / 2 : px;
        ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(start, yy + (i + 1) * lineHeight - 1); ctx.lineTo(start + width, yy + (i + 1) * lineHeight - 1); ctx.stroke();
      }
    });
    ctx.restore();
  }
  richText(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, runs: readonly { readonly text: string; readonly cssClass?: string }[], base: SourceStyleMap, clip: WorkbookCanvasRect = box): void {
    const wrap = base["--office-cell-wrap-text"] === "true", lines: { text: string; style: SourceStyleMap; width: number; size: number }[][] = [[]];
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
        ctx.font = font(style, char); const size = sizePx(style["font-size"], 14.667), measured = ctx.measureText(char).width;
        if (wrap && width && width + measured > box.width - 6) { lines.push([]); width = 0; }
        lines[lines.length - 1]!.push({ text: char, style, width: measured, size }); width += measured;
      }
    }
    const heights = lines.map(line => Math.max(sizePx(base["font-size"], 14.667), ...line.map(unit => unit.size)) * 1.2), total = heights.reduce((a, b) => a + b, 0), vertical = base["--office-cell-vertical"] ?? "bottom", horizontal = base["--office-cell-horizontal"] ?? base["text-align"] ?? "left";
    let yy = vertical === "top" ? box.y + 2 : vertical === "center" ? box.y + Math.max(0, (box.height - total) / 2) : box.y + Math.max(2, box.height - total - 2);
    ctx.save(); ctx.beginPath(); ctx.rect(clip.x, clip.y, clip.width, clip.height); ctx.clip(); ctx.textBaseline = "alphabetic"; ctx.textAlign = "left";
    for (const [index, line] of lines.entries()) {
      const lineWidth = line.reduce((sum, unit) => sum + unit.width, 0), height = heights[index]!; let xx = horizontal === "right" ? box.x + box.width - lineWidth - 3 : horizontal === "center" ? box.x + (box.width - lineWidth) / 2 : box.x + 3;
      for (const unit of line) { ctx.font = font(unit.style, unit.text); ctx.fillStyle = this.color(unit.style, "--office-cell-foreground", unit.style.color ?? "#20252d"); ctx.fillText(unit.text, xx, yy + height - 3); if (/underline/.test(unit.style["text-decoration-line"] ?? "") || !["none", undefined].includes(unit.style["--office-font-underline"])) { ctx.strokeStyle = ctx.fillStyle; ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(xx, yy + height - 1); ctx.lineTo(xx + unit.width, yy + height - 1); ctx.stroke(); } xx += unit.width; }
      yy += height;
    }
    ctx.restore();
  }
  border(ctx: CanvasRenderingContext2D, style: SourceStyleMap, side: string, x1: number, y1: number, x2: number, y2: number): number {
    const kind = style[`--office-cell-border-${side}-kind`] as WorkbookBorderKind | undefined;
    if (!kind || kind === "none") return 0;
    const profiles = workbookBorderStrokes({ kind }); ctx.save(); ctx.strokeStyle = this.color(style, `--office-cell-border-${side}`, style.color ?? "#000");
    for (const stroke of profiles) { ctx.lineWidth = stroke.width * 4 / 3; ctx.lineCap = stroke.cap ?? "butt"; ctx.setLineDash(stroke.dash?.map(value => value * 4 / 3) ?? []); ctx.lineDashOffset = (stroke.phasePt ?? 0) * 4 / 3; const offset = stroke.offset * 4 / 3; ctx.beginPath(); ctx.moveTo(x1 + (x1 === x2 ? offset : 0), y1 + (y1 === y2 ? offset : 0)); ctx.lineTo(x2 + (x1 === x2 ? offset : 0), y2 + (y1 === y2 ? offset : 0)); ctx.stroke(); }
    ctx.restore(); return Math.max(0, ...profiles.map(profile => profile.width));
  }
  visual(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, value: number, rule: WorkbookV3VisualRule): void {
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
  clearTextCache(): void { this.textCache.clear(); this.textCacheUnits = 0; }
  dispose(): void { this.clearTextCache(); this.formatter.dispose(); this.styles.clear(); this.patterns.clear(); }
}
