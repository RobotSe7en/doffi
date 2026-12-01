import { DocumentError } from "@doffi/core";

export interface ParsedCssRgba {
  readonly r: number;
  readonly g: number;
  readonly b: number;
  readonly a: number;
}

const colorContexts = new WeakMap<Document, CanvasRenderingContext2D>();

const hex3 = /^#([0-9a-f])([0-9a-f])([0-9a-f])([0-9a-f])?$/i;
const hex6 = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})?$/i;
const rgbRe = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*(\d+(?:\.\d+)?|\.\d+))?\s*\)$/i;

/** Fast-path parser for canonical #rgb/#rgba/#rrggbb/#rrggbbaa and rgb()/rgba().
 * Avoids touching an HTMLCanvasElement for the vast majority of Office colors. */
export function parseFastCssColor(source: string): ParsedCssRgba | undefined {
  const trimmed = source.trim();
  if (!trimmed) return undefined;
  if (trimmed.charCodeAt(0) === 35 /* # */) {
    const m6 = hex6.exec(trimmed);
    if (m6) {
      return {
        r: parseInt(m6[1]!, 16),
        g: parseInt(m6[2]!, 16),
        b: parseInt(m6[3]!, 16),
        a: m6[4] ? parseInt(m6[4], 16) / 255 : 1,
      };
    }
    const m3 = hex3.exec(trimmed);
    if (m3) {
      return {
        r: parseInt(m3[1]! + m3[1]!, 16),
        g: parseInt(m3[2]! + m3[2]!, 16),
        b: parseInt(m3[3]! + m3[3]!, 16),
        a: m3[4] ? parseInt(m3[4] + m3[4], 16) / 255 : 1,
      };
    }
    return undefined;
  }
  const m = rgbRe.exec(trimmed);
  if (m) {
    const r = Number(m[1]), g = Number(m[2]), b = Number(m[3]), a = m[4] !== undefined ? Number(m[4]) : 1;
    if (
      Number.isInteger(r) && Number.isInteger(g) && Number.isInteger(b) && Number.isFinite(a) &&
      r >= 0 && r <= 255 && g >= 0 && g <= 255 && b >= 0 && b <= 255 && a >= 0 && a <= 1
    ) {
      return { r, g, b, a };
    }
  }
  return undefined;
}

function colorContext(document: Document, strict: boolean): CanvasRenderingContext2D {
  let context = colorContexts.get(document);
  if (!context) {
    const created = document.createElement("canvas").getContext("2d");
    if (!created) {
      if (strict) throw new DocumentError("UnsupportedFeature", "This browser cannot resolve worksheet colors.");
      throw new DocumentError("UnsupportedFeature", "This browser cannot resolve drawing colors.");
    }
    context = created;
    colorContexts.set(document, created);
  }
  return context;
}

/** Parse a CSS color string via fast hex/rgb path or cached 2D canvas fallback.
 * Returns either parsed sRGB channels or the raw canvas fillStyle string if non-sRGB. */
export function resolveCssColorValue(
  document: Document,
  source: string,
  fallback = "#000000",
): ParsedCssRgba | string {
  const fast = parseFastCssColor(source);
  if (fast) return fast;
  const context = colorContext(document, false);
  context.fillStyle = fallback;
  context.fillStyle = source;
  const raw = context.fillStyle;
  return parseFastCssColor(raw) ?? raw;
}

/** Strictly parse a CSS color string, rejecting invalid or non-sRGB values. */
export function parseStrictCssColor(document: Document, source: string): ParsedCssRgba {
  const fast = parseFastCssColor(source);
  if (fast) return fast;
  const context = colorContext(document, true);
  // Invalid Canvas colors leave the previous value intact. Two different
  // sentinels distinguish a rejected value from a valid sentinel-colored input.
  context.fillStyle = "#010203";
  context.fillStyle = source;
  const first = context.fillStyle;
  context.fillStyle = "#040506";
  context.fillStyle = source;
  if (first !== context.fillStyle)
    throw new DocumentError("InvalidDocument", "A worksheet source color cannot be resolved.");
  const parsed = parseFastCssColor(first);
  if (!parsed)
    throw new DocumentError("UnsupportedFeature", "A worksheet color requires an sRGB display value.");
  return parsed;
}
