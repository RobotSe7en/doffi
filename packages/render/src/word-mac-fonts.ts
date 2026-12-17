import { markViewNode, ownViewStyle, viewNodeRole } from "./view-nodes.js";
import type { FontProbeCache } from "./font-probe-cache.js";
import type { HostedWordFonts, WordWebFont } from "./fonts.js";

// Mac Word and CoreText don't expose the same family names. These are Word
// substitutions measured by comparing the PDF's face names to the requested
// family, including a second independent font table and a changed theme.
// A primary webfont registration always takes precedence over a substitution.
const names = (list: string[]): Set<string> => new Set(list.map(item => item.toLowerCase()));
const han = names([
  "PingFang SC", "PingFang TC", "PingFang HK", "PingFang MO", "苹方-简", "苹方",
  "Heiti SC", "Heiti TC", "华文黑体", "微软正黑体", "Hiragino Sans GB",
  "Lantinghei SC", "Lantinghei TC", "LingWai SC", "LingWai TC", "Apple LiSung",
  "Apple LiGothic", "GB18030 Bitmap", "Hiragino Maru Gothic ProN", "Hiragino Mincho ProN",
  "Hiragino Sans", "Klee", "Toppan Bunkyu Midashi Gothic", "Toppan Bunkyu Midashi Mincho",
  "YuGothic", "YuMincho", "YuMincho +36p Kana",
]);
const latin = names([
  "Al Bayan", "Al Nile", "Apple Braille", "Baghdad", "Big Caslon", "Bodoni 72 Smallcaps",
  "Damascus", "DecoType Naskh", "Geeza Pro", "Kailasa", "Kokonor", "KufiStandardGK",
  "Marker Felt", "Myanmar MN", "Myanmar Sangam MN", "Nadeem", "Noto Sans Sunuwar",
  "Noto Serif Myanmar", "Party LET", "Phosphate", "Savoye LET", "SignPainter", "Thonburi",
]);
const missing = names([
  "KaiTi_GB2312", "楷体_GB2312", "SimKai", "Noto Sans CJK SC", "Noto Serif CJK SC",
  "Noto Sans SC", "Noto Serif SC", "Source Han Sans SC", "Source Han Serif SC", "思源宋体", "思源黑体",
]);
const aliases = new Map([
  ["黑体-简", "simhei"], ["楷体-简", "kaiti"], ["宋体-简", "simsun"],
  ["zapf dingbats", "segoe ui symbol"], ["avenir", "Avenir-Roman"], ["academy engraved let", "colonna mt"], ["mishafi", "arabic typesetting"],
  ["微软雅黑 light", "microsoft yahei"], ["farah", "tahoma"],
]);
// These script-specific Noto families have no Latin face in Word.
// Leave the original family in place for the script it was designed for.
const calibriLatin = names(["Noto Sans Batak", "Noto Sans NKo", "Noto Sans Syriac", "Noto Sans Tagalog"]);

// Script-specific fallbacks for faces that cover only part of a line.
// Keeping the original family first lets the shaper use all its own glyphs.
const fallback = new Map<string, string>();
for (const family of names([
  "LiSong Pro", "Wawati TC", "Weibei TC", "HanziPen TC", "Hannotate TC", "Apple SD Gothic Neo",
  "AppleGothic", "AppleMyungjo", "GungSeo", "PCMyungjo", "Toppan Bunkyu Mincho", "Tsukushi A Round Gothic",
  "Tsukushi B Round Gothic", "YuKyokasho", "YuKyokasho Yoko",
])) fallback.set(family, "simsun");
for (const family of names(["LiHei Pro", "BIZ UDGothic", "BIZ UDMincho", "BM Kirang Haerang", "Nanum Gothic", "Osaka"]))
  fallback.set(family, "microsoft yahei");
for (const family of names([
  "Apple Color Emoji", "Arial Hebrew", "Arial Hebrew Scholar", "Al Tarikh", "Beirut", "Corsiva Hebrew", "Devanagari MT",
  "Diwan Kufi", "Diwan Thuluth", "Farisi", "Gujarati MT", "Gurmukhi MT", "ITF Devanagari",
  "ITF Devanagari Marathi", "Kohinoor Gujarati", "Mishafi Gold", "Mshtakan", "Muna", "New Peninim MT",
  "Raanana", "Sana", "Waseem",
])) fallback.set(family, "cambria");

export function includeMacWordFaces(
  requested: Set<string>, fonts: readonly WordWebFont[] | undefined, view: Window,
  available: (family: string) => boolean,
): void {
  if (!fonts?.length || !view.navigator.platform.startsWith("Mac")) return;
  for (const key of [...requested]) {
    const configured = fonts.some(f => !f.fallbackOnly && (f.family.toLowerCase() === key ||
      (!f.equivalentAliases && f.aliases.some(a => a.toLowerCase() === key))));
    if (configured) continue;
    const target = calibriLatin.has(key) ? "calibri" : aliases.get(key) ?? fallback.get(key);
    if (key === "zapf dingbats") requested.add("cambria");
    if (target) requested.add(target.toLowerCase());
    else if (missing.has(key) || han.has(key)) {
      requested.add("simsun");
      if (!/\p{Script=Han}/u.test(key)) requested.add("cambria");
    } else if (latin.has(key)) requested.add("cambria");
    else if (!fonts.some(f => f.family.toLowerCase() === key || f.aliases.some(a => a.toLowerCase() === key)) && !available(key)) {
      requested.add("simsun");
      requested.add("cambria");
    }
  }
}

export function macWordBoldFace(
  node: HTMLElement, family: string, hosted: HostedWordFonts,
  available: (family: string) => boolean,
): { family: string; fallback: boolean } | undefined {
  const key = family.toLowerCase(), configured = hosted.get(key);
  if (typeof configured === "string" || (configured && !configured.fallbackOnly &&
      (!configured.equivalentAliases || configured.family.toLowerCase() === key))) return;
  const script = node.dataset.wordScript;
  const east = script === "eastAsia";
  if (east) {
    if (/^(?:ja|ko)(?:-|$)/i.test(node.lang) || !/\p{Script=Han}/u.test(node.textContent ?? "")) return;
  } else if (script !== "ascii" && script !== "hAnsi" && !(script === "cs" && key === "mishafi")) return;
  let target = key === "zapf dingbats" && script === "ascii" ? "cambria" : aliases.get(key);
  if (script === "ascii" && calibriLatin.has(key)) target = "calibri";
  const secondary = fallback.get(key);
  if (!target && secondary && east === (secondary !== "cambria")) target = secondary;
  if (!target) {
    const unrecognized = han.has(key) || (!east && latin.has(key));
    if (!unrecognized && ((!missing.has(key) && configured) || available(family))) return;
    target = east || /\p{Script=Han}/u.test(key) && !key.includes("_gb2312") ? "simsun" : "cambria";
  }
  const face = hosted.get(target.toLowerCase());
  if (face && typeof face !== "string" && !face.fallbackOnly && face.family.toLowerCase() === target.toLowerCase())
    return { family: face.family, fallback: target === secondary };
  if (target !== secondary && available(target)) return { family: target, fallback: false };
  // Latin/CJK probe strings do not contain any dingbats. Keep the local
  // symbol face for actual Unicode symbols, preserving the original text.
  if (key === "zapf dingbats" && script === "hAnsi" && /\p{Symbol}/u.test(node.textContent ?? ""))
    return { family: "ZapfDingbatsITC", fallback: false };
  return undefined;
}

// The browser may pick two faces inside one script span. In a mixed span
// synthetic ink must stop at the last glyph of the face that needs it.
// Compare metrics with two different backup families. This avoids using
// either a private character list or canvas pixel reads.
export function separateWordFallback(
  node: HTMLElement, primary: string, secondary: string, context: () => CanvasRenderingContext2D,
  probes: FontProbeCache | undefined, budget: number,
): number {
  const text = node.textContent;
  if (!text || viewNodeRole(node) !== "unwrap" || node.childNodes.length !== 1 ||
      node.firstChild?.nodeType !== 3 || !/^[\p{Script=Han}a-zA-Z0-9 ]+$/u.test(text)) return 0;
  const han = node.dataset.wordScript === "eastAsia";
  const stack = "700 96px " + JSON.stringify(primary) + ",";
  const canvas = context();
  const parts: { local: boolean; text: string }[] = [];
  for (const character of text) {
    const measure = (): boolean => {
      canvas.font = stack + (han ? '"Songti SC"' : 'serif');
      const a = canvas.measureText(character);
      canvas.font = stack + (han ? '"PingFang SC"' : 'monospace');
      const b = canvas.measureText(character);
      return a.width === b.width && a.actualBoundingBoxLeft === b.actualBoundingBoxLeft &&
        a.actualBoundingBoxRight === b.actualBoundingBoxRight &&
        a.actualBoundingBoxAscent === b.actualBoundingBoxAscent &&
        a.actualBoundingBoxDescent === b.actualBoundingBoxDescent;
    };
    const local = probes ? probes.available(stack + character, measure) : measure();
    const last = parts[parts.length - 1];
    if (last && local === last.local) last.text += character;
    else if (parts.length > budget) return 0;
    else parts.push({ local, text: character });
  }
  if (parts.length === 1 && parts[0]!.local) return 0;
  const fragment = node.ownerDocument.createDocumentFragment();
  for (const part of parts) {
    const span = markViewNode(node.cloneNode(false) as HTMLElement, "unwrap");
    ownViewStyle(span, "font-family");
    span.style.fontFamily = JSON.stringify(part.local ? primary : secondary);
    span.textContent = part.text;
    fragment.append(span);
  }
  node.replaceWith(fragment);
  return parts.length - 1;
}
