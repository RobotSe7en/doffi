import { macWordBoldFace, separateWordFallback } from "./word-mac-fonts.js";
import type { FontResolution } from "./contracts.js";
import type { FontProbeCache } from "./font-probe-cache.js";
import { FNV1A_OFFSET, fnv1aStep, fnv1aUint32 } from "./fnv1a.js";
import { ownViewStyle } from "./view-nodes.js";
export type { FontResolution } from "./contracts.js";

type CjkFontCategory = "fangsong" | "kai" | "serif" | "sans";

/** Classify a requested font name into its canonical CJK fallback category. */
function classifyCjkFontCategory(name: string, includeFandol = false): CjkFontCategory | undefined {
  if (includeFandol ? /仿宋|fangsong|fandolfang/i.test(name) : /仿宋|fangsong/i.test(name)) return "fangsong";
  if (includeFandol ? /楷|kaiti|simkai|wenkai|fandolkai/i.test(name) : /楷|kaiti|simkai/i.test(name)) return "kai";
  if (includeFandol ? /宋|明|simsun|nsimsun|fandolsong/i.test(name) : /宋|明|simsun|nsimsun|ming|mincho|serif/i.test(name)) return "serif";
  if (includeFandol && /黑|雅黑|等线|simhei|yahei|dengxian|fandolhei/i.test(name)) return "sans";
  return undefined;
}

const CJK_HOSTED_PREFERENCES: Readonly<Record<CjkFontCategory, { readonly preferred: readonly string[]; readonly fallback: string }>> = {
  fangsong: { preferred: ["fangsong"], fallback: "doffi fangsong sc" },
  kai: { preferred: ["kaiti"], fallback: "doffi kai sc" },
  serif: { preferred: ["simsun"], fallback: "doffi serif sc" },
  sans: { preferred: ["simhei", "microsoft yahei"], fallback: "doffi sans sc" },
};

const CJK_SYSTEM_CANDIDATES: Readonly<Record<CjkFontCategory, readonly string[]>> = {
  fangsong: ["FandolFang", "STFangsong", "Noto Serif CJK SC", "serif"],
  kai: ["FandolKai", "LXGW WenKai", "Kaiti SC", "STKaiti", "Noto Serif CJK SC", "serif"],
  serif: ["Noto Serif CJK SC", "FandolSong", "Songti SC", "STSong", "Noto Sans CJK SC", "serif"],
  sans: ["Noto Sans CJK SC", "PingFang SC", "Noto Serif CJK SC", "sans-serif"],
};

/** Font bytes supplied by an application, independent of the document package. */
export interface WordWebFont {
  readonly family: string;
  readonly aliases: readonly string[];
  readonly load: () => Promise<ArrayBuffer>;
  readonly weight?: string;
  readonly style?: string;
  /** The aliases are names of this same native face, for example 宋体 and SimSun. */
  readonly equivalentAliases?: boolean;
  /** Use this face only when the requested face is unavailable. */
  readonly fallbackOnly?: boolean;
}

type HostedWordFont = Pick<WordWebFont, "family" | "equivalentAliases" | "fallbackOnly">;
export type HostedWordFonts = ReadonlyMap<string, string | HostedWordFont>;

const loadedDefinitions = new WeakMap<Document, Set<WordWebFont>>();
const loadedFaces = new WeakMap<Document, Set<FontFace>>();
const loadingDefinitions = new WeakMap<Document, Map<WordWebFont, Promise<void>>>();
const loadedAliases = new WeakMap<Document, Map<string, HostedWordFont>>();

const ignoredFontKeywords = new Set(["inherit", "initial", "unset", "revert", "revert-layer"]);

function unwrapCssVarFallbacks(value: string): string {
  let out = "";
  let i = 0;
  let quote: string | undefined;
  while (i < value.length) {
    const ch = value[i]!;
    if (quote) {
      out += ch;
      if (ch === "\\" && i + 1 < value.length) out += value[++i]!;
      else if (ch === quote) quote = undefined;
      i++;
      continue;
    }
    if (ch === '"' || ch === "'") {
      quote = ch;
      out += ch;
      i++;
      continue;
    }
    if (
      (ch === "v" || ch === "V") &&
      value.slice(i, i + 4).toLowerCase() === "var(" &&
      (i === 0 || !/[a-z0-9_-]/i.test(value[i - 1]!))
    ) {
      let depth = 1;
      let j = i + 4;
      let innerQuote: string | undefined;
      let comma = -1;
      while (j < value.length && depth > 0) {
        const inner = value[j]!;
        if (innerQuote) {
          if (inner === "\\" && j + 1 < value.length) j++;
          else if (inner === innerQuote) innerQuote = undefined;
        } else if (inner === '"' || inner === "'") {
          innerQuote = inner;
        } else if (inner === "(") {
          depth++;
        } else if (inner === ")") {
          depth--;
          if (depth === 0) break;
        } else if (inner === "," && depth === 1 && comma < 0) {
          comma = j;
        }
        j++;
      }
      if (depth === 0) {
        if (comma >= 0) out += unwrapCssVarFallbacks(value.slice(comma + 1, j));
        i = j + 1;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

function extractCssFontNames(css: string, into: Set<string>): void {
  const decl = /(?:font-family|--word-font-(?:ascii|hAnsi|eastAsia|cs)|--office-(?:(?:major|minor|font)-(?:ascii|h-ansi|east-asia|complex-script|symbol|script-[A-Za-z]{4})|bullet-font))\s*:\s*([^;{}<>]+)/gi;
  for (const match of css.matchAll(decl)) {
    for (const part of families(unwrapCssVarFallbacks(match[1]!))) {
      const lower = part.toLowerCase();
      if (!lower || lower.startsWith("var(") || generic.has(lower) || ignoredFontKeywords.has(lower))
        continue;
      into.add(lower);
    }
  }
}

const documentFontNameCache = new WeakMap<object, Set<string>>();

/** Collect lowercased font family names referenced by a document snapshot. */
export function collectDocumentFontNames(snapshot: {
  readonly html: string;
  readonly styles: readonly { readonly css: string }[];
  readonly metadata?: unknown;
}): Set<string> {
  const cached = documentFontNameCache.get(snapshot);
  if (cached) return new Set(cached);
  const names = new Set<string>();
  for (const sheet of snapshot.styles) extractCssFontNames(sheet.css, names);
  for (const match of snapshot.html.matchAll(/\bstyle="([^"]*)"/gi)) {
    const styleText = match[1]!;
    if (!/font-family|--word-font-|--office-/i.test(styleText)) continue;
    const raw = styleText.replaceAll("&quot;", '"').replaceAll("&#34;", '"').replaceAll("&#39;", "'").replaceAll("&apos;", "'");
    extractCssFontNames(raw, names);
  }
  const meta = snapshot.metadata as { word?: { numbering?: readonly { levels?: readonly { font?: string }[] }[]; charts?: readonly { textStyle?: { fonts?: Record<string, string | undefined> } }[]; equations?: readonly unknown[] } } | undefined;
  if (meta?.word) {
    for (const def of meta.word.numbering ?? []) {
      for (const level of def.levels ?? []) if (level.font) for (const part of families(level.font)) names.add(part.toLowerCase());
    }
    for (const chart of meta.word.charts ?? []) {
      for (const face of Object.values(chart.textStyle?.fonts ?? {})) if (face) names.add(face.toLowerCase());
    }
    if (meta.word.equations?.length) { names.add("cambria"); names.add("times new roman"); }
  }
  documentFontNameCache.set(snapshot, names);
  return new Set(names);
}

function selectWordWebFonts(fonts: readonly WordWebFont[], requested?: ReadonlySet<string>): readonly WordWebFont[] {
  if (!requested || !requested.size) return fonts;
  const byName = new Map<string, WordWebFont[]>();
  for (const definition of fonts) {
    for (const name of [definition.family, ...definition.aliases]) {
      const key = name.toLowerCase();
      const list = byName.get(key) ?? [];
      list.push(definition);
      byName.set(key, list);
    }
  }
  const chosen = new Set<WordWebFont>();
  const addDirect = (key: string): boolean => {
    const hits = byName.get(key.toLowerCase());
    if (!hits?.length) return false;
    const primary = hits.filter((item) => !item.fallbackOnly);
    for (const item of primary.length ? primary : hits) chosen.add(item);
    return true;
  };
  let needFangsong = false, needKai = false, needSerif = false, needSans = false;
  for (const name of requested) {
    if (addDirect(name)) continue;
    const category = classifyCjkFontCategory(name);
    if (category === "fangsong") needFangsong = true;
    else if (category === "kai") needKai = true;
    else if (category === "serif") needSerif = true;
    else needSans = true;
  }
  const addCategory = (preferred: readonly string[], fallback: string): void => {
    for (const name of preferred) {
      const hits = byName.get(name.toLowerCase())?.filter((item) => !item.fallbackOnly);
      if (hits?.length) { for (const item of hits) chosen.add(item); return; }
    }
    addDirect(fallback);
  };
  if (needFangsong) addCategory(CJK_HOSTED_PREFERENCES.fangsong.preferred, CJK_HOSTED_PREFERENCES.fangsong.fallback);
  if (needKai) addCategory(CJK_HOSTED_PREFERENCES.kai.preferred, CJK_HOSTED_PREFERENCES.kai.fallback);
  if (needSerif) addCategory(CJK_HOSTED_PREFERENCES.serif.preferred, CJK_HOSTED_PREFERENCES.serif.fallback);
  if (needSans) {
    addCategory(["microsoft yahei", "dengxian"], "doffi sans sc");
    addCategory(["calibri", "aptos"], "doffi sans sc");
  }
  return [...chosen];
}

export function hasUnloadedWordWebFonts(
  document: Document,
  fonts: readonly WordWebFont[],
  requested?: ReadonlySet<string>,
): boolean {
  const seen = loadedDefinitions.get(document);
  const selected = selectWordWebFonts(fonts, requested);
  return selected.some((definition) => !seen?.has(definition));
}

/** Resolve a single font choice to a CSS preview font-family stack and its minimal regular hosted face. */
export function resolveWordWebFontPreview(
  fonts: readonly WordWebFont[],
  requestedName: string,
): { readonly stack: string; readonly faces: readonly WordWebFont[] } {
  const trimmed = requestedName.trim().replace(/^['"]|['"]$/g, "");
  if (!trimmed) return { stack: requestedName, faces: [] };
  const lower = trimmed.toLowerCase();
  const pickRegular = (list: readonly WordWebFont[]): readonly WordWebFont[] => {
    const regular = list.find(
      (item) =>
        (!item.weight || item.weight === "400" || item.weight === "normal") &&
        (!item.style || item.style === "normal"),
    );
    return regular ? [regular] : list.length ? [list[0]!] : [];
  };
  const direct = fonts.filter((definition) =>
    [definition.family, ...definition.aliases].some((alias) => alias.toLowerCase() === lower),
  );
  const primary = direct.filter((definition) => !definition.fallbackOnly);
  if (primary.length) {
    const faces = pickRegular(primary);
    const family = faces[0]!.family;
    const stack =
      family.toLowerCase() === lower
        ? JSON.stringify(trimmed)
        : `${JSON.stringify(family)},${JSON.stringify(trimmed)}`;
    return { stack, faces };
  }
  const fallbackDirect = direct.filter((definition) => definition.fallbackOnly);
  if (fallbackDirect.length) {
    const faces = pickRegular(fallbackDirect);
    return { stack: `${JSON.stringify(trimmed)},${JSON.stringify(faces[0]!.family)}`, faces };
  }
  const byCategory = (
    preferred: readonly string[],
    fallbackFamily: string,
  ): readonly WordWebFont[] => {
    for (const candidate of preferred) {
      const hits = fonts.filter(
        (definition) =>
          !definition.fallbackOnly &&
          [definition.family, ...definition.aliases].some((alias) => alias.toLowerCase() === candidate),
      );
      if (hits.length) return pickRegular(hits);
    }
    return pickRegular(fonts.filter((definition) => definition.family.toLowerCase() === fallbackFamily));
  };
  const category = classifyCjkFontCategory(trimmed, true);
  const heuristic: readonly WordWebFont[] = category
    ? byCategory(CJK_HOSTED_PREFERENCES[category].preferred, CJK_HOSTED_PREFERENCES[category].fallback)
    : [];
  if (heuristic.length)
    return { stack: `${JSON.stringify(trimmed)},${JSON.stringify(heuristic[0]!.family)}`, faces: heuristic };
  return { stack: JSON.stringify(trimmed), faces: [] };
}

export function reuseLoadedWordWebFonts(
  sourceDocument: Document,
  targetDocument: Document,
): FontFace[] {
  const faces = loadedFaces.get(sourceDocument);
  if (!faces?.size || !targetDocument.fonts) return [];
  const added: FontFace[] = [];
  for (const face of faces) {
    if (face.status !== "loaded") continue;
    targetDocument.fonts.add(face);
    added.push(face);
  }
  return added;
}

export async function loadWordWebFonts(
  document: Document,
  fonts: readonly WordWebFont[],
  requested?: ReadonlySet<string>,
): Promise<HostedWordFonts> {
  let seen = loadedDefinitions.get(document);
  if (!seen) { seen = new Set(); loadedDefinitions.set(document, seen); }
  let faces = loadedFaces.get(document);
  if (!faces) { faces = new Set(); loadedFaces.set(document, faces); }
  let inFlight = loadingDefinitions.get(document);
  if (!inFlight) { inFlight = new Map(); loadingDefinitions.set(document, inFlight); }
  let aliases = loadedAliases.get(document);
  if (!aliases) { aliases = new Map(); loadedAliases.set(document, aliases); }
  const pending = selectWordWebFonts(fonts, requested).filter((definition) => !seen!.has(definition));
  await Promise.allSettled(
    pending.map((definition) => {
      const existing = inFlight!.get(definition);
      if (existing) return existing;
      const task = (async () => {
        const view = document.defaultView;
        if (!view) return;
        const face = new view.FontFace(definition.family, await definition.load(), {
          weight: definition.weight ?? "normal",
          style: definition.style ?? "normal",
        });
        await face.load();
        if (!seen!.has(definition)) {
          seen!.add(definition);
          faces!.add(face);
          document.fonts.add(face);
          for (const name of [definition.family, ...definition.aliases]) {
            const key = name.toLowerCase();
            if (!definition.fallbackOnly || !aliases!.has(key)) aliases!.set(key, definition);
          }
        }
      })().finally(() => {
        inFlight!.delete(definition);
      });
      inFlight!.set(definition, task);
      return task;
    }),
  );
  return aliases;
}
const generic = new Set([
  "serif",
  "sans-serif",
  "monospace",
  "cursive",
  "fantasy",
  "system-ui",
]);
function families(value: string): string[] {
  return (value.match(/"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|[^,]+/g) ?? [])
    .map((name) =>
      name
        .trim()
        .replace(/^['"]|['"]$/g, "")
        .replace(/\\(["'\\])/g, "$1"),
    )
    .filter(Boolean);
}

/** Resolve an SDK default before it enters the document's font diagnostics. */
export function resolvePreviewDefaultFont(
  document: Document,
  stack: string,
  hosted?: HostedWordFonts,
  probes?: FontProbeCache,
): string {
  const scope = document.createElement("div"),
    probe = document.createElement("span");
  scope.hidden = true;
  probe.style.setProperty("font-family", stack, "important");
  scope.append(probe);
  document.body.append(scope);
  try {
    const [font] = resolvePreviewFontsInScope(document, scope, "span", probes, hosted);
    if (!font || font.selectedFamily === font.requestedFamily) return stack;
    if (generic.has(font.selectedFamily.toLowerCase())) return font.selectedFamily;
    return JSON.stringify(font.selectedFamily) + "," + stack;
  } finally {
    scope.remove();
  }
}

/** Measure against multiple fallback metrics; this neither requests permission nor loads fonts. */
export function resolvePreviewFonts(
  document: Document,
  selector: string = "[data-node-id]",
  hosted?: HostedWordFonts,
  probes?: FontProbeCache,
): readonly FontResolution[] {
  return resolvePreviewFontsInScope(document, document, selector, probes, hosted);
}
/** Canvas font selection uses the same availability and hosted aliases as DOM preview. */
export function resolvePreviewFontFamily(document: Document, stack: string, probes: FontProbeCache): {
  readonly stack: string;
  readonly resolution: FontResolution;
} {
  probes.watch(document.fonts);
  const context = (): CanvasRenderingContext2D => probes.canvas(() => document.createElement("canvas").getContext("2d", { willReadFrequently: true })!);
  const choice = choosePreviewFontFamily(stack, family => previewFontAvailable(family, context, probes), loadedAliases.get(document));
  return { stack: choice.family, resolution: { requestedFamily: choice.first, selectedFamily: choice.rendered, substituted: choice.rendered !== choice.first && !choice.preferred?.equivalentAliases, missingCharacters: [], glyphAuditComplete: false } };
}
export function previewFontAvailable(family: string, context: () => CanvasRenderingContext2D, probes?: FontProbeCache): boolean {
  if (generic.has(family.toLowerCase()))
    return true;
  const measure = (): boolean => {
    const ctx = context(), quoted = JSON.stringify(family), sample = "汉字中文，。AaWim0123";
    for (const base of ["monospace", "serif", "sans-serif"]) {
      ctx.font = "72px " + base;
      const fallback = ctx.measureText(sample).width;
      ctx.font = "72px " + quoted + "," + base;
      if (Math.abs(ctx.measureText(sample).width - fallback) > 0.01)
        return true;
    }
    return false;
  };
  return probes ? probes.available(family, measure) : measure();
}
const distinctCjkFamilies = new Map<string, readonly string[]>();
for (const names of [
  ["FangSong_GB2312", "仿宋_GB2312"], ["KaiTi_GB2312", "楷体_GB2312"],
  ["STSong", "华文宋体"], ["STHeiti", "华文黑体"], ["STFangsong", "华文仿宋"], ["STKaiti", "华文楷体"],
]) {
  for (const name of names) distinctCjkFamilies.set(name.toLowerCase(), names);
}
function choosePreviewFontFamily(source: string, available: (family: string) => boolean, hosted?: HostedWordFonts, latin = false, word = false): {
  first: string;
  rendered: string;
  preferred: HostedWordFont | undefined;
  family: string;
} {
  const requested = families(source), first = requested[0] ?? "sans-serif", candidate = hosted?.get(first.toLowerCase());
  const configured = typeof candidate === "string" ? { family: candidate } : candidate;
  // GB2312 and ST faces have distinct outlines and advances. A hosted face
  // may list a different family as an alias even when it is installed.
  const native = distinctCjkFamilies.get(first.toLowerCase());
  if (native && (word || native[0]!.endsWith("_GB2312")) && (!configured || configured.fallbackOnly || configured.equivalentAliases)) {
    const exact = native.find(available);
    if (exact) return {
      first, rendered: exact, preferred: { family: exact, equivalentAliases: true },
      family: exact === first ? source : JSON.stringify(exact) + "," + source,
    };
  }
  const preferred = configured?.fallbackOnly && available(first) ? undefined : configured;
  let rendered = preferred?.family ?? requested.find(available);
  if (!rendered) {
    const category = classifyCjkFontCategory(first) ?? "sans";
    const names = category === "fangsong" ? ["FangSong"] : category === "kai" ? ["KaiTi"] : category === "serif" ? ["SimSun"] : latin ? ["Calibri", "Aptos", "Arial", "Microsoft YaHei", "DengXian"] : ["Microsoft YaHei", "DengXian"];
    for (const name of names) {
      const entry = hosted?.get(name.toLowerCase()), font = typeof entry === "string" ? { family: entry } : entry;
      if (font && !font.fallbackOnly) {
        rendered = font.family;
        break;
      }
    }
    rendered ??= CJK_SYSTEM_CANDIDATES[category].find(available)!;
  }
  const family = rendered === first ? source : (generic.has(rendered.toLowerCase()) ? rendered : JSON.stringify(rendered)) + (preferred ? "," + source : "");
  return { first, rendered, preferred, family };
}
/** Limit private probes/window diagnostics to their owning surface. A selector
 * in another mounted document must not participate in font substitution. */
export function resolvePreviewFontsInScope(document: Document, scope: ParentNode, selector: string, probes?: FontProbeCache, hosted?: HostedWordFonts, maxNodes = 0): readonly FontResolution[] {
  hosted ??= loadedAliases.get(document);
  probes?.watch(document.fonts);
  let context: CanvasRenderingContext2D | undefined;
  const probe = (): CanvasRenderingContext2D => {
    const create = () => {
      const canvas = document.createElement("canvas");
      canvas.width = canvas.height = 32;
      return canvas.getContext("2d", { willReadFrequently: true })!;
    };
    return context ??= probes ? probes.canvas(create) : create();
  };
  const cache = new Map<string, boolean>();
  const resolutions = new Map<
    string,
    {
      requestedFamily: string;
      selectedFamily: string;
      substituted: boolean;
      missingCharacters: Set<string>;
      glyphAuditComplete: boolean;
    }
  >();
  const selected = new WeakMap<HTMLElement, string>();
  const resolvedFontByNode = new WeakMap<HTMLElement, string>();
  const available = (family: string): boolean => {
    if (generic.has(family.toLowerCase())) return true;
    const known = cache.get(family);
    if (known !== undefined) return known;
    const found = previewFontAvailable(family, probe, probes);
    cache.set(family, found);
    return found;
  };
  const view = document.defaultView!;
  const nodes: HTMLElement[] = [
    ...(scope instanceof view.HTMLElement && scope.matches(selector) ? [scope] : []),
    ...scope.querySelectorAll<HTMLElement>(selector),
  ];
  // Phase 1 (READ ONLY): Read every node's computed fontFamily before mutating
  // any inline style so large documents trigger one browser style calculation
  // instead of O(N) interleaved style recalculations.
  const pendingWrites: { node: HTMLElement; ownStyle: boolean; fontFamily: string }[] = [];
  const partial: { node: HTMLElement; primary: string; secondary: string }[] = [];
  const eastAsiaChildCache = new WeakMap<HTMLElement, boolean>();
  const hasEastAsiaSibling = (parent: HTMLElement | null): boolean => {
    if (!parent) return false;
    let cached = eastAsiaChildCache.get(parent);
    if (cached === undefined) {
      cached = Boolean(parent.querySelector('[data-office-script="east-asia"],[data-word-script="eastAsia"]'));
      eastAsiaChildCache.set(parent, cached);
    }
    return cached;
  };
  const parsedFamiliesCache = new Map<string, readonly string[]>();
  const parsedFamilies = (value: string): readonly string[] => {
    let list = parsedFamiliesCache.get(value);
    if (!list) {
      list = families(value);
      parsedFamiliesCache.set(value, list);
    }
    return list;
  };
  for (const node of nodes) {
    const computed = view.getComputedStyle(node), sourceFamily = computed.fontFamily;
    const requested = parsedFamilies(sourceFamily);
    if (!requested.length) continue;
    const latin = (node.dataset.officeScript === "ascii" || node.dataset.officeScript === "h-ansi" || node.dataset.wordScript === "ascii" || node.dataset.wordScript === "hAnsi") && !hasEastAsiaSibling(node.parentElement);
    const first = requested[0]!;
    const word = node.hasAttribute("data-sdk-word-script-view");
    const mac = word && hosted && Number(computed.fontWeight) >= 600 && view.navigator.platform.startsWith("Mac")
      ? macWordBoldFace(node, first, hosted, available) : undefined;
    const { rendered, preferred } = mac && !mac.fallback
      ? { rendered: mac.family, preferred: { family: mac.family, equivalentAliases: false } }
      : choosePreviewFontFamily(sourceFamily, available, hosted, latin, word);
    let effectiveFamily = sourceFamily;
    if (mac?.fallback && rendered === first) {
      partial.push({ node, primary: first, secondary: mac.family });
      effectiveFamily = JSON.stringify(first) + "," + JSON.stringify(mac.family);
      pendingWrites.push({ node, ownStyle: true, fontFamily: effectiveFamily });
    } else if (rendered !== first) {
      const cssFamily = generic.has(rendered.toLowerCase()) ? rendered : JSON.stringify(rendered);
      const nextFamily = cssFamily + (preferred ? "," + sourceFamily : "");
      effectiveFamily = nextFamily;
      pendingWrites.push({ node, ownStyle: Boolean(preferred), fontFamily: nextFamily });
    }
    const key = mac && !mac.fallback ? first + "\0" + rendered : first;
    selected.set(node, key);
    resolvedFontByNode.set(node, effectiveFamily);
    if (!resolutions.has(key))
      resolutions.set(key, {
        requestedFamily: first,
        selectedFamily: rendered,
        substituted: rendered !== first && !preferred?.equivalentAliases,
        missingCharacters: new Set(),
        glyphAuditComplete: true,
      });
  }
  // Phase 2 (WRITE ONLY): Commit all inline font-family fallbacks in one pass.
  for (const { node, ownStyle, fontFamily } of pendingWrites) {
    if (ownStyle) ownViewStyle(node, "font-family");
    node.style.fontFamily = fontFamily;
  }
  // A local raster comparison also catches the generic missing-glyph box. This
  // is a preview diagnostic, not a promise of platform-independent font coverage.
  const hashes = new Map<string, number>();
  const metricsCache = new Map<string, {
    width: number;
    left: number;
    right: number;
    ascent: number;
    descent: number;
    hasBox: boolean;
  }>();
  const unavailableAudits = new Set<string>();
  const auditedByFont = new Map<string, Set<string>>();
  let totalAudited = 0;
  const glyphMetrics = (font: string, character: string) => {
    const key = font + "\0w\0" + character;
    const cached = metricsCache.get(key);
    if (cached !== undefined) return cached;
    const ctx = probe();
    ctx.font = "20px " + font;
    const m = ctx.measureText(character);
    const hasBox =
      Number.isFinite(m.actualBoundingBoxLeft) &&
      Number.isFinite(m.actualBoundingBoxRight) &&
      Number.isFinite(m.actualBoundingBoxAscent) &&
      Number.isFinite(m.actualBoundingBoxDescent);
    const value = {
      width: m.width,
      left: hasBox ? m.actualBoundingBoxLeft : 0,
      right: hasBox ? m.actualBoundingBoxRight : 0,
      ascent: hasBox ? m.actualBoundingBoxAscent : 0,
      descent: hasBox ? m.actualBoundingBoxDescent : 0,
      hasBox,
    };
    metricsCache.set(key, value);
    return value;
  };
  const glyphHash = (font: string, character: string, small = false): number => {
    const key = font + "\0" + character + (small ? "\0small" : "");
    const cached = hashes.get(key);
    if (cached !== undefined) return cached;
    const measure = (): number => {
      const ctx = probe();
      const extent = small ? 24 : 32;
      ctx.clearRect(0, 0, extent, extent);
      ctx.font = (small ? "8px " : "20px ") + font;
      ctx.fillText(character, small ? 2 : 6, small ? 18 : 24);
      const pixels = ctx.getImageData(0, 0, extent, extent).data;
      let hash = FNV1A_OFFSET;
      for (let i = 3; i < pixels.length; i += 4) hash = fnv1aStep(hash, pixels[i]!);
      return fnv1aUint32(hash);
    };
    const hash = probes ? probes.glyph(key, measure) : measure(); hashes.set(key, hash); return hash;
  };
  const missingGlyph = (font: string, character: string): boolean => {
    const measure = (): boolean => {
      const supplementary = glyphHash(font, "\u{10ffff}"), bmp = glyphHash(font, "\uffff");
      if (supplementary === bmp) {
        const bmpM = glyphMetrics(font, "\uffff");
        const charM = glyphMetrics(font, character);
        if (bmpM.width > 0 && Math.abs(charM.width - bmpM.width) > 0.25) return false;
        if (
          bmpM.hasBox &&
          charM.hasBox &&
          (Math.abs(charM.left - bmpM.left) > 0.25 ||
            Math.abs(charM.right - bmpM.right) > 0.25 ||
            Math.abs(charM.ascent - bmpM.ascent) > 0.25 ||
            Math.abs(charM.descent - bmpM.descent) > 0.25)
        )
          return false;
        return glyphHash(font, character) === bmp;
      }

      // Some engines put the code point inside their missing-glyph box. At a
      // small size they draw only the border. Compare two controls from the same
      // Unicode range so the box has the same width, and require visible ink.
      const [first, second] = character.length === 2 ? ["\u{10fffe}", "\u{10ffff}"] : ["\ufffe", "\uffff"];
      const outline = glyphHash(font, first, true);
      return outline === glyphHash(font, second, true) &&
        outline !== glyphHash(font, "", true) &&
        outline === glyphHash(font, character, true);
    };
    return probes ? probes.missing(font + "\0" + character, measure) : measure();
  };
  for (const node of nodes) {
    if (
      node.dataset.wordScript !== "eastAsia" &&
      node.dataset.officeScript !== "east-asia" &&
      !node.classList.contains("sdk-number-marker") &&
      !node.classList.contains("sdk-ppt-marker")
    )
      continue;
    const resolution = resolutions.get(selected.get(node) ?? "");
    if (!resolution) continue;
    const font = resolvedFontByNode.get(node) ?? view.getComputedStyle(node).fontFamily;
    if (unavailableAudits.has(font)) { resolution.glyphAuditComplete = false; continue; }
    let audited = auditedByFont.get(font);
    if (!audited) auditedByFont.set(font, audited = new Set());
    for (const character of node.textContent ?? "") {
      // Whitespace intentionally has no ink. Comparing its empty raster with
      // a font's blank missing-glyph control cannot establish a missing glyph.
      if (/\p{White_Space}/u.test(character)) continue;
      if (audited.has(character)) continue;
      if (totalAudited >= 4096) {
        resolution.glyphAuditComplete = false;
        continue;
      }
      audited.add(character);
      totalAudited++;
      try {
        if (missingGlyph(font, character)) resolution.missingCharacters.add(character);
      } catch (error) {
        // Platform/privacy raster failures cannot establish missing glyphs.
        // Keep rendering with an explicit incomplete audit, and stop retrying
        // this face. Source font names and already established results survive.
        if (!(error instanceof view.DOMException)) throw error;
        unavailableAudits.add(font); resolution.glyphAuditComplete = false; break;
      }
    }
  }
  let budget = maxNodes - nodes.length;
  for (const { node, primary, secondary } of partial) {
    if (budget <= 0) break;
    budget -= separateWordFallback(node, primary, secondary, probe, probes, budget);
  }
  return Object.freeze(
    [...resolutions.values()].map((item) =>
      Object.freeze({
        ...item,
        missingCharacters: Object.freeze([...item.missingCharacters]),
      }),
    ),
  );
}
