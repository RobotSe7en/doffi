import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordMetadata } from "@doffi/core";
import { resolvePreviewFonts } from "./fonts.js";
import type { HostedWordFonts } from "./fonts.js";
import type { FontProbeCache } from "./font-probe-cache.js";
import type { FontResolution } from "./fonts.js";
import { markViewNode, ownViewStyle } from "./view-nodes.js";

const pixelsPerPoint = 4 / 3;

function numeral(value: number, format: string): string {
  if (format === "none") return "";
  if (format === "upperLetter" || format === "lowerLetter") {
    let result = "";
    for (let n = value; n > 0; n = Math.floor((n - 1) / 26))
      result = String.fromCharCode(65 + ((n - 1) % 26)) + result;
    return format === "lowerLetter" ? result.toLowerCase() : result;
  }
  if (format === "upperRoman" || format === "lowerRoman") {
    if (value > 1_000_000)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "A derived Roman numbering label exceeds the preview budget.",
      );
    let result = "",
      n = value;
    for (const [amount, letters] of [
      [1000, "M"],
      [900, "CM"],
      [500, "D"],
      [400, "CD"],
      [100, "C"],
      [90, "XC"],
      [50, "L"],
      [40, "XL"],
      [10, "X"],
      [9, "IX"],
      [5, "V"],
      [4, "IV"],
      [1, "I"],
    ] as const) {
      while (n >= amount) {
        result += letters;
        n -= amount;
      }
    }
    return format === "lowerRoman" ? result.toLowerCase() : result;
  }
  return String(value);
}

type Definition = DeepReadonly<WordMetadata["numbering"][number]>;
type Level = Definition["levels"][number];

/** One independent, ordered counter stream per story or chunk. The status
 * bar and printed markers must advance and format the same list labels. */
export function wordNumberingLabels(
  definitions: readonly Definition[],
  numberingStart: Readonly<Record<string, readonly number[]>> = {},
): (id: string | undefined, level: number | undefined, style: string | undefined) =>
  { rule: Level; text: string } | undefined {
  const lookup = new Map(definitions.map(item => [item.numberingId, item]));
  const counters = new Map(Object.entries(numberingStart).map(([id, values]) => [id, [...values]]));
  const links = new Map<string, { id: string; level: number }>();
  for (const definition of definitions) {
    for (const rule of definition.levels) {
      if (rule.pStyle && !links.has(rule.pStyle))
        links.set(rule.pStyle, { id: definition.numberingId, level: rule.level });
    }
  }
  return (id, explicit, style) => {
    const linked = !id && style ? links.get(style) : undefined;
    const definition = lookup.get(id ?? linked?.id ?? "");
    const level = linked?.level ?? explicit ?? 0;
    const rule = definition?.levels.find(item => item.level === level);
    if (!definition || !rule) return;
    const values = counters.get(definition.numberingId) ?? [];
    values[level] = (values[level] ?? rule.start - 1) + 1;
    for (const deeper of definition.levels)
      if (
        deeper.level > level &&
        deeper.restart !== 0 &&
        (deeper.restart === undefined || deeper.restart - 1 >= level)
      )
        values[deeper.level] = deeper.start - 1;
    counters.set(definition.numberingId, values);
    const text = rule.text.replace(/%([1-9])/g, (_match, token: string) => {
      const index = Number(token) - 1;
      const format = definition.levels.find((item) => item.level === index);
      const effectiveFormat = rule.isLgl && index < level ? "decimal" : (format?.format ?? "decimal");
      return numeral(values[index] ?? format?.start ?? 1, effectiveFormat);
    });
    return { rule, text };
  };
}

export function composeWordNumbering(
  document: Document,
  word: DeepReadonly<WordMetadata> | undefined,
  hostedFonts: HostedWordFonts | undefined,
  probes: FontProbeCache,
  assetUrls?: ReadonlyMap<string, string>,
  numberingStart?: Readonly<Record<string, readonly number[]>>,
  assetReferences?: ReadonlyMap<string, string>,
): readonly FontResolution[] {
  if (!word?.numbering.length) return [];
  const view = document.defaultView!,
    tabs = new Map(word.tabs.map((item) => [item.paragraphNodeId, item])),
    linkedStyles = word.numbering.some(def => def.levels.some(level => level.pStyle)),
    entries: {
      paragraph: HTMLElement;
      marker: HTMLElement;
      suffix: "tab" | "space" | "nothing";
      hasContent: boolean;
    }[] = [];
  for (const story of word.stories) {
    const root = document.querySelector('[data-node-id="' + CSS.escape(story.rootNodeId) + '"]');
    if (!root) continue;
    const label = wordNumberingLabels(word.numbering, numberingStart);
    const selector = linkedStyles ? "[data-word-numbering],[data-word-style]" : "[data-word-numbering]";
    for (const paragraph of root.querySelectorAll<HTMLElement>(selector)) {
      if (paragraph.dataset.wordNumberingOff === "true") continue;
      const value = label(
        paragraph.dataset.wordNumbering,
        paragraph.dataset.wordLevel === undefined ? undefined : Number(paragraph.dataset.wordLevel),
        paragraph.dataset.wordStyle,
      );
      if (!value) continue;
      const { rule } = value;
      const marker = markViewNode(document.createElement("span"));
      marker.className = "sdk-number-marker " + rule.cssClass;
      marker.setAttribute("aria-hidden", "true");
      const picUrl = rule.pictureBulletAssetPath
        ? assetUrls?.get(rule.pictureBulletAssetPath)
        : undefined;
      let hasContent = false;
      const picSha = rule.pictureBulletAssetPath ? assetReferences?.get(rule.pictureBulletAssetPath) : undefined;
      if (picUrl || picSha) {
        const img = document.createElement("img");
        img.className = "sdk-picture-bullet";
        if (picUrl) img.src = picUrl;
        if (picSha) img.dataset.wordAssetSha256 = picSha;
        img.alt = "";
        const w = rule.pictureBulletWidthPt ?? 9;
        const h = rule.pictureBulletHeightPt ?? 9;
        img.style.cssText = `width:${w}pt;height:${h}pt;vertical-align:middle;display:inline-block;object-fit:contain`;
        marker.append(img);
        if (rule.suffix === "space") marker.append(document.createTextNode(" "));
        hasContent = true;
      } else {
        marker.textContent = value.text;
        if (rule.suffix === "space") marker.textContent += " ";
        hasContent = Boolean(marker.textContent);
      }
      ownViewStyle(paragraph, "position", "text-indent");
      paragraph.style.position = "relative";
      marker.style.cssText =
        "position:absolute;width:max-content;inline-size:max-content;margin:0;padding:0;text-indent:0;white-space:pre";
      paragraph.prepend(marker);
      entries.push({ paragraph, marker, suffix: rule.suffix, hasContent });
    }
  }
  const fonts = resolvePreviewFonts(document, ".sdk-number-marker", hostedFonts, probes);
  const offsets = entries.map(({ paragraph, marker, suffix, hasContent }) => {
    const css = view.getComputedStyle(paragraph),
      start = parseFloat(css.textIndent) || 0,
      margin = parseFloat(css.marginInlineStart) || 0,
      rect = marker.getBoundingClientRect(),
      width = css.writingMode === "horizontal-tb" ? rect.width : rect.height,
      end = margin + start + width;
    if (suffix !== "tab" || !hasContent)
      return { start, textIndent: start + width };
    const tab = tabs.get(paragraph.dataset.nodeId ?? ""),
      interval = (tab?.defaultInterval ?? word.tabs[0]?.defaultInterval ?? 36) * pixelsPerPoint,
      explicit = tab?.stops.find(
        (stop) => stop.alignment !== "clear" && stop.position * pixelsPerPoint > end,
      ),
      next = explicit
        ? explicit.position * pixelsPerPoint
        : start < 0 && end <= margin
          ? margin
          : (Math.floor(end / interval) + 1) * interval;
    return { start, textIndent: next - margin };
  });
  entries.forEach(({ paragraph, marker }, index) => {
    const { start, textIndent } = offsets[index]!;
    marker.style.insetInlineStart = start + "px";
    paragraph.style.textIndent = textIndent + "px";
  });
  return fonts;
}
