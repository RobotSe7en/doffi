import { ownViewStyle, ownViewAttribute } from "./view-nodes.js";
import { wordFontHasHan } from "./word-font-probe.js";
import { sharedMeasureContext } from "./measure-canvas.js";
import { detectUnitlessLineHeight } from "./typography-shared.js";

/** Preserve the native multiplier for section grids after resolving it to pixels. */
export const wordAutoLineMultipliers: WeakMap<HTMLElement, number> = new WeakMap();

function autoLineMultiplier(node: HTMLElement, view: Window): number {
  return detectUnitlessLineHeight(node, view, undefined, 0.2) ?? 0;
}

function applyParagraphMarkFont(paragraph: HTMLElement, mark: HTMLElement, view: Window): void {
  const block = view.getComputedStyle(paragraph),
    marker = view.getComputedStyle(mark),
    properties = ["font-family", "font-size", "font-style", "font-weight"],
    overrides = properties.flatMap((name) => {
      const value = marker.getPropertyValue(name);
      return value && value !== block.getPropertyValue(name) ? [{ name, value }] : [];
    });
  if (!overrides.length) return;

  // The mark defines the line strut. Pin any changed inheritance on its
  // siblings so a mark's font does not alter the authored text runs.
  const siblings = [...paragraph.children].filter(
    (child): child is HTMLElement =>
      child !== mark && child.namespaceURI === paragraph.namespaceURI && Boolean(child.textContent),
  ).map((child) => {
    const css = view.getComputedStyle(child);
    return { child, values: overrides.map(({ name }) => css.getPropertyValue(name)) };
  });
  for (const { name, value } of overrides) {
    ownViewStyle(paragraph, name);
    paragraph.style.setProperty(name, value);
  }
  for (const { child, values } of siblings) {
    const css = view.getComputedStyle(child);
    for (const [index, { name }] of overrides.entries()) {
      const value = values[index]!;
      if (!value || value === css.getPropertyValue(name)) continue;
      ownViewStyle(child, name);
      child.style.setProperty(name, value);
    }
  }
}

export function composeWordAutoLineSpacing(document: Document, scope: ParentNode): void {
  const view = document.defaultView!;
  const paragraphs: HTMLElement[] = [
    ...(scope instanceof view.HTMLElement && scope.matches('[data-word-line-rule="auto"]') ? [scope] : []),
    ...scope.querySelectorAll<HTMLElement>('[data-word-line-rule="auto"]'),
  ];
  if (!paragraphs.length) return;

  const context = sharedMeasureContext(document),
    probe = document.createElement("span"),
    linux = view.navigator.platform.startsWith("Linux"),
    heights = new Map<string, number>();
  probe.style.cssText =
    "position:absolute;visibility:hidden;display:block;line-height:normal;white-space:pre";
  probe.textContent = "M";
  const single = (
    fontFamily: string,
    fontSize: string,
    fontWeight: string,
    fontStyle: string,
    eastAsian: boolean,
  ): number => {
    const size = parseFloat(fontSize),
      key = `${fontFamily}\0${fontSize}\0${fontWeight}\0${fontStyle}\0${eastAsian ? 1 : 0}`,
      known = heights.get(key);
    if (known !== undefined) return known;

    // A CJK face retains its native line metrics for Latin text too.
    const sampleSize = 4096;
    const cjkFace =
      context &&
      wordFontHasHan(document, context, { fontFamily, fontWeight, fontStyle } as CSSStyleDeclaration);
    if (context) context.font = `${fontStyle} ${fontWeight} ${sampleSize}px ${fontFamily}`;
    const latin = context?.measureText("M"), han = context?.measureText("汉");
    let height: number;
    if (eastAsian || cjkFace) {
      // Measure at a larger size to avoid rounding before scaling to the
      // authored size. Linux's Noto Sans CJK SC bounds already supply the
      // leading measured in the fixed native reference.
      const metrics = eastAsian ? han : latin,
        measured = (metrics?.fontBoundingBoxAscent ?? 0) + (metrics?.fontBoundingBoxDescent ?? 0);
      const includesLeading = linux && measured > 0 && /^"?Noto Sans CJK SC"?(?:,|$)/i.test(fontFamily);
      // Traditional Chinese Office faces have a 256-unit em. Native Word
      // adds 30% leading in integral design units before line multiplication.
      const legacyCjk = /^(?:"?(?:SimSun|SimHei|FangSong|KaiTi|宋体|黑体|仿宋|楷体)"?)(?:,|$)/i.test(fontFamily);
      const factor = includesLeading ? 1 : legacyCjk ? 1 + Math.floor(0.3 * 256) / 256 : 1.3;
      height = (measured > 0 ? measured / sampleSize : 1) * size * factor;
    } else {
      if (!probe.isConnected) document.body.append(probe);
      Object.assign(probe.style, { fontFamily, fontSize: sampleSize + "px", fontWeight, fontStyle });
      height = Math.max(probe.getBoundingClientRect().height / sampleSize * size, size * 1.15);
    }
    heights.set(key, height);
    return height;
  };

  // Apply paragraph-mark font overrides first (rare), then batch read -> measure -> write
  // all auto line-heights to eliminate interleaved style recalculations across paragraphs.
  const multipliers: [HTMLElement, number][] = [];
  for (const paragraph of paragraphs) {
    const multiple = wordAutoLineMultipliers.get(paragraph) ?? autoLineMultiplier(paragraph, view);
    if (!Number.isFinite(multiple) || multiple <= 0) continue;
    multipliers.push([paragraph, multiple]);
  }
  for (const [paragraph] of multipliers) {
    const mark = paragraph.querySelector<HTMLElement>(':scope > [data-word-paragraph-mark="true"]');
    if (mark) applyParagraphMarkFont(paragraph, mark, view);
  }
  const nodeFontSnapshots: {
    node: HTMLElement;
    multiple: number;
    fontFamily: string;
    fontSize: string;
    fontWeight: string;
    fontStyle: string;
    eastAsian: boolean;
  }[] = [];
  const zeroLineHeightRuns: HTMLElement[] = [];
  const syntheticBold: HTMLElement[] = [];
  for (const [paragraph, multiple] of multipliers) {
    wordAutoLineMultipliers.set(paragraph, multiple);
    // A large default paragraph font must not inflate a cell whose
    // complete text is explicitly formatted at a smaller size.
    if (paragraph.closest("td,th") && paragraph.textContent?.trim()) {
      const size = parseFloat(view.getComputedStyle(paragraph).fontSize);
      if ([...paragraph.childNodes].every(child => child instanceof view.HTMLElement &&
          child.hasAttribute("data-word-run") && parseFloat(view.getComputedStyle(child).fontSize) < size))
        zeroLineHeightRuns.push(paragraph);
    }
    const nodes = [paragraph, ...paragraph.querySelectorAll<HTMLElement>("[data-word-run],[data-word-script]")];
    for (const node of nodes) {
      const css = view.getComputedStyle(node);
      // SimSun has no separate bold face. Word widens the synthesized
      // glyph advance by 2% while Blink leaves its advance unchanged.
      if (node.hasAttribute("data-sdk-word-script-view") && node.dataset.wordScript === "eastAsia" &&
          /^"?(?:SimSun|宋体)"?(?:,|$)/i.test(css.fontFamily) && Number(css.fontWeight) >= 600 &&
          css.letterSpacing === "normal")
        syntheticBold.push(node);
      nodeFontSnapshots.push({
        node,
        multiple,
        fontFamily: css.fontFamily,
        fontSize: css.fontSize,
        fontWeight: css.fontWeight,
        fontStyle: css.fontStyle,
        // A source run can wrap an East Asian script span while its own
        // inherited face remains Latin. Only measure the effective span as
        // CJK, otherwise the Latin wrapper contributes a second larger strut.
        eastAsian: node.dataset.wordScript === "eastAsia" &&
          (!node.hasAttribute("data-word-run") || !node.querySelector("[data-sdk-word-script-view]")),
      });
    }
    // A run containing only line breaks contributes no glyph box. The
    // paragraph strut still supplies the height of a genuinely blank line.
    for (const run of paragraph.querySelectorAll<HTMLElement>("[data-word-run]")) {
      if (
        run.textContent || !run.children.length ||
        ![...run.children].every((child) => child.matches("br:not([data-word-break])"))
      )
        continue;
      zeroLineHeightRuns.push(run);
    }
  }
  // CSS centers extra leading. Word puts it below the line. Keep the
  // measured line untouched, then position the painted runs as a group.
  const shifts = new Map<HTMLElement, number>();
  let current: HTMLElement | undefined;
  const lineHeightWrites: [HTMLElement, string][] = nodeFontSnapshots.map((entry) => {
    const height = single(entry.fontFamily, entry.fontSize, entry.fontWeight, entry.fontStyle, entry.eastAsian);
    if (wordAutoLineMultipliers.has(entry.node)) current = entry.node;
    if (current && entry.multiple > 1)
      shifts.set(current, Math.max(shifts.get(current) ?? 0, height * (entry.multiple - 1) / 2));
    return [entry.node, height * entry.multiple + "px"];
  });
  probe.remove();
  for (const [paragraph, multiple] of multipliers) {
    ownViewAttribute(paragraph, "data-sdk-word-auto-line-multiple");
    paragraph.dataset.sdkWordAutoLineMultiple = String(multiple);
    if (shifts.has(paragraph)) {
      ownViewStyle(paragraph, "--sdk-word-ink-shift");
      paragraph.style.setProperty("--sdk-word-ink-shift", -shifts.get(paragraph)! + "px");
    } else paragraph.style.removeProperty("--sdk-word-ink-shift");

    // For sub-single multiples the Word line box itself is the minimum.
    if (multiple < 1 && !paragraph.textContent) {
      ownViewStyle(paragraph, "min-height");
      paragraph.style.minHeight = "0";
    }
  }
  for (const [node, value] of lineHeightWrites) {
    ownViewStyle(node, "line-height");
    node.style.lineHeight = value;
  }
  for (const node of syntheticBold) {
    ownViewStyle(node, "letter-spacing");
    node.style.letterSpacing = "0.02em";
  }
  for (const run of zeroLineHeightRuns) {
    ownViewStyle(run, "line-height");
    run.style.lineHeight = "0";
  }
}
