import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordMetadata } from "@doffi/core";
import type { RenderLimits } from "./contracts.js";
import { HANGING_CLOSING_PUNCTUATION } from "./typography-shared.js";
import { stripCssCommentsAndStrings } from "./css-selectors.js";
import { isMeasuredViewContent, markViewNode, ownViewStyle, viewNodeRole } from "./view-nodes.js";

const paragraphSelector = "p,h1,h2,h3,h4,h5,h6";
const atomSelector =
  "br,img,[data-word-tab],[data-word-drawing],[data-word-native-object]:not([data-word-native-boundary]),[data-word-note-reference],[data-word-equation]";
const eastAsianText =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\u3000-\u303f\uff01-\uffef]/u;
const fullWidth = /[\u3000-\u303f\ufe10-\ufe6f\uff01-\uff60]/u;
const kana = /[\p{Script=Hiragana}\p{Script=Katakana}]/u;
const simpleGraphemeBmp = /^[\x20-\x7e\u3000-\u303f\u4e00-\u9fff\uff01-\uff60\u2014\u2018-\u201f\u2026]+$/;
const bidiChars = /[\u0590-\u08ff\u200f\u202a-\u202e\u2066-\u2069]/;

// ECMA-376 §17.3.1.16 and MS-OI29500 §2.1.52.
const lineRules = {
  hans: {
    before:
      "!%),.:;>?]}¢¨°·ˇˉ―‖’”…‰′″›℃∶、。〃〉》」』】〕〗〞︶︺︾﹀﹄﹚﹜﹞！＂％＇），．：；？］｀｜｝～￠",
    after: "$([{£¥·‘“〈《「『【〔〖〝﹙﹛﹝＄（．［｛￡￥",
    hang: HANGING_CLOSING_PUNCTUATION,
  },
  hant: {
    before:
      "!),.:;?]}¢·–—’”•‥…‧′╴、。〉》」』】〕〞︰︱︳︴︶︸︺︼︾﹀﹂﹄﹏﹐﹑﹒﹔﹕﹖﹗﹚﹜﹞！），．：；？］｜｝､",
    after: "([{£¥‘“‵〈《「『【〔〝︵︷︹︻︽︿﹁﹃﹙﹛﹝（｛",
    hang: "!),.:;?]}’”′、。〉》」』〗〕〞﹚﹜﹞！），．：；？］｝",
  },
  ja: {
    before: "!%),.:;?]}¢°’”‰′″℃、。々〉》」』】〕゛゜ゝゞ・ヽヾ！％），．：；？］｝｡｣､･ﾞﾟ￠",
    after: "$([\\{£¥‘“〈《「『【〔＄（［｛｢￡￥",
    hang: ",.’”、。」』〗），．］｝｡､",
  },
  ko: {
    before: "!%),.:;?]}¢°’”′″℃〉》」』】〕！％），．：；？］｝￠",
    after: "$([\\{£¥‘“〈《「『【〔＄（［｛￡￥￦",
    hang: "!%),.:;?]}¢°’”′″℃〉》」』〗〕！％），．：；？］｝￠",
  },
};
const lineRuleSets = Object.fromEntries(
  Object.entries(lineRules).map(([key, rule]) => [key, {
    hang: new Set(rule.hang), before: new Set(rule.before), after: new Set(rule.after),
  }]),
) as Record<keyof typeof lineRules, { hang: Set<string>; before: Set<string>; after: Set<string> }>;
const strictKana = "ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶーｧｨｩｪｫｬｭｮｯｰ";
const languageAliases = new Map([
  ["zh", "zh-cn"],
  ["zh-hans", "zh-cn"],
  ["zh-hant", "zh-tw"],
  ["ja", "ja-jp"],
  ["ko", "ko-kr"],
]);
type Locale = keyof typeof lineRules;
function locale(language: string): Locale | undefined {
  if (/^zh(?:-|$)/.test(language))
    return /(?:^|-)(?:hant|tw|hk|mo)(?:-|$)/.test(language) ? "hant" : "hans";
  if (/^ja(?:-|$)/.test(language)) return "ja";
  if (/^ko(?:-|$)/.test(language)) return "ko";
  return undefined;
}
function chineseIdeograph(previous: string, language: string): boolean {
  const script = locale(language);
  return (script === "hans" || script === "hant") && /\p{Script=Han}/u.test(previous);
}
function languageKey(value: string): string {
  const tag = value
    .trim()
    .replace(/^["']|["']$/g, "")
    .toLowerCase();
  return languageAliases.get(tag) ?? tag;
}
interface Glyph {
  node: Text;
  offset: number;
  text: string;
  language: string;
  grid: boolean;
  fontSize: number;
  fullWidth: boolean;
  prior: Glyph | undefined;
  next?: Glyph;
  guard?: "join" | "break";
}
interface Punctuation {
  glyph: Glyph;
  span: HTMLElement;
  hanging: boolean;
  leading: boolean;
  start: number;
  end: number;
}

type LayoutPhase = "read" | "write";

function* fitPunctuation(
  items: Punctuation[],
  glyphs: readonly Glyph[],
  paragraph: HTMLElement,
  css: CSSStyleDeclaration,
  range: Range,
  step: () => void,
  batched: boolean,
  filteredHanging = false,
): Generator<LayoutPhase, void> {
  yield "read";
  const writingMode = css.writingMode,
    vertical = writingMode.startsWith("vertical"),
    distributed = css.getPropertyValue("--word-distributed").trim() === "1",
    progress = (rect: DOMRect) =>
      vertical ? (writingMode === "vertical-rl" ? -rect.right : rect.left) : rect.top,
    extent = (rect: DOMRect) => (vertical ? rect.height : rect.width),
    sameLine = (a: DOMRect | undefined, b: DOMRect | undefined): boolean => {
      if (!a || !b) return false;
      const [start, end, size] = vertical
        ? (["left", "right", "width"] as const)
        : (["top", "bottom", "height"] as const);
      return (
        Math.min(a[end], b[end]) - Math.max(a[start], b[start]) > Math.min(a[size], b[size]) / 2
      );
    };
  const measure = () => {
    const measured = new Map<Glyph, DOMRect | undefined>();
    return (glyph: Glyph | undefined): DOMRect | undefined => {
      if (!glyph) return;
      if (measured.has(glyph)) return measured.get(glyph);
      step();
      range.setStart(glyph.node, glyph.offset);
      range.setEnd(glyph.node, glyph.offset + glyph.text.length);
      const rect = range.getBoundingClientRect(),
        visible = extent(rect) > 0.01 ? rect : undefined;
      measured.set(glyph, visible);
      return visible;
    };
  };
  const place = (item: Punctuation, start: number, end: number): void => {
    const nextStart = start ? -start + "px" : "";
    const nextEnd = end ? -end + "px" : "";
    if (item.span.style.marginInlineStart !== nextStart) item.span.style.marginInlineStart = nextStart;
    if (item.span.style.marginInlineEnd !== nextEnd) item.span.style.marginInlineEnd = nextEnd;
  };
  const compressible = distributed
    ? new Map<Glyph, Punctuation>()
    : new Map(items.filter((item) => item.start || item.end).map((item) => [item.glyph, item]));
  const trimSpace = new Map<Punctuation, [number, number]>();
  for (const item of compressible.values()) {
    trimSpace.set(item, [item.start, item.end]);
    item.start = item.end = 0;
  }
  if (items.some((item) => item.start || item.end)) {
    yield "write";
    for (const item of items) place(item, item.start, item.end);
  }

  const leading = new Map<Punctuation, number>();
  if (items.some((item) => item.leading)) {
    for (let pass = 0; pass < 3; pass++) {
      yield "read";
      const read = measure(),
        changes: [Punctuation, number][] = [];
      for (const item of items) {
        if (!item.leading) continue;
        const rect = read(item.glyph),
          prior = read(item.glyph.prior);
        const trim =
          rect && !sameLine(rect, prior)
            ? Math.max(item.start, (extent(rect) - item.end) / 2)
            : item.start;
        if (trim !== (leading.get(item) ?? item.start)) changes.push([item, trim]);
      }
      if (!changes.length) break;
      yield "write";
      for (const [item, trim] of changes) {
        leading.set(item, trim);
        place(item, trim, item.end);
      }
    }
  }

  // A zero-advance inline box paints the original glyph past the line edge.
  // Keep it only when it joins the preceding line at its end.
  const hang = (item: Punctuation, enabled: boolean): void => {
    item.span.style.display = enabled ? "inline-block" : "";
    item.span.style.inlineSize = enabled ? "0px" : "";
    item.span.style.whiteSpace = enabled ? "nowrap" : "";
    // The hanging box has its own line. Keep the glyph at the box's inline
    // start without inheriting the surrounding paragraph's first-line indent.
    item.span.style.textIndent = enabled ? "0" : "";
    item.span.style.textAlign = enabled ? "start" : "";
    place(item, enabled ? 0 : (leading.get(item) ?? item.start), enabled ? 0 : item.end);
  };
  const hasHanging = items.some((item) => item.hanging);
  if (!hasHanging && !compressible.size) return;
  yield "read";
  const before = measure();
  const firstRect = before(glyphs[0]),
    lastRect = glyphs.length > 1 ? before(glyphs[glyphs.length - 1]) : firstRect;
  // A single-line paragraph can neither hang onto an earlier line nor pull a
  // character up from a later line via punctuation compression.
  if (firstRect && lastRect && sameLine(firstRect, lastRect)) return;

  // Moving an early closing mark can change later line breaks. For short
  // runs probe the candidates in source order instead of pruning several
  // interdependent probes from a single speculative layout.
  if (filteredHanging && items.length > 1 && items.length <= 8) {
    for (const item of items) {
      const glyph = item.glyph;
      yield "read";
      const read = measure(), rect = read(glyph);
      if (!rect) continue;
      const offset = progress(rect) - progress(paragraph.getBoundingClientRect());
      yield "write";
      hang(item, true);
      yield "read";
      const after = measure(), moved = after(glyph);
      if (!moved || progress(moved) - progress(paragraph.getBoundingClientRect()) >= offset - 0.5 ||
          !sameLine(moved, after(glyph.prior)) || sameLine(moved, after(glyph.next))) {
        yield "write";
        hang(item, false);
      }
    }
  } else if (hasHanging) {
    const beforeOrigin = batched ? progress(paragraph.getBoundingClientRect()) : 0,
      probes: { item: Punctuation; offset: number }[] = [];
    const isHangingCandidate = (glyph: Glyph, rect: DOMRect): boolean => {
      const prior = before(glyph.prior);
      if (!prior) return false;
      if (!sameLine(rect, prior)) return true;
      if (glyph.prior?.prior && !sameLine(prior, before(glyph.prior.prior))) return true;
      let cur: Glyph | undefined = glyph.prior;
      for (let steps = 0; cur && cur.prior && steps < 32; steps++) {
        const ch = [...cur.text][0]!;
        const prevCh = [...cur.prior.text][0]!;
        const curLoc = locale(cur.language);
        const prevLoc = locale(cur.prior.language);
        const nonBreakable =
          cur.guard === "join" ||
          (!eastAsianText.test(cur.text) && !/\s/.test(cur.text)) ||
          (curLoc !== undefined && lineRuleSets[curLoc].before.has(ch)) ||
          (prevLoc !== undefined && lineRuleSets[prevLoc].after.has(prevCh));
        if (!nonBreakable) return false;
        const boundPrior = cur.prior;
        if (boundPrior.prior) {
          const prevRect = before(boundPrior.prior);
          if (prevRect && !sameLine(rect, prevRect)) return true;
        }
        cur = boundPrior;
      }
      return false;
    };
    for (const item of items) {
      if (!item.hanging) continue;
      const glyph = item.glyph,
        rect = before(glyph);
      if (!rect) continue;
      // Punctuation already on the first line can never move up to an earlier line.
      if (firstRect && sameLine(rect, firstRect)) continue;
      if (!filteredHanging && !isHangingCandidate(glyph, rect)) continue;
      probes.push({ item, offset: progress(rect) - beforeOrigin });
    }
    if (probes.length) {
      yield "write";
      for (const { item } of probes) hang(item, true);
      yield "read";
      const after = measure();
      // Earlier paragraphs can change height between these two reads.
      const afterOrigin = batched && probes.length ? progress(paragraph.getBoundingClientRect()) : 0;
      const rejected = probes.filter(({ item, offset }) => {
        const glyph = item.glyph,
          moved = after(glyph);
        return (
          !moved ||
          progress(moved) - afterOrigin >= offset - 0.5 ||
          !sameLine(moved, after(glyph.prior)) ||
          sameLine(moved, after(glyph.next))
        );
      });
      yield "write";
      for (const { item } of rejected) hang(item, false);
      if (leading.size || probes.length !== rejected.length) {
        yield "read";
        const read = measure();
        const invalid = items.filter((item) => {
          const rect = read(item.glyph);
          return (
            (item.span.style.inlineSize === "0px" &&
              (!sameLine(rect, read(item.glyph.prior)) || sameLine(rect, read(item.glyph.next)))) ||
            (leading.get(item) !== undefined && sameLine(rect, read(item.glyph.prior)))
          );
        });
        yield "write";
        for (const item of invalid) {
          leading.delete(item);
          hang(item, false);
        }
      }
    }
  }

  if (!compressible.size) return;
  yield "read";
  const hanging = new Map(items.filter((item) => item.hanging).map((item) => [item.glyph, item]));
  const beforeAlignment = paragraph.style.getPropertyValue("text-align"),
    priority = paragraph.style.getPropertyPriority("text-align"),
    rtl = css.direction === "rtl",
    needsStartAlign =
      css.textAlign !== "start" &&
      !(css.textAlign === "left" && !rtl) &&
      !(css.textAlign === "right" && rtl),
    hasBidi = rtl || bidiChars.test(paragraph.textContent ?? ""),
    box = paragraph.getBoundingClientRect(),
    padding = parseFloat(css.paddingInlineEnd) || 0,
    border = parseFloat(css.borderInlineEndWidth) || 0,
    edge = vertical ? (rtl ? -box.top : box.bottom) : rtl ? -box.left : box.right,
    inlineEnd = (rect: DOMRect) =>
      vertical ? (rtl ? -rect.top : rect.bottom) : rtl ? -rect.left : rect.right;
  // Measure remaining space before the browser distributes it for justification.
  if (needsStartAlign) {
    yield "write";
    paragraph.style.setProperty("text-align", "start", "important");
  }
  try {
    if (needsStartAlign) yield "read";
    let read = measure();
    for (let index = 0; index < glyphs.length;) {
      const lineStart = index;
      const first = glyphs[index++]!,
        reference = read(first),
        candidates: Punctuation[] = [];
      let last = first,
        end = reference ? inlineEnd(reference) : -Infinity;
      const offer = (glyph: Glyph) => {
        const item = compressible.get(glyph);
        if (item && !leading.has(item) && item.span.style.inlineSize !== "0px")
          candidates.push(item);
      };
      offer(first);
      if (!hasBidi && reference) {
        let chainEnd = lineStart;
        while (chainEnd + 1 < glyphs.length && glyphs[chainEnd + 1] === glyphs[chainEnd]!.next) {
          chainEnd++;
        }
        const tailRect = chainEnd > lineStart ? read(glyphs[chainEnd]) : reference;
        let lineEnd = lineStart;
        if (tailRect && sameLine(reference, tailRect)) {
          lineEnd = chainEnd;
        } else {
          let lo = lineStart, hi = chainEnd;
          while (lo + 1 < hi) {
            const mid = (lo + hi) >> 1;
            const midRect = read(glyphs[mid]);
            if (!midRect) {
              // Fall back to linear walk from lo when zero-width glyphs appear.
              lo = lineStart;
              while (lo + 1 <= chainEnd) {
                const r = read(glyphs[lo + 1]);
                if (r && !sameLine(reference, r)) break;
                lo++;
              }
              hi = lo + 1;
              break;
            }
            if (sameLine(reference, midRect)) lo = mid;
            else hi = mid;
          }
          lineEnd = lo;
        }
        for (let k = lineStart + 1; k <= lineEnd; k++) offer(glyphs[k]!);
        last = glyphs[lineEnd]!;
        const lastRect = read(last);
        if (lastRect) end = Math.max(end, inlineEnd(lastRect));
        index = lineEnd + 1;
      } else {
        while (glyphs[index] === last.next && index < glyphs.length) {
          const glyph = glyphs[index]!,
            rect = read(glyph);
          if (rect && !sameLine(reference, rect)) break;
          if (rect) end = Math.max(end, inlineEnd(rect));
          offer(glyph);
          last = glyph;
          index++;
        }
      }
      const next = last.next,
        nextRect = read(next);
      if (!candidates.length || !next || !nextRect || !reference ||
        hanging.get(last)?.span.style.inlineSize === "0px") continue;
      const after = next.next,
        afterLocale = after && locale(after.language),
        joinedMark =
          after?.guard !== "break" &&
          (after?.guard === "join" ||
            (afterLocale && lineRules[afterLocale].before.includes([...after!.text][0]!))),
        trailing = joinedMark && after?.next ? hanging.get(after) : undefined;
      // Recover only the space needed to fit the next ideograph. A closing
      // mark that must stay with it can make that break unavailable.
      if (
        !eastAsianText.test(next.text) || !/[\p{L}\p{N}]/u.test(next.text) ||
        (joinedMark && !trailing)
      ) continue;
      const room = edge - padding - border - end,
        deficit = extent(nextRect) - room + 0.04,
        capacity = candidates.reduce((sum, item) => {
          const [start, end] = trimSpace.get(item)!;
          return sum + start + end;
        }, 0);
      // Compressing the previous line can leave enough space for the
      // following line's last character, but not its closing punctuation.
      // Re-evaluate that hanging mark even when no more trim is necessary.
      if ((deficit <= 0 && !trailing) || deficit > capacity || room < -0.5) continue;
      yield "write";
      for (const item of candidates) {
        const [start, end] = trimSpace.get(item)!;
        if (deficit > 0) place(item, (deficit * start) / capacity, (deficit * end) / capacity);
      }
      const alreadyHangs = trailing?.span.style.inlineSize === "0px";
      if (trailing && !alreadyHangs) hang(trailing, true);
      read = measure();
      yield "read";
      if (
        sameLine(read(first), read(next)) &&
        (!trailing || (sameLine(read(next), read(after)) && !sameLine(read(after), read(after?.next))))
      ) index += trailing ? 2 : 1;
      else {
        yield "write";
        for (const item of candidates) place(item, 0, 0);
        if (trailing && !alreadyHangs) hang(trailing, false);
        read = measure();
        yield "read";
      }
    }
    if (needsStartAlign) yield "write";
  } finally {
    if (needsStartAlign) paragraph.style.setProperty("text-align", beforeAlignment, priority);
  }
}

/** Complete one layout read or write phase for every independent paragraph. */
function fitParagraphs(tasks: readonly Generator<LayoutPhase, void>[]): void {
  let pending = tasks.map(task => ({ task, next: task.next() }));
  try {
    while ((pending = pending.filter(entry => !entry.next.done)).length) {
      const phase = pending.some(entry => entry.next.value === "write") ? "write" : "read";
      for (const entry of pending) if (entry.next.value === phase) entry.next = entry.task.next();
    }
  } finally {
    for (const entry of pending) if (!entry.next.done) entry.task.return();
  }
}

/** Layout-only additions carry no source identity and can be rebuilt at a new width. */
export function wordPunctuationLayout(
  document: Document,
  word: DeepReadonly<WordMetadata> | undefined,
  grids: ReadonlySet<string>,
  limits: Readonly<RenderLimits>,
  singleColumn = false,
): { reset(): void; measure(root: HTMLElement, fixedGrid?: boolean): void } {
  const options = word?.typography,
    view = document.defaultView!,
    range = document.createRange(),
    segmenter = new Intl.Segmenter("und", { granularity: "grapheme" }),
    overlays: HTMLElement[] = [];
  const before = options?.noLineBreaksBefore,
    after = options?.noLineBreaksAfter,
    beforeKey = before && languageKey(before.language),
    afterKey = after && languageKey(after.language),
    beforeSet = new Set(before?.characters),
    afterSet = new Set(after?.characters);
  const spacing = options?.characterSpacingControl;
  const lastAlignments = new Map<HTMLElement, [string, string]>();
  function reset(): void {
    for (const [paragraph, [value, priority]] of lastAlignments)
      paragraph.style.setProperty("text-align-last", value, priority);
    lastAlignments.clear();
    for (const element of overlays.splice(0)) {
      if (viewNodeRole(element) === "unwrap") element.replaceWith(...element.childNodes);
      else element.remove();
    }
  }
  function measure(root: HTMLElement, fixedGrid?: boolean): void {
    if (!word) return;
    const paragraphs = [...root.querySelectorAll<HTMLElement>(paragraphSelector)];
    const styleCache = new WeakMap<Element, CSSStyleDeclaration>();
    const styleOf = (el: Element): CSSStyleDeclaration => {
      let cached = styleCache.get(el);
      if (!cached) {
        cached = view.getComputedStyle(el);
        styleCache.set(el, cached);
      }
      return cached;
    };
    const ancestorSafeCache = new WeakMap<Element, boolean>();
    const bfcCache = new WeakMap<Element, Element | null>();
    const bfcFloatFreeCache = new WeakMap<Element, boolean>();
    const floatHintSelector =
      ".sdk-word-drop-cap,[data-sdk-word-drop-cap],.sdk-word-floating-table,[style*='float']";
    const isFloatElement = (el: Element): boolean =>
      el.classList.contains("sdk-word-drop-cap") ||
      el.classList.contains("sdk-word-floating-table") ||
      el.hasAttribute("data-sdk-word-drop-cap");
    const hasElementFloat = (el: Element): boolean =>
      isFloatElement(el) || styleOf(el).cssFloat !== "none";
    const isBfcBoundary = (css: CSSStyleDeclaration): boolean =>
      css.display === "flow-root" ||
      /flex|grid|table|inline-block|inline-flex|inline-grid/.test(css.display) ||
      (css.overflowX !== "visible" && css.overflowX !== "clip") ||
      (css.overflowY !== "visible" && css.overflowY !== "clip");
    let stylesheetMayFloat = false;
    for (const style of document.querySelectorAll("style")) {
      if (
        style.hasAttribute("data-sdk-layout-style") ||
        style.hasAttribute("data-sdk-frame-style") ||
        style.hasAttribute("data-sdk-word-frame-font") ||
        style.hasAttribute("data-sdk-input")
      )
        continue;
      const raw =
        style.sheet && style.sheet.cssRules.length > 0
          ? [...style.sheet.cssRules].map((rule) => rule.cssText).join("\n")
          : (style.textContent ?? "");
      if (
        raw &&
        /\bfloat\s*:\s*(?!none\b|inherit\b|initial\b|unset\b)/i.test(
          stripCssCommentsAndStrings(raw),
        )
      ) {
        stylesheetMayFloat = true;
        break;
      }
    }
    const isContainerIndependent = (node: Element): boolean => {
      let cached = ancestorSafeCache.get(node);
      if (cached !== undefined) return cached;
      const css = styleOf(node);
      const ok =
        css.cssFloat === "none" &&
        css.writingMode === "horizontal-tb" &&
        (css.position === "static" || css.position === "relative") &&
        css.transform === "none" &&
        (css.columnCount === "auto" || css.columnCount === "1") &&
        css.columnWidth === "auto" &&
        !/flex|grid|table/.test(css.display) &&
        (css.display === "block" || css.display === "flow-root" || css.display === "contents");
      const result = ok && (node === root || !node.parentElement || isContainerIndependent(node.parentElement));
      ancestorSafeCache.set(node, result);
      return result;
    };
    const nearestBfcAncestor = (node: Element): Element | null => {
      if (bfcCache.has(node)) return bfcCache.get(node)!;
      let result: Element | null = null;
      if (isContainerIndependent(node)) {
        const css = styleOf(node);
        if (node === root || isBfcBoundary(css)) result = node;
        else if (node.parentElement) result = nearestBfcAncestor(node.parentElement);
      }
      bfcCache.set(node, result);
      return result;
    };
    const hasNestedBfcBetween = (descendant: Element, bfc: Element): boolean => {
      for (let cur = descendant.parentElement; cur && cur !== bfc; cur = cur.parentElement) {
        if (cur.tagName === "TABLE" || isBfcBoundary(styleOf(cur))) return true;
      }
      return false;
    };
    const scanSubtreeForFloats = (node: Element): boolean => {
      for (const child of node.children) {
        if (hasElementFloat(child)) return true;
        if (child.tagName === "TABLE" || isBfcBoundary(styleOf(child))) continue;
        if (scanSubtreeForFloats(child)) return true;
      }
      return false;
    };
    const isBfcFloatFree = (bfc: Element): boolean => {
      let cached = bfcFloatFreeCache.get(bfc);
      if (cached !== undefined) return cached;
      let ok = true;
      if (stylesheetMayFloat) {
        ok = !scanSubtreeForFloats(bfc);
      } else {
        for (const match of bfc.querySelectorAll(floatHintSelector)) {
          if (!hasElementFloat(match)) continue;
          if (!hasNestedBfcBetween(match, bfc)) {
            ok = false;
            break;
          }
        }
      }
      bfcFloatFreeCache.set(bfc, ok);
      return ok;
    };
    const isParagraphBatchable = (paragraph: HTMLElement, css: CSSStyleDeclaration): boolean => {
      if (!singleColumn) return false;
      if (paragraph.closest("table,.sdk-word-floating-table,[data-sdk-word-drop-cap]")) return false;
      if (
        css.cssFloat !== "none" ||
        css.writingMode !== "horizontal-tb" ||
        (css.position !== "static" && css.position !== "relative") ||
        css.transform !== "none" ||
        (css.columnCount !== "auto" && css.columnCount !== "1") ||
        css.columnWidth !== "auto" ||
        /flex|grid|table/.test(css.display)
      )
        return false;
      if (paragraph.querySelector(".sdk-word-drop-cap,[data-sdk-word-drop-cap]")) return false;
      const parent = paragraph.parentElement;
      if (!parent) return false;
      const bfc = nearestBfcAncestor(parent);
      return bfc !== null && isBfcFloatFree(bfc);
    };
    // Phase 1 (READ ONLY): Read visibility, computed styles, and glyphs for all
    // paragraphs before writing any punctuation overlays so large documents
    // trigger one style calculation instead of O(N) interleaved recalculations.
    const visible = new Set(paragraphs.filter(paragraph => paragraph.getClientRects().length));
    let work = 0,
      nodes = document.getElementsByTagName("*").length;
    const step = () => {
      if (++work > limits.maxNodes * 32)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Word punctuation exceeds the render work budget.",
        );
    };
    const overlay = (tag: "span" | "wbr", role: "unwrap" | "remove") => {
      if (++nodes > limits.maxNodes)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Word punctuation exceeds the render node budget.",
        );
      const element = markViewNode(document.createElement(tag), role);
      overlays.push(element);
      return element;
    };
    interface PreparedParagraph {
      paragraph: HTMLElement;
      css: CSSStyleDeclaration;
      glyphs: Glyph[];
      top: boolean;
      overflow: boolean;
      compress: boolean;
      hangingCandidates?: ReadonlySet<Glyph>;
    }
    const prepared: PreparedParagraph[] = [];
    for (const paragraph of paragraphs) {
      if (
        !visible.has(paragraph) ||
        paragraph.closest(
          ".sdk-auxiliary,[data-word-drawing],[data-word-native-object]:not([data-word-native-boundary])",
        ) ||
        !paragraph.textContent
      )
        continue;
      const css = styleOf(paragraph);
      if (css.whiteSpace === "nowrap" || css.whiteSpace === "pre") continue;
      const top = css.getPropertyValue("--word-top-line-punctuation").trim() === "1",
        // Word keeps punctuation inside table cells even when the paragraph
        // enables hanging punctuation. Keep applying its regular kinsoku rules.
        overflow =
          !paragraph.closest("td,th") &&
          css.getPropertyValue("--word-overflow-punctuation").trim() !== "0",
        kinsoku = css.getPropertyValue("--word-kinsoku").trim() !== "0",
        custom =
          kinsoku &&
          (before !== undefined ||
            after !== undefined ||
            options?.strictFirstAndLastChars !== undefined),
        // Word uses character compression while justifying or distributing
        // lines. Left, right and centered text retain the native advances.
        compress = css.textAlign === "justify" && spacing && spacing !== "doNotCompress";
      const raw = paragraph.textContent;
      // Word also allows the operator between two Han words to end a
      // line in a table. Leave signed numeric tokens indivisible.
      const plusBoundary = kinsoku && !overflow && /\p{Script=Han}\+\p{Script=Han}/u.test(raw);
      if (!top && !overflow && !custom && !compress && !plusBoundary) continue;
      // UAX #14 treats straight quotes as glue on both sides. Chinese
      // Word text permits a boundary after Han before a straight quote.
      const quoteBoundary = kinsoku && /\p{Script=Han}"/u.test(raw);
      // Proportional kana also changes advances in non-justified paragraphs.
      const hangingOnly = overflow && !top && !custom && !compress &&
        spacing !== "compressPunctuationAndJapaneseKana";
      if (
        hangingOnly && css.writingMode === "horizontal-tb" &&
        paragraph.getBoundingClientRect().height <=
          (parseFloat(css.lineHeight) || parseFloat(css.fontSize) * 1.2 || 16) * 1.45
      ) continue;
      if (
        !custom && !plusBoundary &&
        !/[\p{P}\p{Zs}\p{Script=Hiragana}\p{Script=Katakana}]/u.test(raw)
      )
        continue;
      if (
        !eastAsianText.test(raw) &&
        !custom &&
        !paragraph.querySelector("[lang]") &&
        !locale(languageKey(css.getPropertyValue("--word-language-eastAsia") || paragraph.lang))
      )
        continue;
      const grid =
        (fixedGrid ??
          grids.has(
            paragraph.closest("section[data-node-id]")?.getAttribute("data-node-id") ?? "",
          )) &&
        css.getPropertyValue("--word-paragraph-snap-to-grid").trim() !== "0";
      const glyphs: Glyph[] = [];
      const textRuns: {
        node: Text; language: string; grid: boolean; fontSize: number; fullWidth: boolean;
        chain: number; preserveNewlines: boolean; segments: Intl.Segments | undefined;
      }[] = [];
      let chain = 0;
      let prior: Glyph | undefined,
        inferredLanguage = "";
      const visit = (node: Node): void => {
        step();
        if (node.nodeType === 1) {
          const element = node as HTMLElement;
          if (element.matches(atomSelector)) {
            prior = undefined;
            chain++;
            return;
          }
          if (viewNodeRole(element) === "remove" && !isMeasuredViewContent(element)) return;
          const style = styleOf(element);
          if (style.display === "none" || style.visibility === "hidden") return;
        }
        if (node.nodeType !== 3) {
          for (const child of node.childNodes) visit(child);
          return;
        }
        const text = node as Text,
          parent = text.parentElement!;
        if (!text.length || parent.closest("[data-sdk-word-autospace]")) return;
        const style = styleOf(parent),
          authoredLanguage = languageKey(
            style.getPropertyValue("--word-language-eastAsia") ||
              parent.closest("[lang]")?.getAttribute("lang") ||
              "",
          ),
          // A Latin proofing language inherited by an East Asian script
          // span cannot select that span's native line-breaking rules.
          lang = parent.dataset.wordScript === "eastAsia" && !locale(authoredLanguage) ? "" : authoredLanguage,
          snapped = grid && style.getPropertyValue("--word-run-snap-to-grid").trim() !== "0",
          fontSize = parseFloat(style.fontSize),
          fullWidthVariant = style.fontVariantEastAsian.includes("full-width"),
          data = text.data;
        if (inferredLanguage !== "ja-jp" && kana.test(data)) inferredLanguage = "ja-jp";
        else if (inferredLanguage !== "ja-jp" && /\p{Script=Hangul}/u.test(data))
          inferredLanguage = "ko-kr";
        else if (!inferredLanguage && eastAsianText.test(data)) inferredLanguage = "zh-cn";
        if (hangingOnly) {
          textRuns.push({
            node: text, language: lang, grid: snapped, fontSize, fullWidth: fullWidthVariant,
            chain, preserveNewlines: /^(?:pre|break-spaces)/.test(style.whiteSpace),
            segments: simpleGraphemeBmp.test(data) ? undefined : segmenter.segment(data),
          });
          return;
        }
        if (simpleGraphemeBmp.test(data)) {
          for (let i = 0; i < data.length; i++) {
            step();
            const glyph: Glyph = {
              node: text,
              offset: i,
              text: data[i]!,
              language: lang,
              grid: snapped,
              fontSize,
              fullWidth: fullWidthVariant,
              prior,
            };
            if (prior) prior.next = glyph;
            glyphs.push(glyph);
            prior = glyph;
          }
        } else {
          const preserveNewlines = /^(?:pre|break-spaces)/.test(style.whiteSpace);
          for (const part of segmenter.segment(data)) {
            step();
            if (/^[\r\n]/.test(part.segment) && preserveNewlines) {
              prior = undefined;
              continue;
            }
            const glyph: Glyph = {
              node: text,
              offset: part.index,
              text: part.segment,
              language: lang,
              grid: snapped,
              fontSize,
              fullWidth: fullWidthVariant,
              prior,
            };
            if (prior) prior.next = glyph;
            glyphs.push(glyph);
            prior = glyph;
          }
        }
      };
      visit(paragraph);
      if (hangingOnly) {
        // Probe only potential hanging marks. Keep sparse glyphs for accepted
        // marks, their neighbors and the paragraph endpoints for the fit pass.
        interface Cursor { run: number; offset: number; text: string }
        const at = (run: number, offset: number): Cursor | undefined => {
          const entry = textRuns[run]!, part = entry.segments?.containing(offset),
            text = part?.segment ?? entry.node.data[offset]!;
          if (entry.preserveNewlines && /^[\r\n]/.test(text)) return;
          return { run, offset: part?.index ?? offset, text };
        };
        const neighbor = (cursor: Cursor, direction: -1 | 1): Cursor | undefined => {
          const entry = textRuns[cursor.run]!,
            offset = direction === -1 ? cursor.offset - 1 : cursor.offset + cursor.text.length;
          if (offset >= 0 && offset < entry.node.length) return at(cursor.run, offset);
          const next = cursor.run + direction, adjacent = textRuns[next];
          if (!adjacent || adjacent.chain !== entry.chain) return;
          return at(next, direction === -1 ? adjacent.node.length - 1 : 0);
        };
        const vertical = css.writingMode.startsWith("vertical"),
          sameLine = (a: DOMRect, b: DOMRect): boolean => vertical
            ? Math.min(a.right, b.right) - Math.max(a.left, b.left) > Math.min(a.width, b.width) / 2
            : Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > Math.min(a.height, b.height) / 2;
        const read = (cursor: Cursor): DOMRect | undefined => {
          step();
          const node = textRuns[cursor.run]!.node;
          range.setStart(node, cursor.offset);
          range.setEnd(node, cursor.offset + cursor.text.length);
          const rect = range.getBoundingClientRect();
          return (vertical ? rect.height : rect.width) > 0.01 ? rect : undefined;
        };
        const language = (cursor: Cursor): string => textRuns[cursor.run]!.language || inferredLanguage;
        let first: Cursor | undefined, firstRect: DOMRect | undefined;
        for (let run = 0; run < textRuns.length && !firstRect; run++) {
          for (let offset = 0; offset < textRuns[run]!.node.length;) {
            const cursor = at(run, offset);
            offset = cursor ? cursor.offset + cursor.text.length : offset + 1;
            if (cursor && (firstRect = read(cursor))) { first = cursor; break; }
          }
        }
        if (!firstRect) continue;
        const isCandidate = (cursor: Cursor, rect: DOMRect): boolean => {
          const prior = neighbor(cursor, -1), priorRect = prior && read(prior);
          if (!prior || !priorRect) return false;
          if (!sameLine(rect, priorRect)) return true;
          const priorPrior = neighbor(prior, -1), priorPriorRect = priorPrior && read(priorPrior);
          if (priorPrior && (!priorPriorRect || !sameLine(priorRect, priorPriorRect))) return true;
          let cur = prior;
          for (let steps = 0; steps < 32; steps++) {
            const prev = neighbor(cur, -1);
            if (!prev) break;
            const curLoc = locale(language(cur)), prevLoc = locale(language(prev)),
              nonBreakable =
                (!eastAsianText.test(cur.text) && !/\s/.test(cur.text)) ||
                (curLoc !== undefined && lineRuleSets[curLoc].before.has([...cur.text][0]!)) ||
                (prevLoc !== undefined && lineRuleSets[prevLoc].after.has([...prev.text][0]!));
            if (!nonBreakable) return false;
            const boundPrior = neighbor(prev, -1), prevRect = boundPrior && read(boundPrior);
            if (prevRect && !sameLine(rect, prevRect)) return true;
            cur = prev;
          }
          return false;
        };
        const sparse = textRuns.map(() => new Map<number, Glyph>()),
          candidates = new Set<Glyph>();
        let inlineStart: number | undefined;
        const glyphAt = (cursor: Cursor): Glyph => {
          const cached = sparse[cursor.run]!.get(cursor.offset);
          if (cached) return cached;
          const entry = textRuns[cursor.run]!, glyph: Glyph = {
            node: entry.node, offset: cursor.offset, text: cursor.text, language: language(cursor),
            grid: entry.grid, fontSize: entry.fontSize, fullWidth: entry.fullWidth, prior: undefined,
          };
          sparse[cursor.run]!.set(cursor.offset, glyph);
          return glyph;
        };
        let hasBoundary = false;
        for (const [run, entry] of textRuns.entries()) {
          if (quoteBoundary) {
            for (let i = entry.node.data.indexOf('"'); i >= 0; i = entry.node.data.indexOf('"', i + 1)) {
              step();
              const cursor = at(run, i), previous = cursor && neighbor(cursor, -1);
              if (!cursor || !previous || !chineseIdeograph(previous.text, language(previous))) continue;
              glyphAt(cursor).guard = "break";
              hasBoundary = true;
            }
          }
          const script = locale(entry.language || inferredLanguage);
          if (!script || (entry.grid && word.doNotWrapTextWithPunct)) continue;
          const hang = lineRuleSets[script].hang;
          for (let offset = 0; offset < entry.node.length; offset++) {
            step();
            if (!hang.has(entry.node.data[offset]!)) continue;
            const cursor = at(run, offset)!;
            if (cursor.offset !== offset) continue;
            const rect = read(cursor);
            if (!rect || sameLine(rect, firstRect)) continue;
            // An earlier hanging mark may pull these characters back a
            // line and expose another hanging mark at the next break.
            // Include short Western words in this bounded search window.
            const nearStart = candidates.size > 0 && candidates.size < 8 && !vertical &&
              css.direction === "ltr" && rect.left - (inlineStart ??= paragraph.getBoundingClientRect().left) <= entry.fontSize * 6;
            if (!nearStart && !isCandidate(cursor, rect)) continue;
            const prior = neighbor(cursor, -1);
            if (!prior) continue;
            const glyph = glyphAt(cursor), next = neighbor(cursor, 1);
            glyph.prior = glyphAt(prior);
            glyph.prior.next = glyph;
            if (next) { glyph.next = glyphAt(next); glyph.next.prior = glyph; }
            candidates.add(glyph);
          }
        }
        if (!candidates.size && !hasBoundary) continue;
        glyphAt(first!);
        for (let run = textRuns.length - 1; run >= 0; run--) {
          let last: Cursor | undefined;
          for (let offset = textRuns[run]!.node.length - 1; offset >= 0 && !last; offset--)
            last = at(run, offset);
          if (last) { glyphAt(last); break; }
        }
        for (const run of sparse) glyphs.push(...[...run.values()].sort((a, b) => a.offset - b.offset));
        prepared.push({ paragraph, css, glyphs, top, overflow, compress: false, hangingCandidates: candidates });
        continue;
      }
      if (!glyphs.length) continue;
      for (const glyph of glyphs) glyph.language ||= inferredLanguage;
      if (quoteBoundary || plusBoundary) {
        for (const glyph of glyphs) {
          if (plusBoundary && glyph.prior?.text === "+" && glyph.prior.prior &&
              chineseIdeograph(glyph.prior.prior.text, glyph.language) && /\p{Script=Han}/u.test(glyph.text))
            glyph.guard = "break";
          if (glyph.text === '"' && glyph.prior && chineseIdeograph(glyph.prior.text, glyph.prior.language))
            glyph.guard = "break";
        }
      }
      if (custom) {
        for (const glyph of glyphs) {
          const prev = glyph.prior;
          if (!prev) continue;
          const currentLocale = locale(glyph.language),
            prevLocale = locale(prev.language),
            first = [...glyph.text][0]!,
            last = [...prev.text][0]!,
            nativeBefore = currentLocale ? lineRuleSets[currentLocale].before.has(first) : false,
            nativeAfter = prevLocale ? lineRuleSets[prevLocale].after.has(last) : false;
          const useBefore =
            currentLocale !== undefined &&
            glyph.language === beforeKey &&
            !(currentLocale === "ja" && options?.strictFirstAndLastChars !== undefined);
          const useAfter =
            prevLocale !== undefined &&
            prev.language === afterKey &&
            !(prevLocale === "ja" && options?.strictFirstAndLastChars !== undefined);
          const strict = currentLocale === "ja" ? options?.strictFirstAndLastChars : undefined;
          if (
            (useBefore ? beforeSet.has(first) : nativeBefore) ||
            (useAfter ? afterSet.has(last) : nativeAfter) ||
            (strict && strictKana.includes(first))
          )
            glyph.guard = "join";
          else if (
            (useBefore && nativeBefore) ||
            (useAfter && nativeAfter) ||
            (strict === false && strictKana.includes(first))
          )
            glyph.guard = "break";
        }
      }
      prepared.push({ paragraph, css, glyphs, top, overflow, compress: Boolean(compress) });
    }
    // Phase 2 (WRITE ONLY): Wrap punctuation spans and insert kinsoku guards
    // across all paragraphs before triggering layout reads in fitPunctuation.
    const toFit: { paragraph: HTMLElement; css: CSSStyleDeclaration; glyphs: Glyph[]; punctuation: Punctuation[]; filteredHanging: boolean }[] = [];
    for (const { paragraph, css, glyphs, top, overflow, compress, hangingCandidates } of prepared) {
      const punctuation: Punctuation[] = [];
      const pieces = new Map<Text, { node: Text; offset: number }[]>();
      const split = (text: Text, offset: number): Text => {
        const node = text.splitText(offset),
          list = pieces.get(text) ?? [];
        if (!pieces.has(text)) pieces.set(text, list);
        list.push({ node, offset });
        return node;
      };
      // Splitting from the end keeps offsets within each original text valid.
      for (let index = glyphs.length - 1; index >= 0; index--) {
        const glyph = glyphs[index]!;
        const script = locale(glyph.language),
          base = glyph.text.length === 1 ? glyph.text : [...glyph.text][0]!,
          hanging = Boolean(
            script &&
              overflow &&
              !(glyph.grid && word.doNotWrapTextWithPunct) &&
              glyph.prior &&
              lineRuleSets[script].hang.has(base) &&
              // Two zero-advance closers would paint on top of one another.
              // Only the last mark may hang, and only if the rest of the
              // cluster still fits with its base on the preceding line.
              !(glyph.next && lineRuleSets[script].hang.has(glyph.next.text)) &&
              (!hangingCandidates || hangingCandidates.has(glyph)),
          ),
          mark = (glyph.fullWidth || fullWidth.test(base)) && /[\p{P}\p{Zs}]/u.test(base),
          leading = Boolean(script && top && /\p{P}/u.test(base)),
          trim = Boolean(script && compress && mark && !glyph.grid),
          proportional =
            script === "ja" &&
            spacing === "compressPunctuationAndJapaneseKana" &&
            kana.test(base) &&
            !glyph.grid;
        if (!hanging && !leading && !trim && !proportional && !glyph.guard) continue;
        const span =
          hanging || leading || trim || proportional ? overlay("span", "unwrap") : undefined;
        let target: Node;
        if (span) {
          span.className = "sdk-word-punctuation";
          const end = glyph.offset + glyph.text.length;
          if (end < glyph.node.length) split(glyph.node, end);
          const text = glyph.offset ? split(glyph.node, glyph.offset) : glyph.node;
          text.before(span);
          span.append(text);
          const opening = /[\p{Ps}\p{Pi}]/u.test(base);
          const item = { glyph, span, hanging, leading, start: 0, end: 0 };
          if (trim || proportional) {
            // Full-width punctuation has up to half a cell of trim space.
            // Kana use the font's proportional metrics where supplied.
            if (trim) {
              if (opening) item.start = glyph.fontSize / 2;
              else item.end = glyph.fontSize / 2;
            } else span.style.fontVariantEastAsian = "proportional-width";
          }
          punctuation.push(item);
          target = span;
        } else target = glyph.offset ? split(glyph.node, glyph.offset) : glyph.node;
        if (glyph.guard) {
          const guard = overlay(glyph.guard === "join" ? "span" : "wbr", "remove");
          guard.className = "sdk-word-kinsoku-boundary";
          if (glyph.guard === "join") {
            guard.contentEditable = "false";
            guard.setAttribute("aria-hidden", "true");
            guard.style.cssText = "font-size:0;line-height:0;letter-spacing:0";
          }
          target.parentNode!.insertBefore(guard, target);
        }
      }
      if (!punctuation.length) continue;
      // A split glyph's text may now be in a sibling of its original node.
      for (const list of pieces.values()) list.reverse();
      const cursors = new Map<Text, number>();
      for (const glyph of glyphs) {
        const list = pieces.get(glyph.node);
        if (!list) continue;
        let index = cursors.get(glyph.node) ?? -1;
        while (list[index + 1] && list[index + 1]!.offset <= glyph.offset) index++;
        cursors.set(glyph.node, index);
        const piece = list[index];
        if (!piece) continue;
        glyph.node = piece.node;
        glyph.offset -= piece.offset;
      }
      toFit.push({ paragraph, css, glyphs, punctuation: punctuation.reverse(), filteredHanging: hangingCandidates !== undefined });
    }
    // Phase 3: Measure and fit hanging/leading/compressed punctuation.
    // Batch all independent single-column paragraphs together even when tables or
    // floats exist elsewhere in the document; keep table/float-coupled ones sequential.
    const batchableItems: typeof toFit = [];
    const sequentialItems: typeof toFit = [];
    for (const entry of toFit) {
      if (isParagraphBatchable(entry.paragraph, entry.css)) batchableItems.push(entry);
      else sequentialItems.push(entry);
    }
    if (batchableItems.length >= 4) {
      const tasks = batchableItems.map(({ paragraph, css, glyphs, punctuation, filteredHanging }) =>
        fitPunctuation(punctuation, glyphs, paragraph, css, range, step, true, filteredHanging),
      );
      fitParagraphs(tasks);
    } else {
      for (const { paragraph, css, glyphs, punctuation, filteredHanging } of batchableItems) {
        for (const _phase of fitPunctuation(punctuation, glyphs, paragraph, css, range, step, false, filteredHanging)) {
          /* Small batch: run directly without generator scheduler overhead. */
        }
      }
    }
    for (const { paragraph, css, glyphs, punctuation, filteredHanging } of sequentialItems) {
      for (const _phase of fitPunctuation(punctuation, glyphs, paragraph, css, range, step, false, filteredHanging)) {
        /* Preserve layout order around floats and tables. */
      }
    }
    // A closing mark pulled back from a soft wrap hangs outside the measure.
    // Word still distributes the remaining advance on that line, even when
    // the mark ends the paragraph. Ordinary short last lines stay ragged.
    const justify = toFit.filter(({ css, glyphs, punctuation }) => {
      const last = glyphs.at(-1);
      return last && fullWidth.test(last.text) && /\p{Terminal_Punctuation}/u.test(last.text) &&
        punctuation.some(item => item.glyph === last && item.span.style.inlineSize === "0px") &&
        css.textAlignLast === "auto" && css.direction === "ltr" &&
        ["left", "start", "justify"].includes(css.textAlign);
    });
    for (const { paragraph } of justify) {
      lastAlignments.set(paragraph, [paragraph.style.textAlignLast, paragraph.style.getPropertyPriority("text-align-last")]);
      ownViewStyle(paragraph, "text-align-last");
      paragraph.style.textAlignLast = "justify";
    }
  }
  return { reset, measure };
}
