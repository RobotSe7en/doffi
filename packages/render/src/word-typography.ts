import { DocumentError } from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";
import type { RenderLimits } from "./contracts.js";
import { markViewNode, measureViewContent, ownViewAttribute, ownViewStyle, viewNodeRole } from "./view-nodes.js";
import { sharedMeasureContext } from "./measure-canvas.js";

type Kind = "eastAsia" | "letter" | "number" | "other";
const composed = new WeakMap<Document, { root: Element; snapshot: unknown; visibility: string }>();
// Grapheme bases classify spacing; combining marks and variation sequences stay
// with their base. Fullwidth letters/digits already have an East Asian advance.
function kind(text: string): Kind {
  if (text.length === 1) {
    const code = text.charCodeAt(0);
    if (code >= 0x4e00 && code <= 0x9fff) return "eastAsia";
    if (code >= 0x30 && code <= 0x39) return "number";
    if ((code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a)) return "letter";
    if (
      (code >= 0x20 && code <= 0x2f) ||
      (code >= 0x3a && code <= 0x40) ||
      (code >= 0x5b && code <= 0x60) ||
      (code >= 0x7b && code <= 0x7e) ||
      (code >= 0x3000 && code <= 0x303f) ||
      (code >= 0xff01 && code <= 0xff60)
    )
      return "other";
  }
  const character = [...text][0]!,
    code = character.codePointAt(0)!;
  if (
    /\p{Script_Extensions=Han}|\p{Script_Extensions=Hiragana}|\p{Script_Extensions=Katakana}|\p{Script=Bopomofo}/u.test(
      character,
    ) &&
    !/[\p{P}\p{S}]/u.test(character)
  )
    return "eastAsia";
  if ((code >= 0xff01 && code <= 0xff60) || /\p{Script=Hangul}/u.test(character)) return "other";
  if (/\p{Nd}/u.test(character)) return "number";
  return /\p{L}/u.test(character) ? "letter" : "other";
}
const hasEastAsiaChar =
  /[\u4e00-\u9fff\u3400-\u4dbf\u3040-\u30ff\u3100-\u312f\p{Script_Extensions=Han}\p{Script_Extensions=Hiragana}\p{Script_Extensions=Katakana}\p{Script=Bopomofo}]/u;
const pureCjkOrPunct = /^[\u4e00-\u9fff\u3000-\u303f\uff01-\uff60\u2014\u2018-\u201f\u2026\s]+$/;
/** Keep the document-level typography cache aligned after a single-paragraph update. */
export function syncWordTypographySnapshot(
  document: Document,
  model: ContentDocumentModel,
): void {
  const previous = composed.get(document);
  if (previous) composed.set(document, { ...previous, snapshot: model.snapshot() });
}

/** Office paragraph line rules and deterministic inter-script spacing. The
 * removable, collapsible space is layout data: source UTF-16 and clipboard
 * content retain their exact bytes. */
export function composeWordTypography(
  document: Document,
  model: ContentDocumentModel,
  limits: Readonly<RenderLimits>,
  scope?: HTMLElement,
  maxWork: number = limits.maxNodes * 32,
): void {
  const snapshot = model.snapshot();
  if (!snapshot.metadata.word) return;
  const view = document.defaultView!,
    segmenter = new Intl.Segmenter("und", { granularity: "grapheme" });
  const root = document.querySelector('[data-office-kind="document"]');
  if (!root) return;
  if (!scope) {
    const visibility = [
      ...root.querySelectorAll<HTMLElement>(
        "ins,del,[data-sdk-word-inserted],[data-sdk-word-deleted]",
      ),
    ]
      .map((node) => (node.dataset.nodeId ?? "") + ":" + view.getComputedStyle(node).display)
      .join("|");
    const previous = composed.get(document);
    if (
      previous?.root === root &&
      previous.snapshot === snapshot &&
      previous.visibility === visibility
    )
      return;
    for (const space of root.querySelectorAll("[data-sdk-word-autospace]"))
      if (viewNodeRole(space) === "remove") space.remove();
    composed.set(document, { root, snapshot, visibility });
  } else {
    for (const space of scope.querySelectorAll("[data-sdk-word-autospace]"))
      if (viewNodeRole(space) === "remove") space.remove();
    const previous = composed.get(document);
    if (previous?.root === root) composed.set(document, { ...previous, snapshot });
  }
  const sections = new Map(
      snapshot.metadata.sections?.map((section) => [section.rootNodeId, section]),
    ),
    context = sharedMeasureContext(document)!,
    pitches = new Map<string, number>();
  const pitch = (css: CSSStyleDeclaration): number => {
    const font = `${css.fontStyle} ${css.fontWeight} ${css.fontSize} ${css.fontFamily}`;
    let value = pitches.get(font);
    if (value === undefined) {
      context.font = font;
      value = context.measureText("水").width || parseFloat(css.fontSize);
      pitches.set(font, value);
    }
    return value;
  };
  const baselines = new Map<string, number>();
  const exactBaseline = (css: CSSStyleDeclaration): number => {
    const height = parseFloat(css.lineHeight);
    if (!(height > 0)) return 0;
    const font = css.fontStyle + " " + css.fontWeight + " " + css.fontSize + " " + css.fontFamily;
    let center = baselines.get(font);
    if (center === undefined) {
      context.font = font;
      const metric = context.measureText("M");
      center = (metric.fontBoundingBoxAscent - metric.fontBoundingBoxDescent) / 2;
      baselines.set(font, center);
    }
    // East Asian exact lines use a four-fifths baseline, independent of
    // the default Latin strut that controls an unadjusted CSS line box.
    return Number.isFinite(center) ? height * .8 - Math.floor(height / 2 + center) : 0;
  };
  let nodes = scope ? 0 : document.getElementsByTagName("*").length,
    work = 0;
  // Phase 1 (READ ONLY): Collect paragraph styles and inter-script autospace
  // boundaries before mutating any inline style or text node so large documents
  // trigger one style calculation instead of O(N) interleaved recalculations.
  const paragraphWrites: {
    paragraph: HTMLElement;
    exact: boolean;
    exactRuns: HTMLElement[];
    inkShift: number;
    kinsoku: boolean;
    wrap: boolean;
  }[] = [];
  const boundaryWrites: { text: Text; boundaries: { at: number; size: number }[] }[] = [];
  const paragraphSelector = "p,h1,h2,h3,h4,h5,h6";
  const paragraphs: HTMLElement[] = scope
    ? [...(scope.matches(paragraphSelector) ? [scope] : []), ...scope.querySelectorAll<HTMLElement>(paragraphSelector)]
    : [...document.querySelectorAll<HTMLElement>(paragraphSelector)];
  for (const paragraph of paragraphs) {
    if (
      !paragraph.closest('[data-office-kind="document"]') ||
      paragraph.closest(
        "[data-word-native-object]:not([data-word-native-boundary]),[data-word-drawing]",
      )
    )
      continue;
    const css = view.getComputedStyle(paragraph),
      de = css.getPropertyValue("--word-auto-space-de").trim() !== "0",
      dn = css.getPropertyValue("--word-auto-space-dn").trim() !== "0";
    const exact =
      (paragraph.dataset.wordLineRule ?? css.getPropertyValue("--word-line-rule").trim()) === "exact";
    const exactRuns = exact
      ? [
          ...paragraph.querySelectorAll<HTMLElement>("span,a,b,strong,i,em,u,s,sub,sup,ins,del"),
        ].filter(
          (run) =>
            !run.closest("[data-word-drawing],[data-word-native-object],[data-word-equation]") &&
            view.getComputedStyle(run).display === "inline",
        )
      : [];
    const kinsoku = css.getPropertyValue("--word-kinsoku").trim() !== "0",
      wrap = css.getPropertyValue("--word-word-wrap").trim() !== "0";
    const inkShift = exact && hasEastAsiaChar.test(paragraph.textContent ?? "") ? exactBaseline(css) : 0;
    paragraphWrites.push({ paragraph, exact, exactRuns, kinsoku, wrap, inkShift });
    // Fixed character snapping already supplies the inter-script grid gaps.
    const section = sections.get(
      paragraph.closest("section[data-node-id]")?.getAttribute("data-node-id") ?? "",
    );
    if (
      (!de && !dn) ||
      (section?.grid?.type === "snapToChars" &&
        css.getPropertyValue("--word-paragraph-snap-to-grid").trim() !== "0")
    )
      continue;
    const rawText = paragraph.textContent ?? "";
    if (!rawText || !hasEastAsiaChar.test(rawText)) continue;
    let previous: Kind = "other",
      previousFamily = "",
      previousSize = 0;
    const visit = (node: Node): void => {
      if (++work > maxWork)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Word typography exceeds its render work budget.",
        );
      if (node.nodeType === 1) {
        const element = node as HTMLElement;
        if (
          viewNodeRole(node) === "remove" ||
          element.matches(
            "br,img,[data-word-tab],[data-word-drawing],[data-word-native-object]:not([data-word-native-boundary]),[data-word-note-reference],[data-word-equation]",
          )
        ) {
          previous = "other";
          return;
        }
        if (element.matches("[data-word-paragraph-mark]")) return;
        const computed = view.getComputedStyle(element);
        if (computed.display === "none" || computed.visibility === "hidden") return;
        if (
          ["inline-block", "inline-table", "block"].includes(computed.display) &&
          element !== paragraph
        ) {
          previous = "other";
          return;
        }
      }
      if (node.nodeType !== 3) {
        for (const child of node.childNodes) visit(child);
        return;
      }
      const text = node as Text;
      if (!text.length) return;
      const data = text.data;
      const computed = view.getComputedStyle(text.parentElement!),
        size = pitch(computed),
        boundaries: { at: number; size: number }[] = [];
      // Native Word uses a quarter of an ideograph before a Western
      // run. After Times New Roman the gap before Han is a fifth.
      const following = /^"?Times New Roman"?(?:,|$)/i.test(previousFamily) ? size / 5 : size / 4;
      if (pureCjkOrPunct.test(data)) {
        work += data.length;
        if (work > maxWork)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Word typography exceeds its render work budget.",
          );
        const firstKind = kind(data[0]!);
        if (firstKind === "eastAsia" && ((de && previous === "letter") || (dn && previous === "number"))) {
          boundaries.push({ at: 0, size: following });
        }
        previous = kind(data[data.length - 1]!);
        previousSize = size;
      } else {
        for (const cluster of segmenter.segment(data)) {
          if (++work > maxWork)
            throw new DocumentError(
              "ResourceLimitExceeded",
              "Word typography exceeds its render work budget.",
            );
          const current = kind(cluster.segment),
            other = previous === "eastAsia" ? current : current === "eastAsia" ? previous : "other";
          if ((de && other === "letter") || (dn && other === "number"))
            boundaries.push({
              at: cluster.index,
              size: current === "eastAsia" ? following : previousSize / 4,
            });
          previous = current;
          previousSize = size;
        }
      }
      previousFamily = computed.fontFamily;
      if (boundaries.length) boundaryWrites.push({ text, boundaries });
    };
    visit(paragraph);
  }
  // Phase 2 (WRITE ONLY): Apply all paragraph styles and autospace nodes.
  // Keep graphic anchors on their measured line even when the adjacent
  // glyphs need a baseline adjustment. Recomposition may remove a drawing.
  const target = scope ?? root;
  for (const run of target.querySelectorAll("[data-sdk-word-graphic-run]"))
    run.removeAttribute("data-sdk-word-graphic-run");
  for (const graphic of target.querySelectorAll("[data-word-drawing],img")) {
    const run = graphic.closest<HTMLElement>("[data-word-run]");
    if (run && !run.hasAttribute("data-sdk-word-graphic-run")) {
      ownViewAttribute(run, "data-sdk-word-graphic-run");
      run.setAttribute("data-sdk-word-graphic-run", "");
    }
  }
  for (const { paragraph, exact, exactRuns, kinsoku, wrap, inkShift } of paragraphWrites) {
    // The line rule may be inherited from a paragraph style. Preserve its
    // resolved value on the view so pagination sees the same rule.
    if (exact || paragraph.hasAttribute("data-sdk-word-exact-line")) {
      ownViewAttribute(paragraph, "data-sdk-word-exact-line");
      paragraph.toggleAttribute("data-sdk-word-exact-line", exact);
    }
    if (exact) {
      ownViewStyle(paragraph, "min-height");
      paragraph.style.minHeight = "0";
      if (inkShift) {
        ownViewStyle(paragraph, "--sdk-word-ink-shift");
        paragraph.style.setProperty("--sdk-word-ink-shift", inkShift + "px");
      }
      // Inline boxes with different font metrics can add their ascent and
      // descent to the paragraph's strut. Exact Word line spacing uses only
      // the paragraph's fixed line box for ordinary text.
      for (const run of exactRuns) {
        ownViewStyle(run, "line-height");
        run.style.lineHeight = "0";
      }
    }
    ownViewStyle(paragraph, "text-autospace", "line-break", "word-break");
    paragraph.style.setProperty("text-autospace", "no-autospace");
    paragraph.style.lineBreak = kinsoku ? "strict" : "anywhere";
    paragraph.style.wordBreak = wrap ? "normal" : "break-all";
  }
  for (const { text, boundaries } of boundaryWrites) {
    for (const boundary of boundaries.reverse()) {
      if (++nodes > limits.maxNodes)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Word typography exceeds its render node budget.",
        );
      const after = boundary.at ? text.splitText(boundary.at) : text,
        space = markViewNode(document.createElement("span"));
      measureViewContent(space);
      space.dataset.sdkWordAutospace = "";
      space.setAttribute("aria-hidden", "true");
      space.contentEditable = "false";
      space.style.cssText =
        "font-size:0;line-height:0;letter-spacing:0;white-space:normal;word-spacing:" +
        boundary.size +
        "px";
      after.before(space);
    }
  }
}
