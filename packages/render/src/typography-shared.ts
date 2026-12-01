// ECMA-376 §17.3.1.16 / §21.1.2.2.7 hanging closing punctuation set.
export const HANGING_CLOSING_PUNCTUATION =
  "!%),.:;>?]}¢°·ˇ’”‰′″℃∶、。〃〉》」』〗〕〞﹚﹜﹞！＂％＇），．：；？］｝￠";

export const HANGING_CLOSING_PUNCTUATION_SET: ReadonlySet<string> = new Set([
  ...HANGING_CLOSING_PUNCTUATION,
]);

/** Distinguish a unitless inherited line-height multiplier from a fixed length
 * on engines that expose only the resolved pixel value via getComputedStyle. */
export function detectUnitlessLineHeight(
  node: HTMLElement,
  view: Window,
  computed?: CSSStyleDeclaration,
  tolerance = 0.05,
): number | undefined {
  const typed = node as HTMLElement & {
    computedStyleMap?: () => { get(name: string): { unit?: string; value?: number } | undefined };
  };
  const typedValue = typed.computedStyleMap?.().get("line-height") as
    | { unit?: string; value?: number }
    | undefined;
  if (typedValue) {
    return typedValue.unit === "number" && typeof typedValue.value === "number"
      ? typedValue.value
      : undefined;
  }
  const css = computed ?? view.getComputedStyle(node);
  const size = parseFloat(css.fontSize);
  const rawLineHeight = css.lineHeight.trim();
  const height = parseFloat(rawLineHeight);
  if (!(size > 0) || !Number.isFinite(height)) return undefined;
  if (/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(rawLineHeight)) return Number(rawLineHeight);
  const inline = Number(node.style.lineHeight);
  if (inline > 0 && Math.abs(height - size * inline) < tolerance) return inline;
  const before = node.style.getPropertyValue("font-size");
  const priority = node.style.getPropertyPriority("font-size");
  node.style.setProperty("font-size", size * 2 + "px", "important");
  const doubled = parseFloat(view.getComputedStyle(node).lineHeight);
  if (before) node.style.setProperty("font-size", before, priority);
  else node.style.removeProperty("font-size");
  return Math.abs(doubled - height * 2) < tolerance ? height / size : undefined;
}
