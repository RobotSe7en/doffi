import { DocumentError } from "@doffi/core";
import type { DrawingTextProperties } from "@doffi/core";
import { PresentationTypography } from "../presentation/typography.js";
import { applyPresentationHangingPunctuation } from "../presentation/hanging-punctuation.js";
export interface PresentationV3TextMetrics { readonly contentWidth: number; readonly contentHeight: number; readonly availableWidth: number; readonly availableHeight: number }
export function nextPresentationV3FontScale(scale: number, metrics: PresentationV3TextMetrics): number {
  const heightRatio = metrics.contentHeight > metrics.availableHeight + 1 && metrics.availableHeight > 0 ? Math.sqrt(metrics.availableHeight / metrics.contentHeight) : 1;
  const widthRatio = metrics.contentWidth > metrics.availableWidth + 1 && metrics.availableWidth > 0 ? metrics.availableWidth / metrics.contentWidth : 1;
  return Math.max(.01, scale * Math.min(.95, heightRatio, widthRatio));
}
export function growPresentationV3TextBox(width: number, height: number, metrics: PresentationV3TextMetrics): { readonly width: number; readonly height: number } {
  return { width: width + Math.max(0, metrics.contentWidth - metrics.availableWidth) * .75, height: height + Math.max(0, metrics.contentHeight - metrics.availableHeight) * .75 };
}
// Mac PowerPoint advances full-width SimSun characters in eighths of a
// point. Keep the original em and adjust only the untracked glyph advances.
export function songAdvanceAdjustment(sizePx: number): number {
  return Math.round(sizePx * 6) / 6 - sizePx;
}

function measure(content: HTMLElement): PresentationV3TextMetrics {
  const style = content.ownerDocument.defaultView!.getComputedStyle(content), top = parseFloat(style.paddingTop) || 0, bottom = parseFloat(style.paddingBottom) || 0, left = parseFloat(style.paddingLeft) || 0, right = parseFloat(style.paddingRight) || 0;
  const blocks = [...content.children].filter((element): element is HTMLElement => element instanceof content.ownerDocument.defaultView!.HTMLElement);
  const availableWidth = Math.max(0, content.clientWidth - left - right), availableHeight = Math.max(0, content.clientHeight - top - bottom);
  if (style.writingMode === "vertical-rl") return { availableWidth, availableHeight, contentWidth: blocks.reduce((sum, node) => sum + node.offsetWidth, 0), contentHeight: Math.max(0, content.scrollHeight - top - bottom) };
  return { availableWidth, availableHeight, contentWidth: Math.max(0, content.scrollWidth - left - right), contentHeight: blocks.reduce((sum, node) => { const css = content.ownerDocument.defaultView!.getComputedStyle(node); return sum + node.offsetHeight + (parseFloat(css.marginTop) || 0) + (parseFloat(css.marginBottom) || 0); }, 0) };
}
/** Bounded view-only fit over the same source geometry. Native properties remain
 * authoritative; scaling/shape growth never writes an editing operation. */
export function fitPresentationV3Text(content: HTMLElement, properties: DrawingTextProperties, input: {
  readonly width: number; readonly height: number; readonly anchor: string; readonly rotated: boolean;
  readonly resize: (width: number, height: number) => void; readonly maxPasses?: number;
}): void {
  // Structural spans carry source font defaults. When all runs resolve to a
  // different face, their empty CSS struts can add a pixel to every line.
  for (const p of content.querySelectorAll<HTMLElement>("p,li")) {
    const runs = p.querySelectorAll<HTMLElement>("[data-office-script]");
    const face = runs[0]?.style.fontFamily;
    if (!face || Array.from(runs).some(run => run.style.fontFamily !== face)) continue;
    p.style.fontFamily = face;
    for (const span of p.querySelectorAll<HTMLElement>("span[data-node-id]")) span.style.fontFamily = face;
  }
  const view = content.ownerDocument.defaultView!;
  const fonts = [...content.querySelectorAll<HTMLElement>("p,li,span")].map(node => {
    const css = view.getComputedStyle(node), size = parseFloat(css.fontSize), line = parseFloat(css.lineHeight);
    const song = node.dataset.officeScript === "east-asia" &&
      /^"?(?:SimSun|宋体)"?(?:,|$)/i.test(css.fontFamily) && css.letterSpacing === "normal" &&
      Number(css.fontWeight) < 600;
    return { node, size, line: Number.isFinite(line) ? line : size * 1.2, song };
  });
  const reduction = properties.lineSpacingReduction ?? 0, maxPasses = input.maxPasses ?? 12; let scale = properties.fontScale ?? 1, width = input.width, height = input.height;
  const apply = (): void => {
    for (const font of fonts) {
      const size = font.size * scale;
      font.node.style.fontSize = size + "px";
      if (font.song) {
        const spacing = songAdvanceAdjustment(size);
        font.node.style.letterSpacing = Math.abs(spacing) > 0.0001 ? spacing + "px" : "";
      }
      if (reduction || scale !== 1) font.node.style.lineHeight = font.line * scale * (1 - reduction) + "px";
    }
    content.dataset.presentationFontScale = String(scale);
  };
  const hanging = (): void => { if (!input.rotated && content.style.writingMode !== "vertical-rl") applyPresentationHangingPunctuation(content); };
  apply(); hanging();
  if (properties.autoFit === "normal") for (let pass = 0; pass < maxPasses; pass++) { const metrics = measure(content); if (metrics.contentWidth <= metrics.availableWidth + 1 && metrics.contentHeight <= metrics.availableHeight + 1) break; scale = nextPresentationV3FontScale(scale, metrics); apply(); hanging(); }
  if (properties.autoFit === "shape") for (let pass = 0; pass < maxPasses; pass++) { const metrics = measure(content); if (metrics.contentWidth <= metrics.availableWidth + 1 && metrics.contentHeight <= metrics.availableHeight + 1) break; const size = growPresentationV3TextBox(width, height, metrics); if (!Number.isFinite(size.width) || !Number.isFinite(size.height) || size.width > 1_000_000 || size.height > 1_000_000) throw new DocumentError("ResourceLimitExceeded", "Text auto-fit exceeds its geometry budget."); width = size.width; height = size.height; input.resize(width, height); hanging(); }
  content.dataset.presentationTextAutoFit = properties.autoFit ?? "none";
  const typography = new PresentationTypography(); typography.alignTextBox(content, input.anchor, input.rotated); typography.applySyntheticBold(content);
}
