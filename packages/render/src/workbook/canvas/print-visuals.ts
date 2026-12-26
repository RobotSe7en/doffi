import { DocumentError } from "@doffi/core";
import type { WorkbookResolvedVisualRule } from "@doffi/core";
import { WorkbookCanvasCellPainter } from "./cell-painter.js";
import { paintWorkbookNativeVisual } from "./native-visual-rules.js";
/** Current canonical rule projections for complete workbook output. */
export interface WorkbookPrintOverlays {
  readonly themeCss: string;
  readonly sheets: readonly {
    readonly sheetId: string;
    readonly rules: readonly WorkbookResolvedVisualRule[];
    readonly cells: readonly { readonly row: number; readonly column: number; readonly value: number; readonly ruleIds: readonly string[] }[];
    readonly issues: readonly { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }[];
  }[];
  readonly maxPixels: number;
  readonly maxNodes: number;
  readonly scale: number;
}

/** Adds current native rule paint to full print pages without importing Office
 * again. Traversal includes each isolated print page's open shadow root. */
export function paintWorkbookPrintVisuals(document: Document, payload: WorkbookPrintOverlays): () => void {
  if (!Number.isSafeInteger(payload.maxPixels) || payload.maxPixels < 0 || !Number.isSafeInteger(payload.maxNodes) || payload.maxNodes < 1 || !Number.isFinite(payload.scale) || payload.scale < 1 || payload.scale > 4) throw new DocumentError("InvalidOperation", "Invalid workbook paint budget.");
  const roots: (Document | ShadowRoot)[] = [document], windows: HTMLElement[] = []; let nodes = 0;
  for (let index = 0; index < roots.length; index++) for (const element of roots[index]!.querySelectorAll<HTMLElement>("*")) { nodes++; if (element.shadowRoot) roots.push(element.shadowRoot); if (element.dataset.officeView === "workbook-window") windows.push(element); }
  const painter = new WorkbookCanvasCellPainter(document, { sheets: [], strings: [""], styles: [], dateSystem: "1900" }, payload.themeCss);
  const plans: { cell: HTMLElement; value: number; rules: WorkbookPrintOverlays["sheets"][number]["rules"]; width: number; height: number; rtl: boolean; alignment: string }[] = [];
  let pixels = 0;
  for (const sheet of payload.sheets) {
    const points = new Map(sheet.cells.map(cell => [cell.row * 16384 + cell.column, cell])), rules = new Map(sheet.rules.map(rule => [rule.ruleId, rule]));
    for (const window of windows) if (window.dataset.sheetId === sheet.sheetId) for (const cell of window.querySelectorAll<HTMLElement>('[data-office-view="workbook-cell"]')) {
      const point = points.get(Number(cell.dataset.row) * 16384 + Number(cell.dataset.column)); if (!point) continue;
      const style = document.defaultView!.getComputedStyle(cell), width = Number.parseFloat(style.width), height = Number.parseFloat(style.height);
      if (!(width > 0 && height > 0)) continue;
      const selected = point.ruleIds.map(id => { const rule = rules.get(id); if (!rule) throw new DocumentError("InvalidDocument", "Missing resolved visual rule."); return rule; });
      if (!selected.length) continue;
      pixels += Math.ceil(width * payload.scale) * Math.ceil(height * payload.scale); nodes += 2;
      if (pixels > payload.maxPixels || nodes > payload.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook rule paint exceeds its pixel or node budget.");
      plans.push({ cell, value: point.value, rules: selected, width, height, rtl: window.dir === "rtl", alignment: style.textAlign });
    }
  }
  const cleanup: (() => void)[] = [];
  const dispose = (): void => { for (const clear of cleanup.splice(0).reverse()) clear(); };
  try {
    for (const plan of plans) {
      const { cell, width, height } = plan, canvas = document.createElement("canvas"), content = document.createElement("span"), children = [...cell.childNodes];
      canvas.dataset.doffiWorkbookPrintVisual = ""; canvas.width = Math.ceil(width * payload.scale); canvas.height = Math.ceil(height * payload.scale); canvas.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%;pointer-events:none;z-index:0";
      canvas.setAttribute("aria-hidden", "true"); content.style.cssText = "position:relative;z-index:1"; content.append(...children); cell.append(canvas, content);
      cleanup.push(() => { cell.replaceChildren(...children); canvas.width = canvas.height = 0; });
      const ctx = canvas.getContext("2d"); if (!ctx) throw new DocumentError("UnsupportedFeature", "Standard Canvas 2D is unavailable.");
      ctx.scale(payload.scale, payload.scale);
      let padding = 0;
      for (const rule of plan.rules) { padding = Math.max(padding, paintWorkbookNativeVisual(ctx, { x: 0, y: 0, width, height }, plan.value, rule, cssClass => { const style = painter.classStyle(cssClass); if (!style["--office-scale-color"]) throw new DocumentError("InvalidDocument", "Missing native visual color."); return painter.color(style, "--office-scale", "#000000"); }, plan.rtl)); if (!rule.showValue) content.style.visibility = "hidden"; }
      if (padding && (plan.rtl ? plan.alignment === "right" : plan.alignment === "left" || plan.alignment === "start")) { content.style.display = "block"; content.style.transform = `translateX(${plan.rtl ? -padding : padding}px)`; }
    }
    return dispose;
  } catch (error) { dispose(); throw error; }
}
