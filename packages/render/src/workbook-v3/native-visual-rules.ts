import { DocumentError } from "@doffi/core";
import type { WorkbookRange } from "@doffi/core";
import type { WorkbookCanvasRect } from "./cell-painter.js";
/** Canvas projections, structurally matching the core's readVisualRules RPC.
 * Persisted thresholds/formulas remain exclusively in the core shared model. */
export type WorkbookCanvasNativeIconSet = "3Arrows" | "3ArrowsGray" | "3Flags" | "3TrafficLights1" | "3TrafficLights2" | "3Signs" | "3Symbols" | "3Symbols2" | "4Arrows" | "4ArrowsGray" | "4RedToBlack" | "4Rating" | "4TrafficLights" | "5Arrows" | "5ArrowsGray" | "5Rating" | "5Quarters" | "3Stars" | "3Triangles" | "5Boxes" | "NoIcons";
export interface WorkbookCanvasNativeIcon { readonly set: WorkbookCanvasNativeIconSet; readonly index: number }
interface NativeRuleBase {
  readonly ruleId: string; readonly sheetId: string; readonly ranges: readonly WorkbookRange[]; readonly origin: { readonly row: number; readonly column: number };
  readonly priority: number; readonly showValue: boolean; readonly stopIfTrue: boolean; readonly dialect: "legacy" | "x14"; readonly activeFormula?: string;
}
export type WorkbookCanvasNativeVisualRule = NativeRuleBase & (
  | { readonly kind: "dataBar"; readonly minimum: number; readonly maximum: number; readonly minLength: number; readonly maxLength: number;
      readonly fillClass: string; readonly gradient: boolean; readonly border: boolean; readonly borderClass?: string; readonly direction: "context" | "leftToRight" | "rightToLeft";
      readonly axisPosition: "none" | "automatic" | "middle"; readonly axisClass?: string; readonly negativeBarColorSameAsPositive: boolean; readonly negativeFillClass?: string;
      readonly negativeBarBorderColorSameAsPositive: boolean; readonly negativeBorderClass?: string }
  | { readonly kind: "iconSet"; readonly iconSet: WorkbookCanvasNativeIconSet; readonly cuts: readonly { readonly value: number; readonly gte: boolean }[]; readonly icons: readonly WorkbookCanvasNativeIcon[] }
);
export interface WorkbookCanvasVisualRulesResponse {
  readonly rules: readonly WorkbookCanvasNativeVisualRule[];
  readonly cells: readonly { readonly row: number; readonly column: number; readonly ruleIds: readonly string[] }[];
  readonly issues: readonly { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }[];
}
const sets = new Set<string>(["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes", "NoIcons"]);
export function workbookNativeIconCount(set: string): number { if (!sets.has(set)) throw new DocumentError("InvalidDocument", "Unknown native icon set."); return set === "NoIcons" ? 0 : Number(set[0]); }
export interface WorkbookNativeIconDrawing { readonly kind: "none" | "arrow" | "flag" | "circle" | "triangle" | "diamond" | "check" | "cross" | "exclamation" | "rating" | "quarters" | "star" | "boxes" | "dash"; readonly color: string; readonly angle?: number; readonly circled?: boolean; readonly housed?: boolean; readonly filled?: number }
const RED = "#d44b4b", YELLOW = "#e4b739", GREEN = "#51a66a", BLUE = "#24567a", GRAY = "#b6b6b6";
/** Source identity and low-to-high semantics follow Microsoft ST_IconSetType's
 * reference figures. Vector paths are first-party, not embedded Office bitmaps. */
export function describeWorkbookNativeIcon(icon: WorkbookCanvasNativeIcon): WorkbookNativeIconDrawing {
  const count = workbookNativeIconCount(icon.set), index = icon.index;
  if (!Number.isSafeInteger(index) || index < 0 || index >= Math.max(1, count)) throw new DocumentError("InvalidDocument", "Native icon index is outside its set.");
  if (icon.set === "NoIcons") return { kind: "none", color: "transparent" };
  if (/Arrows/.test(icon.set)) { const angle = count === 3 ? [180, 90, 0][index]! : count === 4 ? [180, 135, 45, 0][index]! : [180, 135, 90, 45, 0][index]!; return { kind: "arrow", angle, color: /Gray/.test(icon.set) ? GRAY : index === 0 ? RED : index === count - 1 ? GREEN : YELLOW }; }
  if (icon.set === "3Flags") return { kind: "flag", color: [RED, YELLOW, GREEN][index]! };
  if (icon.set === "3TrafficLights1" || icon.set === "3TrafficLights2") return { kind: "circle", color: [RED, YELLOW, GREEN][index]!, housed: icon.set === "3TrafficLights2" };
  if (icon.set === "3Signs") return { kind: ["diamond", "triangle", "circle"][index] as "diamond" | "triangle" | "circle", color: [RED, YELLOW, GREEN][index]! };
  if (icon.set === "3Symbols" || icon.set === "3Symbols2") return { kind: ["cross", "exclamation", "check"][index] as "cross" | "exclamation" | "check", color: [RED, YELLOW, GREEN][index]!, circled: icon.set === "3Symbols" };
  if (icon.set === "4RedToBlack") return { kind: "circle", color: ["#000000", "#aaaaaa", "#e89494", "#e32626"][index]! };
  if (icon.set === "4TrafficLights") return { kind: "circle", color: ["#333333", RED, YELLOW, GREEN][index]! };
  if (icon.set === "4Rating" || icon.set === "5Rating") return { kind: "rating", color: BLUE, filled: index + (icon.set === "4Rating" ? 1 : 0) };
  if (icon.set === "5Quarters") return { kind: "quarters", color: "#000000", filled: index };
  if (icon.set === "3Stars") return { kind: "star", color: "#e3b238", filled: index / 2 };
  if (icon.set === "3Triangles") return { kind: index === 1 ? "dash" : "triangle", color: [RED, YELLOW, GREEN][index]!, angle: index === 0 ? 180 : 0 };
  return { kind: "boxes", color: BLUE, filled: index };
}
export function selectWorkbookNativeIcon(rule: Extract<WorkbookCanvasNativeVisualRule, { kind: "iconSet" }>, value: number): WorkbookCanvasNativeIcon {
  if (!Number.isFinite(value) || rule.icons.length !== rule.cuts.length + 1 || !rule.icons.length) throw new DocumentError("InvalidDocument", "Invalid resolved icon thresholds.");
  let index = 0;
  for (const [at, cut] of rule.cuts.entries()) { if (!Number.isFinite(cut.value)) throw new DocumentError("InvalidDocument", "Nonfinite icon threshold."); if (value > cut.value || value === cut.value && cut.gte) index = at + 1; }
  return rule.icons[index]!;
}
export interface WorkbookNativeBarGeometry { readonly start: number; readonly end: number; readonly axis?: number; readonly negative: boolean }
/** Relative geometry keeps native 10/90 lengths and axis/sign direction apart.
 * It does not freeze any imported min/max; the Worker resolves them per revision. */
export function workbookNativeBarGeometry(value: number, rule: Extract<WorkbookCanvasNativeVisualRule, { kind: "dataBar" }>, rightToLeft = false): WorkbookNativeBarGeometry {
  const min = rule.minimum, max = rule.maximum, low = rule.minLength / 100, high = rule.maxLength / 100;
  if (![value, min, max, low, high].every(Number.isFinite) || min >= max || low < 0 || high > 1 || low > high) throw new DocumentError("InvalidDocument", "Invalid resolved data-bar endpoints.");
  const clamp = (n: number): number => Math.max(0, Math.min(1, n)), negative = value < 0;
  const proportion = (n: number, from: number, to: number): number => { const scale = Math.max(Math.abs(n), Math.abs(from), Math.abs(to), 1); return clamp((n / scale - from / scale) / (to / scale - from / scale)); };
  const axisMode = rule.dialect === "legacy" ? "none" : rule.axisPosition;
  let start = 0, end: number, axis: number | undefined;
  if (axisMode === "none") end = low + proportion(value, min, max) * (high - low);
  else {
    axis = axisMode === "middle" ? .5 : min < 0 && max > 0 ? proportion(0, min, max) : max <= 0 ? 1 : 0;
    start = axis;
    const capacity = axisMode === "middle" ? high / 2 : (negative ? axis : 1 - axis) * high;
    const amount = negative ? proportion(-value, Math.max(0, -max), Math.max(0, -min)) : proportion(value, Math.max(0, min), Math.max(0, max));
    const length = value === 0 ? 0 : Math.min(capacity, low + amount * Math.max(0, capacity - low));
    end = start + (negative ? -length : length);
    if (axisMode === "automatic" && !(min < 0 && max > 0)) axis = undefined;
  }
  const rtl = rule.direction === "rightToLeft" || rule.direction === "context" && rightToLeft;
  return { start: rtl ? 1 - start : start, end: rtl ? 1 - end : end, ...(axis === undefined ? {} : { axis: rtl ? 1 - axis : axis }), negative };
}
export function paintWorkbookNativeIcon(ctx: CanvasRenderingContext2D, icon: WorkbookCanvasNativeIcon, x: number, y: number, size: number): void {
  const drawing = describeWorkbookNativeIcon(icon); if (drawing.kind === "none" || size <= 0) return;
  ctx.save(); ctx.translate(x + size / 2, y + size / 2); ctx.scale(size / 16, size / 16); ctx.fillStyle = drawing.color; ctx.strokeStyle = "#555555"; ctx.lineWidth = 1; ctx.lineJoin = "round"; ctx.lineCap = "round";
  const polygon = (points: readonly (readonly number[])[]): void => { ctx.beginPath(); points.forEach((point, index) => index ? ctx.lineTo(point[0]!, point[1]!) : ctx.moveTo(point[0]!, point[1]!)); ctx.closePath(); };
  const circle = (): void => { ctx.beginPath(); ctx.arc(0, 0, 6.5, 0, Math.PI * 2); };
  if (drawing.kind === "arrow") { ctx.rotate((drawing.angle ?? 0) * Math.PI / 180); polygon([[0, -7], [7, 0], [3, 0], [3, 7], [-3, 7], [-3, 0], [-7, 0]]); ctx.fill(); ctx.stroke(); }
  else if (drawing.kind === "circle") { if (drawing.housed) { ctx.fillStyle = "#101010"; ctx.fillRect(-8, -8, 16, 16); ctx.fillStyle = drawing.color; } circle(); ctx.fill(); ctx.stroke(); }
  else if (drawing.kind === "triangle") { ctx.rotate((drawing.angle ?? 0) * Math.PI / 180); polygon([[0, -6], [7, 6], [-7, 6]]); ctx.fill(); ctx.stroke(); }
  else if (drawing.kind === "diamond") { polygon([[0, -7], [7, 0], [0, 7], [-7, 0]]); ctx.fill(); ctx.stroke(); }
  else if (drawing.kind === "flag") { ctx.strokeStyle = "#777777"; ctx.lineWidth = 1.7; ctx.beginPath(); ctx.moveTo(-5, 7); ctx.lineTo(-5, -7); ctx.stroke(); polygon([[-5, -7], [6, -5], [2, -1], [-5, -2]]); ctx.fill(); ctx.stroke(); }
  else if (drawing.kind === "dash") { ctx.fillRect(-7, -2, 14, 4); ctx.strokeRect(-7, -2, 14, 4); }
  else if (drawing.kind === "check" || drawing.kind === "cross" || drawing.kind === "exclamation") {
    if (drawing.circled) { circle(); ctx.fill(); ctx.stroke(); ctx.strokeStyle = "#ffffff"; ctx.fillStyle = "#ffffff"; } else ctx.strokeStyle = drawing.color;
    ctx.lineWidth = 2.3; ctx.beginPath();
    if (drawing.kind === "check") { ctx.moveTo(-4, 0); ctx.lineTo(-1, 3.5); ctx.lineTo(5, -4); ctx.stroke(); }
    else if (drawing.kind === "cross") { ctx.moveTo(-3.5, -3.5); ctx.lineTo(3.5, 3.5); ctx.moveTo(3.5, -3.5); ctx.lineTo(-3.5, 3.5); ctx.stroke(); }
    else { ctx.moveTo(0, -4); ctx.lineTo(0, .5); ctx.stroke(); ctx.beginPath(); ctx.arc(0, 4, 1.2, 0, Math.PI * 2); ctx.fillStyle = drawing.circled ? "#fff" : drawing.color; ctx.fill(); }
  } else if (drawing.kind === "rating") { for (let i = 0; i < 4; i++) { ctx.fillStyle = i < (drawing.filled ?? 0) ? drawing.color : "#c6c6c6"; ctx.fillRect(-7 + i * 4, 6 - (i + 1) * 3.5, 3, (i + 1) * 3.5); } }
  else if (drawing.kind === "quarters") { circle(); ctx.fillStyle = "#fff"; ctx.fill(); if (drawing.filled) { ctx.beginPath(); ctx.moveTo(0, 0); ctx.arc(0, 0, 6.5, -Math.PI / 2, -Math.PI / 2 + drawing.filled * Math.PI / 2); ctx.closePath(); ctx.fillStyle = drawing.color; ctx.fill(); } circle(); ctx.stroke(); }
  else if (drawing.kind === "star") { const points = Array.from({ length: 10 }, (_, i) => { const radius = i % 2 ? 3.2 : 7, angle = i * Math.PI / 5 - Math.PI / 2; return [Math.cos(angle) * radius, Math.sin(angle) * radius]; }); polygon(points); ctx.fillStyle = "#eeeeee"; ctx.fill(); ctx.save(); ctx.clip(); ctx.fillStyle = drawing.color; ctx.fillRect(-8, -8, 16 * (drawing.filled ?? 0), 16); ctx.restore(); polygon(points); ctx.stroke(); }
  else if (drawing.kind === "boxes") { for (let i = 0; i < 4; i++) { const x = i % 2 ? 1 : -7, y = i < 2 ? 1 : -7; ctx.fillStyle = i < (drawing.filled ?? 0) ? drawing.color : "#ffffff"; ctx.fillRect(x, y, 6, 6); ctx.strokeStyle = i < (drawing.filled ?? 0) ? drawing.color : "#cccccc"; ctx.strokeRect(x, y, 6, 6); } }
  ctx.restore();
}
export function paintWorkbookNativeVisual(ctx: CanvasRenderingContext2D, box: WorkbookCanvasRect, value: number, rule: WorkbookCanvasNativeVisualRule, color: (cssClass: string) => string, rightToLeft = false, fontSize = 14.667): number {
  if (rule.kind === "iconSet") { const icon = selectWorkbookNativeIcon(rule, value); if (icon.set === "NoIcons") return 0; const size = Math.max(0, Math.min(box.height - 4, box.width - 4, Math.max(12, fontSize))); paintWorkbookNativeIcon(ctx, icon, rightToLeft ? box.x + box.width - size - 2 : box.x + 2, box.y + (box.height - size) / 2, size); return size + 4; }
  const geometry = workbookNativeBarGeometry(value, rule, rightToLeft), usable = Math.max(0, box.width - 4), first = box.x + 2 + geometry.start * usable, last = box.x + 2 + geometry.end * usable;
  const fillClass = geometry.negative && !rule.negativeBarColorSameAsPositive ? rule.negativeFillClass : rule.fillClass;
  if (!fillClass) throw new DocumentError("InvalidDocument", "A native data bar is missing its required fill.");
  const fill = color(fillClass), height = Math.max(0, box.height - 6), width = Math.abs(last - first);
  ctx.save();
  try {
  if (rule.gradient && width) { const gradient = ctx.createLinearGradient(first, 0, last, 0); gradient.addColorStop(0, fill); gradient.addColorStop(1, "#ffffff"); ctx.fillStyle = gradient; } else ctx.fillStyle = fill;
  ctx.fillRect(Math.min(first, last), box.y + 3, width, height);
  if (rule.border && width) { const border = geometry.negative && !rule.negativeBarBorderColorSameAsPositive ? rule.negativeBorderClass : rule.borderClass; if (!border) throw new DocumentError("InvalidDocument", "A native data bar is missing its required border."); ctx.strokeStyle = color(border); ctx.lineWidth = 1; ctx.strokeRect(Math.min(first, last) + .5, box.y + 3.5, Math.max(0, width - 1), Math.max(0, height - 1)); }
  if (geometry.axis !== undefined) { if (!rule.axisClass) throw new DocumentError("InvalidDocument", "A native data bar is missing its required axis color."); const x = box.x + 2 + geometry.axis * usable; ctx.strokeStyle = color(rule.axisClass); ctx.lineWidth = 1; ctx.beginPath(); ctx.moveTo(x + .5, box.y + 2); ctx.lineTo(x + .5, box.y + box.height - 2); ctx.stroke(); }
  } finally { ctx.restore(); }
  return 0;
}
