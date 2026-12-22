import { areaKey } from "./owned-record.js";
import type { WorkbookScaleStatistics } from "../workbook/rule-reader.js";
import type { RangeTask } from "./range-task.js";
import { copyFormula } from "../workbook/formula-rewrite.js";
import type { WorkbookRange, WorkbookCoordinate } from "../contracts/workbook.js";

export type WorkbookV3IconSetName =
  | "3Arrows" | "3ArrowsGray" | "3Flags" | "3TrafficLights1" | "3TrafficLights2"
  | "3Signs" | "3Symbols" | "3Symbols2" | "4Arrows" | "4ArrowsGray" | "4RedToBlack"
  | "4Rating" | "4TrafficLights" | "5Arrows" | "5ArrowsGray" | "5Rating" | "5Quarters"
  | "3Stars" | "3Triangles" | "5Boxes" | "NoIcons";
export interface WorkbookV3IconReference { readonly set: WorkbookV3IconSetName; readonly index: number }
/** Persisted thresholds retain their kind. gte is preserved even where inert.
 * val text/unknown extension bytes remain in nativeParts, not a second XML model. */
export type WorkbookV3VisualThreshold = { readonly gte: boolean } & (
  | { readonly type: "num" | "percent" | "percentile"; readonly value: number }
  | { readonly type: "min" | "max" | "autoMin" | "autoMax" }
  | { readonly type: "formula"; readonly expression: string }
);
/** Colors use the existing first-party XlsxStyles.scaleColor class convention:
 * --office-scale-color / --office-scale-tint / --office-scale-native-alpha.
 * The render helper resolves the .xlsx-theme ancestor; core need not copy tint. */
export interface WorkbookV3VisualRuleBase {
  readonly ruleId: string;
  readonly sheetId: string;
  readonly ranges: readonly WorkbookRange[];
  readonly origin: WorkbookCoordinate;
  readonly priority: number;
  readonly showValue: boolean;
  readonly stopIfTrue: boolean;
  readonly dialect: "legacy" | "x14";
  /** Extension-only activePresent/formula, evaluated per target coordinate. */
  readonly activeFormula?: string;
}
export interface WorkbookV3DataBarParameters {
  readonly minLength: number;
  readonly maxLength: number;
  readonly fillClass: string;
  readonly gradient: boolean;
  readonly border: boolean;
  readonly borderClass?: string;
  readonly direction: "context" | "leftToRight" | "rightToLeft";
  readonly axisPosition: "none" | "automatic" | "middle";
  readonly axisClass?: string;
  readonly negativeBarColorSameAsPositive: boolean;
  readonly negativeFillClass?: string;
  readonly negativeBarBorderColorSameAsPositive: boolean;
  readonly negativeBorderClass?: string;
}
export type WorkbookV3NativeVisualRule = WorkbookV3VisualRuleBase & (
  | WorkbookV3DataBarParameters & { readonly kind: "dataBar"; readonly thresholds: readonly [WorkbookV3VisualThreshold, WorkbookV3VisualThreshold] }
  | { readonly kind: "iconSet"; readonly thresholds: readonly WorkbookV3VisualThreshold[];
      readonly iconSet: WorkbookV3IconSetName; readonly percent: boolean; readonly reverse: boolean;
      /** Present only for x14 custom=true; source reverse is preserved but ignored. */
      readonly customIcons?: readonly WorkbookV3IconReference[] }
);
/** Worker result reuses fixed source paint parameters but never source thresholds.
 * Only the chosen numeric endpoints/cuts are sent to the Canvas compositor. */
export type WorkbookV3ResolvedVisualRule = WorkbookV3VisualRuleBase & (
  | WorkbookV3DataBarParameters & { readonly kind: "dataBar"; readonly minimum: number; readonly maximum: number }
  | { readonly kind: "iconSet"; readonly iconSet: WorkbookV3IconSetName;
      /** Exactly icons.length-1 transitions: source cfvo[0] is the lowest bucket. */
      readonly cuts: readonly { readonly value: number; readonly gte: boolean }[];
      /** Low to high, already reversed for reverse=true, unless custom=true. */
      readonly icons: readonly WorkbookV3IconReference[] }
);
export interface WorkbookV3VisualRuleReadResponse {
  readonly rules: readonly WorkbookV3ResolvedVisualRule[];
  /** Only eligible cells. Rule IDs remain in ascending priority order. */
  readonly cells: readonly { readonly row: number; readonly column: number; readonly ruleIds: readonly string[] }[];
  readonly issues: readonly { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }[];
}
export interface WorkbookV3VisualRuleReader {
  readVisualRules(sheetId: string, coordinates: readonly WorkbookCoordinate[]): Promise<WorkbookV3VisualRuleReadResponse>;
}

import { DocumentError } from "../errors.js";
import { createWorkbookScalarEvaluator } from "../workbook/scalar.js";
import { parseFormula } from "../workbook/formula.js";
import { workbookExpressionDependencies } from "../workbook/expression-dependencies.js";
import { DEFAULT_WORKBOOK_RULE_LIMITS } from "../workbook/rule-reader.js";
import type { WorkbookRuleReadResponse } from "../workbook/rule-reader.js";
import type { WorkbookReferenceArea } from "../workbook/reference.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookFormulaBridge } from "./formula-bridge.js";

export const WORKBOOK_V3_ICON_SETS: readonly WorkbookV3IconSetName[] = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes", "NoIcons"];
export function workbookV3IconCount(name: WorkbookV3IconSetName): number { return name === "NoIcons" ? 1 : Number(name[0]); }
const inside = (rule: WorkbookV3VisualRuleBase, coordinate: WorkbookCoordinate): boolean => rule.ranges.some(range => coordinate.row >= range.from.row && coordinate.row <= range.to.row && coordinate.column >= range.from.column && coordinate.column <= range.to.column);
const interpolate = (a: number, b: number, ratio: number): number => { const scale = Math.max(Math.abs(a), Math.abs(b), 1); return Math.max(-1, Math.min(1, a / scale * (1 - ratio) + b / scale * ratio)) * scale; };
/** Validate source definitions independently of the permissive style token value
 * envelope. Native syntax admission additionally occurs in the Office adapter. */
export function validateWorkbookV3VisualRule(rule: WorkbookV3NativeVisualRule): void {
  const invalid = (): never => { throw new DocumentError("InvalidDocument", "Invalid workbook visual rule."); };
  if (!rule || typeof rule !== "object" || !["dataBar", "iconSet"].includes(rule.kind) || typeof rule.ruleId !== "string" || !rule.ruleId || typeof rule.sheetId !== "string" || !rule.sheetId || !["legacy", "x14"].includes(rule.dialect) || !Number.isSafeInteger(rule.priority) || rule.priority < 1 || !Array.isArray(rule.ranges) || !rule.ranges.length || rule.ranges.length > 10000 || typeof rule.showValue !== "boolean" || typeof rule.stopIfTrue !== "boolean") invalid();
  const point = (coordinate: WorkbookCoordinate): void => { if (!coordinate || !Number.isSafeInteger(coordinate.row) || !Number.isSafeInteger(coordinate.column) || coordinate.row < 0 || coordinate.row >= 1048576 || coordinate.column < 0 || coordinate.column >= 16384) invalid(); };
  point(rule.origin); for (const range of rule.ranges) { point(range.from); point(range.to); if (range.to.row < range.from.row || range.to.column < range.from.column) invalid(); }
  if (!Array.isArray(rule.thresholds) || rule.thresholds.length !== (rule.kind === "dataBar" ? 2 : rule.iconSet === "NoIcons" ? rule.thresholds.length : workbookV3IconCount(rule.iconSet)) || rule.thresholds.length < 2 || rule.thresholds.length > 5) invalid();
  const formula = (source: string): void => { if (typeof source !== "string" || !source.startsWith("=") || source.length > 8192) invalid(); parseFormula(source, rule.origin); };
  if (rule.activeFormula !== undefined) formula(rule.activeFormula);
  for (const threshold of rule.thresholds) {
    if (!threshold || typeof threshold.gte !== "boolean" || !["num", "percent", "percentile", "min", "max", "autoMin", "autoMax", "formula"].includes(threshold.type)) invalid();
    if (["autoMin", "autoMax"].includes(threshold.type) && rule.dialect !== "x14" || rule.kind === "iconSet" && ["min", "max", "autoMin", "autoMax"].includes(threshold.type)) invalid();
    if (threshold.type === "formula") formula(threshold.expression);
    else if (threshold.type === "num" || threshold.type === "percent" || threshold.type === "percentile") { if (!Number.isFinite(threshold.value) || threshold.type !== "num" && (threshold.value < 0 || threshold.value > 100)) invalid(); }
  }
  const color = (value: string | undefined): void => { if (typeof value !== "string" || !/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(value)) invalid(); };
  if (rule.kind === "dataBar") {
    if (!Number.isInteger(rule.minLength) || !Number.isInteger(rule.maxLength) || rule.minLength < 0 || rule.maxLength > 100 || rule.maxLength < rule.minLength || !["context", "leftToRight", "rightToLeft"].includes(rule.direction) || !["none", "automatic", "middle"].includes(rule.axisPosition) || typeof rule.border !== "boolean" || typeof rule.gradient !== "boolean" || typeof rule.negativeBarColorSameAsPositive !== "boolean" || typeof rule.negativeBarBorderColorSameAsPositive !== "boolean") invalid();
    color(rule.fillClass); if (rule.border) color(rule.borderClass); if (!rule.negativeBarColorSameAsPositive) color(rule.negativeFillClass); if (rule.border && !rule.negativeBarBorderColorSameAsPositive) color(rule.negativeBorderClass); if (rule.axisPosition !== "none") color(rule.axisClass);
  } else {
    if (!WORKBOOK_V3_ICON_SETS.includes(rule.iconSet) || typeof rule.percent !== "boolean" || typeof rule.reverse !== "boolean") invalid();
    if (rule.customIcons) {
      if (rule.customIcons.length !== rule.thresholds.length || rule.dialect !== "x14") invalid();
      for (const icon of rule.customIcons) if (!WORKBOOK_V3_ICON_SETS.includes(icon.set) || !Number.isSafeInteger(icon.index) || icon.index < 0 || icon.index >= workbookV3IconCount(icon.set)) invalid();
    }
  }
}
interface CachedRule { readonly revision: number; readonly resolved?: WorkbookV3ResolvedVisualRule; readonly reason?: string }
/** Revision-bound rule statistics remain Worker-owned. Only numeric endpoints,
 * small icon references and eligible visible coordinates cross the RPC. */
export class WorkbookVisualRuleEngine implements WorkbookV3VisualRuleReader {
  private readonly cache = new Map<string, CachedRule>();
  constructor(private readonly store: ColumnarWorkbookStore, private readonly formulas: WorkbookFormulaBridge, private readonly loadAreas: (areas: readonly WorkbookReferenceArea[]) => Promise<void>, private readonly scalarRules: (sheetId: string, coordinates: readonly WorkbookCoordinate[]) => Promise<WorkbookRuleReadResponse>) {
    const identities = new Set<string>();
    for (const rule of store.shared.visualRules ?? []) { validateWorkbookV3VisualRule(rule); store.sheet(rule.sheetId); if (identities.has(rule.ruleId)) throw new DocumentError("InvalidDocument", "Duplicate visual rule identity."); identities.add(rule.ruleId); }
  }
  private async prepare(rule: WorkbookV3NativeVisualRule, coordinates: readonly WorkbookCoordinate[], streamed: boolean): Promise<void> {
    const areas: WorkbookReferenceArea[] = streamed ? [] : rule.ranges.map(range => ({ sheetId: rule.sheetId, ...range }));
    let steps = 0;
    const add = (expression: string, coordinate: WorkbookCoordinate): void => { const relocated = copyFormula(expression, rule.origin, coordinate); workbookExpressionDependencies(this.formulas.model, parseFormula(relocated, coordinate), { sheetId: rule.sheetId, ...coordinate }, () => { if (++steps > DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps) throw new DocumentError("ResourceLimitExceeded", "Visual rule dependencies exceed their budget."); }, area => areas.push(area)); };
    for (const threshold of rule.thresholds) if (threshold.type === "formula") add(threshold.expression, rule.origin);
    if (rule.activeFormula) for (const coordinate of coordinates) add(rule.activeFormula, coordinate);
    const formulaCells = this.formulas.formulaLocations(areas);
    areas.push(...this.formulas.requiredAreas(formulaCells));
    const unique = new Map(areas.map(area => [areaKey(area), area])); let cells = 0;
    for (const area of unique.values()) { cells += (area.to.row - area.from.row + 1) * (area.to.column - area.from.column + 1); if (cells > DEFAULT_WORKBOOK_RULE_LIMITS.maxValues) throw new DocumentError("ResourceLimitExceeded", "Visual rule sampling exceeds the complete range budget."); }
    await this.loadAreas([...unique.values()]);
  }
  private async resolve(rule: WorkbookV3NativeVisualRule, task?: RangeTask, statistics?: WorkbookScaleStatistics): Promise<CachedRule> {
    const cached = this.cache.get(rule.ruleId); if (cached?.revision === this.store.revision) { if (cached.reason) throw new DocumentError("UnsupportedFeature", cached.reason); return cached; }
    const evaluator = createWorkbookScalarEvaluator(this.formulas.model, { maxCells: DEFAULT_WORKBOOK_RULE_LIMITS.maxValues, maxSteps: DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps });
    try {
      const samples: number[] = [], seen = new Set<number>(); let steps = 0;
      if (!statistics) for (const range of rule.ranges) for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) {
        if (task && seen.size % 256 === 0) await task.checkpoint();
        const key = row * 16384 + column; if (seen.has(key)) continue; seen.add(key);
        const value = evaluator.cell({ sheetId: rule.sheetId, row, column }); steps += value.steps;
        if (steps > DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps || seen.size > DEFAULT_WORKBOOK_RULE_LIMITS.maxValues) throw new DocumentError("ResourceLimitExceeded", "Visual rule evaluation exceeds its budget.");
        if (value.kind === "unavailable") throw new DocumentError("UnsupportedFeature", value.reason);
        if (value.value.type === "number") samples.push(value.value.value);
      }
      if (!(statistics?.count ?? samples.length)) throw new DocumentError("UnsupportedFeature", "empty-numeric-range");
      let minimum = statistics?.minimum ?? Infinity, maximum = statistics?.maximum ?? -Infinity; for (const value of samples) { minimum = Math.min(minimum, value); maximum = Math.max(maximum, value); }
      let sorted: number[] | undefined;
      const threshold = (source: WorkbookV3VisualThreshold): number => {
        switch (source.type) {
          case "min": return minimum; case "max": return maximum; case "autoMin": return Math.min(0, minimum); case "autoMax": return Math.max(0, maximum); case "num": return source.value;
          case "percent": return interpolate(minimum, maximum, source.value / 100);
          case "percentile": { if (statistics) return statistics.percentiles.get(source.value)!; sorted ??= samples.slice().sort((a, b) => a - b); const index = (sorted.length - 1) * source.value / 100, low = Math.floor(index); return interpolate(sorted[low]!, sorted[Math.min(sorted.length - 1, low + 1)]!, index - low); }
          case "formula": {
            if (rule.dialect === "x14" && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(source.expression.slice(1).trim())) return 0;
            const value = evaluator.evaluate(source.expression, { sheetId: rule.sheetId, ...rule.origin });
            if (value.kind !== "value" || value.value.type !== "number") throw new DocumentError("UnsupportedFeature", "non-numeric-threshold"); return value.value.value;
          }
        }
      };
      let resolved: WorkbookV3ResolvedVisualRule;
      if (rule.kind === "dataBar") {
        const from = threshold(rule.thresholds[0]), to = threshold(rule.thresholds[1]);
        if (!(from < to)) throw new DocumentError("UnsupportedFeature", from === to ? "equal-threshold-domain" : "invalid-threshold-order");
        const { thresholds: _thresholds, ...paint } = rule; resolved = { ...paint, minimum: from, maximum: to };
      } else {
        const cuts = rule.thresholds.slice(1).map(source => ({ value: threshold(source), gte: source.gte }));
        if (cuts.some((cut, index) => !Number.isFinite(cut.value) || index > 0 && cut.value < cuts[index - 1]!.value)) throw new DocumentError("UnsupportedFeature", "invalid-threshold-order");
        let icons: readonly WorkbookV3IconReference[] = rule.customIcons ?? Array.from({ length: rule.thresholds.length }, (_, index) => ({ set: rule.iconSet, index: rule.iconSet === "NoIcons" ? 0 : index }));
        if (rule.reverse && !rule.customIcons) icons = icons.slice().reverse();
        const { thresholds: _thresholds, percent: _percent, reverse: _reverse, customIcons: _custom, ...paint } = rule; resolved = { ...paint, cuts, icons };
      }
      const result = { revision: this.store.revision, resolved }; this.cache.set(rule.ruleId, result); return result;
    } finally { evaluator.dispose(); }
  }
  async readVisualRules(sheetId: string, coordinates: readonly WorkbookCoordinate[], task?: RangeTask, samples?: ReadonlyMap<string, WorkbookScaleStatistics>): Promise<WorkbookV3VisualRuleReadResponse> {
    this.store.sheet(sheetId);
    if (!Array.isArray(coordinates) || coordinates.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxCells) throw new DocumentError("ResourceLimitExceeded", "Visual viewport exceeds its coordinate budget.");
    const unique = new Set<string>(); for (const point of coordinates) { this.store.tileId(sheetId, point.row, point.column); const key = `${point.row}.${point.column}`; if (unique.has(key)) throw new DocumentError("InvalidOperation", "Duplicate visual viewport coordinate."); unique.add(key); }
    const definitions = (this.store.shared.visualRules ?? []).filter(rule => rule.sheetId === sheetId && coordinates.some(point => inside(rule, point))).slice().sort((a, b) => a.priority - b.priority);
    if (!definitions.length) return { rules: [], cells: [], issues: [] };
    if (definitions.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxRules) throw new DocumentError("ResourceLimitExceeded", "Visual rule count exceeds its budget.");
    // Complete all dependency admission before binding numeric projections.
    const unavailable = new Map<string, string>();
    for (const definition of definitions) {
      const cached = this.cache.get(definition.ruleId);
      if (cached?.revision === this.store.revision && !definition.activeFormula) continue;
      try { await this.prepare(definition, coordinates.filter(point => inside(definition, point)), !!samples?.has(definition.ruleId)); } catch (error) { unavailable.set(definition.ruleId, error instanceof Error ? error.message : "visual-rule-unavailable"); }
    }
    const revision = this.store.revision;
    const rules: WorkbookV3ResolvedVisualRule[] = [], issues: { ruleId: string; reason: string; row?: number; column?: number }[] = [], resolved = new Map<string, WorkbookV3ResolvedVisualRule>();
    for (const definition of definitions) {
      try { if (unavailable.has(definition.ruleId)) throw new DocumentError("ResourceLimitExceeded", unavailable.get(definition.ruleId)!); const result = await this.resolve(definition, task, samples?.get(definition.ruleId)); if (result.resolved) { rules.push(result.resolved); resolved.set(definition.ruleId, result.resolved); } }
      catch (error) { task?.guard(); const reason = error instanceof Error ? error.message : "visual-rule-unavailable"; this.cache.set(definition.ruleId, { revision: this.store.revision, reason }); issues.push({ ruleId: definition.ruleId, reason }); }
      if (definition.kind === "iconSet" && definition.dialect === "legacy" && definition.thresholds.slice(1).some(threshold => definition.percent ? ["num", "formula"].includes(threshold.type) : ["percent", "percentile"].includes(threshold.type))) issues.push({ ruleId: definition.ruleId, reason: "legacy-percent-type-ambiguity" });
    }
    const metadata = this.formulas.model.snapshot().metadata.workbook.sheets.find(sheet => sheet.sheetId === sheetId)!;
    const needsScalar = definitions.length > 0 && (metadata.conditionalRules?.some(rule => rule.stopIfTrue && definitions.some(definition => rule.priority < definition.priority)) ?? false);
    const scalar = needsScalar ? await this.scalarRules(sheetId, coordinates) : undefined, scalarByCell = new Map(scalar?.cells.map(cell => [`${cell.row}.${cell.column}`, cell]));
    const evaluator = createWorkbookScalarEvaluator(this.formulas.model);
    try {
      const cells: { row: number; column: number; ruleIds: string[] }[] = [];
      for (const point of coordinates) {
        const value = this.store.getCell(sheetId, point.row, point.column).value; if (typeof value !== "number") continue;
        const ruleIds: string[] = [], claimed = new Set<string>();
        for (const definition of definitions) {
          if (!inside(definition, point) || claimed.has(definition.kind)) continue;
          const stop = scalarByCell.get(`${point.row}.${point.column}`)?.conditional.find(result => { const rule = metadata.conditionalRules?.find(rule => rule.ruleId === result.ruleId); return rule?.stopIfTrue && rule.priority < definition.priority && result.state !== "miss"; });
          if (stop) { if (stop.state === "unavailable") issues.push({ ruleId: definition.ruleId, reason: "higher-priority-condition-unavailable", ...point }); continue; }
          if (definition.activeFormula) { const active = evaluator.evaluate(definition.activeFormula, { sheetId, ...definition.origin }, { at: { sheetId, ...point } }); if (active.kind !== "value" || active.value.type === "error") { issues.push({ ruleId: definition.ruleId, reason: "active-condition-unavailable", ...point }); claimed.add(definition.kind); continue; } if (!(active.value.type === "boolean" ? active.value.value : active.value.type === "number" && active.value.value !== 0)) continue; }
          claimed.add(definition.kind); if (resolved.has(definition.ruleId)) ruleIds.push(definition.ruleId); if (definition.stopIfTrue) break;
        }
        if (ruleIds.length) cells.push({ ...point, ruleIds });
      }
      if (revision !== this.store.revision) throw new DocumentError("RevisionConflict", "Visual rules changed while the viewport was read.");
      return { rules, cells, issues };
    } finally { evaluator.dispose(); }
  }
}
