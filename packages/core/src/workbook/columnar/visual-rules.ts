import { areaKey } from "./owned-record.js";
import { readWorkbookRules, createRuleBudget, type RuleBudget, type WorkbookScaleStatistics } from "../rule-reader.js";
import { rangeSize, rangeStatistics } from "./range-statistics.js";
import type { KernelAbortSignal } from "../../worker/protocol.js";
import { RangeTask, scanTiles } from "./range-task.js";
import { copyFormula } from "../formula-rewrite.js";
import type { WorkbookRange, WorkbookCoordinate } from "../../contracts/workbook.js";

export type WorkbookIconSetName =
  | "3Arrows" | "3ArrowsGray" | "3Flags" | "3TrafficLights1" | "3TrafficLights2"
  | "3Signs" | "3Symbols" | "3Symbols2" | "4Arrows" | "4ArrowsGray" | "4RedToBlack"
  | "4Rating" | "4TrafficLights" | "5Arrows" | "5ArrowsGray" | "5Rating" | "5Quarters"
  | "3Stars" | "3Triangles" | "5Boxes" | "NoIcons";
export interface WorkbookIconReference { readonly set: WorkbookIconSetName; readonly index: number }
/** Persisted thresholds retain their kind. gte is preserved even where inert.
 * val text/unknown extension bytes remain in nativeParts, not a second XML model. */
export type WorkbookVisualThreshold = { readonly gte: boolean } & (
  | { readonly type: "num" | "percent" | "percentile"; readonly value: number }
  | { readonly type: "min" | "max" | "autoMin" | "autoMax" }
  | { readonly type: "formula"; readonly expression: string }
);
/** Colors use the existing first-party XlsxStyles.scaleColor class convention:
 * --office-scale-color / --office-scale-tint / --office-scale-native-alpha.
 * The render helper resolves the .xlsx-theme ancestor; core need not copy tint. */
export interface WorkbookVisualRuleBase {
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
export interface WorkbookDataBarParameters {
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
export type WorkbookNativeVisualRule = WorkbookVisualRuleBase & (
  | WorkbookDataBarParameters & { readonly kind: "dataBar"; readonly thresholds: readonly [WorkbookVisualThreshold, WorkbookVisualThreshold] }
  | { readonly kind: "iconSet"; readonly thresholds: readonly WorkbookVisualThreshold[];
      readonly iconSet: WorkbookIconSetName; readonly percent: boolean; readonly reverse: boolean;
      /** Present only for x14 custom=true; source reverse is preserved but ignored. */
      readonly customIcons?: readonly WorkbookIconReference[] }
);
/** Worker result reuses fixed source paint parameters but never source thresholds.
 * Only the chosen numeric endpoints/cuts are sent to the Canvas compositor. */
export type WorkbookResolvedVisualRule = WorkbookVisualRuleBase & (
  | WorkbookDataBarParameters & { readonly kind: "dataBar"; readonly minimum: number; readonly maximum: number }
  | { readonly kind: "iconSet"; readonly iconSet: WorkbookIconSetName;
      /** Exactly icons.length-1 transitions: source cfvo[0] is the lowest bucket. */
      readonly cuts: readonly { readonly value: number; readonly gte: boolean }[];
      /** Low to high, already reversed for reverse=true, unless custom=true. */
      readonly icons: readonly WorkbookIconReference[] }
);
export interface WorkbookVisualRuleReadResponse {
  readonly rules: readonly WorkbookResolvedVisualRule[];
  /** Only eligible cells. Rule IDs remain in ascending priority order. */
  readonly cells: readonly { readonly row: number; readonly column: number; readonly ruleIds: readonly string[] }[];
  readonly issues: readonly { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }[];
}
export interface WorkbookVisualRuleReader {
  readVisualRules(sheetId: string, coordinates: readonly WorkbookCoordinate[]): Promise<WorkbookVisualRuleReadResponse>;
}

import { DocumentError } from "../../errors.js";
import type { WorkbookResolvedValues } from "../calculated-evaluator.js";
import { parseFormula } from "../formula.js";
import { workbookExpressionDependencies } from "../expression-dependencies.js";
import { DEFAULT_WORKBOOK_RULE_LIMITS } from "../rule-reader.js";
import type { WorkbookRuleReadResponse } from "../rule-reader.js";
import type { WorkbookReferenceArea } from "../reference.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookFormulaEngine } from "./formula-engine.js";

export const WORKBOOK_ICON_SETS: readonly WorkbookIconSetName[] = ["3Arrows", "3ArrowsGray", "3Flags", "3TrafficLights1", "3TrafficLights2", "3Signs", "3Symbols", "3Symbols2", "4Arrows", "4ArrowsGray", "4RedToBlack", "4Rating", "4TrafficLights", "5Arrows", "5ArrowsGray", "5Rating", "5Quarters", "3Stars", "3Triangles", "5Boxes", "NoIcons"];
export function workbookIconCount(name: WorkbookIconSetName): number { return name === "NoIcons" ? 1 : Number(name[0]); }
const inside = (rule: WorkbookVisualRuleBase, coordinate: WorkbookCoordinate): boolean => rule.ranges.some(range => coordinate.row >= range.from.row && coordinate.row <= range.to.row && coordinate.column >= range.from.column && coordinate.column <= range.to.column);
const interpolate = (a: number, b: number, ratio: number): number => { const scale = Math.max(Math.abs(a), Math.abs(b), 1); return Math.max(-1, Math.min(1, a / scale * (1 - ratio) + b / scale * ratio)) * scale; };
/** Validate source definitions independently of the permissive style token value
 * envelope. Native syntax admission additionally occurs in the Office adapter. */
export function validateWorkbookVisualRule(rule: WorkbookNativeVisualRule): void {
  const invalid = (): never => { throw new DocumentError("InvalidDocument", "Invalid workbook visual rule."); };
  if (!rule || typeof rule !== "object" || !["dataBar", "iconSet"].includes(rule.kind) || typeof rule.ruleId !== "string" || !rule.ruleId || typeof rule.sheetId !== "string" || !rule.sheetId || !["legacy", "x14"].includes(rule.dialect) || !Number.isSafeInteger(rule.priority) || rule.priority < 1 || !Array.isArray(rule.ranges) || !rule.ranges.length || rule.ranges.length > 10000 || typeof rule.showValue !== "boolean" || typeof rule.stopIfTrue !== "boolean") invalid();
  const point = (coordinate: WorkbookCoordinate): void => { if (!coordinate || !Number.isSafeInteger(coordinate.row) || !Number.isSafeInteger(coordinate.column) || coordinate.row < 0 || coordinate.row >= 1048576 || coordinate.column < 0 || coordinate.column >= 16384) invalid(); };
  point(rule.origin); for (const range of rule.ranges) { point(range.from); point(range.to); if (range.to.row < range.from.row || range.to.column < range.from.column) invalid(); }
  if (!Array.isArray(rule.thresholds) || rule.thresholds.length !== (rule.kind === "dataBar" ? 2 : rule.iconSet === "NoIcons" ? rule.thresholds.length : workbookIconCount(rule.iconSet)) || rule.thresholds.length < 2 || rule.thresholds.length > 5) invalid();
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
    if (!WORKBOOK_ICON_SETS.includes(rule.iconSet) || typeof rule.percent !== "boolean" || typeof rule.reverse !== "boolean") invalid();
    if (rule.customIcons) {
      if (rule.customIcons.length !== rule.thresholds.length || rule.dialect !== "x14") invalid();
      for (const icon of rule.customIcons) if (!WORKBOOK_ICON_SETS.includes(icon.set) || !Number.isSafeInteger(icon.index) || icon.index < 0 || icon.index >= workbookIconCount(icon.set)) invalid();
    }
  }
}
interface CachedRule { readonly revision: number; readonly evictionVersion: number; readonly resolved: WorkbookResolvedVisualRule }
/** Revision-bound rule statistics remain Worker-owned. Only numeric endpoints,
 * small icon references and eligible visible coordinates cross the RPC. */
export class WorkbookVisualRuleEngine implements WorkbookVisualRuleReader {
  private readonly cache = new Map<string, CachedRule>();
  private readonly printFailures?: Map<string, string>;
  constructor(private readonly store: ColumnarWorkbookStore, private readonly formulas: WorkbookFormulaEngine | WorkbookResolvedValues, private readonly loadAreas: (areas: readonly WorkbookReferenceArea[]) => Promise<void>,
    private readonly scalarRules: (sheetId: string, coordinates: readonly WorkbookCoordinate[],
      context: { visualTask: RangeTask | undefined; budget: RuleBudget }) => Promise<WorkbookRuleReadResponse>,
    private readonly values?: WorkbookResolvedValues) {
    // A print reader binds the session's already admitted definitions to
    // one completed value table. Its threshold cache belongs to that job.
    if ("view" in formulas) { this.printFailures = new Map(); return; }
    const identities = new Set<string>();
    for (const rule of store.shared.visualRules ?? []) { validateWorkbookVisualRule(rule); store.sheet(rule.sheetId); if (identities.has(rule.ruleId)) throw new DocumentError("InvalidDocument", "Duplicate visual rule identity."); identities.add(rule.ruleId); }
  }
  private inputs(formulas: WorkbookFormulaEngine, rule: WorkbookNativeVisualRule, coordinates: readonly WorkbookCoordinate[], streamed: boolean, cached: boolean): WorkbookReferenceArea[] {
    const areas: WorkbookReferenceArea[] = streamed || cached
      ? coordinates.map(point => ({ sheetId: rule.sheetId, from: point, to: point }))
      : rule.ranges.map(range => ({ sheetId: rule.sheetId, ...range }));
    let steps = 0;
    const add = (expression: string, coordinate: WorkbookCoordinate): void => { const relocated = copyFormula(expression, rule.origin, coordinate); workbookExpressionDependencies(this.values?.view ?? formulas, parseFormula(relocated, coordinate), { sheetId: rule.sheetId, ...coordinate }, () => { if (++steps > DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps) throw new DocumentError("ResourceLimitExceeded", "Visual rule dependencies exceed their budget."); }, area => areas.push(area)); };
    if (!cached) for (const threshold of rule.thresholds) if (threshold.type === "formula") add(threshold.expression, rule.origin);
    if (rule.activeFormula) for (const coordinate of coordinates) add(rule.activeFormula, coordinate);
    const formulaCells = formulas.formulaLocations(areas);
    for (const area of formulas.requiredAreas(formulaCells, "upstream")) areas.push(area);
    const unique = new Map(areas.map(area => [areaKey(area), area])); let cells = 0;
    for (const area of unique.values()) { cells += (area.to.row - area.from.row + 1) * (area.to.column - area.from.column + 1); if (cells > DEFAULT_WORKBOOK_RULE_LIMITS.maxValues) throw new DocumentError("ResourceLimitExceeded", "Visual rule sampling exceeds the complete range budget."); }
    return [...unique.values()];
  }
  private async resolve(rule: WorkbookNativeVisualRule, values: WorkbookResolvedValues, budget: RuleBudget, task?: RangeTask,
    statistics?: WorkbookScaleStatistics): Promise<WorkbookResolvedVisualRule> {
    const cached = this.cache.get(rule.ruleId);
    if (cached?.revision === this.store.revision) return cached.resolved;
    // Pinned print samples are lazy. Only admitted definitions with an
    // uncached threshold need a scan, after the viewport's rule-count gate.
    if (task && "view" in this.formulas && rangeSize(rule.ranges) > 32768) {
      const percentiles = rule.thresholds.flatMap(t => t.type === "percentile" ? [t.value] : []);
      statistics = await rangeStatistics(rule.sheetId, rule.ranges, percentiles, task,
        (area, guard) => scanTiles(this.store, area, guard, id => this.store.tiles.has(id), async () => {}), values);
    }
    const limits = { maxCells: DEFAULT_WORKBOOK_RULE_LIMITS.maxValues, maxSteps: DEFAULT_WORKBOOK_RULE_LIMITS.maxSteps };
    const evaluator = values.evaluator(limits);
    try {
      const samples: number[] = [], seen = new Set<number>();
      if (!statistics) for (const range of rule.ranges) for (let row = range.from.row; row <= range.to.row; row++) for (let column = range.from.column; column <= range.to.column; column++) {
        if (task && seen.size % 256 === 0) await task.checkpoint();
        const key = row * 16384 + column; if (seen.has(key)) continue; seen.add(key);
        const value = budget.charge(evaluator.cell({ sheetId: rule.sheetId, row, column }));
        if (value.kind === "unavailable") throw new DocumentError("UnsupportedFeature", value.reason);
        if (value.value.type === "number") samples.push(value.value.value);
      }
      if (!(statistics?.count ?? samples.length)) throw new DocumentError("UnsupportedFeature", "empty-numeric-range");
      let minimum = statistics?.minimum ?? Infinity, maximum = statistics?.maximum ?? -Infinity; for (const value of samples) { minimum = Math.min(minimum, value); maximum = Math.max(maximum, value); }
      let sorted: number[] | undefined;
      const threshold = (source: WorkbookVisualThreshold): number => {
        switch (source.type) {
          case "min": return minimum; case "max": return maximum; case "autoMin": return Math.min(0, minimum); case "autoMax": return Math.max(0, maximum); case "num": return source.value;
          case "percent": return interpolate(minimum, maximum, source.value / 100);
          case "percentile": { if (statistics) return statistics.percentiles.get(source.value)!; sorted ??= samples.slice().sort((a, b) => a - b); const index = (sorted.length - 1) * source.value / 100, low = Math.floor(index); return interpolate(sorted[low]!, sorted[Math.min(sorted.length - 1, low + 1)]!, index - low); }
          case "formula": {
            if (rule.dialect === "x14" && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(source.expression.slice(1).trim())) return 0;
            const value = budget.charge(evaluator.evaluate(source.expression, { sheetId: rule.sheetId, ...rule.origin }));
            if (value.kind !== "value" || value.value.type !== "number") throw new DocumentError("UnsupportedFeature", "non-numeric-threshold"); return value.value.value;
          }
        }
      };
      let resolved: WorkbookResolvedVisualRule;
      if (rule.kind === "dataBar") {
        const from = threshold(rule.thresholds[0]), to = threshold(rule.thresholds[1]);
        if (!(from < to)) throw new DocumentError("UnsupportedFeature", from === to ? "equal-threshold-domain" : "invalid-threshold-order");
        const { thresholds: _thresholds, ...paint } = rule; resolved = { ...paint, minimum: from, maximum: to };
      } else {
        const cuts = rule.thresholds.slice(1).map(source => ({ value: threshold(source), gte: source.gte }));
        if (cuts.some((cut, index) => !Number.isFinite(cut.value) || index > 0 && cut.value < cuts[index - 1]!.value)) throw new DocumentError("UnsupportedFeature", "invalid-threshold-order");
        let icons: readonly WorkbookIconReference[] = rule.customIcons ?? Array.from({ length: rule.thresholds.length }, (_, index) => ({ set: rule.iconSet, index: rule.iconSet === "NoIcons" ? 0 : index }));
        if (rule.reverse && !rule.customIcons) icons = icons.slice().reverse();
        const { thresholds: _thresholds, percent: _percent, reverse: _reverse, customIcons: _custom, ...paint } = rule; resolved = { ...paint, cuts, icons };
      }
      this.cache.set(rule.ruleId, { revision: this.store.revision, evictionVersion: this.store.evictionVersion, resolved });
      return resolved;
    } finally { evaluator.dispose(); }
  }
  async readVisualRules(sheetId: string, coordinates: readonly WorkbookCoordinate[], task?: RangeTask, samples?: ReadonlyMap<string, WorkbookScaleStatistics>, budget = createRuleBudget()): Promise<WorkbookVisualRuleReadResponse> {
    const formulas = this.formulas, pinned = "view" in formulas;
    if (pinned) formulas.view.assertCurrent();
    else this.values?.view.assertCurrent();
    this.store.sheet(sheetId);
    if (!Array.isArray(coordinates) || coordinates.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxCells) throw new DocumentError("ResourceLimitExceeded", "Visual viewport exceeds its coordinate budget.");
    if (!pinned) {
      const unique = new Set<number>();
      for (const point of coordinates) {
        this.store.tileId(sheetId, point.row, point.column);
        const key = point.row * 16384 + point.column;
        if (unique.has(key)) throw new DocumentError("InvalidOperation", "Duplicate visual viewport coordinate.");
        unique.add(key);
      }
    }
    const definitions = (this.store.shared.visualRules ?? []).filter(rule => rule.sheetId === sheetId && coordinates.some(point => inside(rule, point)));
    if (!definitions.length) return { rules: [], cells: [], issues: [] };
    if (definitions.length > DEFAULT_WORKBOOK_RULE_LIMITS.maxRules) throw new DocumentError("ResourceLimitExceeded", "Visual rule count exceeds its budget.");
    definitions.sort((a, b) => a.priority - b.priority);
    const metadata = (pinned ? formulas.view.workbook : this.values?.view.workbook ?? formulas.workbook).sheets.find(sheet => sheet.sheetId === sheetId)!;
    const needsScalar = metadata.conditionalRules?.some(rule => rule.stopIfTrue && definitions.some(definition => rule.priority < definition.priority));
    const scalar = needsScalar ? await this.scalarRules(sheetId, coordinates, { visualTask: task, budget }) : undefined, scalarByCell = new Map(scalar?.cells.map(cell => [cell.row * 16384 + cell.column, cell]));
    // Only complete, resident samples cover every subsequent viewport.
    // Streamed or evicted rules retain their thresholds but need fresh point
    // inputs. Admit the union so another rule cannot evict an earlier one.
    const unavailable = new Map<string, string>();
    const resident = (rule: WorkbookNativeVisualRule) => {
      const cached = this.cache.get(rule.ruleId);
      return cached?.revision === this.store.revision && cached.evictionVersion === this.store.evictionVersion &&
        !rule.activeFormula && !samples?.has(rule.ruleId);
    };
    if (!pinned && !definitions.every(resident)) {
      const revision = this.store.revision, areas: WorkbookReferenceArea[] = [], partial: WorkbookNativeVisualRule[] = [];
      const collect = (rule: WorkbookNativeVisualRule, cached: boolean) => {
        try {
          const points = coordinates.filter(point => inside(rule, point));
          for (const area of this.inputs(formulas, rule, points, !!samples?.has(rule.ruleId), cached)) areas.push(area);
        } catch (error) {
          if (error instanceof DocumentError && (error.code === "OperationCancelled" || error.code === "RevisionConflict")) throw error;
          unavailable.set(rule.ruleId, error instanceof Error ? error.message : "visual-rule-unavailable");
        }
      };
      for (const rule of definitions) {
        const cached = this.cache.get(rule.ruleId)?.revision === revision;
        if (cached) partial.push(rule);
        collect(rule, cached);
      }
      if (areas.length) await this.loadAreas(areas);
      // A replayed delta can expire a threshold that let us admit just the
      // visible points. Expand those rules and keep the entire union resident.
      if (partial.length && revision !== this.store.revision) {
        task?.guard();
        for (const rule of partial) collect(rule, false);
        await this.loadAreas(areas);
      }
    }
    // Admitting a cold tile may replay its committed delta. Bind the lease
    // only after admission, before the first asynchronous evaluation.
    task?.guard();
    const values = pinned ? formulas : this.values ?? formulas.currentValues([], budget.hooks);
    const rules: WorkbookResolvedVisualRule[] = [], issues: { ruleId: string; reason: string; row?: number; column?: number }[] = [], resolved = new Map<string, WorkbookResolvedVisualRule>();
    for (const definition of definitions) {
      try {
        const reason = this.printFailures?.get(definition.ruleId) ?? unavailable.get(definition.ruleId);
        if (reason !== undefined) issues.push({ ruleId: definition.ruleId, reason });
        else {
          const result = await this.resolve(definition, values, budget, task, samples?.get(definition.ruleId));
          rules.push(result);
          resolved.set(definition.ruleId, result);
        }
      } catch (error) {
        task?.guard();
        values.view.assertCurrent();
        if (error instanceof DocumentError && error.code !== "UnsupportedFeature") throw error;
        // Only a pinned job has an immutable threshold domain across batches.
        if (error instanceof DocumentError) this.printFailures?.set(definition.ruleId, error.message);
        issues.push({ ruleId: definition.ruleId, reason: error instanceof Error ? error.message : "visual-rule-unavailable" });
      }
      if (definition.kind === "iconSet" && definition.dialect === "legacy" && definition.thresholds.slice(1).some(threshold => definition.percent ? ["num", "formula"].includes(threshold.type) : ["percent", "percentile"].includes(threshold.type))) issues.push({ ruleId: definition.ruleId, reason: "legacy-percent-type-ambiguity" });
    }
    const evaluator = values.evaluator();
    try {
      const cells: { row: number; column: number; ruleIds: string[] }[] = [];
      for (const point of coordinates) {
        if (!rules.some(rule => inside(rule, point))) continue;
        const value = values.number(sheetId, point.row, point.column);
        if (typeof value !== "number") continue;
        const ruleIds: string[] = [], claimed = new Set<string>();
        for (const definition of definitions) {
          if (!inside(definition, point) || claimed.has(definition.kind)) continue;
          const stop = scalarByCell.get(point.row * 16384 + point.column)?.conditional.find(result => { const rule = metadata.conditionalRules?.find(rule => rule.ruleId === result.ruleId); return rule?.stopIfTrue && rule.priority < definition.priority && result.state !== "miss"; });
          if (stop) { if (stop.state === "unavailable") issues.push({ ruleId: definition.ruleId, reason: "higher-priority-condition-unavailable", ...point }); continue; }
          if (definition.activeFormula) {
            const active = budget.charge(evaluator.evaluate(definition.activeFormula, { sheetId, ...definition.origin }, { at: { sheetId, ...point } }));
            if (active.kind !== "value" || active.value.type === "error") {
              issues.push({ ruleId: definition.ruleId, reason: "active-condition-unavailable", ...point });
              claimed.add(definition.kind);
              continue;
            }
            if (!(active.value.type === "boolean" ? active.value.value : active.value.type === "number" && active.value.value !== 0)) continue;
          }
          claimed.add(definition.kind); if (resolved.has(definition.ruleId)) ruleIds.push(definition.ruleId); if (definition.stopIfTrue) break;
        }
        if (ruleIds.length) cells.push({ ...point, ruleIds });
      }
      values.view.assertCurrent();
      return { rules, cells, issues };
    } finally { evaluator.dispose(); }
  }
}

/** Print has already loaded all indexed cells. Resolve thresholds, stopIfTrue
 * and eligible points without calling the live session's viewport calculator. */
export function createWorkbookPrintVisualReader(store: ColumnarWorkbookStore, values: WorkbookResolvedValues, signal: KernelAbortSignal) {
  const { view } = values;
  const task = new RangeTask([], signal, view.assertCurrent);
  const resident = async () => { view.assertCurrent(); };
  const reader = new WorkbookVisualRuleEngine(store, values, resident, (sheetId, coordinates, { budget }) =>
    readWorkbookRules(values, { documentId: view.documentId, revision: view.revision, sheetId, coordinates,
      ...DEFAULT_WORKBOOK_RULE_LIMITS }, { signal, yield: () => task.checkpoint() }, budget));
  return async function readWorkbookVisualRules(sheetId: string, coordinates: readonly WorkbookCoordinate[]) {
    await task.checkpoint();
    return reader.readVisualRules(sheetId, coordinates, task, undefined, createRuleBudget(undefined, signal));
  };
}
