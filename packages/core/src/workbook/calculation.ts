import type { DeepReadonly } from "../runtime.js";
import type { WorkbookReadView } from "./read-view.js";
import type { WorkbookValue } from "../contracts/workbook.js";
import type { WorkbookReferenceArea, WorkbookReferenceLocation } from "./reference.js";
import { parseFormula, type FormulaExpression } from "./formula.js";
import { workbookExpressionDependencies } from "./expression-dependencies.js";
import { copyWorkbookScalarContext, createWorkbookScalarKernel } from "./scalar.js";
import type { ScalarResolved, WorkbookScalarContext, WorkbookScalarUnavailable } from "./scalar.js";
import { WorkbookDependencyIndex } from "./dependency-index.js";
import { checkLimit, freeze } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { calculationCellKey as key } from "./calculation-source.js";

export const WORKBOOK_CALCULATION_VERSION = "doffi-scalar-1";
export interface WorkbookCalculationLimits {
  readonly maxFormulas: number; readonly maxDependencies: number; readonly maxSteps: number; readonly maxReadCells: number; readonly maxCodeUnits: number;
}
export const DEFAULT_WORKBOOK_CALCULATION_LIMITS: WorkbookCalculationLimits = Object.freeze({ maxFormulas: 25_000, maxDependencies: 250_000, maxSteps: 100_000_000, maxReadCells: 250_000, maxCodeUnits: 64 * 1024 * 1024 });
export interface WorkbookCalculationOptions {
  readonly signal?: { readonly aborted: boolean };
  readonly yield?: () => Promise<void>;
  readonly context?: WorkbookScalarContext;
  readonly onProgress?: (progress: { readonly phase: "index" | "calculate"; readonly completed: number; readonly total: number }) => void;
}
export type WorkbookCalculatedCell = WorkbookReferenceLocation & {
  readonly documentId: string; readonly revision: number; readonly batchId: number; readonly engineVersion: string;
} & ({ readonly state: "valid"; readonly value: DeepReadonly<WorkbookValue> } | { readonly state: "stale" } | { readonly state: "unavailable"; readonly issue: WorkbookScalarUnavailable });
export interface WorkbookCalculationResult {
  readonly documentId: string; readonly revision: number; readonly batchId: number; readonly engineVersion: string;
  readonly cells: readonly WorkbookCalculatedCell[];
  readonly calculated: number; readonly reused: number; readonly steps: number; readonly dependencies: number;
  readonly codeUnits: number; readonly readCells: number;
}
export interface WorkbookCalculator {
  calculate(options?: WorkbookCalculationOptions): Promise<WorkbookCalculationResult>;
  calculateSync(options?: Omit<WorkbookCalculationOptions, "yield">): WorkbookCalculationResult;
  getCell(location: WorkbookReferenceLocation): WorkbookCalculatedCell;
  dispose(): void;
}
interface FormulaRecord { readonly key: string; readonly location: WorkbookReferenceLocation; readonly expression: string; readonly ast: FormulaExpression;
  readonly dependencies: readonly DeepReadonly<WorkbookReferenceArea>[]; readonly lazy: boolean; readonly volatile: boolean }
interface Graph { readonly model: WorkbookReadView; readonly records: Map<string, FormulaRecord>;
  readonly reverse: WorkbookDependencyIndex; readonly points: WorkbookDependencyIndex; readonly dependencies: number; readonly volatile: boolean }
interface CalculationSeed { readonly graph: Graph; readonly values: ReadonlyMap<string, ScalarResolved>; readonly context: WorkbookScalarContext; readonly localeKey: string;
  readonly expressionCodeUnits: number; readonly outputCodeUnits: number }

// The private brand survives disposal of the calculator. Neither copying public
// fields nor inheriting the result prototype conveys ownership of its values.
const publishBatch = Symbol();
let batchState: (result: WorkbookCalculationResult) => CalculationSeed;
class CalculationBatch {
  readonly #state: CalculationSeed;
  constructor(token: symbol, state: CalculationSeed, result: WorkbookCalculationResult) {
    if (token !== publishBatch) throw new DocumentError("InvalidOperation", "Only a calculator can publish a batch.");
    this.#state = state;
    Object.defineProperties(this, Object.getOwnPropertyDescriptors(result));
    Object.freeze(this);
  }
  static {
    batchState = result => {
      if (!result || typeof result !== "object" || !(#state in result))
        throw new DocumentError("InvalidOperation", "Calculated reading requires a completed first-party calculation batch.");
      return result.#state;
    };
  }
}
interface CalculationBatch extends WorkbookCalculationResult {}

export function workbookCalculationSource(model: WorkbookReadView, result: WorkbookCalculationResult) {
  const { graph, values, context } = batchState(result);
  model.assertCurrent();
  if (graph.model !== model) throw new DocumentError("RevisionConflict", "The calculation batch belongs to another workbook capture.");
  return { model, values, context };
}
function decimalDigits(value: number): number {
  if (value < 10) return 1;
  if (value < 100) return 2;
  if (value < 1_000) return 3;
  if (value < 10_000) return 4;
  if (value < 100_000) return 5;
  if (value < 1_000_000) return 6;
  return 7;
}
class DependencyPending { constructor(readonly record: FormulaRecord) {} }

/** A calculator retains derived results for one authorized source/provider.
 * Results are installed atomically after cancellation and revision guards. */
export function createWorkbookCalculator(source: WorkbookReadView | (() => WorkbookReadView), input: Partial<WorkbookCalculationLimits> = {}, previous?: WorkbookCalculationResult): WorkbookCalculator {
  if (!input || typeof input !== "object" || Array.isArray(input) || Object.keys(input).some(name => !Object.hasOwn(DEFAULT_WORKBOOK_CALCULATION_LIMITS, name)) || Object.values(input).some(value => !Number.isSafeInteger(value) || value! < 1)) throw new DocumentError("InvalidOperation", "Invalid workbook calculation limits.");
  const limits = { ...DEFAULT_WORKBOOK_CALCULATION_LIMITS, ...input };
  let provider: (() => WorkbookReadView) | undefined = typeof source === "function" ? source : () => source;
  const seed = previous === undefined ? undefined : batchState(previous);
  if (seed && seed.graph.model !== current()) throw new DocumentError("RevisionConflict", "The calculation seed belongs to another workbook capture.");
  let graph = seed?.graph, values: ReadonlyMap<string, ScalarResolved> = seed?.values ?? new Map(), clock = seed?.context.now, localeKey = seed?.localeKey ?? "", batch = previous?.batchId ?? 0, publishedBatch = batch;
  let expressionCodeUnits = seed?.expressionCodeUnits ?? 0, outputCodeUnits = seed?.outputCodeUnits ?? 0;
  function current(): WorkbookReadView { if (!provider) throw new DocumentError("InvalidOperation", "This workbook calculator has been disposed."); const view = provider(); view.assertCurrent(); return view; }
  function recordResult(model: WorkbookReadView, location: WorkbookReferenceLocation, result?: ScalarResolved, resultBatch = publishedBatch): WorkbookCalculatedCell {
    const identity = { ...location, documentId: model.documentId, revision: model.revision, batchId: resultBatch, engineVersion: WORKBOOK_CALCULATION_VERSION };
    return freeze(result === undefined ? { ...identity, state: "stale" } : "type" in result ? { ...identity, state: "valid", value: result } : { ...identity, state: "unavailable", issue: result });
  }
  function* run(options: WorkbookCalculationOptions = {}): Generator<void, WorkbookCalculationResult> {
      if (!options || typeof options !== "object" || Array.isArray(options) || Object.keys(options).some(name => !["signal", "yield", "context", "onProgress"].includes(name))
        || options.yield !== undefined && typeof options.yield !== "function" || options.onProgress !== undefined && typeof options.onProgress !== "function"
        || options.signal !== undefined && (!options.signal || typeof options.signal.aborted !== "boolean")) throw new DocumentError("InvalidOperation", "Invalid workbook calculation options.");
      const model = current(), mine = ++batch;
      const calculationContext = copyWorkbookScalarContext(options.context);
      const resolvedLocale = calculationContext.locale ?? model.locale ?? "zh-CN", changedLocale = resolvedLocale !== localeKey;
      let steps = 0, units = 0, calculated = 0, reused = 0, yields = 0;
      const readCells = new Set<string>();
      const updatedValues = new Set<string>();
      function guard(): void {
        if (options.signal?.aborted || mine !== batch || !provider) throw new DocumentError("OperationCancelled", "Workbook calculation was cancelled.");
        if (current() !== model) throw new DocumentError("RevisionConflict", "Calculation belongs to a previous workbook source.");
      }
      const step = (): void => { checkLimit(++steps, limits.maxSteps); if ((steps & 255) === 1) guard(); };
      const account = (amount: number): void => { units += amount; checkLimit(units, limits.maxCodeUnits); };
      const progress = (phase: "index" | "calculate", completed: number, total: number): void => { if (options.onProgress) try { options.onProgress(freeze({ phase, completed, total })); } catch { /* Host owns progress callback errors. */ } };
      function* checkpoint(): Generator<void> { if (++yields % 64 === 0) yield; guard(); }
      guard(); yield; guard();
      const publish = (next: Graph, calculatedValues: ReadonlyMap<string, ScalarResolved>): WorkbookCalculationResult => {
        let nextExpressionUnits = expressionCodeUnits, nextOutputUnits = outputCodeUnits;
        if (next.records === graph?.records) {
          // Record identities fix every key/expression. Only evaluated values
          // can change the completed table's exact UTF-16 output charge.
          const textUnits = (value: ScalarResolved): number => "type" in value && value.type === "text" ? value.value.length : 0;
          if (calculatedValues !== values) for (const id of updatedValues) nextOutputUnits += textUnits(calculatedValues.get(id)!) - textUnits(values.get(id)!);
          account(nextOutputUnits);
        }
        else {
          nextExpressionUnits = 0; nextOutputUnits = 0;
          const sheetJsonLen = new Map<string, number>();
          for (const record of next.records.values()) {
            const loc = record.location;
            let sLen = sheetJsonLen.get(loc.sheetId);
            if (sLen === undefined) {
              sLen = JSON.stringify(loc.sheetId).length;
              sheetJsonLen.set(loc.sheetId, sLen);
            }
            const keyLen = 4 + sLen + decimalDigits(loc.row) + decimalDigits(loc.column);
            const value = calculatedValues.get(record.key)!, amount = keyLen + ("type" in value && value.type === "text" ? value.value.length : 0);
            nextExpressionUnits += record.expression.length; nextOutputUnits += amount; account(amount);
          }
        }
        // Internal readers use the private immutable value map. Materialize
        // the public records once, only if a caller requests that projection;
        // its complete output budget has already been checked above.
        let cells: readonly WorkbookCalculatedCell[] | undefined;
        const result: WorkbookCalculationResult = Object.freeze({ documentId: model.documentId, revision: model.revision, batchId: mine, engineVersion: WORKBOOK_CALCULATION_VERSION,
          get cells() { return cells ??= Object.freeze([...next.records.values()].map(record => recordResult(model, record.location, calculatedValues.get(record.key)!, mine))); },
          calculated, reused, steps, dependencies: next.dependencies, codeUnits: units, readCells: readCells.size });
        guard(); graph = next; values = calculatedValues; clock = calculationContext.now; localeKey = resolvedLocale; publishedBatch = mine;
        expressionCodeUnits = nextExpressionUnits; outputCodeUnits = nextOutputUnits;
        return new CalculationBatch(publishBatch, {
          graph: next, values: calculatedValues, context: calculationContext,
          localeKey, expressionCodeUnits, outputCodeUnits,
        }, result);
      };
      const sameClock = calculationContext.now?.unixMilliseconds === clock?.unixMilliseconds &&
        calculationContext.now?.utcOffsetMinutes === clock?.utcOffsetMinutes;
      if (graph?.model === model && !changedLocale && (sameClock || !graph.volatile)) {
        checkLimit(graph.records.size, limits.maxFormulas); checkLimit(graph.dependencies, limits.maxDependencies);
        // The completed seed already measured these immutable records and
        // values. Charge the full budget without visiting every formula again.
        checkLimit(steps += graph.records.size, limits.maxSteps); guard(); account(expressionCodeUnits);
        reused = graph.records.size; return publish(graph, values);
      }
      const sharedRecords = graph?.model === model ? graph.records : undefined;
      let records = sharedRecords ?? new Map<string, FormulaRecord>();
      let dependencyCount = 0, volatile = false;
      if (sharedRecords) {
        checkLimit(records.size, limits.maxFormulas);
        checkLimit(steps += records.size, limits.maxSteps);
        account(expressionCodeUnits);
        dependencyCount = graph!.dependencies;
        checkLimit(dependencyCount, limits.maxDependencies);
        volatile = graph!.volatile;
      } else for (const { sheetId, row, column, expression } of model.formulaCells()) {
        step(); checkLimit(records.size + 1, limits.maxFormulas);
        account(expression.length);
        const location = { sheetId, row, column }, ast = parseFormula(expression, location);
        const areas: DeepReadonly<WorkbookReferenceArea>[] = [];
        let lazy = false, sensitive = false;
        workbookExpressionDependencies(model, ast, location, step, area => {
          checkLimit(++dependencyCount, limits.maxDependencies); areas.push(area);
        }, name => {
          lazy ||= ["IF", "IFS", "IFERROR", "IFNA", "INDEX", "MATCH", "VLOOKUP", "HLOOKUP", "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "SUBTOTAL", "COUNTA", "ISBLANK", "ROW", "COLUMN", "ROWS", "COLUMNS"].includes(name);
          sensitive ||= name === "TODAY" || name === "NOW" || name === "SUBTOTAL";
        });
        const id = key(location);
        records.set(id, { key: id, location, expression, ast, dependencies: areas, lazy, volatile: sensitive });
        volatile ||= sensitive;
        step(); progress("index", records.size, limits.maxFormulas); yield* checkpoint();
      }
      const reverse = sharedRecords ? graph!.reverse : new WorkbookDependencyIndex([...records.values()].flatMap(record => record.dependencies.map(area => ({ area, owner: record.key }))), step);
      const points = sharedRecords ? graph!.points : new WorkbookDependencyIndex([...records.values()].map(record => ({ owner: record.key, area: { sheetId: record.location.sheetId, from: record.location, to: record.location } })), step);
      let next: Graph = { model, records, reverse, points, dependencies: dependencyCount, volatile };
      let calculatedValues = new Map<string, ScalarResolved>();
      const dirty = new Set<string>();
      if (sharedRecords && !changedLocale) {
        // Only a context change within the exact same immutable capture can
        // reuse partial results. Propagate clock-dependent values transitively.
        for (const record of records.values()) if (record.volatile) dirty.add(record.key);
        for (const id of dirty) {
          step();
          const at = records.get(id)!.location;
          for (const owner of reverse.query({ sheetId: at.sheetId, from: at, to: at }, step)) dirty.add(owner);
        }
        calculatedValues = new Map(values);
        for (const id of dirty) calculatedValues.delete(id);
        reused = records.size - dirty.size;
      }
      const active = new Set<string>();
      let evaluating: FormulaRecord | undefined, newDependencies = false;
      function rememberDependency(area: DeepReadonly<WorkbookReferenceArea>): void {
        if (!evaluating) return;
        const record = records.get(evaluating.key)!;
        for (const known of record.dependencies) {
          step(); if (known.sheetId === area.sheetId && known.from.row <= area.from.row && known.to.row >= area.to.row && known.from.column <= area.from.column && known.to.column >= area.to.column) return;
        }
        checkLimit(++dependencyCount, limits.maxDependencies); account(area.sheetId.length + 64);
        // Completed graphs are immutable seeds, including their learned
        // dependencies. A later lazy lookup gets its own table before adding
        // an edge; cancellation cannot modify any previously published batch.
        if (records === sharedRecords) { records = new Map(records); next = { ...next, records }; }
        records.set(record.key, { ...record, dependencies: [...record.dependencies, area] }); newDependencies = true;
      }
      function refreshDependencies(): void {
        if (!newDependencies) return;
        const entries = [...records.values()].flatMap(record => record.dependencies.map(area => ({ area, owner: record.key })));
        next = { ...next, reverse: new WorkbookDependencyIndex(entries, step), dependencies: entries.length };
        newDependencies = false;
      }
      const evaluator = createWorkbookScalarKernel(model, { maxSteps: limits.maxSteps, maxCells: limits.maxReadCells, maxCodeUnits: limits.maxCodeUnits }, calculationContext, {
        step, account,
        reference: rememberDependency,
        read: location => { readCells.add(key(location)); checkLimit(readCells.size, limits.maxReadCells); rememberDependency({ sheetId: location.sheetId, from: location, to: location }); },
        cachedCell: location => {
          const id = key(location), known = calculatedValues.get(id); if (known) return known;
          if (active.has(id)) return { kind: "unavailable", reason: "circular-reference" };
          const record = records.get(id); if (record) throw new DependencyPending(record); return undefined;
        },
      });
      function evaluateRecord(record: FormulaRecord): ScalarResolved {
        evaluating = record;
        try {
          const result = evaluator.evaluateExpression(record.ast, record.location, { ...(options.signal ? { signal: options.signal } : {}) }, record.expression.length);
          return result.kind === "value" ? result.value : { kind: "unavailable", reason: result.reason, ...(result.functionName ? { functionName: result.functionName } : {}) };
        } finally { evaluating = undefined; }
      }
      function* prerequisites(record: FormulaRecord): Generator<string> { if (!record.lazy) for (const area of record.dependencies) yield* points.query(area, step); }
      try {
        // Every absent result belongs to the invalidated closure when some
        // results were reused. Its dependency traversal still discovers any
        // pending prerequisite, including lazy references and actual cycles.
        for (const id of reused ? dirty : records.keys()) {
          const root = records.get(id)!;
          if (calculatedValues.has(root.key)) continue;
          const stack = [{ record: root, dependencies: prerequisites(root) }]; active.add(root.key);
          while (stack.length) {
            step(); const frame = stack.at(-1)!, dependency = frame.dependencies.next();
            if (!dependency.done) {
              const record = records.get(dependency.value)!;
              if (!calculatedValues.has(record.key) && !active.has(record.key)) { active.add(record.key); stack.push({ record, dependencies: prerequisites(record) }); } continue;
            }
            try {
              const value = evaluateRecord(frame.record);
              calculatedValues.set(frame.record.key, value); if (records === graph?.records) updatedValues.add(frame.record.key);
              active.delete(frame.record.key); stack.pop(); calculated++;
              progress("calculate", calculated + reused, records.size); yield* checkpoint();
            } catch (error) {
              if (!(error instanceof DependencyPending)) throw error;
              active.add(error.record.key); stack.push({ record: error.record, dependencies: prerequisites(error.record) });
            }
          }
        }
        refreshDependencies();
        // Static prerequisites are an optimization, and may visit an edge
        // that an earlier formula error/condition never actually reads. A
        // provisional circular result must be reconciled with the now-stable
        // values before publication; genuine cycles remain unavailable.
        const provisional = new Set<string>();
        calculatedValues.forEach((value, id) => { if (!("type" in value) && value.reason === "circular-reference") provisional.add(id); });
        const retry = new Set(provisional);
        while (retry.size) {
          step(); const id = retry.values().next().value!; retry.delete(id);
          const record = records.get(id)!, value = evaluateRecord(record);
          if (!("type" in value) && value.reason === "circular-reference") continue;
          calculatedValues.set(id, value); if (records === graph?.records) updatedValues.add(id);
          provisional.delete(id); refreshDependencies();
          for (const owner of next.reverse.query({ sheetId: record.location.sheetId, from: record.location, to: record.location }, step)) if (provisional.has(owner)) retry.add(owner);
          yield* checkpoint();
        }
        refreshDependencies();
        return publish(next, calculatedValues);
      } finally { evaluator.dispose(); active.clear(); }
  }
  return Object.freeze({
    getCell(location: WorkbookReferenceLocation): WorkbookCalculatedCell {
      if (!location || typeof location !== "object" || Object.keys(location).some(name => !["sheetId", "row", "column"].includes(name))) throw new DocumentError("InvalidOperation", "Invalid calculated cell coordinate.");
      const model = current(), cell = model.getCell(location.sheetId, location.row, location.column);
      return recordResult(model, location, !cell?.formula ? cell?.value ?? { type: "blank" } : graph?.model === model ? values.get(key(location)) : undefined);
    },
    async calculate(options: WorkbookCalculationOptions = {}): Promise<WorkbookCalculationResult> {
      const iterator = run(options);
      try {
        for (let result = iterator.next();; result = iterator.next()) {
          if (result.done) return result.value;
          if (options.yield) await options.yield();
        }
      } finally { const cleanup: Iterator<unknown> = iterator; cleanup.return?.(); }
    },
    calculateSync(options: Omit<WorkbookCalculationOptions, "yield"> = {}): WorkbookCalculationResult {
      const iterator = run(options);
      try { for (let result = iterator.next();; result = iterator.next()) if (result.done) return result.value; }
      finally { const cleanup: Iterator<unknown> = iterator; cleanup.return?.(); }
    },
    dispose(): void { provider = undefined; graph = undefined; values = new Map(); clock = undefined; localeKey = ""; batch++; },
  });
}
