import { printReadView } from "@doffi/core/internal";
import { DocumentError } from "@doffi/core";
import { captureWorkbookModel, readWorkbookChangeImpact } from "@doffi/core/internal";
import type { WorkbookCalculationResult, WorkbookChangeImpact } from "@doffi/core";
import type { LegacyWorkbookModel, WorkbookDisplayMetadata, WorkbookReadView } from "@doffi/core/internal";
import { workbookWindowSource } from "./window-source.js";
import type { WorkbookAssetSource } from "./assets.js";
import { modelChartSource } from "./chart-source.js";
import { workbookRuleSource } from "./rule-source.js";
import type { WorkbookPreviewInput, WorkbookPreviewSource } from "./preview-contracts.js";
const sources = new WeakMap<WorkbookPreviewSource, { readonly model: LegacyWorkbookModel; readonly calculation?: WorkbookCalculationResult }>();
const noRules = Object.freeze({});
const updates = new WeakMap<object, WeakMap<object, { readonly cells: WeakRef<object>; readonly rules?: WeakRef<object>; readonly impact: WorkbookChangeImpact }>>();
/** Trusted adapters attest a complete cell/calculation delta against the exact
 * previous providers. IDs alone cannot select a cache, and weak links cannot
 * retain an unbounded chain of old revisions after the owner releases them. */
export function linkWorkbookPreviewSource<Source extends WorkbookPreviewSource>(source: Source, previous: WorkbookPreviewSource, impact: WorkbookChangeImpact): Source {
  if (typeof WeakRef === "undefined") return source;
  let values = updates.get(source.cells); if (!values) { values = new WeakMap(); updates.set(source.cells, values); }
  values.set(source.rules ?? noRules, { cells: new WeakRef(previous.cells), ...(previous.rules ? { rules: new WeakRef(previous.rules) } : {}), impact });
  return source;
}
export function workbookPreviewChangeImpact(previous: WorkbookPreviewSource, source: WorkbookPreviewSource): WorkbookChangeImpact | undefined {
  const link = updates.get(source.cells)?.get(source.rules ?? noRules);
  if (!link || link.cells.deref() !== previous.cells || link.rules?.deref() !== previous.rules) return;
  return link.impact;
}

/** Direct adapter for a host-owned immutable source and optional completed
 * calculation. Worker hosts create these providers inside their Worker. */
export function createWorkbookPreviewSource(model: LegacyWorkbookModel, calculation?: WorkbookCalculationResult, previous?: WorkbookPreviewSource): WorkbookPreviewSource {
  model = captureWorkbookModel(model);
  const before = previous === undefined ? undefined : sources.get(previous);
  let impact: WorkbookChangeImpact | undefined;
  if (before?.model.snapshot().manifest.documentId === model.snapshot().manifest.documentId) try {
    impact = readWorkbookChangeImpact(before.model, model, before.calculation, calculation);
  } catch (error) {
    // An authorized custom immutable provider has no private core proof. Its
    // ordinary read path remains available without the optional optimization.
    if (calculation !== undefined || before.calculation !== undefined || !(error instanceof DocumentError) || error.code !== "InvalidOperation") throw error;
  }
  const { view, snapshot, assets } = legacyPrintSource(model);
  const result = Object.freeze({ kind: "workbook" as const, cells: workbookWindowSource(view, snapshot), assets, charts: modelChartSource(view, calculation), rules: workbookRuleSource(view, snapshot, calculation), ...(impact ? { impact } : {}) });
  sources.set(result, { model, ...(calculation === undefined ? {} : { calculation }) });
  return impact && previous ? linkWorkbookPreviewSource(result, previous, impact) : result;
}
export function workbookPreviewSource(input: WorkbookPreviewInput): WorkbookPreviewSource {
  if (input.kind !== "workbook") throw new DocumentError("UnsupportedFormat", "Workbook preview requires a workbook model or authorized read provider.");
  return Object.freeze("cells" in input ? { kind: "workbook", cells: input.cells, assets: input.assets, charts: input.charts, ...(input.rules ? { rules: input.rules } : {}), ...(input.impact ? { impact: input.impact } : {}) }
    : createWorkbookPreviewSource(input));
}

// Wave 4 differential control only. Native providers never receive HTML cells.
export function legacyPrintSource(model: LegacyWorkbookModel): import("./print-source.js").WorkbookPrintSource {
  const { manifest, metadata, annotations, styles, content } = model.snapshot();
  const snapshot: WorkbookDisplayMetadata = { documentId: manifest.documentId, revision: manifest.revision,
    ...metadata.locale ? { locale: metadata.locale } : {}, workbook: metadata.workbook, assets: manifest.assets,
    themeCss: styles.map(style => style.css).join("\n"), annotations, ...content ? { contentHtml: content.html } : {} };
  const assets: WorkbookAssetSource = { snapshot, async readAsset({ documentId, revision, path, maxBytes }) {
    const bytes = model.getAsset(path, maxBytes);
    if (!bytes) throw new DocumentError("AssetUnavailable", "Missing legacy print asset.");
    return { documentId, revision, path, bytes };
  } };
  const view: WorkbookReadView = { ...printReadView(model),
    regions: id => manifest.chunks.filter(chunk => chunk.sheetId === id).map(chunk =>
      ({ id: chunk.path, tileRow: chunk.row / 256, tileCol: chunk.column / 32 })),
    readWindow: query => model.readWindow(query).map(cell => {
      if (!cell.html.includes("<span")) return cell;
      const td = new DOMParser().parseFromString("<table><tr>" + cell.html + "</tr></table>", "text/html").querySelector("td")!;
      return { ...cell, runs: [...td.childNodes].map(node => ({ text: node.textContent ?? "",
        ...(node instanceof HTMLElement ? { cssClass: node.className } : {}) })) };
    }),
  };
  return { view, snapshot, assets };
}
