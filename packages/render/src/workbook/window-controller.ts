import { DEFAULT_WORKBOOK_RULE_LIMITS, DocumentError } from "@doffi/core";
import type { WorkbookNumberFormatter, WorkbookRuleReadResponse } from "@doffi/core";
import type { WorkbookDisplayMetadata } from "@doffi/core/internal";
import type { FontResolution } from "../contracts.js";
import type { WorkbookAssetSource } from "./assets.js";
import type { WorkbookChartSource } from "@doffi/core/internal";
import { measureWorkbookColumnFont } from "./column-font.js";
import type { WorkbookColumnFont } from "./column-font.js";
import { WorkbookContentSources } from "./content-source.js";
import { layoutWorkbookDrawings } from "./drawing-layout.js";
import type { WorkbookDrawingLayout } from "./drawing-layout.js";
import type { WorkbookSurface } from "./surface.js";
import type { WorkbookViewportLayout } from "./viewport.js";
import { layoutWorkbookWindow } from "./window-layout.js";
import type { WorkbookWindowLayout } from "./window-layout.js";
import { WorkbookWindowLoader } from "./window-loader.js";
import type { WorkbookWindowFrame } from "./window-loader.js";
import { checkWindowCancellation } from "./window-source.js";
import type { WorkbookWindowSource } from "./window-source.js";
import { workbookRuleDiagnostics } from "./rule-source.js";
import type { WorkbookRuleSource, WorkbookRuleDiagnostic } from "./rule-source.js";
import { maximumWorkbookSkew } from "./skew-sources.js";
import { measureWorkbookAutoRows } from "./auto-rows.js";
import type { WorkbookAutoRows } from "./auto-rows.js";
import { WorkbookCellTextCache } from "./cell-text-cache.js";

export interface WorkbookWindowProviders {
  readonly cells: WorkbookWindowSource;
  readonly assets: WorkbookAssetSource;
  readonly charts: WorkbookChartSource;
  readonly rules: WorkbookRuleSource;
}
export interface WorkbookRenderedWindow {
  readonly frame: WorkbookWindowFrame;
  readonly element: HTMLElement;
  readonly nodes: number;
  readonly cells: WorkbookWindowLayout["cells"];
  readonly fonts: readonly FontResolution[];
  readonly diagnostics: readonly (WorkbookDrawingLayout["diagnostics"][number] | WorkbookRuleDiagnostic)[];
  readonly rules: WorkbookRuleReadResponse;
}
interface WorkbookSheetMetrics extends WorkbookAutoRows { readonly normal: WorkbookColumnFont }

/** One job measures each sheet once and transfers each detached page and its
 * drawing leases to the caller until PDF or image capture completes. */
export class WorkbookWindowController {
  private readonly snapshot: WorkbookDisplayMetadata;
  readonly content: WorkbookContentSources;
  private readonly classStyles: boolean;
  private readonly textCache: WorkbookCellTextCache;
  private readonly loader: WorkbookWindowLoader;
  private readonly sheets = new Map<string, WorkbookSheetMetrics>();

  constructor(private readonly surface: WorkbookSurface, private readonly providers: WorkbookWindowProviders,
    private readonly formatter: WorkbookNumberFormatter, private readonly maxNodes: number, private readonly maxCells: number) {
    this.snapshot = providers.cells.snapshot;
    this.classStyles = /^(?:\s*\.[a-zA-Z_][-\w]*\s*\{[^{}]*\}\s*)*$/.test(this.snapshot.themeCss);
    this.textCache = new WorkbookCellTextCache(maxCells, maxNodes, 8 * 1024 * 1024, surface.fontProbes);
    this.loader = new WorkbookWindowLoader(providers.cells, maxCells, maximumWorkbookSkew(surface.document));
    this.content = new WorkbookContentSources(surface.document, this.snapshot);
  }

  async measureSheet(sheetId: string, signal: AbortSignal): Promise<WorkbookSheetMetrics> {
    const existing = this.sheets.get(sheetId);
    if (existing) return existing;
    const normal = measureWorkbookColumnFont(this.surface.source, this.snapshot.workbook, sheetId, this.surface.fontProbes);
    const measured = await measureWorkbookAutoRows(this.surface, this.providers.cells, sheetId, normal, this.formatter, signal,
      {}, { source: this.providers.rules, limits: DEFAULT_WORKBOOK_RULE_LIMITS });
    checkWindowCancellation(signal);
    const metrics = { normal, ...measured };
    this.sheets.set(sheetId, metrics);
    return metrics;
  }

  async render(sheetId: string, layout: WorkbookViewportLayout, dimensions: WorkbookSheetMetrics["dimensions"],
    gridLines: boolean, signal: AbortSignal): Promise<{ state: WorkbookRenderedWindow; assets: WorkbookDrawingLayout["assets"]; dispose(): void }> {
    const sheet = this.snapshot.workbook.sheets.find(sheet => sheet.sheetId === sheetId)!;
    const metrics = this.sheets.get(sheetId)!, { normal } = metrics;
    const frame = await this.loader.load(sheetId, dimensions, layout, signal);
    const rules = await this.providers.rules.read({ documentId: frame.documentId, revision: frame.revision, sheetId,
      ...DEFAULT_WORKBOOK_RULE_LIMITS, coordinates: frame.sourceCoordinates, includeCurrent: true }, signal);
    checkWindowCancellation(signal);
    const cells = layoutWorkbookWindow(this.surface, this.snapshot, frame, dimensions, this.formatter,
      { printGridLines: gridLines, normalSpaceWidthPx: normal.spaceWidthPx, maxNodes: this.maxNodes, maxCellFragments: this.maxCells }, rules,
      this.classStyles && !sheet.tables?.length && !sheet.conditionalRules?.length ? this.textCache : undefined, this.textCache.probes);
    const element = cells.element;
    let drawings: WorkbookDrawingLayout | undefined;
    const dispose = () => { drawings?.dispose(); element.remove(); element.replaceChildren(); };
    try {
      const walker = this.surface.document.createTreeWalker(element, 0xffff_ffff);
      let nodes = 1;
      while (walker.nextNode()) if (++nodes >= this.maxNodes) throw new DocumentError("ResourceLimitExceeded", "The combined workbook window exceeds its node budget.");
      if (nodes >= this.maxNodes) throw new DocumentError("ResourceLimitExceeded", "The combined workbook window has no remaining object-layer budget.");
      drawings = await layoutWorkbookDrawings(this.surface, this.snapshot, frame, dimensions, this.content, this.providers.assets, this.providers.charts,
        this.formatter, signal, { maxNodes: this.maxNodes - nodes }, true);
      checkWindowCancellation(signal);
      element.append(drawings.element);
      const state = { frame, element, nodes: nodes + drawings.nodes, cells: cells.cells, rules,
        fonts: [...normal.fonts, ...metrics.fonts, ...cells.fonts, ...drawings.fonts],
        diagnostics: [...drawings.diagnostics, ...workbookRuleDiagnostics(rules)] };
      return { state, assets: drawings.assets, dispose };
    } catch (error) { dispose(); throw error; }
  }

  dispose(): void {
    this.content.dispose(); this.sheets.clear(); this.textCache.clear();
  }
}
