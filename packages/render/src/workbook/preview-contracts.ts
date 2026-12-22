import type { WorkbookChangeImpact } from "@doffi/core";
import type { LegacyWorkbookModel } from "@doffi/core/internal";
import type { WorkbookWindowSource } from "./window-source.js";
import type { WorkbookAssetSource } from "./assets.js";
import type { WorkbookChartSource } from "./chart-source.js";
import type { WorkbookRuleSource } from "./rule-source.js";

/** The host owns these already validated, authorized providers and their
 * Worker/transport lifetime. A preview never serializes the complete workbook
 * or disposes a shared provider. Identifiers alone grant no access. */
export interface WorkbookPreviewSource {
  readonly kind: "workbook";
  readonly cells: WorkbookWindowSource;
  readonly assets: WorkbookAssetSource;
  readonly charts: WorkbookChartSource;
  readonly rules?: WorkbookRuleSource;
  /** Cell invalidation from this provider's authorized immutable sources and
   * completed calculations. Metadata/style compatibility is checked separately. */
  readonly impact?: WorkbookChangeImpact;
}
export type WorkbookPreviewInput = LegacyWorkbookModel | WorkbookPreviewSource;
