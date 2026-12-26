import type { WorkbookRangeChange } from "../runtime.js";

/** Cell-level invalidation, never an authorization token or an editable
 * source. Layout owners must separately compare metadata, styles and content. */
export interface WorkbookChangeImpact {
  readonly documentId: string;
  readonly fromRevision: number;
  readonly revision: number;
  readonly sourceRanges: readonly WorkbookRangeChange[];
  readonly calculatedRanges: readonly WorkbookRangeChange[];
}
