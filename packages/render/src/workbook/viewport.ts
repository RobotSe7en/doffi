import type { AxisCell } from "./dimensions.js";

export interface WorkbookPane {
  readonly kind: "corner" | "frozenRows" | "frozenColumns" | "body";
  /** Logical inline coordinates work for both left-to-right and RTL sheets. */
  readonly inlineStartPt: number; readonly blockStartPt: number;
  readonly widthPt: number; readonly heightPt: number;
  readonly sourceLeftPt: number; readonly sourceTopPt: number;
  readonly rows: readonly AxisCell[]; readonly columns: readonly AxisCell[];
}
export interface WorkbookViewportLayout {
  readonly widthPt: number; readonly heightPt: number;
  readonly panes: readonly WorkbookPane[];
  readonly scrollLeftPt: number; readonly scrollTopPt: number;
  readonly maxScrollLeftPt: number; readonly maxScrollTopPt: number;
  readonly cellCount: number;
}
