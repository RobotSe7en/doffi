import type { WorkbookScalarUnavailable } from "./scalar.js";
import type { ScalarValue } from "./scalar-values.js";

export type WorkbookRuleValue =
  | { readonly kind: "value"; readonly value: ScalarValue }
  | WorkbookScalarUnavailable;

export type WorkbookRuleReason =
  | WorkbookScalarUnavailable["reason"]
  | "formula-error"
  | "non-numeric-threshold"
  | "empty-scale"
  | "invalid-threshold-order"
  | "invalid-list-reference"
  | "type-mismatch";

export interface WorkbookRuleIssue {
  readonly reason: WorkbookRuleReason;
  readonly functionName?: string;
}

export type WorkbookConditionalEvaluation = {
  readonly ruleId: string;
  readonly state: "match" | "miss" | "unavailable";
  readonly issue?: WorkbookRuleIssue;
  readonly scale?: { readonly fromStop: number; readonly toStop: number; readonly ratio: number };
};

export interface WorkbookValidationEvaluation {
  readonly ruleId: string;
  readonly state: "valid" | "invalid" | "unavailable" | "none";
  readonly issue?: WorkbookRuleIssue;
}
