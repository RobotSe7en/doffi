import type { DeepReadonly, WorkbookAutoFilter, WorkbookFilterCriterion, WorkbookSort } from "@doffi/core";
import { empty } from "../export/xml.js";
import { bool, element, rangeRef, xstring } from "./xml.js";

function filterCriterion(criterion: DeepReadonly<WorkbookFilterCriterion>): string {
  switch (criterion.kind) {
    case "values":
      return element("filters", criterion.values.map(value => empty("filter", { val: xstring(value) })).join("") +
        criterion.dates.map(({ grouping, ...parts }) => empty("dateGroupItem", { ...parts, dateTimeGrouping: grouping })).join(""),
      { blank: bool(criterion.blank) });
    case "custom":
      return element("customFilters", criterion.tests.map(test =>
        empty("customFilter", { operator: test.operator, val: xstring(test.value) })).join(""), { and: bool(criterion.and) });
    case "top":
      return empty("top10", { top: bool(criterion.top), percent: bool(criterion.percent), val: criterion.count });
    case "dynamic":
      return empty("dynamicFilter", { type: criterion.type });
  }
}
function sortState(sort: DeepReadonly<WorkbookSort>): string {
  return element("sortState", sort.keys.map(key => empty("sortCondition", { descending: bool(key.descending), ref: rangeRef({
    from: { row: sort.range.from.row, column: key.column }, to: { row: sort.range.to.row, column: key.column },
  }) })).join(""), { ref: rangeRef(sort.range), caseSensitive: bool(sort.caseSensitive), sortMethod: sort.method });
}
export function autoFilter(filter: DeepReadonly<WorkbookAutoFilter>): string {
  return element("autoFilter", filter.columns.map(column => element("filterColumn", column.criterion ? filterCriterion(column.criterion) : "", {
    colId: column.column - filter.range.from.column, hiddenButton: bool(column.hiddenButton), showButton: bool(column.showButton),
  })).join("") + (filter.sort ? sortState(filter.sort) : ""), { ref: rangeRef(filter.range) });
}
