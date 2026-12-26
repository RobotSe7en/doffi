import type { WorkbookAutoFilter, WorkbookFilterDate, WorkbookRange, WorkbookSort } from "../../contracts/workbook.js";
import { checkLimit, invalid } from "../../document/validation.js";
import { checkRange } from "./range-admission.js";

function contains(outer: WorkbookRange, inner: WorkbookRange): boolean {
  return inner.from.row >= outer.from.row && inner.to.row <= outer.to.row && inner.from.column >= outer.from.column && inner.to.column <= outer.to.column;
}
export function sortDefinition(sort: WorkbookSort, outer: WorkbookRange): number {
  checkRange(sort.range); if (!contains(outer, sort.range)) invalid("A sort definition exceeds its owning range.");
  const columns = new Set<number>();
  for (const key of sort.keys) {
    if (key.column < sort.range.from.column || key.column > sort.range.to.column || columns.has(key.column)) invalid("Sort keys must have unique columns within their range.");
    columns.add(key.column);
  }
  return columns.size + 1;
}
function dateFilter(date: WorkbookFilterDate): void {
  const fields = ["year", "month", "day", "hour", "minute", "second"] as const, end = fields.indexOf(date.grouping);
  for (const [index, key] of fields.entries()) if ((date[key] !== undefined) !== (index <= end)) invalid("A date filter must specify exactly the components of its grouping.");
  if (date.day !== undefined) {
    const leap = date.year % 4 === 0 && (date.year % 100 !== 0 || date.year % 400 === 0), days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    // Excel's historical 1900-02-29 is a supported serial-calendar value.
    if (date.day > days[date.month! - 1]! && !(date.year === 1900 && date.month === 2 && date.day === 29)) invalid("A date filter has an impossible calendar day.");
  }
}
export function filterDefinition(filter: WorkbookAutoFilter, maxItems: number): number {
  checkRange(filter.range); let count = 1; const columns = new Set<number>();
  for (const column of filter.columns) {
    if (column.column < filter.range.from.column || column.column > filter.range.to.column || columns.has(column.column)) invalid("Filter columns must be unique and within their range.");
    columns.add(column.column); count++;
    const criterion = column.criterion;
    if (criterion?.kind === "values") { count += criterion.values.length + criterion.dates.length; checkLimit(count, maxItems); for (const date of criterion.dates) dateFilter(date); }
    if (criterion?.kind === "custom") count += criterion.tests.length;
    if (criterion?.kind === "top" && criterion.percent && criterion.count > 100) invalid("A percentage filter exceeds one hundred percent.");
    checkLimit(count, maxItems);
  }
  if (filter.sort) count += sortDefinition(filter.sort, filter.range);
  return count;
}
