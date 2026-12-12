import type { RibbonBindings } from "../ribbon-structure.js";

export const workbookBindings: RibbonBindings = {
  commands: {
    zoom: "zoom", zoom100: "zoom100",
    sortSettings: "sort-settings",
    filters: "filter-settings",
    clearFilter: "clear-filter",
    reapplyFilter: "reapply-filter",
    fillSeries: "fill-series",
    sortAscending: "sort-ascending",
    sortDescending: "sort-descending",
    worksheets: "sheet-manager",
    formatCells: "format-cells",
    find: "find",
    freezePanes: "freeze",
    unfreezePanes: "unfreeze",
  },
  launchers: { "页面布局": { "页面设置": { id: "print-settings", label: "页面设置对话框" } } },
};
