import type { RibbonBindings } from "../ribbon-structure.js";

export const workbookBindings: RibbonBindings = {
  commands: {
    hyperlinks: "hyperlinks", tables: "tables", rules: "rules",
    printSettings:"print-settings",pageBreaks:"print-settings",printGridlines:"print-settings",printHeadings:"print-settings",
    scaleWidth:"print-settings",scaleHeight:"print-settings",preview:"preview",
    comments:"comments",newComment:"newComment",newNote:"newNote",deleteComment:"deleteComment",prevComment:"prevComment",nextComment:"nextComment",
    zoom: "zoom", zoom100: "zoom100",
    autoSum: "auto-sum", insertFunction: "insert-function", recalculate: "recalculate",
    names: "names", defineName: "define-name", useName: "use-name", recalculateSheet: "recalculate-sheet",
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
