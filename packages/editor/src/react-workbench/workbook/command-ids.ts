import type { RibbonBindings } from "../ribbon-structure.js";

export const workbookBindings: RibbonBindings = {
  commands: {
    comments:"comments",newComment:"newComment",newNote:"newNote",deleteComment:"deleteComment",prevComment:"prevComment",nextComment:"nextComment",
    zoom: "zoom", zoom100: "zoom100",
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
