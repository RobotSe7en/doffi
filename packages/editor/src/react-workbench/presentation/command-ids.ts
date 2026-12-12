import type { RibbonBindings } from "../ribbon-structure.js";

export const presentationBindings: RibbonBindings = {
  commands: {
    newSlide: "add-slide",
    insertTable: "insert-table-dialog",
    insertImage: "insert-image",
    insertTextBox: "insert-text",
    slideShowFromStart: "present-start",
    slideShowFromCurrent: "present-current",
    fitSlide: "fit",
    comments: "comments",
    newComment: "comment",
    fontSettings: "font-dialog",
    editNotes: "notes",
  },
  galleries: { "设计": { "主题": "presentation-theme:" } },
};
