import { wordParityCommandIds } from "./WordParity.js";
import type { RibbonBindings } from "../ribbon-structure.js";

export const wordBindings: RibbonBindings = {
  commands: {
    ...wordParityCommandIds,
    "w:insertChart":"insert-chart",
    "w:insertEquation":"insert-equation",
    "w:insertTextBox":"insert-text-box",
    "w:insertConnector":"insert-connector",
    "w:selectRegion":"drawing-region",
    "w:watermark": "word-watermark",
    wordPageNumberMenu: "word-page-number",
    "w:pageBreak": "page-break",
    "w:insertImage": "image",
    "w:insertLink": "link",
    newComment: "comment",
    comments: "comments",
    "w:fontSettings": "font-dialog",
    fields: "directory-update",
    "w:outline": "outline",
    "w:find": "find",
    "w:replace": "replace",
  },
  galleries: { "设计": { "文档格式": "word-style-set:" } },
  launchers: { "布局": { "页面设置": { id: "page-settings", label: "页面设置对话框" }, "缩进和间距": { id: "paragraph-dialog", label: "段落对话框" } } },
};
