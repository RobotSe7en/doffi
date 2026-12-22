export const wordWorkbenchStyles: string = `
.doffi-wb-root[data-kind="document"] .wb-word-comments-pane{position:absolute;right:0;top:0;bottom:0;z-index:22;width:240px;padding:10px;background:#fff;border-left:1px solid #ddd;overflow:auto}
.doffi-wb-root[data-kind="document"] .wb-word-comments-pane>button{display:block;width:100%;text-align:left;padding:8px;border:0;background:#f5f6f8;margin-top:6px}

.doffi-wb-root[data-kind="document"] .wb-word-page-color-menu .wb-color-picker>.ribbon-tool,.doffi-wb-root[data-kind="document"] .wb-word-table-shading .wb-color-picker>.ribbon-tool{height:62px;min-width:52px;display:flex;flex-direction:column;justify-content:center}
.doffi-wb-root[data-kind="document"] .wb-word-cell-align-grid{display:grid;grid-template-columns:repeat(3,23px);grid-template-rows:repeat(3,20px);gap:1px}
.doffi-wb-root[data-kind="document"] .wb-word-shape-gallery{display:grid;grid-template-columns:repeat(4,1fr);gap:6px}

.doffi-wb-root[data-kind="document"] .wb-word-view-stack{display:flex;flex-direction:column;flex:1;min-width:0;min-height:0;position:relative}
.doffi-wb-root[data-kind="document"] .wb-word-view-stack>.wb-editor-host{flex:1;min-height:0}
.doffi-wb-root[data-kind="document"] .wb-word-split{height:50%;min-height:120px;flex:0 0 50%;border-top:4px solid #bdc5d0;overflow:hidden}
.doffi-wb-root[data-kind="document"] .wb-word-split header{height:28px;display:flex;align-items:center;justify-content:space-between;padding:0 8px;background:#f4f5f7}
.doffi-wb-root[data-kind="document"] .wb-word-immersive{font-size:20px;line-height:1.8;max-height:70vh;overflow:auto;white-space:pre-wrap}
.doffi-wb-root[data-kind="document"][data-word-focus]>.wb-ribbon,[data-word-focus]>.wb-tabs,[data-word-focus]>.wb-titlebar{display:none}
.doffi-wb-root[data-kind="document"] .wb-word-focus-exit{position:absolute;right:16px;top:8px;z-index:40}
.doffi-wb-root[data-kind="document"] .wb-word-view-stack>.wb-word-outline{position:absolute;left:0;top:0;bottom:0;z-index:25}

.doffi-wb-root[data-kind="document"] .wb-word-body {
  display: flex;
  flex: 1;
  min-width: 0;
  min-height: 0;
  position: relative;
  overflow: hidden;
}
.doffi-wb-root .wb-word-nav-tabs {display:flex;gap:8px;border-bottom:1px solid #e1e5eb;margin:4px 0 8px;}
.doffi-wb-root .wb-word-nav-tabs button{background:none;border:0;border-bottom:2px solid transparent;padding:6px 9px;font:inherit;}
.doffi-wb-root .wb-word-nav-tabs button[aria-selected=true]{color:#1757a3;border-color:currentColor;font-weight:600;}
.doffi-wb-root .wb-word-pages{height:calc(100% - 78px);overflow:auto;background:#f4f6f9;}
.doffi-wb-root .wb-word-page-preview{position:absolute;display:flex;align-items:center;justify-content:center;flex-direction:column;gap:4px;background:none;border:0;width:100%;font-size:12px;}
.doffi-wb-root .wb-word-page-preview canvas{background:white;box-shadow:0 0 0 1px #c4cbd3;}
.doffi-wb-root .wb-word-page-preview[aria-current] canvas,.doffi-wb-root .wb-word-page-preview:hover canvas{box-shadow:0 0 0 2px #2562b7;}
.doffi-wb-root[data-kind="document"] .wb-word-outline {
  width: 230px;
  flex: 0 0 230px;
  overflow: auto;
  padding: 10px;
  background: #fff;
  border-right: 1px solid #ddd;
}
.doffi-wb-root[data-kind="document"] .wb-word-outline h2,
.doffi-wb-root[data-kind="document"] .wb-word-find h2 {
  font-size: 13px;
  margin: 0;
  flex: 1;
}
.doffi-wb-root[data-kind="document"] .wb-word-panel-heading {
  display: flex;
  align-items: center;
  gap: 8px;
  margin-bottom: 8px;
}
.doffi-wb-root[data-kind="document"] .wb-word-outline ol {
  padding: 0;
  list-style: none;
  margin: 0;
}
.doffi-wb-root[data-kind="document"] .wb-word-outline li button {
  display: flex;
  width: 100%;
  white-space: normal;
  text-align: left;
  border: 0;
  background: transparent;
  gap: 6px;
}
.doffi-wb-root[data-kind="document"] .wb-word-outline small {
  color: #777;
  white-space: nowrap;
  font-size: 10px;
}
.doffi-wb-root[data-kind="document"] .wb-word-find {
  position: absolute;
  right: 10px;
  top: 10px;
  z-index: 30;
  max-width: calc(100% - 20px);
  width: 420px;
  background: #fff;
  border: 1px solid #bdc5d0;
  border-radius: 6px;
  box-shadow: 0 4px 20px #0002;
  padding: 12px;
}
.doffi-wb-root[data-kind="document"] .wb-word-find form {
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.doffi-wb-root[data-kind="document"] .wb-word-find-row {
  display: flex;
  gap: 5px;
  align-items: center;
  flex-wrap: wrap;
}
.doffi-wb-root[data-kind="document"] .wb-word-find-row input[type="text"] {
  flex: 1;
  min-width: 90px;
}
.doffi-wb-root[data-kind="document"] .wb-word-find label {
  display: flex;
  gap: 4px;
  align-items: center;
}
.doffi-wb-root[data-kind="document"] .wb-word-muted {
  color: #666;
  font-size: 11px;
  margin: 5px 0;
}
.doffi-wb-root[data-kind="document"] .wb-word-font-size {
  width: 62px;
}
.doffi-wb-root[data-kind="document"] .wb-word-menu-host {
  display: flex;
  gap: 0;
  align-items: stretch;
}
.doffi-wb-menu .wb-word-table-grid {
  display: grid;
  grid-template-columns: repeat(8, 20px);
  gap: 3px;
  padding: 6px;
}
.doffi-wb-menu .wb-word-table-grid button {
  width: 20px;
  height: 20px;
  min-width: 0;
  padding: 0;
  border: 1px solid #bbc3cc;
  border-radius: 1px;
}
.doffi-wb-menu .wb-word-table-grid button[data-highlighted="true"] {
  background: #c6dbfa;
  border-color: #185abd;
}
.doffi-wb-menu .wb-word-grid-caption {
  padding: 4px 8px;
  font-size: 12px;
}
@media (max-width: 680px) {
  .doffi-wb-root[data-kind="document"] .wb-word-outline {
    width: 165px;
    flex-basis: 165px;
  }
  .doffi-wb-root[data-kind="document"] .wb-word-find {
    right: 4px;
    top: 4px;
    max-width: calc(100% - 8px);
  }
  .doffi-wb-root[data-kind="document"] .wb-word-status-counts {
    display: none;
  }
}
@media (max-width: 390px) {
  .doffi-wb-root[data-kind="document"] .wb-word-outline {
    position: absolute;
    left: 0;
    top: 0;
    bottom: 0;
    z-index: 25;
    box-shadow: 3px 0 12px #0002;
  }
  .doffi-wb-root[data-kind="document"] .wb-word-status-part {
    gap: 3px;
  }
}

[data-word-format-painter] {
  cursor: crosshair !important;
}
[data-word-format-painter] * {
  cursor: crosshair !important;
}
.doffi-wb-root[data-kind="document"] .wb-editor-host {
  padding: 0;
  background: #eceef1;
}
.doffi-wb-root[data-kind="document"] [data-doffi-word-canvas] {
  padding: 14px 24px;
  box-sizing: border-box;
  background: #eceef1 !important;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part.wb-status-summary {
  gap: 14px;
  white-space: nowrap;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form,
.doffi-wb-root[data-kind="document"] .wb-word-status-part form label {
  display: flex;
  align-items: center;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form button {
  padding-inline: 0;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form input {
  appearance: textfield;
  padding: 0;
  border: 0;
  background: transparent;
  color: inherit;
  text-align: center;
  font: inherit;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part input[type="number"]::-webkit-inner-spin-button,
.doffi-wb-root[data-kind="document"] .wb-word-status-part input[type="number"]::-webkit-outer-spin-button {
  appearance: none;
}
.doffi-wb-root[data-kind="document"][data-compact="true"] .wb-styles-pane-group + .ribbon-group {
  width: 64px;
}
.doffi-wb-root[data-kind="document"][data-compact="true"] .wb-styles-pane-group + .ribbon-group + .ribbon-group {
  width: 61px;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form button[type="submit"] {
  display: none;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form label:focus-within ~ button[type="submit"],
.doffi-wb-root[data-kind="document"] .wb-word-status-part form button[type="submit"]:focus {
  display: inline-flex;
  margin-inline-start: 4px;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form input:focus {
  min-width: 38px;
  background: white;
}
.doffi-wb-root[data-kind="document"] .wb-word-status-part form :disabled {
  opacity: 1;
}
.doffi-wb-root[data-kind="document"]:is([data-width="mobile"],[data-width="small"]) .wb-word-language,
.doffi-wb-root[data-kind="document"]:is([data-width="mobile"],[data-width="small"]) .wb-word-compatibility,
.doffi-wb-root[data-kind="document"][data-width="small"] .wb-word-count,
.doffi-wb-root[data-kind="document"][data-width="small"] .wb-status-controls button span {
  display: none;
}
.doffi-wb-root[data-kind="document"][data-width="small"] .wb-status-controls button {
  padding-inline: 2px;
}
`;
