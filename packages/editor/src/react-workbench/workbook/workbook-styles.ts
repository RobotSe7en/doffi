/** Workbook chrome stays outside the bounded two-canvas editor subtree. */
export const workbookWorkbenchStyles: string = `
.doffi-wb-root .wb-comments {
  width:min(320px,45%); flex:none; overflow:auto; border-left:1px solid #d8dde4;
  padding:12px; background:#f6f7f9; color:#20262c; overflow-wrap:anywhere;
}
.doffi-wb-root .wb-comments header { display:flex; align-items:center; justify-content:space-between; margin-bottom:8px }
.doffi-wb-root .wb-comments article,.doffi-wb-root .wb-comments form,.doffi-wb-root .wb-comment-tip {
  background:white; border:1px solid #d8dde4; border-radius:6px; margin:8px 0; padding:10px;
}
.doffi-wb-root .wb-comments button { margin:2px; padding:4px 6px; border:1px solid #d8dde4; border-radius:4px; background:white }
.doffi-wb-root .wb-comments textarea { display:block; width:100%; min-height:72px; margin:6px 0; resize:vertical }
.doffi-wb-root .wb-comments button[type=submit]:enabled { color:white; background:#107c41 }
.doffi-wb-root .wb-comments p { white-space:pre-wrap; user-select:text }
.doffi-wb-root .wb-comment-tip { position:absolute; max-height:120px; width:236px; overflow:hidden; overflow-wrap:anywhere; z-index:6; box-shadow:0 4px 12px #0002; pointer-events:none }
.doffi-wb-root .wb-book-print fieldset { display:flex; flex-wrap:wrap; gap:10px 16px; border:1px solid #ddd; padding:12px; margin:0 0 10px; }
.doffi-wb-root .wb-book-print label { display:flex; align-items:center; gap:6px }
.doffi-wb-root .wb-book-print input[type=number] { width:64px }
.doffi-wb-root .wb-book-print input:not([type]) { width:136px }
.doffi-wb-root .wb-book-layout {
  display: flex;
  flex: 1;
  flex-direction: column;
  min-width: 0;
  min-height: 0;
  width: 100%;
}
.doffi-wb-root .wb-book-formula {
  display: flex;
  align-items: center;
  gap: 0;
  padding: 0;
  height: 28px;
  flex: none;
  background: #fff;
  border-bottom: 1px solid #dce0e6;
  min-width: 0;
}
.doffi-wb-root .wb-book-formula .wb-book-name {
  width: 84px;
  flex: none;
  border: 0;
  border-right: 1px solid #ddd;
  border-radius: 0;
  padding: 4px 8px;
}
.doffi-wb-root .wb-book-formula .wb-book-input {
  flex: 1;
  min-width: 40px;
  border: 0;
  border-radius: 0;
  padding: 4px 6px;
}
.doffi-wb-root .wb-book-formula button {
  padding: 0;
  border: 0;
  background: transparent;
  color: #7c8586;
  width: 26px;
  height: 26px;
  font-size: 20px;
  border-radius: 0;
}
.doffi-wb-root .wb-book-main {
  display: flex;
  position: relative;
  flex: 1;
  min-width: 0;
  min-height: 100px;
  overflow: hidden;
}
.doffi-wb-root .wb-book-main .wb-editor-host {
  min-height: 150px;
}
.doffi-wb-root .wb-book-sheets {
  display: flex;
  align-items: center;
  gap: 0;
  padding: 0 6px;
  height: 28px;
  min-width: 0;
  flex-wrap: nowrap;
  background: #f3f3f3;
  border-top: 1px solid #d8dde4;
  flex: none;
}
.doffi-wb-root .wb-book-sheet-tabs {
  display: flex;
  gap: 0;
  overflow-x: auto;
  flex: 1;
  min-width: 100px;
}
.doffi-wb-root .wb-book-sheet-tabs button {
  border: 0;
  border-bottom: 3px solid transparent;
  background: transparent;
  padding: 4px 14px;
  font-size: 12px;
  border-radius: 0;
}
.doffi-wb-root .wb-book-sheet-tabs button[aria-selected="true"] {
  color: #107c41;
  border-bottom-color: #107c41;
  background: #fff;
  font-weight: 600;
}
.doffi-wb-root .wb-book-sheet-name {
  width: 120px;
}
.doffi-wb-root .wb-book-find {
  position: absolute;
  right: 8px;
  top: 8px;
  z-index: 10;
  background: #fff;
  border: 1px solid #bac4cf;
  border-radius: 6px;
  box-shadow: 0 4px 20px #0002;
  padding: 10px;
  width: 330px;
  max-width: calc(100% - 16px);
  max-height: calc(100% - 16px);
  overflow: auto;
}
.doffi-wb-root .wb-book-find-heading,
.doffi-wb-root .wb-book-find-options,
.doffi-wb-root .wb-book-find form {
  display: flex;
  align-items: center;
  gap: 6px;
}
.doffi-wb-root .wb-book-find-heading strong {
  flex: 1;
}
.doffi-wb-root .wb-book-find p {
  color: #5d6570;
  font-size: 12px;
  margin: 7px 0;
}
.doffi-wb-root .wb-book-find form input {
  flex: 1;
}
.doffi-wb-root .wb-book-find-options {
  margin: 8px 0;
  flex-wrap: wrap;
}
.doffi-wb-root .wb-book-find-options label {
  display: flex;
  align-items: center;
  gap: 3px;
}
.doffi-wb-root .wb-book-find-results button {
  display: flex;
  gap: 8px;
  text-align: left;
  width: 100%;
  white-space: normal;
  margin-bottom: 3px;
}
.doffi-wb-root .wb-book-find-results span {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.doffi-wb-root .wb-book-diagnostics {
  background: #fff8df;
  padding: 4px 10px;
  max-height: 150px;
  overflow: auto;
  flex: none;
  font-size: 12px;
}
.doffi-wb-root .wb-book-diagnostics p {
  margin: 4px 0;
}
.doffi-wb-root .wb-book-review {
  display: flex;
  align-items: center;
  gap: 5px;
  flex-wrap: wrap;
  padding: 5px 8px;
  background: #eef5ff;
  border-bottom: 1px solid #c9d8eb;
  flex: none;
}
.doffi-wb-root .wb-book-review select {
  max-width: 170px;
}
.doffi-wb-root .wb-book-statistics {
  display: flex;
  gap: 10px;
  flex-wrap: wrap;
}
.doffi-wb-root .wb-book-diagnostic-error {
  display: flex;
  gap: 6px;
  align-items: center;
  padding: 4px 8px;
  background: #fff2f0;
  color: #a12626;
  flex: none;
  white-space: pre-wrap;
}
.doffi-wb-root .wb-book-diagnostic-error span {
  flex: 1;
}
.doffi-wb-root .wb-book-axis {
  width: 64px;
}
.doffi-wb-root .wb-book-filter {
  width: 125px;
}
.doffi-wb-root[data-kind="workbook"] .wb-ribbon {
  flex-wrap: nowrap;
  overflow-x: auto;
}
.doffi-wb-root[data-kind="workbook"] .wb-combobox {
  width: 115px;
}
.doffi-wb-root[data-kind="workbook"] .wb-combobox input {
  min-width: 0;
  width: 0;
  flex: 1;
}
.doffi-wb-root[data-kind="workbook"] .font-group .font-family-field {
  width: 177px;
}
.doffi-wb-root[data-kind="workbook"] .workbook-styles-group {
  width: 216px;
}
.doffi-wb-root[data-kind="workbook"]
  .workbook-styles-group
  > .ribbon-group-content {
  flex-direction: row;
  gap: 4px;
}
.doffi-wb-root[data-kind="workbook"] .workbook-cells {
  width: 76px;
}
.doffi-wb-root[data-kind="workbook"] .workbook-edit {
  width: 233px;
}
@media (max-width: 680px) {
  .doffi-wb-root .wb-book-formula {
    padding: 4px;
  }
  .doffi-wb-root .wb-book-formula .wb-book-name {
    width: 80px;
  }
  .doffi-wb-root .wb-book-sheets {
    padding: 4px;
  }
  .doffi-wb-root .wb-book-sheet-name {
    width: 90px;
  }
  .doffi-wb-root .wb-book-statistics {
    gap: 5px;
  }
  .doffi-wb-root .wb-book-sheets > button {
    font-size: 11px;
    padding: 3px 5px;
  }
}
@media (max-width: 390px) {
  .doffi-wb-root .wb-book-formula .wb-book-name {
    width: 70px;
  }
  .doffi-wb-root .wb-book-formula {
    gap: 2px;
  }
  .doffi-wb-root .wb-book-sheets {
    gap: 2px;
  }
  .doffi-wb-root .wb-book-sheet-tabs {
    flex-basis: 100%;
  }
}

.doffi-wb-root[data-kind="workbook"] .font-group > .ribbon-group-content,
.doffi-wb-root[data-kind="workbook"] .number-group > .ribbon-group-content,
.doffi-wb-root[data-kind="workbook"] .workbook-cells > .ribbon-group-content,
.doffi-wb-root[data-kind="workbook"]
  .workbook-styles-group
  > .ribbon-group-content {
  flex-direction: column;
  justify-content: center;
  gap: 4px;
}
.doffi-wb-root[data-kind="workbook"] .font-group {
  width: 307px;
}
.doffi-wb-root[data-kind="workbook"] .workbook-alignment .ribbon-tool-stack {
  gap: 4px;
  justify-content: center;
}
.doffi-wb-root[data-kind="workbook"] .number-group {
  width: 177px;
}
.doffi-wb-root[data-kind="workbook"] .number-group .wb-combobox {
  width: 155px;
}
.doffi-wb-root[data-kind="workbook"] .font-group .font-size-field {
  width: 52px;
}
.doffi-wb-root[data-kind="workbook"] .font-group .font-size-field input {
  width: 35px;
}
.doffi-wb-root[data-kind="workbook"] .workbook-cells .wb-book-axis {
  width: 56px;
  height: 23px;
}
.doffi-wb-root[data-kind="workbook"]
  .workbook-edit
  .ribbon-tool-stack
  > .ribbon-tool {
  min-height: 20px;
}
.doffi-wb-root[data-kind="workbook"]
  .ribbon-group.workbook-styles-group
  > .ribbon-group-content {
  flex-direction: row;
  gap: 4px;
}
.doffi-wb-root .wb-cell-style-gallery {display:none}
.doffi-wb-root[data-kind="workbook"][data-width="wide"] .workbook-styles-group {
  width: auto;
}
.doffi-wb-root[data-kind="workbook"][data-width="wide"] .wb-cell-style-gallery {
  display:grid;
  grid-template-columns: repeat(5, 82px);
  grid-template-rows: repeat(2, 21px);
  gap:4px 2px;
  padding:4px;
  border:1px solid #d0d0d0;
  border-radius:3px;
  align-self:center;
}
.doffi-wb-root .wb-cell-style-gallery button {
  min-width:0; min-height:0; padding:0 4px; border:1px solid transparent;
  border-radius:1px; text-align:left; font-size:12px; overflow:hidden; text-overflow:ellipsis;
}
.doffi-wb-root .wb-cell-style-gallery button:nth-child(5) {grid-column:1}
.doffi-wb-root .wb-cell-style-gallery button:is(:hover,[aria-pressed="true"]) {border-color:#217346}
.doffi-wb-root .wb-book-fx {font:italic 20px Georgia,serif;color:#bbc0c2;flex:none;width:28px;text-align:center}
`;
