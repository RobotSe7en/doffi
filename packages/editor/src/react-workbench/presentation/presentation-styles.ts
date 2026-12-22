export const presentationWorkbenchStyles: string = `
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail {
  position: relative;
  display: flex;
  flex-direction: column;
  overflow: hidden;
  --rail-width: 152px;
  --thumb-gutter: 26px;
  flex: 0 0 var(--rail-width);
  min-height: 0;
  background: #f5f5f5;
  border-right: 1px solid #d2d2d2;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail-actions {
  display: flex;
  position: absolute;
  top: 5px;
  left: 2px;
  right: 2px;
  z-index: 10;
  gap: 1px;
  padding: 2px;
  background: white;
  border: 1px solid #ddd;
  border-radius: 4px;
  opacity: 0;
  transform: translateY(calc(-100% + 3px));
  transition: opacity 100ms, transform 100ms;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail-actions button {
  flex: 1 1 0;
  min-width: 0;
  height: 24px;
  padding: 0;
  justify-content: center;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail-actions .wb-ribbon-label {
  display: none;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-thumbnails {
  flex: 1;
  min-height: 0;
  overflow: hidden;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-center {
  display: flex;
  flex-direction: column;
  flex: 1;
  min-width: 0;
  min-height: 0;
  background: #f5f5f5;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-notes-prompt {
  border: 0;
  border-top: 1px solid #d2d2d2;
  flex: 0 0 44px;
  background: #f5f5f5;
  color: #202020;
  text-align: left;
  justify-content: flex-start;
  padding: 6px 7px 20px;
  font: 13px/17px -apple-system, sans-serif;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-notes {
  background: #f5f5f5;
  border-top: 1px solid #ccd2dd;
  padding: 5px 8px;
  display: flex;
  flex-direction: column;
  gap: 3px;
  flex: none;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-notes-header {
  display: flex;
  justify-content: space-between;
  font-size: 12px;
  gap: 8px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-notes textarea {
  min-height: 50px;
  height: 56px;
  resize: vertical;
  max-height: 180px;
  width: 100%;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector {
  flex: 0 0 270px;
  width: 270px;
  overflow: auto;
  background: white;
  border-left: 1px solid #ccd2dd;
  padding: 8px;
  min-height: 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector h2 {
  font-size: 13px;
  margin: 10px 0 6px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector h3 {
  font-size: 12px;
  margin: 8px 0 5px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector label {
  display: flex;
  flex-direction: column;
  gap: 4px;
  margin: 5px 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector select[multiple] {
  width: 100%;
  min-height: 78px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-fields {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 5px 8px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-fields input {
  width: 100%;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-flips {
  display: flex;
  gap: 10px;
  flex-wrap: wrap;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-flips label {
  flex-direction: row;
  align-items: center;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-muted {
  color: #666;
  font-size: 11px;
  margin: 5px 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector section {
  border-top: 1px solid #ddd;
  padding: 6px 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-grid,
.doffi-wb-dialog .wb-ppt-chart-grid {
  overflow: auto;
  max-height: 300px;
  max-width: 100%;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-grid table,
.doffi-wb-dialog .wb-ppt-chart-grid table {
  border-collapse: collapse;
  min-width: 100%;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-grid th,
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-grid td,
.doffi-wb-dialog .wb-ppt-chart-grid th,
.doffi-wb-dialog .wb-ppt-chart-grid td {
  border: 1px solid #ddd;
  padding: 2px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-grid input,
.doffi-wb-dialog .wb-ppt-chart-grid input {
  min-width: 70px;
  width: 90px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-tools,
.doffi-wb-dialog .wb-ppt-chart-tools {
  display: flex;
  flex-wrap: wrap;
  gap: 4px;
  margin: 6px 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-chart-json,
.doffi-wb-dialog .wb-ppt-chart-json {
  width: 100%;
  height: 130px;
  font: 11px monospace;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-comments textarea {
  width: 100%;
  height: 70px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-comment {
  border-bottom: 1px solid #ddd;
  padding: 5px 0;
  white-space: pre-wrap;
  overflow-wrap: anywhere;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-comment button {
  margin: 3px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-status-controls {
  display: flex;
  align-items: center;
  gap: 3px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls {
  display: flex;
  gap: 6px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls button {
  gap: 5px;
  height: 22px;
  border-radius: 4px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls [data-command-id="preview"] .wb-ribbon-label {display:none}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls button[aria-pressed="true"] {background:#dedede}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls svg {width:16px;height:16px}
.doffi-wb-root[data-kind="presentation"] .wb-ribbon input[type="number"] {
  width: 58px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-file {
  position: absolute;
  width: 1px;
  height: 1px;
  opacity: 0;
  overflow: hidden;
}
@media (max-width: 900px) {
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector {
    flex-basis: 220px;
    width: 220px;
  }
}
@media (max-width: 680px) {
  .doffi-wb-root[data-kind="presentation"] .wb-editor-host {
    padding: 14px 12px 24px;
  }
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-rail {
    --rail-width: 94px;
    overflow: hidden;
  }
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-rail-actions {
    display: none;
  }
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-inspector {
    position: absolute;
    right: 0;
    top: 0;
    bottom: 0;
    z-index: 12;
    width: min(270px, 80vw);
    box-shadow: -4px 0 14px #0002;
  }
  .doffi-wb-root[data-kind="presentation"]
    .wb-ppt-inspector[data-mobile-open="false"] {
    display: none;
  }
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-notes-header span {
    display: none;
  }
  .doffi-wb-root[data-kind="presentation"] .doffi-presentation-editor {
    min-height: 180px !important;
  }
}
@media (max-width: 390px) {
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-notes {
    padding: 4px;
  }
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-status-controls {
    gap: 3px;
  }
}
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-thumbnails
  .doffi-presentation-thumbnails {
  background: #f5f5f5 !important;
  width: 100% !important;
}
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-thumbnails
  button[aria-current="true"] {
  border-color: #fff !important;
  box-shadow: 0 0 0 3px var(--wb-accent);
}
.doffi-wb-root[data-kind="presentation"] .wb-editor-host {
  padding: 0 2px;
  background: #f5f5f5;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail:hover .wb-ppt-rail-actions,
.doffi-wb-root[data-kind="presentation"] .wb-ppt-rail-actions:focus-within {
  opacity: 1;
  transform: translateY(0);
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-thumbnails button {
  display: block;
  left: var(--thumb-gutter) !important;
  height: auto !important;
  padding: 0 !important;
  border-radius: 5px;
  box-shadow: 0 0 0 1px #d3d3d3;
  border-color: #fff !important;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-thumbnails canvas {
  display: block;
  border-radius: 3px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-thumbnails button::before {
  content: attr(data-slide-number);
  position: absolute;
  top: 0;
  right: calc(100% + 9px);
  font: 12px/16px -apple-system, sans-serif;
  color: #202020;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-thumbnails button > span {
  display: none !important;
}
@media(min-width:1440px) {
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-rail {--rail-width:196px;--thumb-gutter:30px}
}
@media(max-width:1100px) {
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-rail {--rail-width:105px;--thumb-gutter:23px}
}
@media(max-width:800px) {
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-rail {--rail-width:100px;--thumb-gutter:21px}
  .doffi-wb-root[data-kind="presentation"] .wb-ppt-view-controls {display:none}
}
@media(max-width:460px) {
  .doffi-wb-root[data-kind="presentation"] .wb-status-summary .wb-ppt-language {display:none}
}
`;

export const presentationRibbonStyles: string = `
.doffi-wb-root .wb-ppt-find {
  position: absolute;
  top: 8px;
  right: 14px;
  z-index: 30;
  display: grid;
  grid-template-columns: minmax(55px, 1fr) auto repeat(3, 26px);
  gap: 4px;
  padding: 10px;
  width: min(362px, calc(100% - 28px));
  align-items: center;
  background: white;
  border: 1px solid #d9d9d9;
  border-radius: 12px;
  box-shadow: 0 4px 14px #0002;
}
.doffi-wb-root .wb-ppt-find input[type="search"] {
  min-width: 0;
  height: 26px;
  border-radius: 6px;
  padding-inline: 7px;
  border: 1px solid #b1b1b1;
}
.doffi-wb-root .wb-ppt-find label {
  grid-column: 1 / -1;
  display: flex;
  align-items: center;
}
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-two-rows
  > .ribbon-group-content {
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 5px;
}
.doffi-wb-root[data-kind="presentation"] .font-group > .ribbon-group-content,
.doffi-wb-root[data-kind="presentation"] .paragraph-group > .ribbon-group-content {
  gap: 10px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-insert-group > .ribbon-group-content {
  align-items: flex-start;
  gap: 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-drawing-group .wb-color-picker > .ribbon-tool:first-child {
  width: auto;
  height: 20px;
  min-height: 20px;
  padding: 0 5px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-drawing-group {
  width: 203px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .clipboard-group {
  width: 122px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .clipboard-group .ribbon-tool-stack > .ribbon-tool {
  width: auto;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .clipboard-group .ribbon-tool-stack > .ribbon-tool > span:last-child {
  display: inline;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .wb-ppt-slides-group {
  width: 132px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .font-group {
  width: 342px;
  padding-inline: 10px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .font-group .font-family-field {
  width: 173px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .font-group .ribbon-font-selects {
  gap: 1px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .font-group .ribbon-font-selects > .ribbon-tool:not(.wb-ribbon-menu-tool) {
  width: 20px;
  padding-inline: 0;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .paragraph-group {
  width: 293px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .paragraph-group .ribbon-icon-row,
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .font-group .ribbon-icon-row:not(.ribbon-font-selects) {
  width: 100%;
  justify-content: space-between;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .wb-ppt-insert-group {
  width: 169px;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .wb-ppt-insert-group > .ribbon-group-content {
  justify-content: space-between;
}
.doffi-wb-root[data-kind="presentation"][data-width="wide"] .wb-ppt-drawing-group ~ .ribbon-group {
  width: 57px;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-two-rows .ribbon-icon-row {
  height: 24px;
  flex-wrap: nowrap;
}
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-two-rows
  .ribbon-icon-row
  > .ribbon-tool {
  flex-shrink: 0;
}
.doffi-wb-root[data-kind="presentation"] .wb-ppt-file {
  display: none;
}
.doffi-wb-root[data-kind="presentation"] .font-group .font-family-field {
  width: 100px;
}

.doffi-wb-root .wb-transition-strip {
  display: flex;
  align-items: center;
  border: 1px solid #cfcfcf;
  border-radius: 3px;
  padding: 0 2px;
  height: 58px;
}
.doffi-wb-root .wb-transition-strip .transition {
  max-width: clamp(248px, calc(100vw - 650px), 920px);
  overflow-x: auto;
  gap: 0;
  height: 54px;
  scrollbar-width: none;
}
.doffi-wb-root .wb-transition-strip .transition > button {
  flex: 0 0 clamp(68px, 5.75vw, 92px);
  height: 54px;
  gap: 0;
  padding: 1px 3px;
}
.doffi-wb-root .wb-transition-strip .transition > button > span {
  border: none;
  height: 37px;
  width: 54px;
  background: transparent;
}
.doffi-wb-root .wb-transition-strip .transition > button[aria-pressed="true"] {
  background: #fbe0d8;
  border: 1px solid #cd7056;
  border-radius: 3px;
}
.doffi-wb-root .wb-transition-strip > button { padding: 0 3px; min-width: 17px; height: 50px; }
.doffi-wb-root .wb-transition-options,
.doffi-wb-root .wb-transition-action {
  display:flex; flex-direction: column; align-items:center; justify-content:center;
  gap: 4px; font-size:11px; background:transparent; border:0;
}
.doffi-wb-root .wb-transition-time input[type="number"] { width: 72px; font-variant-numeric:tabular-nums; }
.doffi-wb-root .wb-transition-time label { display:flex; align-items:center; gap:5px; }
.doffi-wb-root .wb-transition-time .ribbon-icon-row > label:first-child { width:130px; justify-content:space-between; }
`;
