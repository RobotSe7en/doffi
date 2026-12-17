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
  .doffi-wb-root[data-kind="presentation"] .presentation-v3-editor {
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
  .presentation-v3-thumbnails {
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
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-rail-actions:hover,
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
`;

export const presentationRibbonStyles: string = `
.doffi-wb-root[data-kind="presentation"]
  .wb-ppt-two-rows
  > .ribbon-group-content {
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 5px;
}
.doffi-wb-root[data-kind="presentation"] .font-group {
  width: auto;
}
.doffi-wb-root[data-kind="presentation"] .paragraph-group {
  width: 226px;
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
.doffi-wb-root[data-kind="presentation"] .wb-ppt-drawing-group {
  width: 268px;
}
`;
