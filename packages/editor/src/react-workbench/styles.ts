/** Shared React chrome; component rules own menus, dialogs and ribbon controls. */
export const workbenchChromeStyles: string = /* css */ `
.doffi-wb-root button {
  transition: none;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid #d5d9df;
  border-radius: 4px;
  background: #fff;
  padding: 4px 8px;
  gap: 4px;
  font: inherit;
  color: inherit;
  cursor: pointer;
  white-space: nowrap;
}

.doffi-wb-dialog * {
  box-sizing: border-box;
}

.doffi-wb-menu * {
  box-sizing: border-box;
}

.doffi-wb-dialog [hidden] {
  display: none;
}

.doffi-wb-menu [hidden] {
  display: none !important;
}

.doffi-wb-dialog button {
  font: inherit;
  color: inherit;
  border: 1px solid #d5d9df;
  border-radius: 4px;
  background: #fff;
  padding: 4px 8px;
  cursor: pointer;
  white-space: nowrap;
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.doffi-wb-root svg {
  flex-shrink: 0;
}

.doffi-wb-dialog button:disabled {
  cursor: default;
  opacity: 0.4;
}

.doffi-wb-menu button:disabled {
  opacity: 0.45;
  cursor: default;
}

.doffi-wb-root button[aria-pressed="true"] {
  background: #dce8f9;
  border-color: var(--wb-accent);
}

.doffi-wb-root button[aria-pressed="mixed"] {
  background: #dce8f9;
  border-color: var(--wb-accent);
}

.doffi-wb-root textarea {
  font: inherit;
  color: inherit;
  border: 1px solid #ccd2dd;
  border-radius: 3px;
  padding: 3px 5px;
  min-width: 0;
  max-width: 100%;
  background: white;
}

.doffi-wb-dialog input {
  min-width: 0;
  font: inherit;
  border: 1px solid #d5d5d5;
  border-radius: 5px;
  background: white;
  color: #222;
  padding: 3px 7px;
  min-height: 25px;
  max-width: 100%;
}

.doffi-wb-dialog select {
  min-width: 0;
  font: inherit;
  border: 1px solid #d5d5d5;
  border-radius: 5px;
  background: white;
  color: #222;
  padding: 3px 7px;
  min-height: 25px;
  max-width: 100%;
  width: 100%;
}

.doffi-wb-dialog textarea {
  min-width: 0;
  font: inherit;
  border: 1px solid #d5d5d5;
  border-radius: 5px;
  background: white;
  color: #222;
  padding: 3px 7px;
  min-height: 25px;
  max-width: 100%;
}

.doffi-wb-dialog :focus-visible {
  outline: 2px solid #185abd;
  outline-offset: 1px;
}

.doffi-wb-menu :focus-visible {
  outline: 2px solid #185abd;
  outline-offset: 1px;
}

.doffi-wb-root .wb-autosave {
  display: flex;
  align-items: center;
  margin-right: 4px;
  gap: 7px;
  font-size: 11px;
}

.doffi-wb-root .wb-qat {
  display: flex;
  align-items: center;
  min-width: 0;
  max-width: 100%;
  flex-wrap: nowrap;
  gap: 2px;
}

.doffi-wb-root .wb-tabs button {
  position: relative;
  border: 0;
  border-bottom: 3px solid transparent;
  border-radius: 0;
  padding: 7px 12px;
  background: transparent;
}

.doffi-wb-root .wb-group {
  display: flex;
  align-items: center;
  gap: 4px;
  flex-wrap: wrap;
  max-width: 420px;
  border-right: 1px solid #ddd;
  padding: 0 10px 14px 2px;
  position: relative;
}

.doffi-wb-root .wb-group > legend {
  position: absolute;
  bottom: 0;
  left: 0;
  right: 8px;
  text-align: center;
  color: #666;
  font-size: 11px;
}

.doffi-wb-root .wb-content {
  flex: 1;
  display: flex;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  position: relative;
}

.doffi-wb-root .wb-editor-host {
  flex: 1;
  min-width: 0;
  min-height: 0;
  position: relative;
  overflow: hidden;
}

.doffi-wb-root .wb-status input[type="number"] {
  width: 58px;
}

.doffi-wb-root .wb-error {
  color: #a12626;
  white-space: pre-wrap;
}

.doffi-wb-dialog [role="alert"] {
  color: #a12626;
  white-space: pre-wrap;
}

.doffi-wb-root .office-keytip {
  position: absolute;
  left: 50%;
  top: 24px;
  z-index: 20;
  background: #fff6bf;
  color: #222;
  border: 1px solid #777;
  padding: 0 3px;
  font-size: 11px;
  pointer-events: none;
}

.doffi-wb-menu {
  position: fixed;
  z-index: 2147483000;
  background: white;
  color: #222;
  max-width: calc(100vw - 16px);
  max-height: calc(100dvh - 16px);
  overflow: auto;
  min-width: 180px;
  padding: 5px 0;
  border: 1px solid #c0c0c0;
  border-radius: 6px;
  box-shadow: 0 7px 24px #0003;
  font:
    12px/1.4 -apple-system,
    BlinkMacSystemFont,
    "PingFang SC",
    sans-serif;
}

.doffi-wb-menu [role="separator"] {
  height: 1px;
  background: #ddd;
  margin: 3px;
}

.doffi-wb-dialog {
  --wb-accent: #185abd;
  box-sizing: border-box;
  width: 660px;
  max-width: calc(100vw - 32px);
  max-height: calc(100dvh - 32px);
  border: 1px solid #c7c7c7;
  border-radius: 10px;
  padding: 0;
  color: #252525;
  background: #fff;
  box-shadow: 0 16px 60px #0004;
  font:
    13px/1.45 -apple-system,
    BlinkMacSystemFont,
    "PingFang SC",
    sans-serif;
  overflow: auto;
}

.doffi-wb-dialog::backdrop {
  background: #0002;
}

.doffi-wb-dialog h2 {
  font-size: 15px;
  margin: 0 0 14px;
}

.doffi-wb-dialog .wb-dialog-content {
  display: flex;
  margin: 0 20px 12px;
  padding: 25px 18px 18px;
  border: 1px solid #e6e6e6;
  border-radius: 4px;
  background: #f8f8f8;
  min-height: 420px;
  flex-direction: column;
  gap: 12px;
}

.doffi-wb-dialog label {
  display: flex;
  flex-direction: column;
  gap: 5px;
  color: #333;
  font: inherit;
}

.doffi-wb-dialog label.office-checkbox-label {
  flex-direction: row;
  align-items: center;
}

.doffi-wb-dialog .wb-dialog-tabs {
  display: flex;
  justify-content: center;
  padding: 10px 14px 0;
  margin-bottom: -10px;
  gap: 0;
  background: #fff;
  position: sticky;
  top: 0;
  z-index: 1;
}

.doffi-wb-dialog [role="tabpanel"] {
  flex-direction: column;
  gap: 10px;
  display: block;
}

.doffi-wb-dialog .wb-dialog-footer {
  margin-top: 16px;
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 12px;
  padding: 3px 20px 18px;
  margin: 0;
}

.doffi-wb-dialog button.primary {
  background: var(--wb-accent, #185abd);
  color: white;
}

.doffi-wb-root .wb-split-button {
  display: inline-flex;
  align-items: stretch;
}

.doffi-wb-root .wb-split-button > button:first-child {
  border-radius: 4px 0 0 4px;
}

.doffi-wb-root .wb-split-button > button:last-of-type {
  border-radius: 0 4px 4px 0;
  padding: 3px 4px;
}

.doffi-wb-root .wb-group-launcher {
  position: absolute;
  bottom: 0;
  right: 0;
  padding: 0;
  width: 15px;
  height: 15px;
  border: 0;
  background: transparent;
}

.doffi-wb-root .wb-group-launcher > span {
  display: none;
}

.doffi-wb-menu.wb-color-menu {
  width: 250px;
  padding: 7px;
}

.doffi-wb-root .wb-color-grid {
  display: grid;
  grid-template-columns: repeat(10, minmax(0, 1fr));
  gap: 3px;
  padding: 6px 0;
}

.doffi-wb-root .wb-highlight-grid {
  display: grid;
  grid-template-columns: repeat(5, minmax(0, 1fr));
  gap: 5px;
  padding: 7px 0;
}

.doffi-wb-menu .wb-color-swatch {
  display: block;
  min-width: 0;
  width: 100%;
  height: 19px;
  padding: 0;
  border: 1px solid #bbb;
  border-radius: 0;
}

.doffi-wb-menu .wb-color-swatch:hover {
  outline: 2px solid #185abd;
  outline-offset: 1px;
}

.doffi-wb-menu .wb-color-swatch:focus {
  outline: 2px solid #185abd;
  outline-offset: 1px;
}

.doffi-wb-root .wb-highlight-grid .wb-color-swatch {
  height: 25px;
}

.doffi-wb-root .wb-custom-color {
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 6px 0;
}

.doffi-wb-root .wb-custom-color input[type="color"] {
  width: 30px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .wb-custom-color input[type="text"] {
  width: 82px;
  min-width: 0;
}

.doffi-wb-root .wb-custom-color button {
  width: auto;
}

.doffi-wb-dialog .wb-dialog-extra:first-child {
  margin-right: auto;
}

.doffi-wb-root .wb-collaboration { display: grid; gap: 12px; overflow-wrap: anywhere; }
.doffi-wb-root .wb-collaboration fieldset { margin: 0; padding: 12px; min-width: 0; border: 1px solid #d7dbe0; border-radius: 6px; }
.doffi-wb-root .wb-collaboration legend { font-weight: 600; }
.doffi-wb-root .wb-collaboration button { white-space: normal; margin: 6px 4px 0 0; }
.doffi-wb-root .wb-collaboration [role="alert"] { color: #a52020; }

.doffi-wb-root .wb-dock-pane {
  display: flex;
  flex-direction: column;
  flex: 0 0 auto;
  width: 300px;
  max-width: 90vw;
  min-height: 0;
  background: #f8f9fa;
  color: #242424;
  border-left: 1px solid #ddd;
  border-right: 1px solid #ddd;
  font:
    13px/1.4 system-ui,
    sans-serif;
}

.doffi-wb-root .wb-dock-pane[data-dock="left"] {
  order: -1;
}

.doffi-wb-root .wb-dock-pane[data-dock="floating"] {
  position: absolute;
  right: 10px;
  top: 10px;
  max-height: 90%;
  z-index: 20;
  box-shadow: 0 5px 20px #0003;
}

.doffi-wb-root .wb-dock-header {
  display: flex;
  align-items: center;
  gap: 8px;
  padding: 8px 12px;
  border-bottom: 1px solid #ddd;
}

.doffi-wb-root .wb-dock-header h3 {
  flex: 1;
  margin: 0;
  font-size: 14px;
}

.doffi-wb-root .wb-dock-body {
  padding: 12px;
  overflow: auto;
  display: flex;
  flex-direction: column;
  gap: 10px;
  min-height: 0;
}

.doffi-wb-root .wb-dock-pane label {
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.doffi-wb-root .wb-dock-pane label.office-checkbox-label {
  flex-direction: row;
  align-items: center;
}

.doffi-wb-root .wb-dock-pane button {
  font: inherit;
  border: 1px solid #ccd2dd;
  background: #fff;
  color: inherit;
  border-radius: 4px;
  padding: 4px 8px;
  cursor: pointer;
}

.doffi-wb-root .wb-dock-pane input {
  font: inherit;
  min-width: 0;
  max-width: 100%;
  padding: 4px;
  border: 1px solid #ccd2dd;
}

.doffi-wb-root .wb-dock-pane select {
  font: inherit;
  min-width: 0;
  max-width: 100%;
  padding: 4px;
  border: 1px solid #ccd2dd;
}

.doffi-wb-root .wb-dock-pane textarea {
  font: inherit;
  min-width: 0;
  max-width: 100%;
  padding: 4px;
  border: 1px solid #ccd2dd;
}

.doffi-wb-root .wb-dock-pane [hidden] {
  display: none !important;
}

.doffi-wb-root .wb-dock-pane button:disabled {
  opacity: 0.45;
}

.doffi-wb-root .wb-style-gallery button {
  min-width: 70px;
  min-height: 45px;
  display: flex;
  flex-direction: column;
  justify-content: center;
}

.doffi-wb-root .wb-dialog-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px;
  align-items: end;
}

.doffi-wb-root .dialog-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px;
  align-items: end;
}

.doffi-wb-root .wb-dialog-grid .wide {
  grid-column: 1/-1;
}

.doffi-wb-root .dialog-grid .wide {
  grid-column: 1/-1;
}

.doffi-wb-root .wb-dialog-preview {
  padding: 12px;
  border: 1px solid #ccc;
  min-height: 60px;
  background: #fff;
  overflow: hidden;
}

.doffi-wb-root .dialog-preview {
  padding: 12px;
  border: 1px solid #ccc;
  min-height: 60px;
  background: #fff;
  overflow: hidden;
}

.doffi-wb-root .wb-dialog-grid fieldset {
  min-width: 0;
}

.doffi-wb-root .wb-dialog-grid legend {
  font-weight: 600;
}

.doffi-wb-root .wb-color-picker [aria-valuetext="混合"] {
  border-bottom-style: dashed !important;
  border-bottom-color: #777 !important;
}

.doffi-wb-root .wb-style-list {
  display: flex;
  flex-direction: column;
  gap: 4px;
  max-height: 240px;
  overflow: auto;
}

.doffi-wb-root .wb-style-list [role="option"] {
  display: flex;
  align-items: center;
  justify-content: space-between;
  min-height: 38px;
  text-align: left;
}

.doffi-wb-root .wb-style-list [aria-selected="true"] {
  background: #dce8f9;
  border-color: #185abd;
}

.doffi-wb-root .wb-style-badge {
  font:
    14px system-ui,
    sans-serif;
  color: #666;
  margin-left: 10px;
}

.doffi-wb-root .wb-style-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(80px, 1fr));
  gap: 5px;
}

.doffi-wb-root .wb-style-grid button {
  display: flex;
  flex-direction: column;
  align-items: center;
  padding: 8px;
}

.doffi-wb-root .border-preview {
  min-height: 70px;
  padding: 12px;
  background: #fff;
  border: 1px solid #ccc;
  overflow: hidden;
}

.doffi-wb-root .shading-preview {
  min-height: 70px;
  padding: 12px;
  background: #fff;
  border: 1px solid #ccc;
  overflow: hidden;
}

.doffi-wb-root .wb-fill-preview {
  min-height: 70px;
  padding: 12px;
  background: #fff;
  border: 1px solid #ccc;
  overflow: hidden;
}

.doffi-wb-root .wb-style-preview {
  min-height: 70px;
  padding: 12px;
  background: #fff;
  border: 1px solid #ccc;
  overflow: hidden;
}

.doffi-wb-root .paragraph-preview {
  min-height: 70px;
  padding: 12px;
  border: 1px solid #ccc;
  overflow: hidden;
  background: #f6f6f6;
}

.doffi-wb-root .paragraph-preview > div {
  background: white;
  min-height: 30px;
}

.doffi-wb-root .wb-excel-color-grid {
  display: grid;
  grid-template-columns: repeat(8, 24px);
  gap: 4px;
}

.doffi-wb-root .wb-excel-color-grid button {
  width: 24px;
  height: 24px;
  min-width: 0;
  padding: 0;
  border: 1px solid #aaa;
  border-radius: 0;
}

.doffi-wb-root .wb-excel-color-grid button:focus-visible {
  outline: 2px solid #107c41;
  outline-offset: 1px;
}

.doffi-wb-root .wb-color-field {
  display: flex;
  align-items: center;
  gap: 6px;
}

.doffi-wb-root .wb-color-field input[type="color"] {
  width: 32px;
  height: 26px;
  padding: 0;
}

.doffi-wb-root[data-kind="presentation"] {
  --wb-accent: #b7472a;
}

.doffi-wb-root[data-kind="workbook"] {
  --wb-accent: #107c41;
}

.doffi-wb-root * {
  box-sizing: border-box;
}

.doffi-wb-root [hidden] {
  display: none !important;
}

.doffi-wb-root input {
  border: 1px solid #ccd2dd;
  border-radius: 3px;
  padding: 3px 5px;
  min-width: 0;
  max-width: 100%;
  background: white;
  font: inherit;
  color: inherit;
}

.doffi-wb-root select {
  border: 1px solid #ccd2dd;
  border-radius: 3px;
  padding: 3px 5px;
  min-width: 0;
  max-width: 100%;
  background: white;
  font: inherit;
  color: inherit;
}

.doffi-wb-root button:disabled {
  opacity: 0.33;
  cursor: default;
}

.doffi-wb-root button:hover:not(:disabled) {
  background: #e7e7e7;
}

.doffi-wb-root button:focus-visible {
  outline: 2px solid #8badde;
  outline-offset: 1px;
}

.doffi-wb-root input:focus-visible {
  outline: 2px solid #8badde;
  outline-offset: 1px;
}

.doffi-wb-root select:focus-visible {
  outline: 2px solid #8badde;
  outline-offset: 1px;
}

.doffi-wb-root .wb-tabs > button {
  position: relative;
  align-self: stretch;
  flex-shrink: 0;
  padding: 5px 12px;
  border: 0;
  border-radius: 0;
  font-size: 12px;
  color: #292929;
}

.doffi-wb-root .wb-tabs > button[aria-selected="true"] {
  font-weight: 600;
  color: #292929;
}

.doffi-wb-root .wb-tabs > button[aria-selected="true"]:after {
  content: "";
  position: absolute;
  left: 12px;
  right: 12px;
  bottom: 3px;
  height: 3px;
  border-radius: 2px;
  background: var(--wb-accent);
}

.doffi-wb-root
  .ribbon-group[data-has-launcher="true"]:not(.font-group):not(
    .paragraph-group
  ):not(.styles-group) {
  padding-right: 19px;
}

.doffi-wb-root .ribbon-group:last-child {
  border-right: 0;
}

.doffi-wb-root .ribbon-group-content {
  display: flex;
  align-items: flex-start;
  justify-content: center;
  gap: 4px;
  height: 62px;
  min-height: 0;
  flex: 1;
}

.doffi-wb-root .ribbon-group-caption {
  display: none;
}

.doffi-wb-root .ribbon-tool {
  display: inline-flex;
  align-items: center;
  justify-content: flex-start;
  gap: 4px;
  padding: 3px;
  min-height: 22px;
  border: 1px solid transparent;
  border-radius: 4px;
  font-size: 11px;
  line-height: 1.2;
  color: #333;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-tool > svg {
  color: #595959;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-tool.large {
  flex-direction: column;
  justify-content: flex-start;
  min-width: 43px;
  height: 62px;
  padding: 4px 3px 0;
  gap: 4px;
}

.doffi-wb-root .ribbon-tool.large > span:last-child {
  font-size: 11px;
  white-space: normal;
  line-height: 1.15;
  max-width: 74px;
  text-align: center;
}

.doffi-wb-root .ribbon-tool[aria-pressed="true"] {
  background: #e5e5e5;
  border-color: transparent;
  color: #292929;
}

.doffi-wb-root .ribbon-tool-stack {
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  gap: 0;
  height: 62px;
  justify-content: center;
}

.doffi-wb-root .ribbon-tool-stack > .ribbon-tool {
  min-height: 20px;
  padding-block: 1px;
}

.doffi-wb-root .clipboard-group {
  padding-inline: 2px 9px;
}

.doffi-wb-root .clipboard-group .ribbon-tool-stack > .ribbon-tool {
  width: 22px;
  height: 20px;
  padding: 1px;
}

.doffi-wb-root
  .clipboard-group
  .ribbon-tool-stack
  > .ribbon-tool
  > span:last-child {
  display: none;
}

.doffi-wb-root [data-icon="paste"] > svg {
  color: #d07a25;
}

.doffi-wb-root [data-icon="brush"] > svg {
  color: #d07a25;
}

.doffi-wb-root [data-icon="mic"] > svg {
  color: #0089d6;
}

.doffi-wb-root [data-icon="addins"] > svg {
  color: #ff6c25;
}

.doffi-wb-root [data-icon="editor"] > svg {
  color: #185abd;
}

.doffi-wb-root .font-group > .ribbon-group-content {
  flex-direction: column;
  justify-content: center;
  gap: 6px;
}

.doffi-wb-root .paragraph-group > .ribbon-group-content {
  flex-direction: column;
  justify-content: center;
  gap: 6px;
}

.doffi-wb-root[data-kind="document"] .font-group {
  width: 375px;
  padding-inline: 10px;
}

.doffi-wb-root[data-kind="document"] .paragraph-group {
  width: 338px;
  padding-inline: 10px;
}

.doffi-wb-root[data-kind="document"]
  :is(.font-group, .paragraph-group)
  :is(.ribbon-font-selects, .ribbon-icon-row) {
  width: 100%;
  justify-content: space-between;
}

.doffi-wb-root .ribbon-font-selects {
  display: flex;
  align-items: center;
  gap: 2px;
  height: 24px;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-icon-row {
  display: flex;
  align-items: center;
  gap: 2px;
  height: 24px;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-glyph {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 16px;
  height: 20px;
  font-family: Georgia, serif;
  font-size: 15px;
  line-height: 20px;
}

.doffi-wb-root .ribbon-glyph sup {
  font-size: 9px;
}

.doffi-wb-root .ribbon-glyph sub {
  font-size: 9px;
}

.doffi-wb-root .ribbon-divider {
  display: inline-block;
  width: 1px;
  height: 19px;
  background: #dfdfdf;
  margin-inline: 3px;
}

.doffi-wb-root .ribbon-dialog-launcher {
  position: absolute;
  right: 3px;
  bottom: 1px;
  z-index: 1;
  width: 13px;
  height: 13px;
  min-height: 0;
  padding: 0;
  color: #666;
  border-radius: 2px;
}

.doffi-wb-root .ribbon-dialog-launcher:hover:not(:disabled) {
  background: #e4e9f2;
  color: #185abd;
}

.doffi-wb-root .ribbon-dialog-launcher > svg {
  width: 9px;
  height: 9px;
}

.doffi-wb-root .ribbon-dialog-launcher > span {
  display: none;
}

.doffi-wb-root .wb-combobox input {
  border: 0;
  border-radius: 3px;
  min-width: 0;
  padding: 2px 5px;
  font-size: 11px;
  width: 100%;
  background: transparent;
  outline-offset: 0;
}

.doffi-wb-root .wb-combobox[aria-disabled="true"] {
  opacity: 0.5;
}

.doffi-wb-root .font-size-field {
  width: 54px;
}

.doffi-wb-root .wb-combobox-error {
  position: absolute;
  z-index: 80;
  left: 0;
  top: 26px;
  width: 220px;
  padding: 7px;
  color: #9c3131;
  background: #fff1f0;
  border: 1px solid #e6b7b2;
  font-size: 11px;
}

.doffi-wb-root .styles-group {
  overflow: hidden;
  padding-inline: 9px 5px;
  flex: 1 1 180px;
  min-width: 180px;
  max-width: 278px;
}

.doffi-wb-root .styles-group > .ribbon-group-content {
  align-items: center;
  min-width: 0;
  gap: 0;
}

.doffi-wb-root .wb-style-gallery > button:hover:not(:disabled) {
  background: #f2f6fc;
  border-color: #c6d7ee;
}

.doffi-wb-root .wb-style-gallery > button[aria-pressed="true"] {
  border-color: #185abd;
  box-shadow: inset 0 0 0 1px #185abd;
  background: #eef4fc;
}

.doffi-wb-root .wb-style-gallery > button > span {
  display: flex;
  align-items: flex-end;
  justify-content: center;
  width: 100%;
  height: 26px;
  padding-bottom: 2px;
  line-height: 1.08;
  white-space: nowrap;
  border-bottom: 1px solid #ececec;
  overflow: hidden;
}

.doffi-wb-root .wb-style-gallery small {
  font:
    11px system-ui,
    sans-serif;
  color: #333;
  font-size: 10px;
  line-height: 14px;
  max-width: 76px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.doffi-wb-root .ribbon-group-content > select {
  align-self: center;
  border: 1px solid #d0d0d0;
  border-radius: 4px;
  background: #fff;
  font-size: 11px;
  padding: 4px;
}

.doffi-wb-root .ribbon-tool-stack > label {
  display: flex;
  align-items: center;
  gap: 5px;
  font-size: 11px;
  margin: 2px 0;
}

.doffi-wb-root .ribbon-tool-stack input[type="checkbox"] {
  width: 12px;
  height: 12px;
  margin: 0;
}

.doffi-wb-root .workbook-alignment {
  width: 274px;
}

.doffi-wb-root .workbook-alignment > .ribbon-group-content {
  align-items: center;
  gap: 12px;
}

.doffi-wb-root .workbook-alignment .ribbon-tool-stack {
  gap: 6px;
}

.doffi-wb-root .number-group {
  width: 177px;
}

.doffi-wb-root .number-group .ribbon-tool-stack {
  gap: 6px;
  align-items: stretch;
  width: 100%;
}

.doffi-wb-root .number-group .ribbon-icon-row {
  justify-content: space-between;
}

.doffi-wb-root[data-kind="workbook"] .font-group {
  width: 307px;
}

.doffi-wb-root[data-kind="workbook"] .font-size-field {
  width: 52px;
}

.doffi-wb-root[data-kind="workbook"]
  .font-group
  :is(.ribbon-font-selects, .ribbon-icon-row) {
  width: 100%;
  justify-content: space-between;
}

.doffi-wb-root .wb-combobox-more {
  border-top: 1px solid #ddd !important;
  margin-top: 4px;
}

.doffi-wb-root {
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 300px;
  position: relative;
  --wb-accent: #185abd;
  min-width: 0;
  color: #292929;
  background: #f5f5f5;
  font:
    12px/1.35 -apple-system,
    BlinkMacSystemFont,
    "PingFang SC",
    sans-serif;
  max-width: 100%;
}

.doffi-wb-root .wb-titlebar {
  align-items: center;
  border-bottom: 1px solid #ddd;
  grid-template-columns: auto minmax(0, 1fr) auto;
  min-height: 40px;
  background: #f5f5f5;
  color: #444;
  border: 0;
  gap: 8px;
  display: flex;
  position: relative;
  justify-content: space-between;
  height: 40px;
  padding: 3px 16px;
  flex-wrap: nowrap;
}

.doffi-wb-root .wb-titlebar h1 {
  flex: 1;
  font: inherit;
  text-align: center;
  margin: 0;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.doffi-wb-root .wb-titlebar > .wb-qat > button {
  border: 0;
  background: transparent;
  padding: 3px;
  justify-content: center;
}

.doffi-wb-root .wb-titlebar > .wb-qat > button:hover:not(:disabled) {
  background: #e8e8e8;
}

.doffi-wb-root .wb-titlebar > .wb-qat > button:disabled {
  opacity: 0.35;
}

.doffi-wb-root .wb-header-actions {
  display: flex;
  align-items: center;
  gap: 4px;
  min-width: 0;
  max-width: 100%;
}

.doffi-wb-root .wb-header-extras {
  display: flex;
  align-items: center;
  gap: 4px;
  min-width: 0;
  max-width: 100%;
}

.doffi-wb-root .wb-header-extras input[type="file"] {
  display: none;
}

.doffi-wb-root .wb-header-extras select {
  width: 150px;
  max-width: 100%;
}

.doffi-wb-root .wb-titlebar .wb-mode {
  flex-shrink: 0;
  gap: 4px;
  border-radius: 15px;
  padding: 4px 11px;
  border: 1px solid #d5d5d5;
  background: #fafafa;
}

.doffi-wb-root .wb-autosave button {
  width: 34px;
  height: 17px;
  padding: 1px;
  border-radius: 12px;
  background: #d9d9d9;
  justify-content: flex-start;
}

.doffi-wb-root .wb-autosave button[aria-checked="true"] {
  background: var(--wb-accent);
  justify-content: flex-end;
}

.doffi-wb-root .wb-autosave i {
  width: 14px;
  height: 14px;
  border-radius: 50%;
  background: white;
  box-shadow: 0 1px 3px #0003;
}

.doffi-wb-root .wb-tabs {
  flex: none;
  border-bottom: 1px solid #ddd;
  display: flex;
  align-items: center;
  height: 32px;
  min-height: 32px;
  padding: 0 10px;
  background: #f5f5f5;
  overflow-x: auto;
  scrollbar-width: none;
  border: 0;
  gap: 0;
  flex-shrink: 0;
}

.doffi-wb-root .wb-tabs button[aria-selected="true"] {
  border-bottom-color: var(--wb-accent);
  border: 0;
  color: #292929;
}

.doffi-wb-root .wb-ribbon {
  flex: none;
  max-width: 100%;
  border-bottom: 1px solid #d9dce1;
  gap: 8px;
  align-items: stretch;
  display: block;
  height: 74px;
  min-height: 74px;
  padding: 5px 8px;
  margin: 0 7px 6px;
  border: 1px solid #e8e8e8;
  border-radius: 13px;
  background: #fff;
  box-shadow: 0 2px 4px #00000012;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

/* The native title, tab strip and ribbon share an edge. The browser
   host keeps the window controls, leaving room here for the doffi mark. */
.doffi-wb-root:not([data-kind="workbook"]) .wb-tabs {
  margin-top: -2px;
  padding-inline: 20px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-tabs > button {
  padding-bottom: 9px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-tabs > button[aria-selected="true"]:after {
  bottom: 4px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-ribbon {
  margin-inline: 8px;
  border-radius: 16px;
}
.doffi-wb-root .wb-brand {
  color: var(--wb-accent);
  font: 700 19px/1 -apple-system, sans-serif;
  letter-spacing: -.7px;
  width: 78px;
  flex: none;
  padding-inline-start: 4px;
}
.doffi-wb-root .wb-title-suffix {
  white-space: nowrap;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-titlebar {
  padding-inline-end: 4px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-qat {
  gap: 0;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-autosave {
  gap: 6px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-autosave button {
  width: 36px;
  height: 18px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-qat [data-command-id="undo"] {
  margin-right: 12px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-header-actions {
  gap: 8px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-header-actions > button {
  height: 26px;
  min-width: 26px;
}
.doffi-wb-root[data-kind="document"] .wb-titlebar .wb-mode,
.doffi-wb-root:not([data-kind="workbook"]) .wb-titlebar .wb-open {
  width: 82px;
  padding: 3px 5px;
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-title-heading {
  max-width: calc(100% - 804px);
}
.doffi-wb-root:not([data-kind="workbook"]):is([data-width="narrow"], [data-width="mobile"], [data-width="small"]) .wb-title-heading {
  position: static;
  transform: none;
  flex: 1;
  max-width: none;
}
.doffi-wb-root:is([data-width="narrow"], [data-width="mobile"], [data-width="small"]) .wb-title-suffix,
.doffi-wb-root:is([data-width="narrow"], [data-width="mobile"], [data-width="small"]) .wb-brand {
  display: none;
}
.doffi-wb-root:not([data-kind="workbook"]):is([data-width="mobile"], [data-width="small"]) .wb-autosave {
  display: none;
}
.doffi-wb-root:not([data-kind="workbook"]):is([data-width="mobile"], [data-width="small"]) .wb-titlebar {
  gap: 3px;
  padding-inline: 5px;
}
.doffi-wb-root:not([data-kind="workbook"]):is([data-width="mobile"], [data-width="small"]) .wb-header-actions {
  gap: 2px;
}
.doffi-wb-root:not([data-kind="workbook"]):is([data-width="mobile"], [data-width="small"]) .wb-titlebar .wb-open {
  width: 28px;
  font-size: 0;
  padding: 3px;
}
.doffi-wb-root:not([data-kind="workbook"])[data-width="small"] .wb-titlebar .wb-mode {
  width: 28px;
  font-size: 0;
  gap: 0;
}
.doffi-wb-root:not([data-kind="workbook"])[data-width="small"] .wb-qat > button {
  width: 21px;
  min-width: 21px;
}
.doffi-wb-root:not([data-kind="workbook"])[data-width="small"] .wb-qat [data-command-id="undo"] {
  margin-right: 0;
}
.doffi-wb-root .wb-ribbon-scroll {
  position: absolute;
  top: 74px;
  right: 7px;
  width: 18px;
  height: 66px;
  padding: 0;
  border: 0;
  border-left: 1px solid #d9d9d9;
  border-radius: 0 12px 12px 0;
  background: #fafafa;
}
.doffi-wb-root .wb-ribbon-scroll[data-direction="-1"] {
  right: auto;
  left: 7px;
  transform: rotate(180deg);
}
.doffi-wb-root:not([data-kind="workbook"]) .wb-status {
  height: 28px;
  min-height: 28px;
}
.doffi-wb-root[data-kind="document"] .clipboard-group {
  width: 84px;
}
.doffi-wb-root[data-kind="document"][data-compact="true"] .font-group {
  width: 373px;
}
.doffi-wb-root[data-kind="document"][data-compact="true"] .paragraph-group {
  width: 335px;
}
.doffi-wb-root[data-kind="document"] .font-group > .ribbon-group-content,
.doffi-wb-root[data-kind="document"] .paragraph-group > .ribbon-group-content {
  gap: 10px;
}
.doffi-wb-root[data-kind="document"] .font-group .ribbon-font-selects {
  justify-content: flex-start;
  gap: 6px;
}
.doffi-wb-root:not([data-kind="workbook"]) :is(.font-group, .paragraph-group) .ribbon-icon-row:not(.ribbon-font-selects) {
  padding-right: 8px;
}
.doffi-wb-root[data-kind="document"] .font-group .font-size-field {
  margin-left: -5px;
}

.doffi-wb-root .wb-ribbon [role="tabpanel"] {
  display: flex;
  align-items: stretch;
  gap: 0;
  height: 62px;
  min-width: 100%;
  width: max-content;
}

.doffi-wb-root .ribbon-group {
  display: flex;
  flex-direction: column;
  flex-shrink: 0;
  border: 0;
  border-right: 1px solid #d9d9d9;
  padding: 0 9px;
  position: relative;
}

.doffi-wb-root .ribbon-tool[aria-pressed="mixed"] {
  background: #e5e5e5;
  border: 1px dashed var(--wb-accent);
}

.doffi-wb-root .wb-split-button > .ribbon-tool {
  border: 1px solid transparent;
}

.doffi-wb-root .ribbon-font-selects .wb-split-button {
  height: 24px;
}

.doffi-wb-root .ribbon-icon-row .wb-split-button {
  height: 24px;
}

.doffi-wb-root .wb-style-gallery {
  border-right: 0;
  overflow: hidden;
  display: flex;
  align-items: center;
  gap: 4px;
  height: 54px;
  padding: 2px 4px;
  border: 1px solid #d4d4d4;
  border-radius: 4px;
  background: #fbfbfb;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
  min-width: 0;
  flex: 1;
  max-width: 460px;
}

.doffi-wb-root .wb-style-gallery > button {
  gap: 1px;
  opacity: 1;
  flex: 0 0 76px;
  width: 76px;
  min-width: 76px;
  height: 48px;
  padding: 2px 3px 3px;
  overflow: hidden;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: space-between;
  border: 1px solid transparent;
  border-radius: 3px;
  background: #fff;
}

.doffi-wb-root .wb-style-sample {
  font-size: 18px;
  display: flex;
  align-items: flex-end;
  justify-content: center;
  width: 100%;
  height: 26px;
  overflow: hidden;
  white-space: nowrap;
  line-height: 1.08;
  border-bottom: 1px solid #ececec;
}

.doffi-wb-root[data-compact="true"] .wb-style-gallery {
  display: none;
}

.doffi-wb-root .wb-status {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  height: 25px;
  min-height: 25px;
  padding: 2px 16px;
  border-top: 1px solid #ddd;
  background: #f5f5f5;
  color: #666;
  font-size: 11px;
  flex-wrap: nowrap;
  overflow: hidden;
  white-space: nowrap;
}

.doffi-wb-root .wb-status-summary {display:flex;align-items:center;gap:18px;min-width:0;overflow:hidden}
.doffi-wb-root .wb-status-controls {display:flex;align-items:center;gap:2px}
.doffi-wb-root .wb-status button {display:inline-flex;align-items:center;justify-content:center;padding:3px 6px;border:0;border-radius:0;background:transparent;font:inherit;color:inherit;cursor:pointer}
.doffi-wb-root .wb-status button[aria-pressed=true] {background:#dedede}
.doffi-wb-root .wb-status button:disabled {opacity:.35;cursor:default}
.doffi-wb-root .wb-zoom-number {min-width:42px;text-align:right}
.doffi-wb-root .wb-visually-hidden {position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap;border:0}
.doffi-wb-root .wb-status input[type="range"] {
  appearance: none;
  width: 120px;
  height: 2px;
  min-height: 2px;
  background: #bbb;
  padding: 0;
  border: 0;
  margin: 0 4px;
}

.doffi-wb-root .wb-status input[type="range"]::-webkit-slider-thumb {
  appearance: none;
  width: 13px;
  height: 13px;
  border: 1px solid #ccc;
  background: #fff;
  border-radius: 50%;
  box-shadow: 0 1px 3px #0002;
}

.doffi-wb-root .wb-status input[type="range"]::-moz-range-thumb {
  width: 13px;
  height: 13px;
  border: 1px solid #ccc;
  background: #fff;
  border-radius: 50%;
}

.doffi-wb-root .wb-combobox {
  align-items: stretch;
  max-width: 100%;
  display: flex;
  position: relative;
  flex-shrink: 0;
  height: 24px;
  min-width: 0;
  border: 1px solid #d2d2d2;
  background: #fff;
  border-radius: 3px;
}

.doffi-wb-root .wb-combobox > input {
  border-radius: 3px 0 0 3px;
  border: 0;
  width: 100%;
  flex: 1;
  padding: 2px 5px;
  min-width: 0;
  font-size: 11px;
}

.doffi-wb-root .font-family-field {width:100px}
.doffi-wb-root .font-size-field {width:54px}
.doffi-wb-root .font-size-field > input {width:100%}

.doffi-wb-root .wb-combobox > button {
  border-radius: 0;
  border: 0;
  background: transparent;
  padding: 0 3px;
  font-size: 9px;
}

.doffi-wb-menu .wb-color-grid {
  display: grid;
  grid-template-columns: repeat(10, minmax(0, 1fr));
  gap: 3px;
  padding: 6px 0;
}

.doffi-wb-menu .wb-highlight-grid {
  display: grid;
  grid-template-columns: repeat(5, minmax(0, 1fr));
  gap: 5px;
  padding: 7px 0;
}

.doffi-wb-menu .wb-custom-color {
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 6px 0;
}

.doffi-wb-menu .wb-custom-color input[type="text"] {
  width: 82px;
  min-width: 0;
}

.doffi-wb-menu .wb-custom-color input[type="color"] {
  width: 30px;
  padding: 0;
  border: 0;
}

.doffi-wb-menu .wb-custom-color button {
  width: auto;
}

.doffi-wb-dialog .wb-dialog-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 10px;
  align-items: end;
}

.doffi-wb-dialog .dialog-grid {
  display: grid;
  grid-template-columns: 2fr 1.1fr 0.8fr;
  gap: 12px 16px;
  align-items: end;
}

.doffi-wb-dialog .wb-dialog-grid .wide {
  grid-column: 1/-1;
}

.doffi-wb-dialog .dialog-grid .wide {
  grid-column: 1/-1;
}

.doffi-wb-dialog .wb-dialog-preview {
  padding: 12px;
  border: 1px solid #ccc;
  min-height: 60px;
  background: #fff;
  overflow: hidden;
}

.doffi-wb-dialog .dialog-preview {
  padding: 12px;
  overflow: hidden;
  display: grid;
  place-items: center;
  min-height: 82px;
  background: white;
  border: 1px solid #888;
  margin: 10px 35px 0;
  font-size: 22px;
  color: #111;
}

.doffi-wb-root .wb-qat .ribbon-tool > span:last-child {
  display: none;
}

.doffi-wb-root .ribbon-font-selects .wb-color-picker > button:last-of-type {
  width: 12px;
  min-width: 12px;
  padding: 2px 0;
}

.doffi-wb-root .ribbon-icon-row .wb-color-picker > button:last-of-type {
  width: 12px;
  min-width: 12px;
  padding: 2px 0;
}

.doffi-wb-root .wb-title-heading {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 6px;
  min-width: 0;
  position: absolute;
  left: 50%;
  transform: translateX(-50%);
  max-width: 42%;
  pointer-events: none;
}

.doffi-wb-root .wb-title-heading h1 {
  flex: 0 1 auto;
}

.doffi-wb-root .wb-document-icon {
  color: var(--wb-accent);
  flex-shrink: 0;
}

.doffi-wb-root .wb-tabs > button {
  background: transparent;
}

.doffi-wb-root .wb-menu-button {
  display: inline-flex;
  align-items: stretch;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-font-selects .wb-menu-button {
  height: 24px;
}

.doffi-wb-root .ribbon-icon-row .wb-menu-button {
  height: 24px;
}

.doffi-wb-root
  .ribbon-font-selects
  .ribbon-tool:where(
    :not(.ribbon-text-tool):not(.wb-ribbon-menu-tool):not(.wb-split-toggle)
  ) {
  width: 23px;
  height: 24px;
  min-height: 24px;
  padding: 2px;
  justify-content: center;
}

.doffi-wb-root
  .ribbon-font-selects
  .ribbon-tool:where(
    :not(.ribbon-text-tool):not(.wb-ribbon-menu-tool):not(.wb-split-toggle)
  )
  > span:last-child {
  display: none;
}

.doffi-wb-root
  .ribbon-icon-row:not(.ribbon-labeled-row)
  .ribbon-tool:where(
    :not(.ribbon-text-tool):not(.wb-ribbon-menu-tool):not(.wb-split-toggle)
  ) {
  width: 23px;
  height: 24px;
  min-height: 24px;
  padding: 2px;
  justify-content: center;
}

.doffi-wb-root
  .ribbon-icon-row:not(.ribbon-labeled-row)
  .ribbon-tool:where(
    :not(.ribbon-text-tool):not(.wb-ribbon-menu-tool):not(.wb-split-toggle)
  )
  > span:last-child {
  display: none;
}

.doffi-wb-root .ribbon-tool.ribbon-text-tool {
  width: auto;
  flex-shrink: 0;
  padding: 2px 6px;
  justify-content: flex-start;
}

.doffi-wb-root .ribbon-labeled-row .ribbon-tool {
  width: auto;
  flex-shrink: 0;
  padding: 2px 5px;
}

.doffi-wb-root .ribbon-labeled-row .ribbon-tool > span:last-child {
  display: inline;
}

.doffi-wb-root .ribbon-font-selects .wb-split-toggle {
  width: 9px;
  min-width: 9px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .ribbon-font-selects .wb-color-picker > button:last-of-type {
  width: 12px;
  min-width: 12px;
  padding: 2px 0;
}

.doffi-wb-root .ribbon-icon-row .wb-split-toggle {
  width: 9px;
  min-width: 9px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .ribbon-icon-row .wb-color-picker > button:last-of-type {
  width: 12px;
  min-width: 12px;
  padding: 2px 0;
}

.doffi-wb-root .wb-style-gallery-menu {
  display: inline-flex;
  height: 54px;
  align-self: center;
  flex-shrink: 0;
}

.doffi-wb-root .wb-style-gallery-menu > .ribbon-tool {
  width: 18px;
  height: 54px;
  padding: 0;
  border: 1px solid #d4d4d4;
  border-radius: 0 4px 4px 0;
  background: #fafafa;
  flex-direction: column;
  justify-content: center;
}

.doffi-wb-root .wb-style-gallery-menu > button > svg {
  display: none;
}

.doffi-wb-root .wb-style-gallery-menu > button > span:not(.gallery-chevron) {
  display: none;
}

.doffi-wb-root .gallery-chevron {
  font-size: 12px;
}

.doffi-wb-root[data-compact="true"] .styles-group {
  width: 43px;
  min-width: 43px;
  flex: 0 0 43px;
  padding-inline: 0;
}

.doffi-wb-root[data-compact="true"] .styles-group > .ribbon-group-content {
  justify-content: center;
}

.doffi-wb-root[data-compact="true"] .wb-style-gallery-menu {
  height: 62px;
}

.doffi-wb-root[data-compact="true"] .wb-style-gallery-menu > .ribbon-tool {
  width: 43px;
  height: 62px;
  border: 0;
  background: transparent;
  gap: 3px;
}

.doffi-wb-root[data-compact="true"] .wb-style-gallery-menu > button > svg {
  display: block;
}

.doffi-wb-root[data-compact="true"]
  .wb-style-gallery-menu
  > button
  > span:not(.gallery-chevron) {
  display: inline;
  font-size: 11px;
}

.doffi-wb-root[data-compact="true"] .wb-style-gallery-menu .gallery-chevron {
  display: none;
}

.doffi-wb-root[data-compact="true"] .styles-group .wb-group-launcher {
  display: none;
}

.doffi-wb-menu button {
  font: inherit;
  color: inherit;
  cursor: pointer;
  white-space: nowrap;
  gap: 4px;
  display: flex;
  align-items: center;
  justify-content: flex-start;
  width: 100%;
  border: 0;
  background: #fff;
  text-align: left;
  padding: 5px 14px;
  min-height: 26px;
  border-radius: 0;
}

.doffi-wb-menu button:hover:not(:disabled) {
  background: #e7eef8;
}

.doffi-wb-menu.wb-combobox-options {
  max-height: 360px;
  min-width: 110px;
}

.doffi-wb-menu.wb-combobox-options button {
  display: flex;
  justify-content: space-between;
  min-height: 27px;
  padding: 3px 12px;
  font-size: 12px;
  border-radius: 0;
  overflow: hidden;
  text-overflow: ellipsis;
}

.doffi-wb-menu.wb-combobox-options [aria-selected="true"] {
  background: #dce8f9;
}

.doffi-wb-menu .wb-option-section {
  padding: 5px 8px;
  font:
    600 11px/1.4 system-ui,
    sans-serif;
  color: #666;
  background: #f4f5f7;
}

.doffi-wb-menu .wb-font-missing {
  font:
    11px system-ui,
    sans-serif;
  color: #a12626;
  margin-left: 12px;
}

.doffi-wb-root .wb-qat > button {
  min-width: 28px;
  border: 0;
  background: transparent;
  padding: 3px;
}

.doffi-wb-root .wb-header-actions > button {
  border: 0;
  background: transparent;
  padding: 3px;
}

.doffi-wb-root .wb-titlebar .wb-open {
  background: var(--wb-accent);
  color: #fff;
  border-radius: 16px;
  padding: 5px 13px;
}

.doffi-wb-root .wb-file-menu {
  font-weight: 700;
  letter-spacing: 2px;
}

.doffi-wb-root .wb-header-extras .doffi-host-open {
  display: none;
}

.doffi-wb-root .wb-styles-pane-group .ribbon-tool.large {
  width: 52px;
}

.doffi-wb-root .clipboard-group .wb-split-button > .wb-split-toggle {
  width: 9px;
  min-width: 9px;
  height: 62px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .clipboard-group .wb-split-button > .ribbon-tool.large {
  width: 44px;
  min-width: 44px;
  padding: 2px 5px;
}

.doffi-wb-root .wb-styles-pane-group {
  padding: 0 2px;
}

.doffi-wb-root .styles-group {
  border-right: 0;
}

.doffi-wb-root .wb-native-command-gallery {
  display: flex;
  align-items: center;
  gap: 4px;
  height: 60px;
  max-width: 502px;
  overflow-x: auto;
  scrollbar-width: thin;
}

.doffi-wb-root .wb-native-command-gallery > button {
  display: flex;
  flex-direction: column;
  width: 68px;
  flex: 0 0 68px;
  height: 60px;
  padding: 2px;
  gap: 2px;
}

.doffi-wb-root .wb-native-command-gallery > button > span {
  display: flex;
  align-items: center;
  justify-content: center;
  position: relative;
  width: 62px;
  height: 42px;
  background: #fff;
  border: 1px solid #ccc;
  border-top: 5px solid #4472c4;
  font:
    20px Georgia,
    serif;
}

.doffi-wb-root .wb-native-command-gallery > button > span > i {
  position: absolute;
  bottom: 6px;
  left: 8px;
  width: 40px;
  height: 3px;
  background: #c8c8c8;
}

.doffi-wb-root .wb-native-command-gallery small {
  font-size: 10px;
  white-space: nowrap;
  max-width: 66px;
  overflow: hidden;
  text-overflow: ellipsis;
}

.doffi-wb-root .wb-native-command-gallery.transition > button > span {
  background: #e9f2f9;
  border-top: 1px solid #ccc;
}

.doffi-wb-root .wb-native-pen-gallery {
  display: flex;
  align-items: center;
  gap: 14px;
  height: 60px;
  padding: 0 8px;
}

.doffi-wb-root .wb-native-pen-gallery button {
  height: 60px;
  align-items: flex-end;
  padding-bottom: 2px;
  border-bottom: 3px solid currentColor;
}

.doffi-wb-root .wb-ribbon-spacing {
  display: flex;
  gap: 10px;
}

.doffi-wb-root .wb-ribbon-spacing label {
  display: flex;
  align-items: center;
  gap: 5px;
  font-size: 11px;
}

.doffi-wb-root .wb-ribbon-spacing input {
  width: 54px;
  height: 22px;
  min-height: 0;
}

.doffi-wb-dialog .wb-dialog-title {
  padding: 6px 20px;
  font-size: 13px;
  font-weight: 600;
  border-bottom: 1px solid #eee;
  margin: 0;
}

.doffi-wb-dialog .wb-dialog-tabs button {
  padding: 3px 15px;
  border: 1px solid #dedede;
  background: #ededed;
  color: #333;
  border-radius: 0;
  font: inherit;
  min-height: 24px;
}

.doffi-wb-dialog .wb-dialog-tabs button:first-child {
  border-radius: 6px 0 0 6px;
}

.doffi-wb-dialog .wb-dialog-tabs button:last-child {
  border-radius: 0 6px 6px 0;
}

.doffi-wb-dialog .wb-dialog-tabs button[aria-selected="true"] {
  background: white;
  box-shadow: 0 1px 3px #0002;
}

.doffi-wb-dialog
  input:not([type="number"]):not([type="checkbox"]):not([type="color"]) {
  width: 100%;
}

.doffi-wb-dialog input[type="number"] {
  width: 86px;
}

.doffi-wb-dialog input[type="checkbox"] {
  min-height: 0;
  width: 14px;
  accent-color: var(--wb-accent);
  margin: 0 6px 0 0;
}

.doffi-wb-dialog input:focus {
  outline: 2px solid #8daed9;
  outline-offset: 1px;
}

.doffi-wb-dialog select:focus {
  outline: 2px solid #8daed9;
  outline-offset: 1px;
}

.doffi-wb-dialog fieldset {
  margin: 0 0 18px;
  padding: 15px 0 0;
  border: 0;
  border-top: 1px solid #dedede;
  min-width: 0;
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 12px 20px;
}

.doffi-wb-dialog legend {
  padding: 0 8px 0 0;
  font-weight: 600;
}

.doffi-wb-dialog .wb-dialog-footer button {
  padding: 4px 17px;
  border: 1px solid transparent;
  border-radius: 6px;
  background: #efefef;
  color: #333;
  font: inherit;
  min-width: 62px;
}

.doffi-wb-dialog .wb-dialog-footer button.primary {
  background: var(--wb-accent, #185abd);
  color: #fff;
}

.doffi-wb-dialog .dialog-stack {
  display: flex;
  flex-direction: column;
  gap: 12px;
}

.doffi-wb-dialog .wb-font-colors {
  grid-template-columns: repeat(4, minmax(0, 1fr));
}

.doffi-wb-dialog fieldset > .dialog-grid {
  width: 100%;
  grid-column: 1/-1;
}

.doffi-wb-dialog .wb-font-colors input[type="color"] {
  width: 100%;
  padding: 3px 7px;
}

.doffi-wb-dialog .wb-combobox {
  width: 100%;
  height: 25px;
}

.doffi-wb-dialog .wb-combobox > input {
  width: 100%;
  min-width: 0;
}

.doffi-wb-root .wb-ribbon-menu-tool {
  width: auto;
  gap: 2px;
  height: 24px;
  min-height: 24px;
  padding: 2px;
  justify-content: center;
}

.doffi-wb-root .ribbon-icon-row .wb-ribbon-menu-tool > .wb-ribbon-label {
  display: none;
}

.doffi-wb-root .wb-menu-arrow {
  font: 10px system-ui;
  width: 8px;
  line-height: 16px;
}

.doffi-wb-root .wb-color-picker > .ribbon-tool:first-child {
  width: 24px;
  padding: 2px;
  border: 0;
  color: #333;
}

.doffi-wb-root .wb-color-symbol {
  display: inline-flex;
  height: 19px;
  width: 18px;
  align-items: center;
  justify-content: center;
  border-bottom: 3px solid;
  font:
    16px Georgia,
    serif;
}

.doffi-wb-root
  .ribbon-icon-row:not(.ribbon-labeled-row)
  .wb-split-button
  > .wb-split-toggle {
  width: 9px;
  min-width: 9px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .ribbon-font-selects .wb-split-button > .wb-split-toggle {
  width: 9px;
  min-width: 9px;
  padding: 0;
  border: 0;
}

.doffi-wb-root .ribbon-tool > svg {
  color: #595959;
}

.doffi-wb-root .ribbon-dialog-launcher > svg {
  color: #666;
}

.doffi-wb-root .ribbon-tool[data-icon="paste"] > svg {
  color: #595959;
}

.doffi-wb-root .ribbon-icon-row .wb-color-picker > .ribbon-tool:first-child {
  width: 24px;
  padding: 2px;
  border: 0;
}

.doffi-wb-root
  .ribbon-font-selects
  .wb-color-picker
  > .ribbon-tool:first-child {
  width: 24px;
  padding: 2px;
  border: 0;
}

.doffi-wb-root .wb-menu-form {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 8px 14px;
}

.doffi-wb-root .wb-menu-form label {
  display: flex;
  align-items: center;
  gap: 8px;
  justify-content: space-between;
}

.doffi-wb-root .ribbon-group.clipboard-group {
  padding-inline: 2px 9px;
}

.doffi-wb-root .ribbon-tool-stack > .wb-menu-button {
  height: 20px;
  flex-shrink: 0;
}

.doffi-wb-root .ribbon-tool-stack > .wb-menu-button > button {
  min-height: 20px;
  height: 20px;
  padding-block: 1px;
}

.doffi-wb-root .wb-menu-button > .ribbon-tool.large {
  position: relative;
}

.doffi-wb-root .ribbon-tool.large > .wb-menu-arrow {
  position: absolute;
  right: 2px;
  bottom: 2px;
  line-height: 10px;
}

.doffi-wb-root .wb-menu-axis {
  min-width: 240px;
}

.doffi-wb-root .wb-menu-axis .ribbon-icon-row {
  height: auto;
  flex-wrap: wrap;
}

@media (max-width: 680px) {
  .doffi-wb-root .wb-tabs {
    padding-inline: 4px;
  }

  .doffi-wb-root .wb-tabs > button {
    padding-inline: 10px;
  }

  .doffi-wb-root .ribbon-group {
    padding-inline: 7px;
  }

  .doffi-wb-root .wb-titlebar {
    padding: 3px 7px;
    gap: 3px;
  }

  .doffi-wb-root .wb-titlebar h1 {
    font-size: 11px;
  }

  .doffi-wb-root .wb-qat {
    gap: 0;
  }

  .doffi-wb-root .wb-autosave {
    display: none;
  }

  .doffi-wb-root .wb-header-actions {
    gap: 3px;
  }

  .doffi-wb-root .wb-status {
    padding: 2px 8px;
    font-size: 10px;
    gap: 3px;
  }

  .doffi-wb-root .wb-status input[type="range"] {
    width: 65px;
  }
}

@media (max-width: 1080px) {
  .doffi-wb-root .wb-titlebar {
    grid-template-columns: auto minmax(0, 1fr);
  }

  .doffi-wb-root .wb-titlebar h1 {
    text-align: left;
  }

  .doffi-wb-root .wb-header-actions {
    grid-column: 1/-1;
    justify-content: flex-end;
  }

  .doffi-wb-root .wb-header-extras {
    flex-wrap: wrap;
  }
}

@media (max-width: 390px) {
  .doffi-wb-root .wb-qat > button {
    padding: 2px;
  }

  .doffi-wb-root .wb-header-extras select {
    width: 110px;
  }

  .doffi-wb-root .wb-titlebar .wb-mode {
    padding: 3px 7px;
  }

  .doffi-wb-root .wb-tabs button {
    padding: 5px 7px;
  }
}

@media (max-width: 1080px) {
  .doffi-wb-root .wb-title-heading {
    justify-content: flex-start;
  }
}

@media (max-width: 600px) {
  .doffi-wb-dialog .wb-dialog-content {
    margin-inline: 10px;
    padding: 18px 12px;
  }
  .doffi-wb-dialog .dialog-grid {
    grid-template-columns: 1fr 1fr;
  }
  .doffi-wb-dialog .dialog-preview {
    margin-inline: 0;
  }
}

@media (max-width: 1080px) {
  .doffi-wb-root .wb-title-heading {
    position: static;
    transform: none;
    flex: 1;
    max-width: none;
  }

}

@media (max-width: 680px) {
  .doffi-wb-root .wb-qat > button {
    min-width: 22px;
    padding: 2px;
  }

  .doffi-wb-root .wb-titlebar .wb-open {
    font-size: 0;
    padding: 4px;
  }

  .doffi-wb-root .wb-titlebar .wb-mode {
    padding: 3px 6px;
    font-size: 11px;
  }
}

.doffi-wb-menu [role^="menuitem"] svg {
  vertical-align: middle;
  margin-right: 6px;
}
.doffi-wb-root .wb-table-style-gallery {
  display: flex;
  gap: 4px;
  height: 56px;
  align-items: center;
}
.doffi-wb-root .wb-table-style-gallery button {
  display: flex;
  flex-direction: column;
  gap: 3px;
  align-items: center;
  padding: 4px;
  border: 1px solid #ddd;
  height: 54px;
  background: white;
}
.doffi-wb-root .wb-table-style-gallery small {
  font-size: 10px;
}
.doffi-wb-root .wb-header-extras {
  padding: 8px 12px;
  border-top: 1px solid #ddd;
}

.doffi-wb-dialog .wb-word-font-fields {
  grid-template-columns: minmax(120px, 224px) 124px 90px;
}
@media (max-width: 600px) {
  .doffi-wb-dialog .wb-word-font-fields {
    grid-template-columns: minmax(0, 1fr) minmax(0, 1fr);
  }
  .doffi-wb-dialog .wb-word-font-fields > label:first-child,
  .doffi-wb-dialog .wb-word-font-fields > label:last-child {
    grid-column: 1/-1;
  }
}

.doffi-wb-root .wb-catalog-menu-large,.doffi-wb-root .wb-catalog-menu-small{position:relative}
.doffi-wb-root .wb-catalog-menu-large{min-width:44px}
.doffi-wb-root .wb-catalog-menu-large[aria-label="页边距"]{min-width:45px}
.doffi-wb-root .wb-catalog-menu-small{padding-right:9px}
.doffi-wb-root .wb-catalog-menu-large::after,.doffi-wb-root .wb-catalog-menu-small::after{content:"⌄";position:absolute;right:1px;bottom:1px;font:10px system-ui;line-height:10px}
.doffi-wb-root[data-kind=document] [id$="-panel-layout"] .ribbon-group[aria-label="页面设置"]{width:346px}
.doffi-wb-root[data-kind=document] [id$="-panel-layout"] .ribbon-group[aria-label="缩进和间距"]{width:250px}
.doffi-wb-root[data-kind=document] [id$="-panel-layout"] .ribbon-group[aria-label="排列"]{width:259px}
`;
