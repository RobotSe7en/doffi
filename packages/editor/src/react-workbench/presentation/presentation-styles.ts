export const presentationWorkbenchStyles: string = `
.doffi-wb-root[data-kind=presentation] .wb-ppt-rail{display:flex;flex-direction:column;flex:0 0 174px;width:174px;min-height:0;background:#f1f3f6;border-right:1px solid #ccd2dd}
.doffi-wb-root[data-kind=presentation] .wb-ppt-rail-heading{display:flex;justify-content:space-between;padding:8px;font-weight:600}
.doffi-wb-root[data-kind=presentation] .wb-ppt-rail-actions{display:flex;flex-wrap:wrap;gap:3px;padding:4px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-rail-actions button{font-size:11px;padding:3px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-thumbnails{flex:1;min-height:0;overflow:hidden}
.doffi-wb-root[data-kind=presentation] .wb-ppt-center{display:flex;flex-direction:column;flex:1;min-width:0;min-height:0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-notes{background:#fff;border-top:1px solid #ccd2dd;padding:5px 8px;display:flex;flex-direction:column;gap:3px;flex:none}
.doffi-wb-root[data-kind=presentation] .wb-ppt-notes-header{display:flex;justify-content:space-between;font-size:12px;gap:8px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-notes textarea{min-height:50px;height:56px;resize:vertical;max-height:180px;width:100%}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector{flex:0 0 270px;width:270px;overflow:auto;background:white;border-left:1px solid #ccd2dd;padding:8px;min-height:0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector h2{font-size:13px;margin:10px 0 6px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector h3{font-size:12px;margin:8px 0 5px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector label{display:flex;flex-direction:column;gap:4px;margin:5px 0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector select[multiple]{width:100%;min-height:78px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-fields{display:grid;grid-template-columns:1fr 1fr;gap:5px 8px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-fields input{width:100%}
.doffi-wb-root[data-kind=presentation] .wb-ppt-flips{display:flex;gap:10px;flex-wrap:wrap}
.doffi-wb-root[data-kind=presentation] .wb-ppt-flips label{flex-direction:row;align-items:center}
.doffi-wb-root[data-kind=presentation] .wb-ppt-muted{color:#666;font-size:11px;margin:5px 0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector section{border-top:1px solid #ddd;padding:6px 0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-grid,.doffi-wb-dialog .wb-ppt-chart-grid{overflow:auto;max-height:300px;max-width:100%}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-grid table,.doffi-wb-dialog .wb-ppt-chart-grid table{border-collapse:collapse;min-width:100%}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-grid th,.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-grid td,.doffi-wb-dialog .wb-ppt-chart-grid th,.doffi-wb-dialog .wb-ppt-chart-grid td{border:1px solid #ddd;padding:2px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-grid input,.doffi-wb-dialog .wb-ppt-chart-grid input{min-width:70px;width:90px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-tools,.doffi-wb-dialog .wb-ppt-chart-tools{display:flex;flex-wrap:wrap;gap:4px;margin:6px 0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-chart-json,.doffi-wb-dialog .wb-ppt-chart-json{width:100%;height:130px;font:11px monospace}
.doffi-wb-root[data-kind=presentation] .wb-ppt-comments textarea{width:100%;height:70px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-comment{border-bottom:1px solid #ddd;padding:5px 0;white-space:pre-wrap;overflow-wrap:anywhere}
.doffi-wb-root[data-kind=presentation] .wb-ppt-comment button{margin:3px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-status-controls{display:flex;align-items:center;gap:6px}
.doffi-wb-root[data-kind=presentation] .wb-ribbon input[type=number]{width:58px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-file{position:absolute;width:1px;height:1px;opacity:0;overflow:hidden}
@media(max-width:900px){.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector{flex-basis:220px;width:220px}.doffi-wb-root[data-kind=presentation] .wb-ppt-rail{flex-basis:150px;width:150px}}
@media(max-width:680px){.doffi-wb-root[data-kind=presentation] .wb-ppt-rail{flex-basis:90px;width:90px;overflow:hidden}.doffi-wb-root[data-kind=presentation] .wb-ppt-rail-actions{display:none}.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector{position:absolute;right:0;top:0;bottom:0;z-index:12;width:min(270px,80vw);box-shadow:-4px 0 14px #0002}.doffi-wb-root[data-kind=presentation] .wb-ppt-inspector[data-mobile-open=false]{display:none}.doffi-wb-root[data-kind=presentation] .wb-ppt-notes-header span{display:none}.doffi-wb-root[data-kind=presentation] .presentation-v3-editor{min-height:180px!important}}
@media(max-width:390px){.doffi-wb-root[data-kind=presentation] .wb-ppt-rail{flex-basis:74px;width:74px}.doffi-wb-root[data-kind=presentation] .wb-ppt-rail-heading{font-size:10px;padding:4px}.doffi-wb-root[data-kind=presentation] .wb-ppt-notes{padding:4px}.doffi-wb-root[data-kind=presentation] .wb-ppt-status-controls{gap:3px}}
`;

export const presentationRibbonStyles: string = `
.doffi-wb-root[data-kind=presentation] .wb-ppt-two-rows>.ribbon-group-content{display:flex;flex-direction:column;justify-content:center;gap:5px}
.doffi-wb-root[data-kind=presentation] .font-group{width:350px}
.doffi-wb-root[data-kind=presentation] .paragraph-group{width:225px}
.doffi-wb-root[data-kind=presentation] .wb-ppt-two-rows .ribbon-icon-row{height:24px;flex-wrap:nowrap}
.doffi-wb-root[data-kind=presentation] .wb-ppt-two-rows .ribbon-icon-row>.ribbon-tool{flex-shrink:0}
.doffi-wb-root[data-kind=presentation] .wb-ppt-file{display:none}
`;
