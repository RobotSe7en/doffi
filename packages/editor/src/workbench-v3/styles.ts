export const workbenchChromeStyles: string = `
.doffi-wb-root{--wb-accent:#185abd;display:flex;flex-direction:column;height:100%;min-height:300px;min-width:0;position:relative;background:#f4f5f7;color:#242424;font:13px/1.4 system-ui,sans-serif}
.doffi-wb-root[data-kind=workbook]{--wb-accent:#107c41}.doffi-wb-root[data-kind=presentation]{--wb-accent:#b7472a}
.doffi-wb-root *,.doffi-wb-dialog *,.doffi-wb-menu *{box-sizing:border-box}
.doffi-wb-root [hidden],.doffi-wb-dialog [hidden],.doffi-wb-menu [hidden]{display:none!important}
.doffi-wb-root button,.doffi-wb-dialog button,.doffi-wb-menu button{font:inherit;color:inherit;border:1px solid #d5d9df;border-radius:4px;background:#fff;padding:4px 8px;cursor:pointer;white-space:nowrap;display:inline-flex;align-items:center;gap:4px}
.doffi-wb-root svg{flex-shrink:0}
.doffi-wb-root button:disabled,.doffi-wb-dialog button:disabled,.doffi-wb-menu button:disabled{opacity:.45;cursor:default}
.doffi-wb-root button:hover:not(:disabled),.doffi-wb-menu button:hover:not(:disabled){background:#e7eef8}
.doffi-wb-root button[aria-pressed=true],.doffi-wb-root button[aria-pressed=mixed]{background:#dce8f9;border-color:var(--wb-accent)}
.doffi-wb-root input,.doffi-wb-root select,.doffi-wb-root textarea,.doffi-wb-dialog input,.doffi-wb-dialog select,.doffi-wb-dialog textarea{font:inherit;color:inherit;border:1px solid #ccd2dd;border-radius:3px;padding:3px 5px;min-width:0;max-width:100%;background:white}
.doffi-wb-root button:focus-visible,.doffi-wb-root input:focus-visible,.doffi-wb-root select:focus-visible,.doffi-wb-dialog :focus-visible,.doffi-wb-menu :focus-visible{outline:2px solid #185abd;outline-offset:1px}
.doffi-wb-root .wb-titlebar{display:flex;align-items:center;gap:8px;min-height:40px;padding:4px 10px;background:#f7f7f7;border-bottom:1px solid #ddd;flex-wrap:wrap}
.doffi-wb-root .wb-titlebar h1{font:600 13px system-ui,sans-serif;margin:0;flex:1;min-width:40px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.doffi-wb-root .wb-qat,.doffi-wb-root .wb-header-extras,.doffi-wb-root .wb-autosave{display:flex;align-items:center;gap:4px}
.doffi-wb-root .wb-qat{flex-wrap:wrap;min-width:0;max-width:100%}.doffi-wb-root .wb-header-extras{min-width:0;max-width:100%}
.doffi-wb-root .wb-tabs{display:flex;gap:3px;overflow-x:auto;flex:none;padding:0 8px;background:#fafafa;border-bottom:1px solid #ddd}
.doffi-wb-root .wb-tabs button{position:relative;border:0;border-bottom:3px solid transparent;border-radius:0;padding:7px 12px;background:transparent}
.doffi-wb-root .wb-tabs button[aria-selected=true]{color:var(--wb-accent);border-bottom-color:var(--wb-accent)}
.doffi-wb-root .wb-ribbon{flex:none;max-width:100%;overflow-x:auto;background:#fff;border-bottom:1px solid #d9dce1;min-height:75px;padding:6px;display:flex;gap:8px}
.doffi-wb-root .wb-ribbon [role=tabpanel]{display:flex;gap:8px;min-width:max-content}
.doffi-wb-root .wb-group{display:flex;align-items:center;gap:4px;flex-wrap:wrap;max-width:420px;border-right:1px solid #ddd;padding:0 10px 14px 2px;position:relative}
.doffi-wb-root .wb-group>legend{position:absolute;bottom:0;left:0;right:8px;text-align:center;color:#666;font-size:11px}
.doffi-wb-root .wb-content{flex:1;display:flex;min-width:0;min-height:0;overflow:hidden;position:relative}
.doffi-wb-root .wb-editor-host{flex:1;min-width:0;min-height:0;position:relative;overflow:hidden}
.doffi-wb-root .wb-status{display:flex;align-items:center;justify-content:space-between;gap:8px;min-height:28px;padding:2px 10px;border-top:1px solid #ddd;background:#fafafa;flex-wrap:wrap;font-size:12px}
.doffi-wb-root .wb-status input[type=number]{width:58px}.doffi-wb-root .wb-status input[type=range]{width:100px}
.doffi-wb-root .wb-error,.doffi-wb-dialog [role=alert]{color:#a12626;white-space:pre-wrap}
.doffi-wb-root .office-keytip{position:absolute;left:50%;top:24px;z-index:20;background:#fff6bf;color:#222;border:1px solid #777;padding:0 3px;font-size:11px;pointer-events:none}
.doffi-wb-menu{position:fixed;z-index:2147483000;background:white;color:#222;border:1px solid #bac2cf;border-radius:5px;box-shadow:0 5px 24px #0003;padding:4px;min-width:160px;max-width:calc(100vw - 16px);max-height:calc(100dvh - 16px);overflow:auto;font:13px/1.4 system-ui,sans-serif}
.doffi-wb-menu button{display:block;width:100%;border:0;text-align:left;background:white;padding:6px 10px}.doffi-wb-menu [role=separator]{height:1px;background:#ddd;margin:3px}
.doffi-wb-dialog{color:#222;background:white;border:1px solid #bac2cf;border-radius:8px;padding:16px;width:520px;max-width:calc(100vw - 32px);max-height:calc(100dvh - 32px);overflow:auto;font:13px/1.4 system-ui,sans-serif;box-shadow:0 10px 50px #0004}
.doffi-wb-dialog::backdrop{background:#0003}.doffi-wb-dialog h2{font-size:15px;margin:0 0 14px}.doffi-wb-dialog .wb-dialog-content{display:flex;flex-direction:column;gap:12px}.doffi-wb-dialog label{display:flex;gap:8px;flex-direction:column}.doffi-wb-dialog label.office-checkbox-label{flex-direction:row;align-items:center}
.doffi-wb-dialog .wb-dialog-tabs{display:flex;gap:4px;margin-bottom:12px}.doffi-wb-dialog [role=tabpanel]{display:flex;flex-direction:column;gap:10px}.doffi-wb-dialog .wb-dialog-footer{display:flex;justify-content:flex-end;gap:8px;margin-top:16px}.doffi-wb-dialog button.primary{background:var(--wb-accent,#185abd);color:white}
@media(max-width:680px){.doffi-wb-root .wb-titlebar{padding:4px;gap:3px}.doffi-wb-root .wb-autosave{display:none}.doffi-wb-root .wb-tabs{padding:0}.doffi-wb-root .wb-tabs button{padding:6px 9px}.doffi-wb-root .wb-status{padding:3px;font-size:11px}.doffi-wb-root .wb-status input[type=range]{width:65px}.doffi-wb-root .wb-ribbon{min-height:64px}}
@media(max-width:390px){.doffi-wb-root .wb-titlebar h1{max-width:120px}.doffi-wb-root .wb-qat{gap:2px}.doffi-wb-root .wb-qat button{padding:3px 4px}.doffi-wb-root .wb-tabs button{padding:6px 7px}}
`;
