export const workbenchChromeStyles: string = `
.doffi-wb-root{--wb-accent:#185abd;display:flex;flex-direction:column;height:100%;min-height:300px;min-width:0;position:relative;background:#f4f5f7;color:#242424;font:13px/1.4 system-ui,sans-serif}.doffi-wb-root[data-kind=workbook]{--wb-accent:#107c41}.doffi-wb-root[data-kind=presentation]{--wb-accent:#b7472a}.doffi-wb-root *,.doffi-wb-dialog *,.doffi-wb-menu *{box-sizing:border-box}.doffi-wb-root [hidden],.doffi-wb-dialog [hidden],.doffi-wb-menu [hidden]{display:none!important}.doffi-wb-root button,.doffi-wb-dialog button,.doffi-wb-menu button{font:inherit;color:inherit;border:1px solid #d5d9df;border-radius:4px;background:#fff;padding:4px 8px;cursor:pointer;white-space:nowrap;display:inline-flex;align-items:center;gap:4px}.doffi-wb-root svg{flex-shrink:0}.doffi-wb-root button:disabled,.doffi-wb-dialog button:disabled,.doffi-wb-menu button:disabled{opacity:.45;cursor:default}.doffi-wb-root button:hover:not(:disabled),.doffi-wb-menu button:hover:not(:disabled){background:#e7eef8}.doffi-wb-root button[aria-pressed=true],.doffi-wb-root button[aria-pressed=mixed]{background:#dce8f9;border-color:var(--wb-accent)}.doffi-wb-root input,.doffi-wb-root select,.doffi-wb-root textarea,.doffi-wb-dialog input,.doffi-wb-dialog select,.doffi-wb-dialog textarea{font:inherit;color:inherit;border:1px solid #ccd2dd;border-radius:3px;padding:3px 5px;min-width:0;max-width:100%;background:white}.doffi-wb-root button:focus-visible,.doffi-wb-root input:focus-visible,.doffi-wb-root select:focus-visible,.doffi-wb-dialog :focus-visible,.doffi-wb-menu :focus-visible{outline:2px solid #185abd;outline-offset:1px}.doffi-wb-root .wb-titlebar{display:flex;align-items:center;gap:8px;min-height:40px;padding:4px 10px;background:#f7f7f7;border-bottom:1px solid #ddd;flex-wrap:wrap}.doffi-wb-root .wb-titlebar h1{font:600 13px system-ui,sans-serif;margin:0;flex:1;min-width:40px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.doffi-wb-root .wb-qat,.doffi-wb-root .wb-header-extras,.doffi-wb-root .wb-autosave{display:flex;align-items:center;gap:4px}.doffi-wb-root .wb-qat{flex-wrap:wrap;min-width:0;max-width:100%}.doffi-wb-root .wb-header-extras{min-width:0;max-width:100%}.doffi-wb-root .wb-tabs{display:flex;gap:3px;overflow-x:auto;flex:none;padding:0 8px;background:#fafafa;border-bottom:1px solid #ddd}.doffi-wb-root .wb-tabs button{position:relative;border:0;border-bottom:3px solid transparent;border-radius:0;padding:7px 12px;background:transparent}.doffi-wb-root .wb-tabs button[aria-selected=true]{color:var(--wb-accent);border-bottom-color:var(--wb-accent)}.doffi-wb-root .wb-ribbon{flex:none;max-width:100%;overflow-x:auto;background:#fff;border-bottom:1px solid #d9dce1;min-height:75px;padding:6px;display:flex;gap:8px}.doffi-wb-root .wb-ribbon [role=tabpanel]{display:flex;gap:8px;min-width:max-content}.doffi-wb-root .wb-group{display:flex;align-items:center;gap:4px;flex-wrap:wrap;max-width:420px;border-right:1px solid #ddd;padding:0 10px 14px 2px;position:relative}.doffi-wb-root .wb-group>legend{position:absolute;bottom:0;left:0;right:8px;text-align:center;color:#666;font-size:11px}.doffi-wb-root .wb-content{flex:1;display:flex;min-width:0;min-height:0;overflow:hidden;position:relative}.doffi-wb-root .wb-editor-host{flex:1;min-width:0;min-height:0;position:relative;overflow:hidden}.doffi-wb-root .wb-status{display:flex;align-items:center;justify-content:space-between;gap:8px;min-height:28px;padding:2px 10px;border-top:1px solid #ddd;background:#fafafa;flex-wrap:wrap;font-size:12px}.doffi-wb-root .wb-status input[type=number]{width:58px}.doffi-wb-root .wb-status input[type=range]{width:100px}.doffi-wb-root .wb-error,.doffi-wb-dialog [role=alert]{color:#a12626;white-space:pre-wrap}.doffi-wb-root .office-keytip{position:absolute;left:50%;top:24px;z-index:20;background:#fff6bf;color:#222;border:1px solid #777;padding:0 3px;font-size:11px;pointer-events:none}.doffi-wb-menu{position:fixed;z-index:2147483000;background:white;color:#222;border:1px solid #bac2cf;border-radius:5px;box-shadow:0 5px 24px #0003;padding:4px;min-width:160px;max-width:calc(100vw - 16px);max-height:calc(100dvh - 16px);overflow:auto;font:13px/1.4 system-ui,sans-serif}.doffi-wb-menu button{display:block;width:100%;border:0;text-align:left;background:white;padding:6px 10px}.doffi-wb-menu [role=separator]{height:1px;background:#ddd;margin:3px}.doffi-wb-dialog{color:#222;background:white;border:1px solid #bac2cf;border-radius:8px;padding:16px;width:520px;max-width:calc(100vw - 32px);max-height:calc(100dvh - 32px);overflow:auto;font:13px/1.4 system-ui,sans-serif;box-shadow:0 10px 50px #0004}.doffi-wb-dialog::backdrop{background:#0003}.doffi-wb-dialog h2{font-size:15px;margin:0 0 14px}.doffi-wb-dialog .wb-dialog-content{display:flex;flex-direction:column;gap:12px}.doffi-wb-dialog label{display:flex;gap:8px;flex-direction:column}.doffi-wb-dialog label.office-checkbox-label{flex-direction:row;align-items:center}.doffi-wb-dialog .wb-dialog-tabs{display:flex;gap:4px;margin-bottom:12px}.doffi-wb-dialog [role=tabpanel]{display:flex;flex-direction:column;gap:10px}.doffi-wb-dialog .wb-dialog-footer{display:flex;justify-content:flex-end;gap:8px;margin-top:16px}.doffi-wb-dialog button.primary{background:var(--wb-accent,#185abd);color:white}.doffi-wb-root .wb-combobox{display:inline-flex;position:relative;align-items:stretch;max-width:100%;min-width:70px}.doffi-wb-root .wb-combobox>input{width:110px;border-radius:3px 0 0 3px}.doffi-wb-root .wb-combobox>button{padding:2px 4px;border-radius:0 3px 3px 0}.doffi-wb-root .wb-combobox-options{min-width:90px}.doffi-wb-root .wb-combobox-options button{display:flex;align-items:center;justify-content:space-between;width:100%;font:inherit}.doffi-wb-root .wb-combobox-options [aria-selected=true]{background:#dce8f9}.doffi-wb-root .wb-option-section{padding:5px 8px;font:600 11px/1.4 system-ui,sans-serif;color:#666;background:#f4f5f7}.doffi-wb-root .wb-font-missing{font:11px system-ui,sans-serif;color:#a12626;margin-left:12px}.doffi-wb-root .wb-combobox-error{position:absolute;top:100%;left:0;z-index:5;background:#fff;color:#a12626;border:1px solid #a12626;padding:3px}.doffi-wb-root .wb-combobox-more{border-top:1px solid #ddd!important}.doffi-wb-root .wb-split-button{display:inline-flex;align-items:stretch}.doffi-wb-root .wb-split-button>button:first-child{border-radius:4px 0 0 4px}.doffi-wb-root .wb-split-button>button:last-of-type{border-radius:0 4px 4px 0;padding:3px 4px}.doffi-wb-root .wb-group-launcher{position:absolute;bottom:0;right:0;padding:0;width:15px;height:15px;border:0;background:transparent}.doffi-wb-root .wb-group-launcher>span{display:none}.doffi-wb-menu.wb-color-menu{width:250px;padding:7px}.doffi-wb-root .wb-color-grid{display:grid;grid-template-columns:repeat(10,minmax(0,1fr));gap:3px;padding:6px 0}.doffi-wb-root .wb-highlight-grid{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:5px;padding:7px 0}.doffi-wb-menu .wb-color-swatch{display:block;min-width:0;width:100%;height:19px;padding:0;border:1px solid #bbb;border-radius:0}.doffi-wb-menu .wb-color-swatch:hover,.doffi-wb-menu .wb-color-swatch:focus{outline:2px solid #185abd;outline-offset:1px}.doffi-wb-root .wb-highlight-grid .wb-color-swatch{height:25px}.doffi-wb-root .wb-custom-color{display:flex;align-items:center;gap:4px;padding:6px 0}.doffi-wb-root .wb-custom-color input[type=color]{width:30px;padding:0;border:0}.doffi-wb-root .wb-custom-color input[type=text]{width:82px;min-width:0}.doffi-wb-root .wb-custom-color button{width:auto}.doffi-wb-dialog .wb-dialog-extra:first-child{margin-right:auto}.doffi-wb-root .wb-dock-pane{display:flex;flex-direction:column;flex:0 0 auto;width:300px;max-width:90vw;min-height:0;background:#f8f9fa;color:#242424;border-left:1px solid #ddd;border-right:1px solid #ddd;font:13px/1.4 system-ui,sans-serif}.doffi-wb-root .wb-dock-pane[data-dock=left]{order:-1}.doffi-wb-root .wb-dock-pane[data-dock=floating]{position:absolute;right:10px;top:10px;max-height:90%;z-index:20;box-shadow:0 5px 20px #0003}.doffi-wb-root .wb-dock-header{display:flex;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid #ddd}.doffi-wb-root .wb-dock-header h3{flex:1;margin:0;font-size:14px}.doffi-wb-root .wb-dock-body{padding:12px;overflow:auto;display:flex;flex-direction:column;gap:10px;min-height:0}.doffi-wb-root .wb-dock-pane label{display:flex;flex-direction:column;gap:4px}.doffi-wb-root .wb-dock-pane label.office-checkbox-label{flex-direction:row;align-items:center}.doffi-wb-root .wb-dock-pane button{font:inherit;border:1px solid #ccd2dd;background:#fff;color:inherit;border-radius:4px;padding:4px 8px;cursor:pointer}.doffi-wb-root .wb-dock-pane input,.doffi-wb-root .wb-dock-pane select,.doffi-wb-root .wb-dock-pane textarea{font:inherit;min-width:0;max-width:100%;padding:4px;border:1px solid #ccd2dd}.doffi-wb-root .wb-dock-pane [hidden]{display:none!important}.doffi-wb-root .wb-dock-pane button:disabled{opacity:.45}.doffi-wb-root .wb-style-gallery{display:flex;gap:4px;max-width:450px;overflow:auto}.doffi-wb-root .wb-style-gallery button{min-width:70px;min-height:45px;display:flex;flex-direction:column;justify-content:center}.doffi-wb-root .wb-dialog-grid,.doffi-wb-root .dialog-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;align-items:end}.doffi-wb-root .wb-dialog-grid .wide,.doffi-wb-root .dialog-grid .wide{grid-column:1/-1}.doffi-wb-root .wb-dialog-preview,.doffi-wb-root .dialog-preview{padding:12px;border:1px solid #ccc;min-height:60px;background:#fff;overflow:hidden}.doffi-wb-root .office-align-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:3px}.doffi-wb-root .office-align-grid button{justify-content:center}.doffi-wb-root .wb-dialog-grid fieldset{min-width:0}.doffi-wb-root .wb-dialog-grid legend{font-weight:600}.doffi-wb-root .wb-color-picker [aria-valuetext="混合"]{border-bottom-style:dashed!important;border-bottom-color:#777!important}.doffi-wb-root .wb-style-list{display:flex;flex-direction:column;gap:4px;max-height:240px;overflow:auto}.doffi-wb-root .wb-style-list [role=option]{display:flex;align-items:center;justify-content:space-between;min-height:38px;text-align:left}.doffi-wb-root .wb-style-list [aria-selected=true]{background:#dce8f9;border-color:#185abd}.doffi-wb-root .wb-style-badge{font:14px system-ui,sans-serif;color:#666;margin-left:10px}.doffi-wb-root .wb-style-sample{font-size:18px;line-height:1.4;white-space:nowrap}.doffi-wb-root .wb-style-gallery small{font:11px system-ui,sans-serif}.doffi-wb-root .wb-style-grid{display:grid;grid-template-columns:repeat(3,minmax(80px,1fr));gap:5px}.doffi-wb-root .wb-style-grid button{display:flex;flex-direction:column;align-items:center;padding:8px}.doffi-wb-root .paragraph-preview,.doffi-wb-root .border-preview,.doffi-wb-root .shading-preview,.doffi-wb-root .wb-fill-preview,.doffi-wb-root .wb-style-preview{min-height:70px;padding:12px;background:#fff;border:1px solid #ccc;overflow:hidden}.doffi-wb-root .paragraph-preview{background:#f6f6f6}.doffi-wb-root .paragraph-preview>div{background:white;min-height:30px}.doffi-wb-root .wb-excel-color-grid{display:grid;grid-template-columns:repeat(8,24px);gap:4px}.doffi-wb-root .wb-excel-color-grid button{width:24px;height:24px;min-width:0;padding:0;border:1px solid #aaa;border-radius:0}.doffi-wb-root .wb-excel-color-grid button:focus-visible{outline:2px solid #107c41;outline-offset:1px}.doffi-wb-root .wb-color-field{display:flex;align-items:center;gap:6px}.doffi-wb-root .wb-color-field input[type=color]{width:32px;height:26px;padding:0}
@media(max-width:680px){.doffi-wb-root .wb-titlebar{padding:4px;gap:3px}.doffi-wb-root .wb-autosave{display:none}.doffi-wb-root .wb-tabs{padding:0}.doffi-wb-root .wb-tabs button{padding:6px 9px}.doffi-wb-root .wb-status{padding:3px;font-size:11px}.doffi-wb-root .wb-status input[type=range]{width:65px}.doffi-wb-root .wb-ribbon{min-height:64px}}
@media(max-width:390px){.doffi-wb-root .wb-titlebar h1{max-width:120px}.doffi-wb-root .wb-qat{gap:2px}.doffi-wb-root .wb-qat button{padding:3px 4px}.doffi-wb-root .wb-tabs button{padding:6px 7px}}


.doffi-wb-root{--wb-accent:#185abd;min-width:0;background:#f5f5f5;color:#292929;font:12px/1.35 -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif}
.doffi-wb-root[data-kind=presentation]{--wb-accent:#b7472a}.doffi-wb-root[data-kind=workbook]{--wb-accent:#107c41}
.doffi-wb-root *{box-sizing:border-box}.doffi-wb-root [hidden]{display:none!important}
.doffi-wb-root button,.doffi-wb-root input,.doffi-wb-root select{font:inherit;color:inherit}
.doffi-wb-root button{display:inline-flex;align-items:center;justify-content:center;border:1px solid transparent;border-radius:4px;background:transparent;padding:3px;color:inherit;cursor:pointer;gap:3px;white-space:nowrap;transition:none}
.doffi-wb-root button:disabled{opacity:.33;cursor:default}.doffi-wb-root button:hover:not(:disabled){background:#e7e7e7}
.doffi-wb-root button:focus-visible,.doffi-wb-root input:focus-visible,.doffi-wb-root select:focus-visible{outline:2px solid #8badde;outline-offset:1px}
.doffi-wb-root .wb-tabs{display:flex;align-items:center;gap:0;height:32px;min-height:32px;padding:0 10px;background:#f5f5f5;overflow-x:auto;scrollbar-width:none;border:0}
.doffi-wb-root .wb-tabs>button{position:relative;align-self:stretch;flex-shrink:0;padding:5px 12px;border:0;border-radius:0;font-size:12px;color:#292929}
.doffi-wb-root .wb-tabs>button[aria-selected=true]{font-weight:600;color:#292929}
.doffi-wb-root .wb-tabs>button[aria-selected=true]:after{content:"";position:absolute;left:12px;right:12px;bottom:3px;height:3px;border-radius:2px;background:var(--wb-accent)}
.doffi-wb-root .office-ribbon-panel{display:flex;align-items:stretch;height:74px;min-height:74px;padding:5px 8px;margin:0 7px 6px;border:1px solid #e8e8e8;border-radius:13px;background:#fff;box-shadow:0 2px 4px #00000012;overflow-x:auto;overflow-y:hidden;scrollbar-width:none}
.doffi-wb-root .ribbon-group{position:relative;display:flex;flex-direction:column;flex-shrink:0;padding:0 9px;border-right:1px solid #d9d9d9}
.doffi-wb-root .ribbon-group[data-has-launcher="true"]:not(.font-group):not(.paragraph-group){padding-right:19px}
.doffi-wb-root .ribbon-group:last-child{border-right:0}
.doffi-wb-root .ribbon-group-content{display:flex;align-items:flex-start;justify-content:center;gap:4px;height:62px;min-height:0;flex:1}
.doffi-wb-root .ribbon-group-caption{display:none}
.doffi-wb-root .ribbon-tool{display:inline-flex;align-items:center;justify-content:flex-start;gap:4px;padding:3px;min-height:22px;border:1px solid transparent;border-radius:4px;font-size:11px;line-height:1.2;color:#333}
.doffi-wb-root .ribbon-tool>svg{color:#595959;flex-shrink:0}
.doffi-wb-root .ribbon-tool.large{flex-direction:column;justify-content:flex-start;min-width:43px;height:62px;padding:4px 3px 0;gap:4px}
.doffi-wb-root .ribbon-tool.large>span:last-child{font-size:11px;white-space:normal;line-height:1.15;max-width:74px;text-align:center}
.doffi-wb-root .ribbon-tool[aria-pressed=true]{background:#e5e5e5;border-color:transparent;color:#292929}
.doffi-wb-root .ribbon-tool-stack{display:flex;flex-direction:column;align-items:flex-start;gap:0;height:62px;justify-content:center}
.doffi-wb-root .ribbon-tool-stack>.ribbon-tool{min-height:20px;padding-block:1px}
.doffi-wb-root .clipboard-group{padding-inline:2px 9px}
.doffi-wb-root .clipboard-group .ribbon-tool-stack>.ribbon-tool{width:22px;height:20px;padding:1px}
.doffi-wb-root .clipboard-group .ribbon-tool-stack>.ribbon-tool>span:last-child{display:none}
.doffi-wb-root [data-icon=paste]>svg,.doffi-wb-root [data-icon=brush]>svg{color:#d07a25}
.doffi-wb-root [data-icon=mic]>svg{color:#0089d6}.doffi-wb-root [data-icon=addins]>svg{color:#ff6c25}.doffi-wb-root [data-icon=editor]>svg{color:#185abd}
.doffi-wb-root .font-group>.ribbon-group-content,.doffi-wb-root .paragraph-group>.ribbon-group-content{flex-direction:column;justify-content:center;gap:6px}
.doffi-wb-root[data-kind=document] .font-group{width:375px;padding-inline:13px}
.doffi-wb-root[data-kind=document] .paragraph-group{width:338px;padding-inline:13px}
.doffi-wb-root[data-kind=document] :is(.font-group,.paragraph-group) :is(.ribbon-font-selects,.ribbon-icon-row){width:100%;justify-content:space-between}
.doffi-wb-root .ribbon-font-selects,.doffi-wb-root .ribbon-icon-row{display:flex;align-items:center;gap:2px;height:24px;flex-shrink:0}
.doffi-wb-root .ribbon-icon-row>.ribbon-tool,.doffi-wb-root .ribbon-font-selects>.ribbon-tool{width:23px;height:24px;min-height:24px;padding:2px;justify-content:center}
.doffi-wb-root .ribbon-icon-row>.ribbon-tool>span:last-child,.doffi-wb-root .ribbon-font-selects>.ribbon-tool>span:last-child{display:none}
.doffi-wb-root .ribbon-glyph{display:inline-flex;align-items:center;justify-content:center;min-width:16px;height:20px;font-family:Georgia,serif;font-size:15px;line-height:20px}
.doffi-wb-root .ribbon-glyph sup,.doffi-wb-root .ribbon-glyph sub{font-size:9px}
.doffi-wb-root .ribbon-divider{display:inline-block;width:1px;height:19px;background:#dfdfdf;margin-inline:3px}
.doffi-wb-root .ribbon-dialog-launcher{position:absolute;right:3px;bottom:1px;z-index:1;width:13px;height:13px;min-height:0;padding:0;color:#666;border-radius:2px}
.doffi-wb-root .ribbon-dialog-launcher:hover:not(:disabled){background:#e4e9f2;color:#185abd}
.doffi-wb-root .ribbon-dialog-launcher>svg{width:9px;height:9px}.doffi-wb-root .ribbon-dialog-launcher>span{display:none}
.doffi-wb-root .wb-combobox{display:flex;position:relative;border:1px solid #d2d2d2;border-radius:3px;background:#fff;height:24px;flex-shrink:0}
.doffi-wb-root .wb-combobox input{border:0;border-radius:3px;min-width:0;padding:2px 5px;font-size:11px;width:100%;background:transparent;outline-offset:0}
.doffi-wb-root .wb-combobox>button{border:0;padding:0 3px;font-size:9px;background:transparent;border-radius:0}
.doffi-wb-root .wb-combobox[aria-disabled="true"]{opacity:.5}
.doffi-wb-root .font-family-field{width:100px}.doffi-wb-root .font-size-field{width:54px}
.doffi-wb-root .wb-combobox-options{position:fixed;z-index:70;overflow:auto;border:1px solid #b7b7b7;border-radius:5px;padding:4px 0;background:#fff;box-shadow:0 5px 20px #0003;max-width:calc(100vw - 16px)}
.doffi-wb-root .wb-combobox-options>button{display:block;width:100%;text-align:left;padding:3px 12px;min-height:25px;font-size:12px;border:0;border-radius:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.doffi-wb-root .font-options>button{font-size:14px;min-height:27px}
.doffi-wb-root .wb-combobox-options>button:hover,.doffi-wb-root .wb-combobox-options>button[aria-selected=true]{background:#dbe7f7}
.doffi-wb-root .wb-combobox-options>span{display:block;padding:7px;color:#666;font-size:11px}
.doffi-wb-root .wb-combobox-error{position:absolute;z-index:80;left:0;top:26px;width:220px;padding:7px;color:#9c3131;background:#fff1f0;border:1px solid #e6b7b2;font-size:11px}
.doffi-wb-root .styles-group{flex:1;min-width:180px;overflow:hidden;padding-inline:9px 5px}
.doffi-wb-root .styles-group>.ribbon-group-content{align-items:center;min-width:0;gap:0}
.doffi-wb-root .wb-style-gallery{display:flex;align-items:center;gap:4px;height:54px;padding:2px 4px;border:1px solid #d4d4d4;border-right:0;border-radius:4px 0 0 4px;background:#fbfbfb;overflow:hidden;min-width:0;flex:1}
.doffi-wb-root .wb-style-gallery>button{display:flex;flex-direction:column;align-items:center;justify-content:space-between;gap:1px;height:48px;flex:0 0 76px;padding:2px 3px 3px;border:1px solid transparent;border-radius:3px;background:#fff;opacity:1;overflow:hidden}
.doffi-wb-root .wb-style-gallery>button:hover:not(:disabled){background:#f2f6fc;border-color:#c6d7ee}
.doffi-wb-root .wb-style-gallery>button[aria-pressed=true]{border-color:#185abd;box-shadow:inset 0 0 0 1px #185abd;background:#eef4fc}
.doffi-wb-root .wb-style-gallery>button>span{display:flex;align-items:flex-end;justify-content:center;width:100%;height:26px;padding-bottom:2px;line-height:1.08;white-space:nowrap;border-bottom:1px solid #ececec;overflow:hidden}
.doffi-wb-root .wb-style-gallery small{color:#333;font-size:10px;line-height:14px;max-width:76px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.doffi-wb-root .wb-style-gallery-menu{height:54px;align-self:center}
.doffi-wb-root .wb-style-gallery-menu>.ribbon-tool{width:18px;height:54px;padding:0;border:1px solid #d4d4d4;border-radius:0 4px 4px 0;background:#fafafa;color:#444;flex-direction:column;justify-content:center}
.doffi-wb-root .wb-style-gallery-menu>.ribbon-tool:hover:not(:disabled){background:#e9eef6;border-color:#b8cbe5}
.doffi-wb-root .wb-style-gallery-menu>.ribbon-tool>span:not(.gallery-chevron),.doffi-wb-root .wb-style-gallery-menu .menu-arrow{display:none}
.doffi-wb-root .wb-style-gallery-menu .gallery-chevron{display:inline-flex;align-items:center;justify-content:center;font-size:12px;line-height:1;color:#555}
.doffi-wb-root .office-style-grid{display:grid;grid-template-columns:repeat(4,98px);gap:6px;padding:8px 10px}
.doffi-wb-root .menu-arrow{font:10px system-ui;width:8px;line-height:16px}
.doffi-wb-root .menu-split-arrow{width:9px;padding:0;border:0;font-size:10px;line-height:24px}
.doffi-wb-root .highlight-symbol{transform:rotate(-12deg);font-size:20px}.doffi-wb-root .fill-symbol{font-size:22px}
.doffi-wb-root .office-highlight-grid{display:grid;grid-template-columns:repeat(5,32px);gap:6px;padding:8px 14px}
.doffi-wb-root .office-custom-color{position:relative;display:flex;align-items:center;justify-content:space-between;padding:5px 14px;border-top:1px solid #ddd;cursor:pointer}
.doffi-wb-root .office-custom-color:hover{background:#dce8f8}
.doffi-wb-root .office-custom-color input{height:24px;padding:0;opacity:0;position:absolute;inset:0;width:100%;cursor:pointer}
.doffi-wb-root .office-list-gallery{display:grid;grid-template-columns:repeat(3,1fr);gap:5px;padding:8px}
.doffi-wb-root .office-list-gallery button>i{font-size:9px;font-style:normal;line-height:16px;color:#777}
.doffi-wb-root .office-table-grid-wrap{padding:6px 10px 8px}
.doffi-wb-root .office-table-grid-title{font-size:11px;font-weight:600;color:#333;margin-bottom:6px}
.doffi-wb-root .office-table-grid{display:grid;grid-template-columns:repeat(8,18px);gap:3px}
.doffi-wb-root .office-shape-grid{display:grid;grid-template-columns:repeat(4,34px);gap:4px;padding:4px 10px 8px}
.doffi-wb-root .ribbon-spin-stack{display:flex;flex-direction:column;justify-content:center;gap:4px;height:62px}
.doffi-wb-root .ribbon-spin-field{display:inline-flex;align-items:center;justify-content:space-between;gap:5px;font-size:11px;color:#333}
.doffi-wb-root .ribbon-spin-field>span{min-width:30px;text-align:right}
.doffi-wb-root .ribbon-spin-box{display:inline-flex;align-items:stretch;height:22px;border:1px solid #d0d0d0;border-radius:3px;background:#fff;overflow:hidden}
.doffi-wb-root .ribbon-spin-box>input{width:54px;height:100%;padding:1px 4px;border:0;background:transparent;font-size:11px;text-align:right;outline:0}
.doffi-wb-root .ribbon-spin-box:focus-within{border-color:#185abd}
.doffi-wb-root .ribbon-spin-arrows{display:flex;flex-direction:column;border-left:1px solid #e0e0e0;width:13px}
.doffi-wb-root .ribbon-spin-arrows>button{flex:1;min-height:0;height:10px;padding:0;border:0;border-radius:0;font-size:7px;line-height:1;color:#666}
.doffi-wb-root .ribbon-spin-arrows>button:hover:not(:disabled){background:#e7eef8;color:#185abd}
.doffi-wb-root .ribbon-spin-box>input:disabled{opacity:.45;background:#f5f5f5}
.doffi-wb-root .office-align-grid{display:grid;grid-template-columns:repeat(3,22px);grid-template-rows:repeat(3,19px);gap:1px;align-self:center;padding:1px;border:1px solid #e2e2e2;border-radius:4px;background:#fafafa}
.doffi-wb-root .office-align-grid>button{width:22px;height:19px;padding:0;border-radius:2px;color:#444}
.doffi-wb-root .office-align-grid>button:hover:not(:disabled){background:#dce8f8;color:#185abd}
.doffi-wb-root .office-table-style-gallery{display:flex;align-items:center;gap:5px;height:58px}
.doffi-wb-root .office-table-style-gallery>button{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:3px;width:62px;height:54px;padding:3px;border:1px solid #d4d4d4;border-radius:4px;background:#fff}
.doffi-wb-root .office-table-style-gallery>button:hover:not(:disabled){border-color:#185abd;background:#eef4fc}
.doffi-wb-root .office-table-style-gallery small{font-size:10px;line-height:12px;color:#333}
.doffi-wb-root .ribbon-group-content>select{align-self:center;border:1px solid #d0d0d0;border-radius:4px;background:#fff;font-size:11px;padding:4px}
.doffi-wb-root .ribbon-tool-stack>label{display:flex;align-items:center;gap:5px;font-size:11px;margin:2px 0}
.doffi-wb-root .ribbon-tool-stack input[type=checkbox]{width:12px;height:12px;margin:0}
.doffi-wb-root .view-description{align-self:center;font-size:11px;color:#777}
.doffi-wb-root .pen-gallery{display:flex;align-items:center;gap:10px}.doffi-wb-root .pen-gallery>button{border-bottom:3px solid currentColor;padding:6px}
.doffi-wb-root .workbook-alignment{width:274px}
.doffi-wb-root .workbook-alignment>.ribbon-group-content{align-items:center;gap:12px}
.doffi-wb-root .workbook-alignment-left{display:flex;flex-direction:column;justify-content:center;gap:6px}
.doffi-wb-root .workbook-alignment .ribbon-tool-stack{gap:6px}
.doffi-wb-root .number-group{width:177px}
.doffi-wb-root .number-group .ribbon-tool-stack{gap:6px;align-items:stretch;width:100%}
.doffi-wb-root .number-format-field{width:155px}
.doffi-wb-root .number-group .ribbon-icon-row{justify-content:space-between}
.doffi-wb-root[data-kind=workbook] .font-group{width:307px}
.doffi-wb-root[data-kind=workbook] .font-family-field{width:177px}
.doffi-wb-root[data-kind=workbook] .font-size-field{width:52px}
.doffi-wb-root[data-kind=workbook] .font-group :is(.ribbon-font-selects,.ribbon-icon-row){width:100%;justify-content:space-between}
.doffi-wb-root .wb-style-gallery-menu>button>svg{display:none}
.doffi-wb-root .wb-combobox-more{border-top:1px solid #ddd!important;margin-top:4px}
.doffi-wb-root .native-command-gallery{display:flex;align-items:center;gap:4px;height:60px;max-width:502px;overflow-x:auto;scrollbar-width:thin}
.doffi-wb-root .native-command-gallery>button{display:flex;flex-direction:column;width:68px;flex:0 0 68px;height:60px;padding:2px;gap:2px;opacity:1}
.doffi-wb-root .native-command-gallery>button:disabled{opacity:.45}
.doffi-wb-root .native-command-gallery>button>span{display:flex;align-items:center;justify-content:center;position:relative;width:62px;height:42px;background:#fff;border:1px solid #ccc;border-top:5px solid #4472c4;font:20px Georgia,serif}
.doffi-wb-root .native-command-gallery>button>span>i{position:absolute;bottom:6px;left:8px;width:40px;height:3px;background:#c8c8c8}
.doffi-wb-root .native-command-gallery small{font-size:10px;white-space:nowrap;max-width:66px;overflow:hidden;text-overflow:ellipsis}
.doffi-wb-root .native-command-gallery.transition>button>span{background:#e9f2f9;border-top:1px solid #ccc}
.doffi-wb-root .native-pen-gallery{display:flex;align-items:center;gap:14px;height:60px;padding:0 8px}
.doffi-wb-root .native-pen-gallery button{height:60px;align-items:flex-end;padding-bottom:2px;border-bottom:3px solid currentColor;opacity:.65}
.doffi-wb-root[data-compact=true] .styles-group{min-width:55px;flex:0 0 55px;padding-inline:5px}
.doffi-wb-root[data-compact=true] .wb-style-gallery{display:none}
.doffi-wb-root[data-compact=true] .wb-style-gallery-menu{height:62px}
.doffi-wb-root[data-compact=true] .wb-style-gallery-menu>.ribbon-tool{width:44px;height:62px;border:0;background:transparent;flex-direction:column;gap:3px}
.doffi-wb-root[data-compact=true] .wb-style-gallery-menu>button>svg{display:block}
.doffi-wb-root[data-compact=true] .wb-style-gallery-menu .gallery-chevron{display:none}
.doffi-wb-root[data-compact=true] .wb-style-gallery-menu>button:after{content:"样式";font-size:11px}
@media(max-width:680px){.doffi-wb-root .wb-tabs{padding-inline:4px}.doffi-wb-root .wb-tabs>button{padding-inline:10px}.doffi-wb-root .ribbon-group{padding-inline:7px}}

.doffi-wb-root{background:#f5f5f5;font:12px/1.35 -apple-system,BlinkMacSystemFont,"PingFang SC",sans-serif;max-width:100%}
.doffi-wb-root .wb-titlebar{display:grid;grid-template-columns:auto minmax(0,1fr) auto;min-height:40px;padding:3px 12px;background:#f5f5f5;color:#444;border:0;gap:8px}
.doffi-wb-root .wb-titlebar h1{font:inherit;text-align:center;margin:0;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.doffi-wb-root .wb-titlebar button{border:0;background:transparent;padding:3px;justify-content:center}
.doffi-wb-root .wb-titlebar button:hover:not(:disabled){background:#e8e8e8}
.doffi-wb-root .wb-titlebar button:disabled{opacity:.35}
.doffi-wb-root .wb-header-actions,.doffi-wb-root .wb-header-extras{display:flex;align-items:center;gap:4px;min-width:0;max-width:100%}
.doffi-wb-root .wb-header-extras input[type=file]{display:none}
.doffi-wb-root .wb-header-extras select{width:150px;max-width:100%}
.doffi-wb-root .wb-titlebar .wb-mode{border:1px solid #d5d5d5;border-radius:15px;padding:4px 11px;background:#fafafa;flex-shrink:0}
.doffi-wb-root .wb-autosave button{width:34px;height:17px;padding:1px;border-radius:12px;background:#d9d9d9;justify-content:flex-start}
.doffi-wb-root .wb-autosave button[aria-checked=true]{background:var(--wb-accent);justify-content:flex-end}
.doffi-wb-root .wb-autosave i{width:14px;height:14px;border-radius:50%;background:white;box-shadow:0 1px 3px #0003}
.doffi-wb-root .wb-tabs{border:0;gap:0;flex-shrink:0}
.doffi-wb-root .wb-tabs button[aria-selected=true]{border:0;color:#292929}
.doffi-wb-root .office-ribbon-panel.wb-ribbon{display:block;height:74px;min-height:74px;padding:5px 8px;margin:0 7px 6px;border:1px solid #e8e8e8;border-radius:13px;background:#fff;box-shadow:0 2px 4px #00000012;overflow-x:auto;overflow-y:hidden;scrollbar-width:none}
.doffi-wb-root .wb-ribbon [role=tabpanel]{display:flex;align-items:stretch;min-width:max-content;gap:0;height:62px}
.doffi-wb-root .ribbon-group{border:0;border-right:1px solid #d9d9d9;padding:0 9px;position:relative}
.doffi-wb-root .ribbon-tool[aria-pressed=mixed]{background:#e5e5e5;border:1px dashed var(--wb-accent)}
.doffi-wb-root .wb-split-button>.ribbon-tool{border:1px solid transparent}
.doffi-wb-root .ribbon-font-selects .wb-split-button,.doffi-wb-root .ribbon-icon-row .wb-split-button{height:24px}
.doffi-wb-root .ribbon-icon-row .wb-split-button .ribbon-tool,.doffi-wb-root .ribbon-font-selects .wb-split-button .ribbon-tool{padding:2px;min-height:24px}
.doffi-wb-root .ribbon-icon-row .wb-split-button .ribbon-tool>span:last-child{display:none}
.doffi-wb-root .wb-style-gallery{display:flex;align-items:center;gap:4px;height:54px;padding:2px 4px;border:1px solid #d4d4d4;border-radius:4px;background:#fbfbfb;overflow-x:auto;overflow-y:hidden;scrollbar-width:none;min-width:0;flex:1;max-width:460px}
.doffi-wb-root .wb-style-gallery>button{flex:0 0 76px;width:76px;min-width:76px;height:48px;padding:2px 3px 3px;overflow:hidden;display:flex;flex-direction:column;align-items:center;justify-content:space-between;border:1px solid transparent;border-radius:3px;background:#fff}
.doffi-wb-root .wb-style-sample{display:flex;align-items:flex-end;justify-content:center;width:100%;height:26px;overflow:hidden;white-space:nowrap;line-height:1.08;border-bottom:1px solid #ececec}
.doffi-wb-root[data-compact=true] .wb-style-gallery{display:none}
.doffi-wb-root .wb-status{height:25px;min-height:25px;padding:2px 14px;border-top:1px solid #ddd;background:#f5f5f5;color:#666;font-size:11px;flex-wrap:nowrap;overflow:hidden;white-space:nowrap}
.doffi-wb-root .wb-status input[type=range]{appearance:none;width:100px;height:2px;min-height:2px;background:#bbb;padding:0;border:0;margin:0 4px}
.doffi-wb-root .wb-status input[type=range]::-webkit-slider-thumb{appearance:none;width:13px;height:13px;border:1px solid #ccc;background:#fff;border-radius:50%;box-shadow:0 1px 3px #0002}
.doffi-wb-root .wb-status input[type=range]::-moz-range-thumb{width:13px;height:13px;border:1px solid #ccc;background:#fff;border-radius:50%}
.doffi-wb-root .wb-combobox{height:24px;min-width:0;border:1px solid #d2d2d2;background:#fff;border-radius:3px}
.doffi-wb-root .wb-combobox>input{border:0;width:100px;padding:2px 5px;min-width:0;font-size:11px}
.doffi-wb-root .font-size-field>input{width:50px}
.doffi-wb-root .wb-combobox>button{border:0;background:transparent;padding:0 3px;font-size:9px}
.doffi-wb-menu .wb-color-grid{display:grid;grid-template-columns:repeat(10,minmax(0,1fr));gap:3px;padding:6px 0}
.doffi-wb-menu .wb-highlight-grid{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:5px;padding:7px 0}
.doffi-wb-menu .wb-custom-color{display:flex;align-items:center;gap:4px;padding:6px 0}
.doffi-wb-menu .wb-custom-color input[type=text]{width:82px;min-width:0}
.doffi-wb-menu .wb-custom-color input[type=color]{width:30px;padding:0;border:0}
.doffi-wb-menu .wb-custom-color button{width:auto}
.doffi-wb-menu .wb-option-section{padding:5px 8px;font-size:11px;color:#666;background:#f4f5f7}
.doffi-wb-menu .wb-font-missing{font:11px sans-serif;color:#a12626;margin-left:12px}
.doffi-wb-menu.wb-combobox-options button{display:flex;justify-content:space-between;min-height:27px}
.doffi-wb-menu.wb-combobox-options [aria-selected=true]{background:#dce8f9}
.doffi-wb-dialog .wb-dialog-grid,.doffi-wb-dialog .dialog-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;align-items:end}
.doffi-wb-dialog .wb-dialog-grid .wide,.doffi-wb-dialog .dialog-grid .wide{grid-column:1/-1}
.doffi-wb-dialog .wb-dialog-preview,.doffi-wb-dialog .dialog-preview{padding:12px;border:1px solid #ccc;min-height:60px;background:#fff;overflow:hidden}
@media(max-width:1080px){.doffi-wb-root .wb-titlebar{grid-template-columns:auto minmax(0,1fr)}.doffi-wb-root .wb-titlebar h1{text-align:left}.doffi-wb-root .wb-header-actions{grid-column:1/-1;justify-content:flex-end}.doffi-wb-root .wb-header-extras{flex-wrap:wrap}}
@media(max-width:680px){.doffi-wb-root .wb-titlebar{padding:3px 7px;gap:3px}.doffi-wb-root .wb-titlebar h1{font-size:11px}.doffi-wb-root .wb-qat{gap:0}.doffi-wb-root .wb-autosave{display:none}.doffi-wb-root .wb-header-actions{gap:3px}.doffi-wb-root .wb-status{padding:2px 8px;font-size:10px;gap:3px}.doffi-wb-root .wb-status input[type=range]{width:65px}}
@media(max-width:390px){.doffi-wb-root .wb-qat button{padding:2px}.doffi-wb-root .wb-header-extras select{width:110px}.doffi-wb-root .wb-titlebar .wb-mode{padding:3px 7px}.doffi-wb-root .wb-tabs button{padding:5px 7px}}
.doffi-wb-menu.wb-combobox-options{max-height:360px;min-width:110px}
.doffi-wb-root .wb-qat .ribbon-tool>span:last-child{display:none}
.doffi-wb-root .ribbon-font-selects .ribbon-tool,.doffi-wb-root .ribbon-icon-row .ribbon-tool{width:23px;height:24px;min-height:24px;padding:2px;justify-content:center}
.doffi-wb-root .ribbon-font-selects .ribbon-tool>span:last-child,.doffi-wb-root .ribbon-icon-row .ribbon-tool>span:last-child{display:none}
.doffi-wb-root .ribbon-font-selects .wb-split-toggle,.doffi-wb-root .ribbon-icon-row .wb-split-toggle,.doffi-wb-root .ribbon-font-selects .wb-color-picker>button:last-of-type,.doffi-wb-root .ribbon-icon-row .wb-color-picker>button:last-of-type{width:12px;min-width:12px;padding:2px 0}
`;
