import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "./workbench-v3-harness.js";

const entry: string = reactWorkbenchTestHelpers + `
import {OfficeChrome} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeChrome.tsx")};
import {OfficeDialog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeDialog.tsx")};
import {OfficeComboBox} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeComboBox.tsx")};
import {RibbonTool} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/RibbonPrimitives.tsx")};
window.probe={OfficeChrome,OfficeDialog,OfficeComboBox,RibbonTool,createElement,flushSync,mount:mountReactWorkbench};`;

it("mounts only the active ribbon and shares one command subscription with its tools", async () => {
  const h = await createWorkbenchV3Browser({entry});
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as any).probe, listeners = new Set<(commands: any[]) => void>();
      let snapshot = [{id:"bold",label:"加粗",enabled:true}], mounts = 0;
      const target = {commands:()=>snapshot,executeCommand:async()=>{},subscribeCommands:(listener: (commands:any[])=>void)=>{listeners.add(listener);listener(snapshot);return()=>listeners.delete(listener);}};
      const tools = () => Array.from({length:12},(_,i)=>a.createElement(a.RibbonTool,{key:i,target,commandId:"bold"}));
      const tabs = [{id:"home",label:"开始",render:tools},{id:"insert",label:"插入",render:()=>{mounts++;return tools();}}];
      const shell = a.mount(document.getElementById("host"),a.OfficeChrome,{kind:"document",target,tabs});
      await new Promise(yes=>setTimeout(yes,0));
      const initial = {panels:document.querySelectorAll('[role="tabpanel"]:not([hidden]) .ribbon-tool').length,hiddenTools:document.querySelectorAll('[role="tabpanel"][hidden] .ribbon-tool').length,mounts,subscriptions:listeners.size};
      a.flushSync(()=>document.querySelector<HTMLButtonElement>('[role="tab"][id$="tab-insert"]')!.click());
      snapshot=[{id:"bold",label:"加粗",enabled:false}];a.flushSync(()=>listeners.forEach(listener=>listener(snapshot)));
      const disabled = [...document.querySelectorAll<HTMLButtonElement>('[role="tabpanel"]:not([hidden]) button')].every(button=>button.disabled);
      const subscriptions=listeners.size;shell.unmount();return {initial,disabled,subscriptions,released:listeners.size};
    });
    expect(result).toEqual({initial:{panels:12,hiddenTools:0,mounts:0,subscriptions:1},disabled:true,subscriptions:1,released:0});
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("refreshes stable value getters and cleans up each dialog exactly once", async () => {
  const h = await createWorkbenchV3Browser({entry});
  try {
    const result = await h.page.evaluate(async () => {
      const a=(window as any).probe,host=document.getElementById("host")!;
      let options=["初始选项"],cleanups=0;
      const getter=()=>options,combo=a.mount(host,a.OfficeComboBox,{label:"选项",options:getter,commit:()=>{},openRequest:1});
      await new Promise(yes=>setTimeout(yes,0));
      options=["更新选项"];combo.update({value:""});
      const updated=host.textContent!.includes("更新选项")&&!host.textContent!.includes("初始选项");combo.unmount();
      let dialog:any;dialog=a.mount(host,a.OfficeDialog,{open:true,title:"清理",onCleanup:()=>cleanups++,onClose:()=>dialog.update({open:false})});
      a.flushSync(()=>host.querySelector<HTMLButtonElement>('button:not(.primary)')!.click());dialog.unmount();
      const closed=cleanups;
      const external=a.mount(host,a.OfficeDialog,{open:true,title:"卸载",onCleanup:()=>cleanups++,onClose:()=>{}});external.unmount();
      return {updated,closed,total:cleanups};
    });
    expect(result).toEqual({updated:true,closed:1,total:2});expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
