import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-v3-harness.js";

const entry: string = reactWorkbenchTestHelpers + `
import {OfficeChrome} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeChrome.tsx")};
import {OfficeDialog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeDialog.tsx")};
import {OfficeComboBox} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeComboBox.tsx")};
import {RibbonTool,WorkbenchCommandContext} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/RibbonPrimitives.tsx")};
import {memo,useContext} from "react";
const CommandProbe=memo(({report})=>{report(useContext(WorkbenchCommandContext));return null;});
window.probe={OfficeChrome,OfficeDialog,OfficeComboBox,RibbonTool,CommandProbe,createElement,flushSync,mount:mountReactWorkbench};`;

it("mounts only the active ribbon and shares one command subscription with its tools", async () => {
  const h = await createWorkbenchV3Browser({entry});
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as any).probe, listeners = new Set<(commands: any[]) => void>();
      let snapshot = [{id:"bold",label:"加粗",enabled:true}], mounts = 0, reads = 0;
      const target = {commands:()=>{reads++;return snapshot;},executeCommand:async()=>{},subscribeCommands:(listener: (commands:any[])=>void)=>{listeners.add(listener);listener(snapshot);return()=>listeners.delete(listener);}};
      const tools = () => Array.from({length:12},(_,i)=>a.createElement(a.RibbonTool,{key:i,target,commandId:"bold"}));
      const tabs = [{id:"home",label:"开始",render:tools},{id:"insert",label:"插入",render:()=>{mounts++;return tools();}}];
      const shell = a.mount(document.getElementById("host"),a.OfficeChrome,{kind:"document",target,tabs});
      await new Promise(yes=>setTimeout(yes,0));
      const initial = {panels:document.querySelectorAll('[role="tabpanel"]:not([hidden]) .ribbon-tool').length,hiddenTools:document.querySelectorAll('[role="tabpanel"][hidden] .ribbon-tool').length,mounts,subscriptions:listeners.size,reads};
      a.flushSync(()=>document.querySelector<HTMLButtonElement>('[role="tab"][id$="tab-insert"]')!.click());
      snapshot=[{id:"bold",label:"加粗",enabled:false}];a.flushSync(()=>listeners.forEach(listener=>listener(snapshot)));
      const disabled = [...document.querySelectorAll<HTMLButtonElement>('[role="tabpanel"]:not([hidden]) button')].every(button=>button.disabled);
      const subscriptions=listeners.size;shell.unmount();return {initial,disabled,subscriptions,reads,released:listeners.size};
    });
    expect(result).toEqual({initial:{panels:12,hiddenTools:0,mounts:0,subscriptions:1,reads:1},disabled:true,subscriptions:1,reads:1,released:0});
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("keeps command context stable across chrome state changes and updates it for new commands or targets", async () => {
  const h = await createWorkbenchV3Browser({entry});
  try {
    const result = await h.page.evaluate(async () => {
      const a=(window as any).probe,seen:any[]=[],listeners=new Set<(commands:any[])=>void>();
      const commands=[{id:"bold",label:"加粗",enabled:true}],target={commands:()=>commands,executeCommand:async()=>{},subscribeCommands:(listener:(commands:any[])=>void)=>{listeners.add(listener);listener(commands);return()=>listeners.delete(listener);}};
      const status=a.createElement(a.CommandProbe,{report:(value:any)=>seen.push(value)});
      const shell=a.mount(document.getElementById("host"),a.OfficeChrome,{kind:"document",target,tabs:[{id:"home",label:"开始",render:()=>null}],status});
      await new Promise(yes=>setTimeout(yes,0));
      const initial=seen.length;
      for(let i=0;i<2;i++)a.flushSync(()=>document.querySelector<HTMLButtonElement>('.wb-file-menu')!.click());
      a.flushSync(()=>document.dispatchEvent(new KeyboardEvent("keydown",{key:"Alt",bubbles:true})));
      a.flushSync(()=>document.dispatchEvent(new KeyboardEvent("keyup",{key:"Alt",bubbles:true})));
      const local=seen.length;
      const next=[{...commands[0],enabled:false}];a.flushSync(()=>listeners.forEach(listener=>listener(next)));
      const updated=seen.length===initial+1&&seen.at(-1).commands===next;
      const other={...target,commands:()=>next,subscribeCommands:(listener:(commands:any[])=>void)=>{listeners.add(listener);listener(next);return()=>listeners.delete(listener);}};
      shell.update({target:other});
      const replaced=seen.at(-1).target===other&&seen.at(-1).commands===next;
      shell.unmount();return {initial,local,updated,replaced,released:listeners.size};
    });
    expect(result).toEqual({initial:1,local:1,updated:true,replaced:true,released:0});expect(h.errors).toEqual([]);
  } finally {await h.close();}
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
