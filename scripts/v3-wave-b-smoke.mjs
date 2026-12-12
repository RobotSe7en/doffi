import { resolveLocalBrowserExecutable } from "./playwright.mjs";
import { createServer } from "vite";
import { chromium } from "@playwright/test";
import { networkInterfaces } from "node:os";
import { resolve } from "node:path";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { readDocumentZip } from "../packages/office/dist/document-zip.js";
const root=process.cwd(),cache=resolve(root,".cache/v3-wave-b"),address=process.env.DOFFI_LAN_HOST?.trim()||Object.values(networkInterfaces()).flat().find(value=>value?.family==="IPv4"&&!value.internal&&/^(?:192\.168\.|10\.|172\.(?:1[6-9]|2\d|3[01])\.)/.test(value.address))?.address;
const fallback=!address||address==="doffi.lan",host=address||"doffi.lan";
await mkdir(cache,{recursive:true});
const server=await createServer({root:resolve(root,"apps/playground"),configFile:resolve(root,"apps/playground/vite.config.ts"),logLevel:"error",server:{host:fallback?"127.0.0.1":"0.0.0.0",allowedHosts:[host],port:0}});
let browser;const result={passed:false,origin:"",secureContext:undefined,routes:[],workers:[],errors:[]};
const assert=(value,message)=>{if(!value)throw new Error(message);};
async function ready(page){await page.waitForFunction(()=>document.querySelector('header button[aria-label="返回首页"]')?.disabled===false);}
async function mode(page,kind,editing){
 const next=editing?"edit":"readonly";if(await page.locator('.doffi-wb-root').getAttribute('data-mode')===next)return;
 if(kind!=="Word")await page.getByRole("button",{name:"文件菜单",exact:true}).click();
 await page.getByRole(kind==="Word"?"button":"menuitem",{name:editing?"切换编辑":"切换查看",exact:true}).click();
 await page.waitForFunction(mode=>document.querySelector('.doffi-wb-root')?.dataset.mode===mode,next);
}
try{
 await server.listen();const port=server.httpServer.address().port,origin=`http://${host}:${port}`;result.origin=origin;
 const executablePath=resolveLocalBrowserExecutable();
 browser=await chromium.launch({headless:true,...(executablePath?{executablePath}:{}),args:["--no-proxy-server",...(fallback?["--host-resolver-rules=MAP doffi.lan 127.0.0.1"]:[])]});
 const page=await browser.newPage({viewport:{width:1440,height:1000}});page.setDefaultTimeout(30000);page.on("pageerror",error=>result.errors.push(error.stack??error.message));
 await page.addInitScript(()=>{const Native=window.Worker;window.__waveBWorkers=[];window.Worker=class extends Native{constructor(url,options){super(url,options);window.__waveBWorkers.push({url:String(url),type:options?.type??"classic"});}};});
 await page.goto(origin);await page.getByRole("button",{name:"新建 Word",exact:true}).waitFor();result.secureContext=await page.evaluate(()=>isSecureContext);assert(result.secureContext===false,"LAN HTTP must be an insecure context.");result.defaultV3=true;
 for(const [kind,label,fixture,selector,extension]of[["Word","Word","docx/08-comments-revisions.docx","[data-word-v3-canvas]","docx"],["Workbook","Excel","xlsx/02-styles-dates.xlsx","[data-workbook-v3-editor]","xlsx"],["Presentation","PPT","pptx/01-rich-text.pptx",".presentation-v3-stage","pptx"]]){
  if(kind==="Workbook")await page.getByRole("link",{name:"试用 Workbook v3",exact:true}).click();else await page.getByRole("button",{name:"新建 "+label,exact:true}).click();await ready(page);await page.locator(selector).waitFor();
  const filename=fixture.split('/').pop();await page.getByLabel(`${kind} v3 打开 ${extension.toUpperCase()}`,{exact:true}).setInputFiles(resolve(root,"examples",fixture));await page.waitForFunction(name=>document.querySelector('header h1')?.textContent===name,filename);await ready(page);
  await mode(page,kind,true);await page.evaluate(selector=>{const root=document.querySelector(selector);window.__waveBSurface=root;window.__waveBPage=root.shadowRoot?.querySelector('.word-v3-page,.presentation-v3-slide')??root.querySelector('canvas');},selector);
  await mode(page,kind,false);await mode(page,kind,true);const same=await page.evaluate(selector=>{const root=document.querySelector(selector);return window.__waveBSurface===root&&window.__waveBPage===(root.shadowRoot?.querySelector('.word-v3-page,.presentation-v3-slide')??root.querySelector('canvas'));},selector);assert(same,kind+" mode switch rebuilt its surface.");
  if(kind==="Word"){
   await page.locator('[data-word-v3-canvas]').evaluate(root=>{const stage=root.shadowRoot.querySelector('[contenteditable="true"]'),span=stage.querySelector('[data-word-source-node]');stage.focus();const range=document.createRange();range.selectNodeContents(span);range.collapse(true);const selection=root.shadowRoot.getSelection?.()??document.getSelection();selection.removeAllRanges();selection.addRange(range);});
   await page.keyboard.type("Wave C ");
   await page.waitForFunction(()=>document.querySelector('[data-word-v3-canvas]').shadowRoot.textContent.includes("Wave C "));
  }
  if(kind==="Workbook"){
   const canvas=page.locator('[data-workbook-v3-editor] canvas').last(),box=await canvas.boundingBox();await page.mouse.dblclick(box.x+60,box.y+34);const input=page.getByRole("textbox",{name:"编辑单元格",exact:true});await input.waitFor();await input.fill("Wave C 中文𠀀");await input.press("Enter");await input.waitFor({state:"detached"});
   result.workers.push(...await page.evaluate(()=>window.__waveBWorkers));const counts=await page.evaluate(()=>{const root=document.querySelector('[data-workbook-v3-editor]');return{nodes:root.querySelectorAll('*').length,canvases:root.querySelectorAll('canvas').length,cells:root.querySelectorAll('[data-row][data-column],td,th').length};});assert(counts.nodes<100&&counts.canvases===2&&counts.cells===0,"Workbook created cell DOM or extra canvases.");
  }
  if(kind==="Presentation"){const notes=page.getByRole("textbox",{name:"演讲者备注",exact:true});if(!await notes.isVisible()){await page.getByRole("tablist",{name:"功能区",exact:true}).getByRole("tab",{name:"视图",exact:true}).click();await page.getByRole("button",{name:"备注",exact:true}).click();}await notes.fill("Wave C 演讲者备注");await notes.blur();}
  const downloading=page.waitForEvent("download");await page.getByRole("button",{name:"下载 "+extension.toUpperCase(),exact:true}).click();const download=await downloading,path=await download.path(),bytes=new Uint8Array(await readFile(path)),files=readDocumentZip(bytes);assert(files.has("[Content_Types].xml"),"Native save is not an OPC package.");
  if(kind==="Word"){const pending=page.waitForEvent("popup");await page.getByRole("button",{name:"打印预览",exact:true}).click();const popup=await pending;await popup.locator('[data-print-pages]').waitFor();const pages=Number(await popup.locator('[data-print-pages]').getAttribute('data-print-pages'));assert(pages>0,"Word print preview is empty.");await popup.close();result.wordPrintPages=pages;}
  result.routes.push({kind,opened:true,sameCanvas:same,downloadBytes:bytes.length});await page.getByRole("button",{name:"返回首页",exact:true}).click();await page.getByRole("button",{name:"新建 Word",exact:true}).waitFor();
 }
 assert(result.workers.some(worker=>worker.type==="classic"&&/workbook-worker/.test(worker.url)),"A classic static Workbook Worker was not observed.");assert(result.errors.length===0,result.errors.join("\n"));result.browser=browser.version();result.passed=true;
}finally{await browser?.close();await server.close();await writeFile(resolve(cache,"smoke.json"),JSON.stringify(result,null,2)+"\n");console.log(JSON.stringify(result,null,2));}
