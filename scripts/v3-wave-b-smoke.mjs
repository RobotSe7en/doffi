import { createServer } from "vite";
import { chromium } from "@playwright/test";
import { networkInterfaces } from "node:os";
import { resolve } from "node:path";
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { readDocumentZip } from "../packages/office/dist/document-zip.js";
const root=process.cwd(),cache=resolve(root,".cache/v3-wave-b"),address=Object.values(networkInterfaces()).flat().find(value=>value?.family==="IPv4"&&!value.internal&&/^(?:192\.168\.|10\.|172\.(?:1[6-9]|2\d|3[01])\.)/.test(value.address))?.address;
if(!address)throw new Error("A LAN IPv4 interface is required to verify !isSecureContext.");
await mkdir(cache,{recursive:true});
const server=await createServer({root:resolve(root,"apps/playground"),configFile:resolve(root,"apps/playground/vite.config.ts"),logLevel:"error",server:{host:"0.0.0.0",port:0}});
let browser;const result={passed:false,origin:"",secureContext:undefined,routes:[],workers:[],errors:[]};
const assert=(value,message)=>{if(!value)throw new Error(message);};
try{
 await server.listen();const port=server.httpServer.address().port,origin=`http://${address}:${port}`;result.origin=origin;
 const localChrome="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",executablePath=process.env.DOFFI_BROWSER_EXECUTABLE??process.env.DOFFI_CHROMIUM_EXECUTABLE??(existsSync(localChrome)?localChrome:undefined);
 browser=await chromium.launch({headless:true,...(executablePath?{executablePath}:{}),args:["--no-proxy-server"]});
 const page=await browser.newPage({viewport:{width:1440,height:1000}});page.setDefaultTimeout(30000);page.on("pageerror",error=>result.errors.push(error.stack??error.message));
 await page.addInitScript(()=>{const Native=window.Worker;window.__waveBWorkers=[];window.Worker=class extends Native{constructor(url,options){super(url,options);window.__waveBWorkers.push({url:String(url),type:options?.type??"classic"});}};});
 await page.goto(origin);await page.getByRole("link",{name:"试用 Word v3",exact:true}).waitFor();result.secureContext=await page.evaluate(()=>isSecureContext);assert(result.secureContext===false,"LAN HTTP must be an insecure context.");result.v1Default=true;
 for(const [kind,flag,fixture,selector,extension]of[["Word","word-v3","docx/08-comments-revisions.docx","[data-word-v3-canvas]","docx"],["Workbook","workbook-v3","xlsx/02-styles-dates.xlsx","[data-workbook-v3-editor]","xlsx"],["Presentation","presentation-v3","pptx/01-rich-text.pptx",".presentation-v3-stage","pptx"]]){
  await page.goto(origin+"/?"+flag+"=1");const edit=page.getByRole("button",{name:"切换编辑",exact:true});await edit.waitFor();await page.waitForFunction(()=>!document.querySelector('header button')?.disabled);await page.locator(selector).waitFor();
  await page.getByLabel(`${kind} v3 打开 ${extension.toUpperCase()}`,{exact:true}).setInputFiles(resolve(root,"examples",fixture));await page.waitForFunction(()=>!document.querySelector('header button')?.disabled);
  await edit.click();await page.evaluate(selector=>{const root=document.querySelector(selector);window.__waveBSurface=root;window.__waveBPage=root.shadowRoot?.querySelector('.word-v3-page,.presentation-v3-slide')??root.querySelector('canvas');},selector);
  await page.getByRole("button",{name:"切换查看",exact:true}).click();await edit.click();const same=await page.evaluate(selector=>{const root=document.querySelector(selector);return window.__waveBSurface===root&&window.__waveBPage===(root.shadowRoot?.querySelector('.word-v3-page,.presentation-v3-slide')??root.querySelector('canvas'));},selector);assert(same,kind+" mode switch rebuilt its surface.");
  if(kind==="Workbook"){
   const canvas=page.locator('[data-workbook-v3-editor] canvas').last(),box=await canvas.boundingBox();await page.mouse.dblclick(box.x+60,box.y+34);const input=page.getByRole("textbox",{name:"编辑单元格",exact:true});await input.waitFor();await input.fill("Wave B 中文𠀀");await input.press("Enter");await input.waitFor({state:"detached"});
   result.workers.push(...await page.evaluate(()=>window.__waveBWorkers));const counts=await page.evaluate(()=>{const root=document.querySelector('[data-workbook-v3-editor]');return{nodes:root.querySelectorAll('*').length,canvases:root.querySelectorAll('canvas').length,cells:root.querySelectorAll('[data-row][data-column],td,th').length};});assert(counts.nodes<100&&counts.canvases===2&&counts.cells===0,"Workbook created cell DOM or extra canvases.");
  }
  if(kind==="Presentation"){const notes=page.getByRole("textbox",{name:"演讲者备注",exact:true});await notes.fill("Wave B 演讲者备注");await notes.blur();}
  const downloading=page.waitForEvent("download");await page.getByRole("button",{name:"下载 "+extension.toUpperCase(),exact:true}).click();const download=await downloading,path=await download.path(),bytes=new Uint8Array(await readFile(path)),files=readDocumentZip(bytes);assert(files.has("[Content_Types].xml"),"Native save is not an OPC package.");
  if(kind==="Word"){const pending=page.waitForEvent("popup");await page.getByRole("button",{name:"打印预览",exact:true}).click();const popup=await pending;await popup.locator('[data-print-pages]').waitFor();const pages=Number(await popup.locator('[data-print-pages]').getAttribute('data-print-pages'));assert(pages>0,"Word print preview is empty.");await popup.close();result.wordPrintPages=pages;}
  result.routes.push({kind,opened:true,sameCanvas:same,downloadBytes:bytes.length});await page.getByRole("link",{name:"返回默认工作台",exact:true}).click();await page.getByRole("link",{name:"试用 Word v3",exact:true}).waitFor();
 }
 assert(result.workers.some(worker=>worker.type==="classic"&&/workbook-worker/.test(worker.url)),"A classic static Workbook Worker was not observed.");assert(result.errors.length===0,result.errors.join("\n"));result.browser=browser.version();result.passed=true;
}finally{await browser?.close();await server.close();await writeFile(resolve(cache,"smoke.json"),JSON.stringify(result,null,2)+"\n");console.log(JSON.stringify(result,null,2));}
