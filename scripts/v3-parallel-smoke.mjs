import { createServer } from 'vite';
import { chromium } from '@playwright/test';
import { resolve } from 'node:path';
import { writeFile } from 'node:fs/promises';
// Serial real-browser acceptance for public entry wiring and a classic static Worker.
const root=process.cwd();
const server=await createServer({root:resolve(root,'apps/playground'),configFile:resolve(root,'apps/playground/vite.config.ts'),logLevel:'error',server:{host:'127.0.0.1',port:0}});
let browser;
try {
 await server.listen(); const url=server.resolvedUrls.local[0];
 browser=await chromium.launch({headless:true,executablePath:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
 const page=await browser.newPage({viewport:{width:1280,height:900}}),errors=[];
 page.on('pageerror',e=>errors.push(e.stack??e.message));
 await page.goto(url); await page.getByRole('link',{name:'试用 Word v3'}).waitFor();
 await page.getByRole('link',{name:'试用 Word v3'}).click();
 await page.locator('.word-v3-page').waitFor(); await page.getByRole('button',{name:'切换编辑',exact:true}).waitFor({state:'visible'});
 await page.getByRole('button',{name:'切换编辑',exact:true}).click();
 const same=await page.evaluate(()=>{window.__pageNode=document.querySelector('[data-word-v3-canvas]').shadowRoot.querySelector('.word-v3-page');return !!window.__pageNode;});
 await page.getByRole('button',{name:'切换查看',exact:true}).click(); await page.getByRole('button',{name:'切换编辑',exact:true}).click();
 const preserved=await page.evaluate(()=>window.__pageNode===document.querySelector('[data-word-v3-canvas]').shadowRoot.querySelector('.word-v3-page'));
 if(!same||!preserved)throw new Error('Playground mode change replaced the page.');
 const worker=await page.evaluate(async root=>{
  const core=await import('/@fs/'+root+'/packages/core/src/workbook-v3/index.ts');
  const id='s.t0.0',shared={dateSystem:'1900',sheets:[{sheetId:'s',name:'Sheet1',rowCount:4,columnCount:2,tileIds:[id]}],strings:[''],styles:[null]},engine=new core.ColumnarWorkbookStore(shared);
  engine.setCell('s',0,0,{value:4});engine.setCell('s',0,1,{value:null,formula:'=A1+1'});
  const store=new core.InMemoryWorkbookChunkStore({formatVersion:2,documentId:'browser-smoke',kind:'workbook',outline:[],chunkIndex:{[id]:{snapshotPath:'chunks/'+id+'.snap.bin'}},assetIndex:{},versionVector:{}});
  await store.writeStyles({colors:{},fonts:{},styles:{},numbering:{},workbook:{format:'doffi-workbook-chunks',version:1,data:{...shared,strings:engine.strings.snapshot()}}},'');
  await store.commitChunkSnapshot(id,core.encodeWorkbookTile(engine.tiles.get(id)),0);
  const session=core.createWorkbookKernelSession({actorId:'browser',store,clientOptions:{workerUrl:'/@fs/'+root+'/packages/core/dist/workbook-v3/workbook-worker.js'}});
  try {await session.open();await session.setCell('s',0,0,{value:9});const formula=await session.getCell('s',0,1),projection=await session.projectViewport({sheetId:'s',row:0,column:0,rows:2,columns:2});return {formula:formula.value,bytes:projection.frame.byteLength,sameBuffer:projection.transferables[0]===projection.frame.buffer};}
  finally {await session.dispose();}
 },root);
 if(worker.formula!==10||worker.bytes<128||!worker.sameBuffer)throw new Error('Static browser Workbook Worker failed: '+JSON.stringify(worker));
 await page.getByRole('link',{name:'返回默认工作台'}).click();await page.getByRole('link',{name:'试用 Word v3'}).waitFor();
 if(errors.length)throw new Error(errors.join('\n'));
 const result={passed:true,chromium:await browser.version(),v1Default:true,v3Entry:true,modePreserved:preserved,v1Fallback:true,staticWorkbookWorker:worker,errors};
 await writeFile(resolve(root,'.cache/v3-integration/smoke.json'),JSON.stringify(result,null,2)+'\n');console.log(JSON.stringify(result,null,2));
}finally{await browser?.close();await server.close();}
