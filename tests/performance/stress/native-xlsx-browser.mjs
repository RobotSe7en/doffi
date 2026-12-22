import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { existsSync, mkdirSync, writeFileSync } from "node:fs";
import { preview } from "vite";
import { chromium } from "@playwright/test";
import { resolveLocalBrowserOptions } from "../../../scripts/playwright.mjs";
import { largeWorkbook } from "./large-xlsx.mjs";

const cache = ".cache/stage4-8/";
mkdirSync(cache,{recursive:true});
const path = cache+"native-500000.xlsx", saved = cache+"native-browser-"+process.pid+".xlsx";
if (!existsSync(path)) writeFileSync(path,largeWorkbook());
const server = await preview({root:"apps/playground",configFile:false,preview:{host:"127.0.0.1",port:0,open:false}});
const browser = await chromium.launch({headless:true,...resolveLocalBrowserOptions()});
const cdp = await browser.newBrowserCDPSession();
let peak = 0, samples = 0, sampling = false;
const failures = [], workerUrls = [];
async function sample() {
  if (sampling) return;
  sampling=true;
  try {
    const {processInfo} = await cdp.send("SystemInfo.getProcessInfo");
    const ids = processInfo.map(info=>info.id).filter(id=>id>0);
    const {stdout} = await promisify(execFile)("ps",["-o","rss=","-p",ids.join(",")]);
    const rss = stdout.trim().split(/\s+/).reduce((sum,amount)=>sum+Number(amount)*1024,0);
    peak=Math.max(peak,rss);samples++;
  } finally {sampling=false;}
}
const timer = setInterval(()=>void sample().catch(e=>failures.push(e.message)),200);
const page = await browser.newPage({viewport:{width:1500,height:900}});
page.setDefaultTimeout(90_000);
page.on("pageerror",e=>failures.push(e.message));
page.on("worker",worker=>workerUrls.push(worker.url()));
const field = name=>page.getByRole("textbox",{name,exact:true});
async function ready() {
  await page.waitForFunction(()=>document.activeElement?.matches("[data-doffi-workbook]") && document.querySelector('[aria-label="公式栏"]')?.disabled === false);
}
async function select(address) {
  await field("名称框").fill(address);
  await field("名称框").press("Enter");
  await ready();
  await page.waitForFunction(s=>document.querySelector('[data-doffi-workbench="workbook"] footer')?.textContent.includes("选区 "+s),address);
}
async function open(file) {
  const start = performance.now();
  await page.locator('input[type="file"]').first().setInputFiles(file);
  await page.waitForFunction(()=>document.querySelector('[role="alert"]') || document.querySelector('[aria-label="公式栏"]')?.disabled===false);
  if (await page.getByRole("alert").count()) throw new Error(await page.getByRole("alert").first().innerText());
  return performance.now()-start;
}
try {
  await page.goto(server.resolvedUrls.local[0]);
  await page.evaluate(()=>{
    const samples = window.ticks = [];
    let previous=performance.now();
    const tick=now=>{samples.push(now-previous);previous=now;requestAnimationFrame(tick);};
    requestAnimationFrame(tick);
  });
  const openMs = await open(path);
  console.log({openMs,workerUrls});
  await select("T500000");
  assert.equal(await field("公式栏").inputValue(),"500019");
  await field("公式栏").fill("浏览器末行");
  await field("公式栏").press("Enter");
  await ready();
  const before=performance.now();
  const wait = page.waitForEvent("download");
  await page.getByRole("button",{name:"下载 XLSX",exact:true}).click();
  await (await wait).saveAs(saved);
  const saveMs=performance.now()-before;
  await page.getByRole("button",{name:"返回首页",exact:true}).click();
  const reopenMs=await open(saved);
  await select("T500000");
  assert.equal(await field("公式栏").inputValue(),"浏览器末行");
  await select("T5000");
  assert.equal(await field("公式栏").inputValue(),"=A5000+1");
  const metrics=await page.evaluate(()=>{
    const times=window.ticks.slice().sort((a,b)=>a-b), root=document.querySelector("[data-doffi-workbook-editor]");
    return {frames:times.length,p95:times[Math.floor(times.length*.95)],longest:times[times.length-1],nodes:root.querySelectorAll("*").length,canvases:root.querySelectorAll("canvas").length,cells:root.querySelectorAll('[role="gridcell"],td').length};
  });
  console.log(JSON.stringify({browser:browser.version(),openMs,saveMs,reopenMs,workerUrls,rssSumPeak:peak,samples,metrics,failures}));
  assert.ok(peak>0 && samples>0);
  assert.ok(workerUrls.filter(url=>url.includes("xlsx-codec-worker")).length>=3);
  assert.deepEqual(failures,[]);
  assert.ok(metrics.nodes<100 && metrics.cells===0 && metrics.canvases===2);
} catch (error) {
  console.error({failures,workerUrls,alert:await page.getByRole("alert").allTextContents()});
  throw error;
} finally {
  clearInterval(timer);
  await browser.close();
  await server.close();
}
