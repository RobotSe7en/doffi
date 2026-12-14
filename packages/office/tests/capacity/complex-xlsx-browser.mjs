// Run from the workspace root after build:packages and
// node packages/office/tests/capacity/native-xlsx.mjs 500000 complex.
// Pass the original baseline XLSX as argv[2] for a byte-identical comparison.
// Both codec and session Workers run through their public browser entry points.
import assert from "node:assert/strict";
import { existsSync } from "node:fs";
import { mkdir, writeFile, access } from "node:fs/promises";
import { resolve } from "node:path";
import { chromium } from "@playwright/test";
import { build, preview } from "vite";
import { resolveLocalBrowserExecutable } from "../../../../scripts/playwright.mjs";

const cache = resolve(".cache/stage4-8-audit-fixes");
const root = resolve(cache, "canvas-" + process.pid);
const baseline = resolve(cache, "baseline/complex-500000.xlsx");
const file = resolve(process.argv[2] ?? (existsSync(baseline) ? baseline : resolve(cache, "complex-500000.xlsx")));
await access(file);
await mkdir(root, {recursive:true});
await writeFile(root + "/index.html", '<!doctype html><meta charset="utf-8"><div id="host" style="width:1100px;height:720px"></div><script type="module" src="./main.js"></script>');
await writeFile(root + "/codec.js", 'import {startXlsxCodecWorker} from "@doffi/office"; startXlsxCodecWorker(self);');
await writeFile(root + "/main.js", `
import {InMemoryWorkbookChunkStore, createWorkbookKernelSession} from "@doffi/core";
import {importXlsxInWorker} from "@doffi/office";
import {mountWorkbookV3Editor} from "@doffi/editor";
window.api = {InMemoryWorkbookChunkStore, createWorkbookKernelSession, mountWorkbookV3Editor,
  decode: (bytes, store) => importXlsxInWorker(new Worker(new URL("./codec.js", import.meta.url), {type:"module"}),
    bytes, store, {documentId:"workbook-v3"})};
`);
await build({root, configFile:false, logLevel:"error", build:{target:"es2019"}});
const server = await preview({root, configFile:false, preview:{host:"127.0.0.1",port:0,open:false}});
let browser;
try {
  browser = await chromium.launch({headless:true, executablePath:resolveLocalBrowserExecutable()});
  const page = await browser.newPage({viewport:{width:1280,height:900}});
  const errors = [], workers = [];
  page.on("pageerror", e => errors.push(e.message));
  page.on("worker", worker => workers.push(worker.url()));
  await page.route("**/input.xlsx", route => route.fulfill({path:file}));
  await page.goto(server.resolvedUrls.local[0]);
  const report = await page.evaluate(async () => {
    const {InMemoryWorkbookChunkStore, createWorkbookKernelSession, mountWorkbookV3Editor, decode} = window.api;
    const bytes = new Uint8Array(await (await fetch("/input.xlsx")).arrayBuffer());
    const start = performance.now(), store = new InMemoryWorkbookChunkStore();
    const {cells, formulas} = await decode(bytes, store);
    const imported = performance.now();
    const session = createWorkbookKernelSession({actorId:"human",store});
    const read = store.readChunk.bind(store);
    let reads = 0;
    store.readChunk = id => { reads++; return read(id); };
    const sheetId = "sheet-1", paints = [], errors = [], intervals = [], metrics = {};
    let editor, raf, previous;
    const sample = t => {
      if (previous !== undefined) intervals.push(t - previous);
      previous = t;
      raf = requestAnimationFrame(sample);
    };
    const measure = async (name, work) => {
      const t = performance.now(), before = reads, count = paints.length;
      await work();
      metrics[name] = {ms:performance.now() - t, reads:reads - before, frames:paints.length - count};
    };
    try {
      await session.open();
      editor = mountWorkbookV3Editor(document.getElementById("host"), session, {
        onFrame: frame => paints.push(frame.durationMs), onError: error => errors.push(String(error))
      });
      await editor.ready;
      const surface = editor.surface;
      await surface.settled();
      const go = async row => { await surface.scrollToCell(row, 0, "start"); await surface.settled(); };
      const range = {sheetId,from:{row:0,column:0},to:{row:499999,column:18}};
      paints.length = 0;
      raf = requestAnimationFrame(sample);
      const sorting = measure("sort", () => session.sortRange(range,[{column:0},{column:1}]));
      await measure("foreground", async () => {
        await session.setCell(sheetId, 499999, 19, {value:"并发编辑"});
        surface.invalidate();
        await surface.settled();
      });
      await sorting;
      await measure("first", async () => { surface.invalidate(); await surface.settled(); });
      await measure("cold", () => go(220000));
      await measure("scroll", async () => {
        for (let i=0; i<120; i++) {
          await new Promise(requestAnimationFrame);
          surface.scroller.scrollBy(0, 192);
          await surface.settled();
        }
      });
      let seed = 0x5eed1234, row;
      await measure("jump", async () => {
        for (let i=0; i<32; i++) {
          seed = (Math.imul(seed,1664525) + 1013904223) >>> 0;
          row = seed % 499950;
          await go(row);
          if (!surface.cellRect(row, 0)) throw new Error("Missing sorted destination row " + row);
        }
      });
      const first = Math.floor(row/500), id = first + 1000*(row%500);
      if ((await session.getCell(sheetId,row,0)).value !== first || (await session.getCell(sheetId,row,1)).value !== id)
        throw new Error("The sorted tile did not retain both keys");
      await measure("edit", async () => {
        await session.setCell(sheetId,row,0,{value:-1});
        surface.invalidate();
        await surface.settled();
      });
      if ((await session.getCell(sheetId,row,0)).value !== -1 || (await session.getCell(sheetId,499999,19)).value !== "并发编辑")
        throw new Error("Lost a foreground edit");
      intervals.sort((a,b) => a-b);
      return {cells, formulas, importMs:imported-start, metrics, reads, frames:intervals.length,
        p95:intervals[Math.floor(intervals.length*.95)], longest:intervals.at(-1), paints, errors};
    } finally {
      cancelAnimationFrame(raf);
      await editor?.dispose();
      await session.dispose();
    }
  });
  console.log(JSON.stringify({browser:browser.version(), ...report, workers, pageErrors:errors}));
  assert.deepEqual([...errors,...report.errors], []);
  assert.equal(report.cells, 10_000_000);
  assert.equal(report.formulas, 5000);
  assert.equal(workers.length, 2);
  assert.ok(report.metrics.scroll.frames >= 120 && report.metrics.jump.frames >= 32);
  assert.ok(report.paints.every(ms => ms < 16), "Canvas paint reached " + Math.max(...report.paints) + "ms");
  assert.ok(report.metrics.foreground.ms < 50 && report.metrics.edit.ms < 50, "Edit and redraw exceeded 50ms");
  assert.ok(report.frames >= 120 && report.p95 < 25, "rAF p95 reached " + report.p95 + "ms");
} finally {
  await browser?.close();
  await server.close();
}
