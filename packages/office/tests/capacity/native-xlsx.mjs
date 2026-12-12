import assert from "node:assert/strict";
import { Worker, parentPort, workerData } from "node:worker_threads";
import { readFileSync, writeFileSync, existsSync, mkdirSync } from "node:fs";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, createWorkbookSessionWorkerServer } from "@doffi/core";
import { importXlsxInWorker, exportXlsxInWorker, startXlsxCodecWorker } from "../../dist/index.js";
import { largeWorkbook } from "./large-xlsx.mjs";

const workers = {}, rows = Number(process.argv[2] ?? 500_000);
function endpoint(port, name) {
  const listeners = new Map();
  return {
    postMessage(message, transfers) { port.postMessage(message, transfers); },
    addEventListener(_, listener) {
      const handle = data => {
        if (data.measurement) { workers[name] = data.measurement; return; }
        listener({data});
      };
      listeners.set(listener, handle);
      port.on("message", handle);
    },
    removeEventListener(_, listener) { port.off("message",listeners.get(listener)); },
    terminate() { void port.terminate(); }
  };
}
if (parentPort) {
  let peak = 0, samples = 0;
  function sample() {
    const {heapUsed, external, arrayBuffers, rss} = process.memoryUsage();
    samples++;
    if (heapUsed + external > peak) {
      peak = heapUsed + external;
      parentPort.postMessage({measurement: {peak,heapUsed,external,arrayBuffers,rss,samplesAtPeak:samples}});
    }
  }
  setInterval(sample,5);
  const target = endpoint(parentPort);
  const send = target.postMessage;
  target.postMessage = (message, transfers) => {
    if (message.kind === "complete" || message.kind === "response" || message.kind === "failure") sample();
    send(message,transfers);
  };
  if (workerData === "edit" || workerData === "verify") createWorkbookSessionWorkerServer(target);
  else startXlsxCodecWorker(target);
  sample();
} else {
  mkdirSync(".cache/stage4-8",{recursive:true});
  const path = ".cache/stage4-8/native-"+rows+".xlsx";
  const input = existsSync(path) ? new Uint8Array(readFileSync(path)) : largeWorkbook(rows);
  if (!existsSync(path)) writeFileSync(path,input);
  console.log({rows, inputBytes:input.byteLength});
  const create = name => endpoint(new Worker(new URL(import.meta.url), {workerData:name}),name);
  const times = {}, inputBytes = input.length;
  let rss = 0, last = performance.now(), maxGap = 0, total = 0, reads = 0;
  const ticker = setInterval(() => {
    const now = performance.now();
    rss = Math.max(rss,process.memoryUsage.rss());
    maxGap = Math.max(maxGap,now-last);
    last = now;
    total++;
  },5);
  const start = performance.now();
  try {
    const store = new InMemoryWorkbookChunkStore();
    const imported = await importXlsxInWorker(create("import"),input,store,{documentId:"workbook-v3"});
    times.import = performance.now()-start;
    console.log({import:times.import, measurements:workers, cells:imported.cells});
    assert.equal(imported.cells, rows*20);
    assert.equal(imported.formulas, 5_000);
    assert.equal(imported.chunkIds.length,Math.ceil(rows/256));
    const open = async (source,actorId) => {
      const s = createWorkbookKernelSession({store:source,actorId,clientOptions:{createWorker:()=>create(actorId)}});
      await s.open({sheetId:"sheet-1",row:0,column:0,rows:32,columns:20});
      return s;
    };
    const editor = await open(store,"edit");
    times.toFirstEditable = performance.now()-start;
    assert.equal((await editor.getCell("sheet-1",rows-1,19)).value,rows+19);
    let t = performance.now();
    await editor.setCell("sheet-1",rows-1,19,{value:"末行 🧮"});
    times.edit = performance.now()-t;
    await editor.setCell("sheet-1",0,0,{value:400});
    assert.equal((await editor.getCell("sheet-1",0,19)).value,401);
    await editor.flush();
    await editor.dispose();
    const read = store.readChunk.bind(store);
    store.readChunk = id => {reads++; return read(id);};
    t = performance.now();
    const saved = await exportXlsxInWorker(create("save"),store);
    times.save = performance.now()-t;
    console.log({save:times.save, measurements:workers, bytes:saved.bytes.length, report:saved.report,reads});
    const outputBytes = saved.bytes.length;
    t = performance.now();
    const next = new InMemoryWorkbookChunkStore();
    const reopened = await importXlsxInWorker(create("reopen"),saved.bytes,next,{documentId:"workbook-v3"});
    assert.equal(reopened.cells,rows*20);
    assert.equal(reopened.formulas,5_000);
    const verified = await open(next,"verify");
    times.strictReopen = performance.now()-t;
    for (const [row,col,value] of [[0,0,400],[0,19,401],[4999,19,5001],[255,7,263],[256,7,264],[rows-2,19,rows+18],[rows-1,19,"末行 🧮"]]) {
      assert.equal((await verified.getCell("sheet-1",row,col)).value,value);
    }
    assert.equal((await verified.getCell("sheet-1",0,19)).formula,"=A1+1");
    if (process.argv[3] === "concurrent") {
      try {
        let inputPeak = 0;
        const range={sheetId:"sheet-1",from:{row:0,column:0},to:{row:rows-1,column:18}};
        const progress = async (label, command) => {
          let finished=false, spins=0, longestViewport=0, longestInput=0, slowestCycle=0, operationMs=0;
          const start=performance.now();
          const task=command().then(value=>({value}), error=>({error})).finally(()=>{operationMs=performance.now()-start; finished=true;});
          while (!finished) {
            const cursor=performance.now(),row=(spins*12121)%(rows-26);
            const view=await verified.projectViewport({sheetId:"sheet-1",row,column:0,rows:25,columns:20});
            assert.ok(view.frame.byteLength>0);
            const seen=performance.now();
            longestViewport=Math.max(longestViewport,seen-cursor);
            const value = label+"-"+spins;
            await verified.setCell("sheet-1",rows-1,19,{value});
            longestInput=Math.max(longestInput,performance.now()-seen);
            assert.equal((await verified.getCell("sheet-1",rows-1,19)).value,value);
            slowestCycle=Math.max(slowestCycle,performance.now()-cursor);
            if (!finished) spins++;
            await new Promise(done=>setTimeout(done,16));
          }
          const result=await task;
          times[label] = operationMs;
          console.log({label,spins,longestViewport,longestInput,slowestCycle,operationMs,elapsed:performance.now()-start,peak:workers.verify.peak,resident:verified.loadedChunkIds.length});
          if ("error" in result) throw result.error;
          inputPeak=Math.max(inputPeak,longestInput);
          assert.ok(spins>0);
          return result.value;
        };
        await progress("filter",()=>verified.filterRows("sheet-1",0,{operator:"gt",value:25}));
        await verified.clearFilter("sheet-1");
        const query = {text:String(rows+18),wholeCell:true};
        const found = await progress("find",()=>verified.findCells(range,query));
        assert.deepEqual([...found.coordinates],[rows-1,18]);
        assert.equal(await progress("replace",()=>verified.replaceAll(range,query,"-135")),1);
        assert.equal((await verified.getCell("sheet-1",rows-1,18)).value,-135);
        await progress("sort",()=>verified.sortRange(range,[{column:0,descending:true},{column:1}]));
        assert.equal((await verified.getCell("sheet-1",0,0)).value,rows);
        assert.equal((await verified.getCell("sheet-1",0,19)).value,rows+1);
        assert.equal((await verified.getCell("sheet-1",0,18)).value,-135);
        await verified.flush();
        assert.ok(inputPeak < 50,"unrelated foreground input reached "+inputPeak+"ms");
        assert.ok(times.filter < 300,"filter reached "+times.filter+"ms");
        assert.ok(times.sort < 300,"multikey sort reached "+times.sort+"ms");
      } finally { await verified.dispose(); }
    } else await verified.dispose();
    const result = {rows,cells:reopened.cells,formulas:reopened.formulas,tiles:reopened.chunkIds.length,inputBytes,outputBytes,reads,times,workers,processRss:rss,hostMaxGap:maxGap,hostSamples:total};
    console.log(JSON.stringify(result));
    assert.equal(Object.keys(workers).length,5);
    assert.ok(reads < 10, "localized export must not fetch all source tiles");
    for (const [key,sample] of Object.entries(workers)) assert.ok(sample.peak<350_000_000,key+" Worker memory");
  } finally { clearInterval(ticker); }
}
