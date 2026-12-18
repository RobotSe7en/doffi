import assert from "node:assert/strict";
import { Worker, parentPort, workerData } from "node:worker_threads";
import { readFileSync, writeFileSync, existsSync, mkdirSync } from "node:fs";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, createWorkbookSessionWorkerServer } from "@doffi/core";
import { importXlsxInWorker, exportXlsxInWorker, startXlsxCodecWorker } from "../../../packages/office/dist/index.js";
import { largeWorkbook, complexWorkbook, permutation } from "./large-xlsx.mjs";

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
} else await run();

async function run() {
  const complex = process.argv[3] === "complex";
  const dir = complex ? ".cache/stage4-8-audit-fixes" : ".cache/stage4-8";
  mkdirSync(dir,{recursive:true});
  const baseline = dir + "/baseline/complex-" + rows + ".xlsx";
  const path = complex ? existsSync(baseline) ? baseline : dir + "/complex-" + rows + ".xlsx" : dir + "/native-" + rows + ".xlsx";
  const input = existsSync(path) ? new Uint8Array(readFileSync(path)) : complex ? complexWorkbook(rows) : largeWorkbook(rows);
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
    if (complex) {
      await exerciseComplex({store, open, create, times, inputBytes, host: () => ({rss, hostMaxGap: maxGap})});
      return;
    }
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

// node tests/performance/stress/native-xlsx.mjs 500000 complex
async function exerciseComplex({store, open, create, times, inputBytes, host}) {
  assert.equal(rows, 500_000);
  let reads = 0;
  const sheetId="sheet-1", ids=permutation(rows), per=rows/1000;
  const read=store.readChunk.bind(store);
  store.readChunk=(...args)=>{reads++; return read(...args);};
  const metrics={};
  async function measure(label,fn){
    const prior=reads, begin=performance.now();
    try {return await fn()} finally {
      times[label]=performance.now()-begin;
      metrics[label]={ms:times[label],reads:reads-prior};
      console.log(JSON.stringify({label,...metrics[label],...host(),workers}));
    }
  }
  const editor=await measure("open",()=>open(store,"edit"));
  let sorted = false;
  const view=async row=>{
    const v=await editor.projectViewport({sheetId,row,column:0,rows:32,columns:20});
    assert.ok(v.frame.byteLength>0);
    if (sorted) {
      const data = new DataView(v.frame.buffer, v.frame.byteOffset, v.frame.byteLength);
      for (let i=0;i<32;i++) {
        const expected = Math.floor((row+i)/per) + 1000*((row+i)%per);
        assert.equal(data.getFloat64(32 + 24*(20*i+1) + 8,true),expected);
      }
    }
  };
  const check=async (s,r)=>{
    const first=Math.floor(r/per),id=first+1000*(r%per);
    const get=async c=>(await s.getCell(sheetId,r,c));
    assert.equal((await get(0)).value,first);
    assert.equal((await get(1)).value,id);
    assert.equal((await get(2)).value,"地区"+(id%32));
    assert.equal((await get(3)).styleId,1);
    if(r<5000) assert.equal((await get(19)).value,first+1);
  };
  try {
    const range={sheetId,from:{row:0,column:0},to:{row:rows-1,column:18}};
    let finished=false;
    const task=measure("sort",()=>editor.sortRange(range,[{column:0},{column:1}])).finally(()=>{finished=true});
    let spins=0, latency=[];
    const write=performance.now();
    await editor.setCell(sheetId,rows-1,19,{value:"并发编辑"});
    times.input=performance.now()-write;
    while(!finished){
      const t=performance.now();
      await view((spins++*12121)%(rows-32));
      latency.push(performance.now()-t);
      await new Promise(done=>setTimeout(done,16));
    }
    await task;
    sorted = true;
    assert.ok(spins > 0);
    metrics.sort.foreground = {spins, slowestViewport:Math.max(...latency), input:times.input};
    await measure("first",()=>view(0));
    const sequence=async (label,positions)=>{
      const samples=[];
      await measure(label,async()=>{for (const r of positions) {
        const t=performance.now();await view(r);samples.push(performance.now()-t);
      }});
      metrics[label].samples=samples;
    };
    await sequence("scroll",Array.from({length:64},(_,i)=>(i+1)*32));
    await sequence("jump",Array.from({length:32},(_,i)=>ids[i]%(rows-32)));
    await measure("coldFirst",()=>view(220000));
    await sequence("coldScroll",Array.from({length:64},(_,i)=>220000+(i+1)*32));
    await check(editor,0);await check(editor,per+23);
    await measure("undo",()=>editor.undo());
    assert.equal((await editor.getCell(sheetId,0,1)).value,ids[0]);
    await measure("redo",()=>editor.redo());
    await check(editor,0);
    await measure("flush",()=>editor.flush());
  } finally {await editor.dispose()}
  const saved=await measure("export",()=>exportXlsxInWorker(create("save"),store));
  const outputBytes=saved.bytes.length;
  const next=new InMemoryWorkbookChunkStore();
  const reopened=await measure("reopen",()=>importXlsxInWorker(create("reopen"),saved.bytes,next,{documentId:"workbook-v3"}));
  assert.equal(reopened.cells,rows*20);assert.equal(reopened.formulas,5000);
  const verified=await open(next,"verify");
  try {
    for(const r of [0,1,255,256,per+23,4999,rows-1]) await check(verified,r);
    assert.equal((await verified.getCell(sheetId,rows-1,19)).value,"并发编辑");
    assert.equal((await verified.getCell(sheetId,0,19)).formula,"=A1+1");
  } finally {await verified.dispose()}
  console.log(JSON.stringify({rows,inputBytes,outputBytes,times,metrics,reads,workers,...host()}));
  assert.equal(Object.keys(workers).length,5);
  assert.ok(metrics.coldFirst.reads <= 33, "one base plus at most 32 source rows");
  assert.ok(metrics.jump.reads <= 32 * 34, "random viewport overfetch");
  assert.ok(metrics.export.reads <= 2 * Math.ceil(rows/256) + 10, "each tile once as source and once as destination");
  assert.ok(times.input < 50, "foreground input reached " + times.input + "ms");
  for (const [name, sample] of Object.entries(workers)) assert.ok(sample.peak < 350_000_000, name + " Worker memory");
}
