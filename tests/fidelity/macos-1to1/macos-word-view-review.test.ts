import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createMacosWordBrowser } from "./word-browser.js";
import { macosWordDocx, wordParagraph, wordRun } from "./word-showcase-fixture.js";
import { wordStoreData } from "../shared/word-browser-harness.mjs";

let browser: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { browser = await createMacosWordBrowser(); });
afterAll(async () => { await browser?.close(); });
async function source() {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-view-review", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(macosWordDocx(wordParagraph(wordRun("Source text ".repeat(35)))), store, { documentId: "mac-view-review" });
  return wordStoreData(store);
}

it("MAC-WORD-VIEW keeps an active native IME buffer during a draft viewport resize and commits it before rebuilding", async () => {
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.doffiWord.createWordKernelSession({ actorId: "view-ime", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await s.open();
    const errors: string[] = [], e = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session: s, mode: "edit", canvas: { fonts: w.wordFonts, background: false }, onError: (error: Error) => errors.push(error.message) });
    try {
      await e.ready; await e.setLayoutMode("draft"); await e.canvas.measureAll(); await e.idle();
      const chunkId = e.canvas.layout.chunkIds[0], paragraph = s.getChunk(chunkId).blocks.find((node: any) => node.textRange), before = paragraph.text, initialWidth = e.canvas.layout.view.draftWidthPx;
      e.selection.set({ chunkId, nodeId: paragraph.nodeId, offset: 0 }); e.input.restore();
      const span = e.canvas.stage.querySelector('[data-word-source-node="' + CSS.escape(paragraph.nodeId) + '"]'), original = span.closest("p"), text = document.createTreeWalker(span, NodeFilter.SHOW_TEXT).nextNode();
      if (!(text instanceof Text)) throw new Error("Missing current paragraph input text.");
      e.canvas.stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "" }));
      text.insertData(0, "合成");
      e.canvas.element.style.width = "500px";
      for (let index = 0; index < 8; index++) await new Promise(yes => requestAnimationFrame(yes));
      const held = { connected: original.isConnected, width: e.canvas.layout.view.draftWidthPx, composing: e.input.composing };
      e.canvas.stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "合成" }));
      await e.idle(); for (let index = 0; index < 8; index++) await new Promise(yes => requestAnimationFrame(yes)); await e.idle();
      const typed = s.getChunk(chunkId).nodes.get(paragraph.nodeId).text; await e.commands.undo(); await e.idle();
      return { held, initialWidth, finalWidth: e.canvas.layout.view.draftWidthPx, typed: typed === "合成" + before, undone: s.getChunk(chunkId).nodes.get(paragraph.nodeId).text === before, errors };
    } finally { await e.dispose(); await s.dispose(); }
  }, await source());
  expect(result.held.composing).toBe(true); expect(result.held.connected).toBe(true); expect(result.held.width).toBe(result.initialWidth);
  expect(result.finalWidth).toBeCloseTo(500, 0); expect(result.typed).toBe(true); expect(result.undone).toBe(true); expect(result.errors).toEqual([]);
}, 60000);

it("MAC-WORD-VIEW retains a source page-geometry update arriving while its preceding rebuild is measuring", async () => {
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.doffiWord.createWordKernelSession({ actorId: "view-geometry", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await s.open();
    const canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), s, { fonts: w.wordFonts, background: false });
    try {
      await canvas.ready; await canvas.measureAll();
      const chunkId = canvas.layout.chunkIds[0], section = s.getStyles().word.metadata.sections[0], setup = section.pageSetup ?? s.getStyles().word.metadata.pageSetup;
      let begin!: () => void, release!: () => void; const entered = new Promise<void>(yes => { begin = yes; }), barrier = new Promise<void>(yes => { release = yes; }), create = canvas.createMeasurePool;
      let intercepted = false;
      canvas.createMeasurePool = function () { const pool = create.call(this), request = pool.request; pool.request = async function (...args: unknown[]) { if (!intercepted) { intercepted = true; begin(); await barrier; } return request.apply(this, args); }; return pool; };
      await s.setWordSection(section.sectionId, { pageSetup: { ...setup, width: 600 } });
      const first = canvas.invalidateChunks([chunkId]); await entered;
      await s.setWordSection(section.sectionId, { pageSetup: { ...setup, width: 400 } });
      const second = canvas.invalidateChunks([chunkId]); release(); await Promise.all([first, second]);
      canvas.createMeasurePool = create; await canvas.invalidateChunks([chunkId]); await canvas.syncViewport();
      return { source: s.getStyles().word.metadata.sections[0].pageSetup.width, measured: canvas.layout.setupForChunk(chunkId).width, dom: canvas.stage.querySelector(".doffi-word-page").getBoundingClientRect().width };
    } finally { canvas.dispose(); await s.dispose(); }
  }, await source());
  expect(result.source).toBe(400); expect(result.measured).toBe(result.source); expect(Math.abs(result.dom - result.source * 4 / 3)).toBeLessThan(1 / 64);
}, 60000);

it("MAC-WORD-VIEW does not add physical keep-lines gaps between continuous draft bands", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-draft-keep", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const lines = (count: number): string => Array.from({ length: count }, (_, index) => (index ? "<w:r><w:br/></w:r>" : "") + wordRun("Line " + index)).join("");
  const exact = '<w:spacing w:line="480" w:lineRule="exact"/>';
  await importDocxToChunkedPackage(macosWordDocx(wordParagraph(lines(30), exact) + wordParagraph(lines(5), exact + "<w:keepLines/>")), store, { documentId: "mac-draft-keep" });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.doffiWord.createWordKernelSession({ actorId: "view-keep", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await s.open();
    const canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), s, { fonts: w.wordFonts, background: false });
    try {
      await canvas.ready; await canvas.setLayoutMode("draft"); await canvas.measureAll(); await canvas.syncViewport();
      const metrics = canvas.layout.getChunk(canvas.layout.chunkIds[0]).blocks, first = metrics[0], second = metrics[1];
      return { gap: second.relTopPx - first.relTopPx - first.heightPx, firstHeight: first.heightPx, secondHeight: second.heightPx };
    } finally { canvas.dispose(); await s.dispose(); }
  }, await wordStoreData(store));
  expect(result.firstHeight).toBeGreaterThan(900); expect(result.secondHeight).toBeGreaterThan(100); expect(result.gap).toBeCloseTo(0, 1);
}, 60000);

it("MAC-WORD-VIEW retries a superseded internal paint while public cancellation and current paint failures stay observable", async () => {
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.doffiWord.createWordKernelSession({ actorId: "view-paint", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await s.open();
    const errors: string[] = [], canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), s, { fonts: w.wordFonts, background: false, onError: (error: Error) => errors.push(error.message) });
    try {
      await canvas.ready; await canvas.measureAll(); await canvas.syncViewport();
      const chunkId = canvas.layout.chunkIds[0], paragraph = s.getChunk(chunkId).blocks.find((node: any) => node.textRange), pool = canvas.measurePool, painter = canvas.painter, page = painter.page;
      let begin!: () => void, intercepted = false, publicResult: Promise<string> | undefined;
      const entered = new Promise<void>(yes => { begin = yes; });
      pool.invalidate([chunkId]);
      painter.page = async function (...args: unknown[]) {
        if (!intercepted) { intercepted = true; const request = pool.request(chunkId, "viewport"); publicResult = request.then(() => "resolved", (error: { code: string }) => error.code); begin(); await request; }
        return page.apply(this, args);
      };
      for (const mounted of canvas.mounted.values()) mounted.signature = "force asynchronous paint";
      const painting = canvas.syncViewport(); await entered;
      await s.insertText(paragraph.nodeId, 0, "new source "); await canvas.invalidateChunks([chunkId]); await painting;
      const cancelled = await publicResult;
      painter.page = page; await canvas.measureAll(); await canvas.syncViewport();
      const updated = canvas.stage.textContent.includes("new source ");
      painter.page = async () => { throw new w.doffiWord.DocumentError("OperationCancelled", "current paint failure"); };
      for (const mounted of canvas.mounted.values()) mounted.signature = "force current failure";
      const currentFailure = await canvas.syncViewport().then(() => "swallowed", (error: Error) => error.message);
      painter.page = page;
      return { cancelled, updated, currentFailure, errors };
    } finally { canvas.dispose(); await s.dispose(); }
  }, await source());
  expect(result.cancelled).toBe("OperationCancelled"); expect(result.updated).toBe(true);
  expect(result.currentFailure).toBe("current paint failure"); expect(result.errors).toEqual([]);
}, 60000);

it("MAC-WORD-VIEW queues editor mode and formatting-mark changes behind an in-flight source refresh without cancelling the edit", async () => {
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string,any>, s=w.doffiWord.createWordKernelSession({actorId:"mode-queue",store:await w.wordStore(data),clientOptions:{inlineFallback:true}});await s.open();
    const errors:string[]=[],e=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session:s,mode:"edit",canvas:{fonts:w.wordFonts,background:false},onError:(error:Error)=>errors.push(error.message)});
    try {
      await e.ready;await e.canvas.measureAll();await e.idle();
      const id=e.canvas.layout.chunkIds[0],paragraph=s.getChunk(id).blocks.find((node:any)=>node.textRange),pool=e.canvas.measurePool,request=pool.request;
      let begin!:()=>void,release!:()=>void,intercepted=false;const entered=new Promise<void>(yes=>{begin=yes;}),barrier=new Promise<void>(yes=>{release=yes;});
      pool.request=async function(...args:unknown[]){if(!intercepted){intercepted=true;begin();await barrier;}return request.apply(this,args);};
      const editing=e.run(()=>s.insertText(paragraph.nodeId,0,"kept edit "));await entered;
      const direct=await e.canvas.setLayoutMode("draft").then(()=>"accepted",(error:{code:string})=>error.code),mode=e.setLayoutMode("draft"),marks=e.setShowFormattingMarks(true);
      release();await Promise.all([editing,mode,marks]);await e.idle();
      return{direct,draft:e.canvas.layout.draft,marks:e.canvas.showFormattingMarks,text:s.getChunk(id).nodes.get(paragraph.nodeId).text,errors};
    }finally{await e.dispose();await s.dispose();}
  },await source());
  expect(result.direct).toBe("InvalidOperation");expect(result.draft).toBe(true);expect(result.marks).toBe(true);expect(result.text.startsWith("kept edit ")).toBe(true);expect(result.errors).toEqual([]);
},60000);

it("MAC-WORD-VIEW preserves an IME buffer that starts while a layout rebuild is waiting for an older paint", async () => {
  const result=await browser.page.evaluate(async data=>{
    const w=window as unknown as Record<string,any>,s=w.doffiWord.createWordKernelSession({actorId:"ime-during-paint",store:await w.wordStore(data),clientOptions:{inlineFallback:true}});await s.open();
    const errors:string[]=[],e=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session:s,mode:"edit",canvas:{fonts:w.wordFonts,background:false},onError:(error:Error)=>errors.push(error.message)});
    try{
      await e.ready;await e.setLayoutMode("draft");await e.canvas.measureAll();await e.idle();
      const canvas=e.canvas,id=canvas.layout.chunkIds[0],paragraph=s.getChunk(id).blocks.find((node:any)=>node.textRange),painter=canvas.painter,paint=painter.page;
      let begin!:()=>void,release!:()=>void,intercepted=false;const entered=new Promise<void>(yes=>{begin=yes;}),barrier=new Promise<void>(yes=>{release=yes;});
      painter.page=async function(...args:unknown[]){if(!intercepted){intercepted=true;begin();await barrier;}return paint.apply(this,args);};
      for(const mounted of canvas.mounted.values())mounted.signature="paint barrier";
      const painting=canvas.syncViewport();await entered;const changing=e.setLayoutMode("pages");
      for(let i=0;i<2;i++)await new Promise(yes=>requestAnimationFrame(yes));
      e.selection.set({chunkId:id,nodeId:paragraph.nodeId,offset:0});canvas.stage.focus();e.input.restore();
      const span=canvas.stage.querySelector('[data-word-source-node="'+CSS.escape(paragraph.nodeId)+'"]'),original=span.closest("p"),text=document.createTreeWalker(span,NodeFilter.SHOW_TEXT).nextNode();if(!(text instanceof Text))throw new Error("Missing native IME text");
      canvas.stage.dispatchEvent(new CompositionEvent("compositionstart",{bubbles:true,data:""}));text.insertData(0,"合成");release();await painting;await changing;
      const connected=original.isConnected;canvas.stage.dispatchEvent(new CompositionEvent("compositionend",{bubbles:true,data:"合成"}));await e.idle();
      for(let i=0;i<4;i++)await new Promise(yes=>requestAnimationFrame(yes));await e.idle();
      return{connected,draft:canvas.layout.draft,typed:s.getChunk(id).nodes.get(paragraph.nodeId).text.startsWith("合成"),errors};
    }finally{await e.dispose();await s.dispose();}
  },await source());
  expect(result.connected).toBe(true);expect(result.draft).toBe(false);expect(result.typed).toBe(true);expect(result.errors).toEqual([]);
},60000);

it("MAC-WORD-VIEW rejects an over-budget auxiliary-story refresh before replacing pinned body or old story DOM",async()=>{
  const result=await browser.page.evaluate(async data=>{
    const w=window as unknown as Record<string,any>,s=w.doffiWord.createWordKernelSession({actorId:"story-budget",store:await w.wordStore(data),clientOptions:{inlineFallback:true}});await s.open();
    const canvas=w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"),s,{fonts:w.wordFonts,background:false});
    try{
      await canvas.ready;await canvas.measureAll();await canvas.syncViewport();
      const id=canvas.layout.chunkIds[0],paragraph=s.getChunk(id).blocks.find((node:any)=>node.textRange),page=canvas.stage.querySelector(".doffi-word-page"),body=page.querySelector(".doffi-word-body"),pin=canvas.pinBlock(id,paragraph.nodeId,0),root=canvas.element.shadowRoot;
      const filler=document.createElement("div"),count=7998-root.querySelectorAll("*").length-1;for(let i=0;i<count;i++)filler.append(document.createElement("i"));root.append(filler);
      const before=root.querySelectorAll("*").length;await s.insertWordStory(s.getStyles().word.metadata.sections[0].sectionId,"header","default","new header");
      const rejected=await canvas.syncViewport().then(()=>"accepted",(error:{code:string})=>error.code),after=root.querySelectorAll("*").length,unchanged=page.querySelector(".doffi-word-body")===body&&page.querySelectorAll(".sdk-page-story").length===0;
      filler.remove();await canvas.syncViewport();
      const mounted=[...canvas.mounted.values()] as any[],accounted=mounted.reduce((sum,entry)=>sum+entry.nodeCount,0)===canvas.mountedNodeCount&&mounted.every(entry=>entry.nodeCount===entry.page.element.querySelectorAll("*").length+1);
      canvas.unpin(pin);return{before,after,rejected,unchanged,accounted,header:page.textContent.includes("new header"),nodes:root.querySelectorAll("*").length};
    }finally{canvas.dispose();await s.dispose();}
  },await source());
  expect(result.before).toBe(7998);expect(result.after).toBe(result.before);expect(result.rejected).toBe("ResourceLimitExceeded");expect(result.unchanged).toBe(true);expect(result.accounted).toBe(true);expect(result.header).toBe(true);expect(result.nodes).toBeLessThan(8000);
},60000);

it("MAC-WORD-VIEW reflows visible and measured offscreen hidden text on both mark toggles without source, history or cold-read changes", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-hidden-view", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const hidden = (name: string): string => wordParagraph(wordRun(name + " ") + wordRun("Secret words ".repeat(60), "<w:vanish/>") + wordRun(" end"));
  const spacer = (name: string): string => wordParagraph(wordRun(name), '<w:spacing w:line="7200" w:lineRule="exact"/>');
  const body = Array.from({ length: 16 }, (_, index) => (index === 0 ? hidden("FIRST") : index === 9 ? hidden("OFFSCREEN") : spacer("Ordinary group " + index)) + spacer("Space after group " + index)).join("");
  await importDocxToChunkedPackage(macosWordDocx(body), store, { documentId: "mac-hidden-view", blocksPerChunk: 2 });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordStore(data), s = w.doffiWord.createWordKernelSession({ actorId: "hidden-view", store, clientOptions: { inlineFallback: true } }); await s.open();
    const errors: string[] = [], canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), s, { fonts: w.wordFonts, background: false, onError: (error: Error) => errors.push(error.message) });
    let phase = "initial viewport";
    try {
      await canvas.ready; await canvas.syncViewport();
      const firstId = canvas.layout.chunkIds[0], lateId = canvas.layout.chunkIds[9], lateNode = s.getStyles().word.chunks.find((chunk: any) => chunk.chunkId === lateId).topNodeIds[0];
      const firstNode = s.getChunk(firstId).blocks[0].nodeId;
      phase = "history seed"; await s.insertText({ chunkId: firstId, nodeId: firstNode }, 0, "history proof "); await s.undo(); await canvas.invalidateChunks([firstId]);
      phase = "visit then leave hidden paragraph"; await canvas.jumpToNode(lateNode, lateId); await canvas.jumpToNode(firstNode, firstId); for (let index = 0; index < 4; index++) { await new Promise(yes => requestAnimationFrame(yes)); await canvas.syncViewport(); } await canvas.measurePool.request(lateId, "background");
      const height = (chunkId: string, nodeId: string): number => canvas.layout.getChunk(chunkId).blocks.find((block: any) => block.blockId === nodeId).heightPx;
      const ids = [...s.loadedChunkIds], source = () => JSON.stringify({ styles: s.getStyles(), chunks: ids.map(id => [id, s.getChunk(id).blocks.map((node: any) => w.doffiWord.wordNodeHtml(node))]) }), before = source(), firstBefore = height(firstId, firstNode), lateBefore = height(lateId, lateNode);
      const offscreen = !canvas.stage.querySelector('[data-word-source-node="' + CSS.escape(lateNode) + '"]'), cold = !s.getChunk(canvas.layout.chunkIds[15]), discovered = [...canvas.measurePool.hiddenTextChunkIds].sort(), reads: string[] = [], writes: string[] = [], read = store.readChunk.bind(store), delta = store.writeChunkDelta.bind(store), styles = store.writeStyles.bind(store);
      store.readChunk = (id: string) => { reads.push(id); return read(id); }; store.writeChunkDelta = (...args: unknown[]) => { writes.push("delta"); return delta(...args); }; store.writeStyles = (...args: unknown[]) => { writes.push("styles"); return styles(...args); };
      const history = [s.canUndo, s.canRedo];
      phase = "show marks"; await canvas.setShowFormattingMarks(true);
      const offscreenInvalidatedOpen = !canvas.measurePool.get(lateId), firstOpen = height(firstId, firstNode), shown = getComputedStyle(canvas.stage.querySelector('[data-sdk-word-hidden="true"]')).display;
      phase = "offscreen shown measurement"; await canvas.measurePool.request(lateId, "background"); const lateOpen = height(lateId, lateNode);
      phase = "hide marks"; await canvas.setShowFormattingMarks(false);
      const offscreenInvalidatedClose = !canvas.measurePool.get(lateId), firstClosed = height(firstId, firstNode), toggleReads = [...reads], toggleWrites = [...writes], sameLoaded = JSON.stringify(s.loadedChunkIds) === JSON.stringify(ids), sameSource = source() === before, sameHistory = JSON.stringify([s.canUndo, s.canRedo]) === JSON.stringify(history);
      phase = "return offscreen"; await canvas.jumpToNode(lateNode, lateId);
      const lateClosed = height(lateId, lateNode), paragraph = canvas.stage.querySelector('[data-word-source-node="' + CSS.escape(lateNode) + '"]').closest("p"), hiddenNode = paragraph.querySelector('[data-sdk-word-hidden="true"]'), returnedHeight = paragraph.getBoundingClientRect().height, closed = getComputedStyle(hiddenNode).display;
      phase = "print while shown"; await canvas.setShowFormattingMarks(true);
      const print = await w.doffiWord.renderWordPrint(s, { fonts: w.wordFonts }), printHidden = print.pages.flatMap((page: HTMLElement) => [...page.querySelectorAll<HTMLElement>('[data-sdk-word-hidden="true"]')]).map((node: HTMLElement) => ({ display: getComputedStyle(node).display, width: node.getBoundingClientRect().width })); print.dispose();
      const redo = await s.redo(), restoredRedo = s.getChunk(firstId).nodes.get(firstNode).text.startsWith("history proof "); await s.undo();
      return { offscreen, cold, discovered, expected: [firstId, lateId].sort(), offscreenInvalidatedOpen, offscreenInvalidatedClose, firstBefore, firstOpen, firstClosed, lateBefore, lateOpen, lateClosed, returnedHeight, shown, closed, toggleReads, toggleWrites, sameLoaded, sameSource, sameHistory, printHidden, redo, restoredRedo, historySource: source() === before, errors };
    } catch (error) { throw new Error(phase + ": " + (error as Error).message); }
    finally { canvas.dispose(); await s.dispose(); }
  }, await wordStoreData(store));
  expect(result.offscreen).toBe(true); expect(result.cold).toBe(true); expect(result.discovered).toEqual(result.expected); expect(result.offscreenInvalidatedOpen).toBe(true); expect(result.offscreenInvalidatedClose).toBe(true);
  expect(result.firstOpen).toBeGreaterThan(result.firstBefore + 100); expect(result.lateOpen).toBeGreaterThan(result.lateBefore + 100); expect(result.firstClosed).toBeCloseTo(result.firstBefore, 4); expect(result.lateClosed).toBeCloseTo(result.lateBefore, 4); expect(result.returnedHeight).toBeCloseTo(result.lateBefore, 4);
  expect(result.shown).toBe("inline"); expect(result.closed).toBe("none"); expect(result.toggleReads).toEqual([]); expect(result.toggleWrites).toEqual([]); expect(result.sameLoaded).toBe(true); expect(result.sameSource).toBe(true); expect(result.sameHistory).toBe(true); expect(result.redo).toBe(true); expect(result.restoredRedo).toBe(true); expect(result.historySource).toBe(true); expect(result.printHidden).toEqual([{ display: "none", width: 0 }, { display: "none", width: 0 }]); expect(result.errors).toEqual([]);
}, 60000);

it("MAC-WORD-VIEW invalidates a live hidden-text unit before its derived hidden flag has been published", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-hidden-active", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(macosWordDocx(wordParagraph(wordRun("Visible ") + wordRun("Secret words ".repeat(60), "<w:vanish/>") + wordRun(" end"))), store, { documentId: "mac-hidden-active" });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, s = w.doffiWord.createWordKernelSession({ actorId: "hidden-active", store: await w.wordStore(data), clientOptions: { inlineFallback: true } }); await s.open();
    const errors: string[] = [], canvas = w.doffiWord.mountVirtualizedWordCanvas(document.getElementById("host"), s, { fonts: w.wordFonts, background: false, onError: (error: Error) => errors.push(error.message) });
    try {
      await canvas.ready; await canvas.measureAll(); await canvas.syncViewport();
      const id = canvas.layout.chunkIds[0], pool = canvas.measurePool, node = s.getChunk(id).blocks[0], before = w.doffiWord.wordNodeHtml(node), height = (): number => canvas.layout.getChunk(id).blocks[0].heightPx, closed = height(), scheduler = pool.scheduler, originalYield = scheduler.yield, budget = pool.sliceBudgetMs;
      let begin!: () => void, release!: () => void, intercepted = false;
      const entered = new Promise<void>(yes => { begin = yes; }), barrier = new Promise<void>(yes => { release = yes; });
      scheduler.yield = async function () { if (!intercepted && pool.element.querySelector('[data-sdk-word-hidden="true"]')) { intercepted = true; begin(); await barrier; } return originalYield.call(this); }; pool.sliceBudgetMs = .000001;
      pool.clearStyleCaches([id]); pool.invalidate([id]);
      const prior = pool.request(id, "viewport").then(() => "resolved", (error: { code: string }) => error.code); await entered;
      const activeDiscovered = pool.hiddenTextChunkIds.includes(id), unpublished = !pool.get(id) && !pool.progress.get(id)?.hasHiddenText, toggle = canvas.setShowFormattingMarks(true); release(); await toggle; const cancelled = await prior;
      scheduler.yield = originalYield; pool.sliceBudgetMs = budget;
      for (let index = 0; index < 4; index++) { await new Promise(yes => requestAnimationFrame(yes)); await canvas.syncViewport(); }
      const shown = height(), marked = getComputedStyle(canvas.stage.querySelector('[data-sdk-word-hidden="true"]')).display; await canvas.setShowFormattingMarks(false);
      return { activeDiscovered, unpublished, cancelled, closed, shown, closedAgain: height(), marked, source: w.doffiWord.wordNodeHtml(s.getChunk(id).nodes.get(node.nodeId)) === before, history: [s.canUndo, s.canRedo], errors };
    } finally { canvas.dispose(); await s.dispose(); }
  }, await wordStoreData(store));
  expect(result.activeDiscovered).toBe(true); expect(result.unpublished).toBe(true); expect(result.cancelled).toBe("OperationCancelled"); expect(result.shown).toBeGreaterThan(result.closed + 100); expect(result.closedAgain).toBeCloseTo(result.closed, 4); expect(result.marked).toBe("inline"); expect(result.source).toBe(true); expect(result.history).toEqual([false, false]); expect(result.errors).toEqual([]);
}, 60000);

it.each(["readonly", "edit"])("measures repeating stories with run typography and per-page fields in %s", async mode => {
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const header = wordParagraph(wordRun("月度报告", '<w:sz w:val="16"/>'), '<w:jc w:val="right"/>');
  const footer = wordParagraph('<w:fldSimple w:instr="PAGE">' + wordRun("9") + '</w:fldSimple>', '<w:jc w:val="center"/>');
  const docx = macosWordDocx(wordParagraph(wordRun("First")) + wordParagraph(wordRun("Second"), "<w:pageBreakBefore/>"), {
    section: '<w:headerReference w:type="default" r:id="part2"/><w:footerReference w:type="default" r:id="part3"/>',
    additions: {
      "word/header.xml": '<w:hdr ' + ns + '>' + header + '</w:hdr>',
      "word/footer.xml": '<w:ftr ' + ns + '>' + footer + '</w:ftr>',
    },
  });
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "stories", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(docx, store, { documentId: "stories" });
  const result = await browser.page.evaluate(async ({ data, mode }) => {
    const w = window as unknown as Record<string, any>;
    const s = w.doffiWord.createWordKernelSession({ actorId: "reader", store: await w.wordStore(data), clientOptions: { inlineFallback: true } });
    await s.open();
    const e = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session: s, mode, canvas: { fonts: w.wordFonts, background: false } });
    try {
      await e.ready; await e.canvas.measureAll(); await e.idle();
      return Array.from(e.canvas.stage.querySelectorAll(".doffi-word-page") as NodeListOf<HTMLElement>, page => {
        const top = page.querySelector<HTMLElement>(".sdk-page-story[data-office-story=header] p")!;
        const bottom = page.querySelector<HTMLElement>(".sdk-page-story[data-office-story=footer] p")!;
        return [top.textContent, getComputedStyle(top).textAlign, top.style.minHeight, bottom.textContent, getComputedStyle(bottom).textAlign];
      });
    } finally { await e.dispose(); await s.dispose(); }
  }, { data: await wordStoreData(store), mode });
  expect(result).toEqual(["1", "2"].map(page => ["月度报告", "right", "0px", page, "center"]));
});

it.each(["readonly","edit"])("aligns only hanging CJK sentence endings to the measure in %s", async mode => {
  // A non-integral number of ideographs fits the line. Vary the indent
  // independently of the font so neither a page width nor a phrase is special.
  const text = "山川河流".repeat(8);
  const body = [0,80,160].flatMap(indent=>["。","！",""].map(mark=>
    wordParagraph(wordRun(text + mark, '<w:lang w:eastAsia="zh-CN"/>'),
      '<w:ind w:right="'+(1226+indent)+'"/><w:overflowPunct w:val="1"/><w:jc w:val="left"/>'))).join("");
  const store = new InMemoryChunkStore({ formatVersion:2,documentId:"hang",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{} });
  await importDocxToChunkedPackage(macosWordDocx(body),store,{documentId:"hang"});
  const result = await browser.page.evaluate(async ({data,mode})=>{
    const w=window as any,s=w.doffiWord.createWordKernelSession({actorId:"reader",store:await w.wordStore(data),clientOptions:{inlineFallback:true}});
    await s.open();
    const e=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session:s,mode,canvas:{fonts:w.wordFonts,background:false}});
    try {
      await e.ready;await e.canvas.measureAll();await e.idle();
      return Array.from(e.canvas.stage.querySelectorAll(".doffi-word-body p") as NodeListOf<HTMLElement>,p=>{
        const hanging=p.querySelector<HTMLElement>(".sdk-word-punctuation");
        return {aligned:getComputedStyle(p).textAlignLast==="justify", mark:hanging?.style.inlineSize==="0px",
          gap:hanging?Math.abs(hanging.getBoundingClientRect().left-p.getBoundingClientRect().right):null};
      });
    } finally { await e.dispose();await s.dispose(); }
  },{data:await wordStoreData(store),mode});
  expect(result.some(r=>r.mark)).toBe(true);
  expect(result.some(r=>!r.mark)).toBe(true);
  for(const r of result) {
    expect(r.aligned).toBe(r.mark);
    if(r.mark) expect(r.gap).toBeLessThan(1);
  }
});

it.each(["readonly", "edit"])("uses authored directory metrics, adjacent list styles and a single merged fill in %s", async mode => {
  const spacing = '<w:spacing w:line="312" w:lineRule="auto" w:before="0" w:after="0"/>';
  const entries = [16, 19, 21].map(size => wordParagraph(
    '<w:r><w:rPr><w:sz w:val="' + size + '"/></w:rPr><w:t>附录</w:t><w:tab/><w:t>17</w:t></w:r>',
    '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="5500"/></w:tabs>' + spacing,
  )).join("");
  const numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>' +
    '<w:spacing w:before="0" w:after="180" w:line="240" w:lineRule="auto"/><w:contextualSpacing/>';
  const list = ["编制", "校核", "批准"].map((label, index) => wordParagraph(wordRun(label),
    numbered + (index === 2 ? '<w:rPr><w:b w:val="0"/><w:sz w:val="24"/></w:rPr>' : ""))).join("");
  const rows = ["245769", "D9DBDE", "FFFFFF"].map((color, i) =>
    '<w:tr><w:trPr><w:trHeight w:val="580"/></w:trPr><w:tc><w:tcPr>' +
    (i ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') +
    '<w:shd w:val="clear" w:fill="' + color + '"/></w:tcPr>' + wordParagraph(i ? "" : wordRun("阶段")) +
    '</w:tc><w:tc>' + wordParagraph(wordRun(String(i + 1))) + '</w:tc></w:tr>').join("");
  const table = '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>' +
    '<w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid>' + rows + '</w:tbl>';
  const numbering = '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:abstractNum w:abstractNumId="2"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num></w:numbering>';
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "metrics", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(macosWordDocx(entries + list + table, { additions: { "word/numbering.xml": numbering } }), store, { documentId: "metrics" });
  const result = await browser.page.evaluate(async ({ data, mode }) => {
    const w = window as any, s = w.doffiWord.createWordKernelSession({ actorId: "metrics", store: await w.wordStore(data), clientOptions: { inlineFallback: true } });
    await s.open();
    const e = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session: s, mode, canvas: { fonts: w.wordFonts, background: false, macPointScale: true } });
    try {
      await e.ready; await e.canvas.measureAll(); await e.idle();
      const root = e.canvas.stage as HTMLElement;
      const paragraphs = [...root.querySelectorAll<HTMLElement>(".doffi-word-body p")].filter(p => !p.closest("td,th"));
      const tops = paragraphs.filter(p => p.hasAttribute("data-word-numbering")).map(p => p.getBoundingClientRect().top);
      const leaders = paragraphs.slice(0, 3).map(p => {
        const tab = p.querySelector<HTMLElement>("[data-word-tab]")!;
        const range = document.createRange();
        range.selectNodeContents(tab);
        const baseline = range.getBoundingClientRect().bottom;
        const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        let page = walker.nextNode();
        while (page && page.textContent !== "17") page = walker.nextNode();
        if (!page) throw new Error("Missing page number after leader");
        range.selectNodeContents(page);
        return { offset: baseline - range.getBoundingClientRect().bottom, overflow: p.scrollWidth - p.clientWidth,
          glyphs: tab.textContent, page: range.toString() };
      });
      const heights = paragraphs.slice(0, 3).map(p => {
        const runs = [...p.querySelectorAll<HTMLElement>("[data-word-run],[data-word-script]")];
        return [p.getBoundingClientRect().height, Math.max(...runs.map(run => parseFloat(getComputedStyle(run).lineHeight))) * .75];
      });
      const segments = [...root.querySelectorAll<HTMLElement>("td[rowspan] > .sdk-word-continuation-segment")];
      return { tops, heights, leaders, base: getComputedStyle(segments[0]!.parentElement!).backgroundColor,
        fills: segments.map(el => getComputedStyle(el).backgroundColor) };
    } finally { await e.dispose(); await s.dispose(); }
  }, { data: await wordStoreData(store), mode });
  expect(result.heights).toHaveLength(3);
  for (const leader of result.leaders) {
    expect(leader.page).toBe("17");
    expect(leader.glyphs).toMatch(/^\.+$/);
    expect(leader.offset).toBeCloseTo(0, 1);
    expect(leader.overflow).toBe(0);
  }
  for (const [actual, run] of result.heights) expect(actual).toBeCloseTo(run!, 0);
  expect(result.tops).toHaveLength(3);
  const [a, b, c] = result.tops;
  expect(c! - b!).toBeCloseTo(b! - a!, 0);
  expect(result.base).toBe("rgb(36, 87, 105)");
  expect(result.fills).toEqual(Array(3).fill("rgb(36, 87, 105)"));
});
