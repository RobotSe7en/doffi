import { expect, it } from "vitest";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
import { createWordV3EditorBrowser, syntheticWordV3EditorStore } from "../../performance/stress/word-editor-benchmark.mjs";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";

it("keeps paragraph tabs local and never pins an unmounted logical selection endpoint after a native DOCX edit", async () => {
  const store=new InMemoryChunkStore({formatVersion:2,documentId:"local-tabs",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
  await importDocxToChunkedPackage(completeDocxV3Fixture({headings:40,pages:40,revisions:0,tableRows:0,preface:true}),store,{documentId:"local-tabs",blocksPerChunk:5});
  const harness=await createWordV3EditorBrowser();
  try {
    const result=await harness.page.evaluate(async data=>{
      const w=window as unknown as Record<string,any>,session=w.wordV3.createWordKernelSession({actorId:"tabs",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});await session.open();
      const editor=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts}});await editor.ready;await editor.canvas.measureAll();
      const canvas=editor.canvas,first=session.readOutline()[0],last=session.readOutline().at(-1);await canvas.jumpToNode(first.nodeId,first.chunkId);await editor.idle();
      const clear=canvas.measurePool.clearStyleCaches.bind(canvas.measurePool);let globalClears=0;
      canvas.measurePool.clearStyleCaches=()=>{globalClears++;return clear();};
      await session.insertText(first.nodeId,0,"\t");await editor.idle();
      await session.setParagraphTabStops(first.nodeId,{defaultInterval:36,stops:[{position:72,alignment:"left",leader:"none"}]});await editor.idle();
      const tabClears=globalClears,host=document.createElement("div");host.style.cssText="width:1000px;height:700px";document.body.append(host);
      const fresh=w.wordV3.mountVirtualizedWordCanvas(host,session,{background:false,fonts:w.wordV3Fonts});await fresh.ready;await fresh.measureAll();await canvas.measureAll();
      const geometry=(c:any)=>c.layout.chunkIds.map((id:string)=>{const r=c.measurePool.get(id);return [r.metrics,r.fragments];});
      const normalize=(value:any)=>JSON.stringify(value,(_key,item)=>typeof item==="number"?Math.round(item*1e6)/1e6:item);
      const editEqual=normalize(geometry(canvas))===normalize(geometry(fresh));editor.setMode("readonly");await editor.idle();const previewEqual=normalize(geometry(canvas))===normalize(geometry(fresh));editor.setMode("edit");fresh.dispose();host.remove();
      await canvas.jumpToNode(first.nodeId,first.chunkId);await editor.idle();
      editor.selection.set({...first,offset:0});editor.input.restore();canvas.stage.focus();await new Promise(yes=>requestAnimationFrame(yes));
      const pin=canvas.pinBlock.bind(canvas),calls:string[]=[];canvas.pinBlock=(chunkId:string,...args:any[])=>{calls.push(chunkId);return pin(chunkId,...args);};
      const unmounted=!canvas.stage.querySelector('[data-word-source-node="'+last.nodeId+'"]');editor.selection.set({...first,offset:0},{...last,offset:0});
      await session.insertText(first.nodeId,0,"前");await editor.idle();
      const pinnedColdEndpoint=calls.includes(last.chunkId),focus=editor.selection.range.focus.nodeId===last.nodeId;
      await editor.dispose();await session.dispose();return {tabClears,editEqual,previewEqual,unmounted,pinnedColdEndpoint,focus};
    },await wordStoreData(store));
    expect(result).toEqual({tabClears:0,editEqual:true,previewEqual:true,unmounted:true,pinnedColdEndpoint:false,focus:true});
  } finally {await harness.close();}
},30000);

it("reuses only a converged unchanged suffix and matches fresh preview/edit layout, including new heading CSS", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "layout", store, clientOptions: { inlineFallback: true } });
      await session.open(); const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } });
      await editor.ready; await editor.canvas.measureAll();
      await editor.commands.insertTable("p0", 2, 2); await editor.idle();
      const pool = editor.canvas.measurePool, old = pool.get("s0.c0"), tail = old.fragments.find((f: any) => f.blockId !== "p0");
      await session.insertText("p0", 0, "新"); await editor.idle();
      const reused = pool.get("s0.c0").fragments.includes(tail);
      const diffs: unknown[] = [];
      const difference = (a: any, b: any, path = ""): unknown => { if (JSON.stringify(a) === JSON.stringify(b)) return undefined; if (!a || !b || typeof a !== "object" || typeof b !== "object") return { path, a, b }; for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) { const d = difference(a[key], b[key], path + "/" + key); if (d) return d; } return undefined; };
      const compareFresh = async () => {
        const host = document.createElement("div"); host.style.cssText = "width:1000px;height:700px"; document.body.append(host);
        const fresh = w.wordV3.mountVirtualizedWordCanvas(host, session, { background: false, fonts: w.wordV3Fonts }); await fresh.ready; await fresh.measureAll(); await editor.canvas.measureAll();
        const geometry = (canvas: any) => canvas.layout.chunkIds.map((id: string) => { const r = canvas.measurePool.get(id); return [id, r.metrics, r.fragments]; });
        // CSS geometry is compared to one millionth of a pixel; all source data remains exact.
        const normalize = (value: unknown) => JSON.parse(JSON.stringify(value, (_key, item: unknown) => typeof item === "number" ? Math.round(item * 1e6) / 1e6 : item));
        const a = normalize(geometry(editor.canvas)), b = normalize(geometry(fresh)), equal = JSON.stringify(a) === JSON.stringify(b); diffs.push(difference(a, b)); fresh.dispose(); host.remove(); return equal;
      };
      const shortEqual = await compareFresh(), beforeWrap = pool.get("s0.c0").fragments.find((f: any) => f.blockId !== "p0");
      await session.insertText("p0", 0, "长文中文 ".repeat(500)); await editor.idle();
      const wrappingRemeasured = !pool.get("s0.c0").fragments.includes(beforeWrap), wrapEqual = await compareFresh();
      await editor.commands.heading("p2", 3); await editor.canvas.jumpToNode("p2"); await editor.idle();
      const heading = editor.canvas.stage.querySelector('[data-node-id="p2"]') as HTMLElement;
      const size = getComputedStyle(heading).fontSize, themeCount = editor.canvas.element.shadowRoot.querySelectorAll("[data-sdk-source-styles]").length;
      editor.setMode("readonly"); await editor.idle(); const readonlySize = getComputedStyle(editor.canvas.stage.querySelector('[data-node-id="p2"]')).fontSize;
      const headingEqual = await compareFresh(); await editor.dispose(); await session.dispose();
      return { reused, shortEqual, wrappingRemeasured, wrapEqual, size, readonlySize, themeCount, headingEqual, diffs };
    }, await wordStoreData(await syntheticWordV3EditorStore(32)));
    console.log(JSON.stringify(result));
    expect(result).toEqual({ reused: true, shortEqual: true, wrappingRemeasured: true, wrapEqual: true, size: "18.6667px", readonlySize: "18.6667px", themeCount: 1, headingEqual: true, diffs: [undefined, undefined, undefined] });
  } finally { await harness.close(); }
}, 20000);

it("keeps an ordered sweep's existing nearby job alive when the viewport evicts it", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "sweep", store, clientOptions: { inlineFallback: true } });
      await session.open(); const host = document.getElementById("host")!, index = new w.wordV3.WordLayoutIndex(session.getStyles().word), pool = new w.wordV3.OffscreenMeasurePool(host, session, index, { fonts: w.wordV3Fonts });
      const nearby = pool.request("s0.c0", "nearby"), sweep = pool.measureAll(); pool.retainWindow(new Set());
      await Promise.all([nearby, sweep]); const count = pool.measuredChunkIds.length; pool.dispose(); await session.dispose(); return count;
    }, await wordStoreData(await syntheticWordV3EditorStore(40)));
    expect(result).toBe(2);
  } finally { await harness.close(); }
}, 10000);

it("keeps freshly painted PAGE labels when editing an unpinned page", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "page-fields", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready; await editor.canvas.measureAll();
      await editor.canvas.jumpToNode("p2"); await editor.idle();
      await editor.commands.insertField("p2", 0, "PAGE", "cached"); await editor.idle();
      const field = session.getChunk("s0.c0").records.find((record: any) => record.field === "fields").value.nodeId;
      const surface = editor.canvas.stage.querySelector('[data-word-page-index="2"]');
      const label = (): string => editor.canvas.stage.querySelector('[data-word-page-index="2"] [data-node-id="' + field + '"]').textContent;
      const inserted = label(); await editor.commands.setParagraphProperties("p2", { align: "center" }); await editor.idle();
      const edited = label(), point = { chunkId: "s0.c0", nodeId: "p2", offset: 1 };
      editor.selection.set(point); editor.pins.pin("focus", point); editor.canvas.stage.focus(); editor.input.restore();
      await editor.commands.setParagraphProperties("p2", { align: "right" }); await editor.idle(); const pinned = label();
      editor.setMode("readonly"); await editor.idle(); const readonly = label(), samePage = surface === editor.canvas.stage.querySelector('[data-word-page-index="2"]');
      await editor.dispose(); await session.dispose(); return { inserted, edited, pinned, readonly, samePage };
    }, await wordStoreData(await syntheticWordV3EditorStore(8)));
    expect(result).toEqual({ inserted: "3", edited: "3", pinned: "3", readonly: "3", samePage: true });
  } finally { await harness.close(); }
}, 20000);

it("keeps the native caret when a continuous band receives earlier chunks after switching from print view", async()=>{
  const harness=await createWordV3EditorBrowser();
  try{
    const result=await harness.page.evaluate(async data=>{
      const w=window as any,session=w.wordV3.createWordKernelSession({actorId:"long-caret",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});
      await session.open();
      const errors:string[]=[];
      const editor=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts},onError:(e:Error)=>errors.push(e.message)});
      const canvas=editor.canvas,stage=canvas.stage as HTMLElement;
      try {
        await editor.ready;
        await canvas.jumpToNode("p80");await editor.idle();
        const point={chunkId:"s0.c4",nodeId:"p80",offset:1};
        stage.focus();editor.selection.set(point);editor.input.restore();editor.input.capture();
        await editor.setLayoutMode("continuous");await editor.idle();
        await canvas.jumpToNode("p89");await editor.idle();
        // p80 can span a band boundary. Lease and retain the actual caret
        // fragment instead of assuming the first duplicate is active.
        editor.selection.set(point);editor.input.restore();
        if(!editor.input.capture())throw new Error("No native caret before reflow");
        const native=(stage.getRootNode() as ShadowRoot&{getSelection():Selection}).getSelection();
        const original=native.anchorNode;
        const mounted=original?.parentElement?.closest('[data-node-id="p80"]');
        await canvas.jumpToNode("p45");
        for(const chunkId of canvas.layout.chunkIds)await canvas.measurePool.request(chunkId,"viewport");
        await canvas.syncViewport();await editor.idle();
        return {caret:!!original&&original===native.anchorNode&&!!mounted?.contains(original),focus:editor.selection.range.focus.nodeId,
          prefix:!!stage.querySelector('[data-word-source-node="p45"]'),dom:stage.getRootNode() instanceof ShadowRoot?canvas.element.shadowRoot.querySelectorAll("*").length:Infinity,errors};
      }finally{await editor.dispose();await session.dispose();}
    },await wordStoreData(await syntheticWordV3EditorStore(90)));
    expect(result).toMatchObject({caret:true,focus:"p80",prefix:true,errors:[]});
    expect(result.dom).toBeLessThan(8000);
  }finally{await harness.close();}
},20000);

it("returns clean projections from retired layout pools while keeping history for edited blocks",async()=>{
  const harness=await createWordV3EditorBrowser();
  try{
    const result=await harness.page.evaluate(async data=>{
      const w=window as any,session=w.wordV3.createWordKernelSession({actorId:"outgoing",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});
      await session.open();
      const canvas=new w.wordV3.VirtualizedWordCanvas(document.getElementById("host"),session,{background:false,fonts:w.wordV3Fonts});
      try{
        await canvas.ready;
        for (const id of canvas.layout.chunkIds.slice(12,24)) await canvas.measurePool.request(id,"background");
        const before=session.loadedChunkIds.length;
        await session.insertText("p300",0,"测");
        await canvas.setLayoutMode("continuous");await session.idle();
        const released=!session.getChunk("s0.c20"),preserved=session.getChunk("s0.c15")?.nodes.get("p300")?.text?.startsWith("测");
        await canvas.setLayoutMode("pages");await session.idle();
        const undo=await session.undo();
        return {before,released,preserved,undo,original:session.getChunk("s0.c15")?.nodes.get("p300")?.text?.startsWith("中文")};
      }finally{canvas.dispose();await session.dispose();}
    },await wordStoreData(await syntheticWordV3EditorStore(480)));
    expect(result.before).toBeGreaterThan(12);
    expect(result).toMatchObject({released:true,preserved:true,undo:true,original:true});
  }finally{await harness.close();}
},20000);

it("reuses an unchanged suffix during review with an inline picture and rejects reuse after geometry changes", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as any, store = await w.wordV3Store(data), relay = new w.wordV3.InMemorySyncRelay();
      const shared = {store,clientOptions:{inlineFallback:true}};
      const session = w.wordV3.createWordKernelSession({...shared,actorId:"human",transport:relay.createTransport()});
      await session.open();
      const e = w.WordEditorController.mountWordEditor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts}});
      await e.ready;
      const bytes = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="), c=>c.charCodeAt(0));
      await e.commands.insertImage("p0",0,bytes,"image/png",{width:8,height:8});
      await e.commands.insertField("p0",1,"PAGE","1");
      await e.commands.insertTable("p0",2,2);
      await e.idle();
      const agent = w.wordV3.createWordKernelSession({...shared,actorKind:"agent",actorId:"agent",agentRunId:"probe",transport:relay.createTransport()});
      await agent.open();
      try {
        const fragment = (id:string)=>e.canvas.measurePool.get("s0.c0").fragments.find((f:any)=>f.blockId===id);
        const tail = ()=>fragment("p17");
        const original = tail(), picture = session.getDrawings()[0], retained = [];
        for (const [i,method] of ["acceptHunk","rejectBranch","rejectHunk","acceptBranch"].entries()) {
          await agent.insertText("p0",0,"建议"+i);await e.idle();
          const hunk = session.getChunk("s0.c0").suggestions.find((h:any)=>h.status==="pending");
          await e.collaboration[method](hunk.branchId,hunk.hunkId);
          retained.push(!!original && tail()===original);
        }
        const text = (await session.readParagraph("p0")).text;
        const accepted = text.startsWith("建议") && text.includes("建议0") && text.includes("建议3") && !text.includes("建议1") && !text.includes("建议2");
        const prior = fragment("p13");
        await e.run(async()=>{
          await session.insertText("p13",0,"远");
          await session.insertText("p0",0,"近");
        });
        await e.idle();
        const coalesced = !!prior && !!fragment("p13") && fragment("p13")!==prior;
        const reused = !!original && tail()===original;
        await session.updateDrawing(picture.nodeId,{geometry:{...picture.geometry,width:75,height:62}});
        await e.idle();
        return {accepted,retained,coalesced,reused,remeasured:!!tail() && tail()!==original};
      } finally {await agent.dispose();await e.dispose();await session.dispose();}
    },await wordStoreData(await syntheticWordV3EditorStore(46)));
    expect(result).toEqual({accepted:true,retained:[true,true,true,true],coalesced:true,reused:true,remeasured:true});
  } finally {await harness.close();}
},20000);

it("invalidates an unmounted overlay without repainting the viewport and shows it on jump", async () => {
  const harness = await createWordV3EditorBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as any, relay = new w.wordV3.InMemorySyncRelay();
      const connect = async (actorId: string) => {
        const session = w.wordV3.createWordKernelSession({ actorId, store: await w.wordV3Store(data), clientOptions: { inlineFallback: true },
          transport: relay.createTransport(), ...(actorId === "agent" ? { actorKind: "agent", agentRunId: "offscreen", collaborationMode: "suggestion_overlay" } : {}) });
        await session.open();
        return session;
      };
      const session = await connect("human"), agent = await connect("agent");
      const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"),
        { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } });
      const { canvas } = editor, last = "s0.c3";
      try {
        await editor.ready; await canvas.measureAll();
        await canvas.jumpToNode("p0"); await editor.idle();
        const comment = await session.addAnnotation(await session.createTextAnchor("p0", 0, 2), "before");
        await editor.idle();
        const marker = () => editor.annotations.element.querySelector('[data-word-v3-annotation="' + comment + '"]');
        const old = marker();
        await session.insertText("p0", 3, "new"); await editor.idle();
        await session.resolveAnnotation(comment, true); await editor.idle();
        const retained = old && marker() === old && old.textContent === "✓";
        await canvas.measurePool.request(last, "background"); await canvas.syncViewport(); await editor.idle();
        await new Promise(requestAnimationFrame);
        const unmounted = !canvas.stage.querySelector('[data-word-chunk-id="' + last + '"]');
        let structures = 0, fields = 0, states = 0;
        const paint = editor.paintStructure.bind(editor), refresh = canvas.refreshFieldsForPages.bind(canvas);
        editor.paintStructure = (...args: any[]) => { structures++; return paint(...args); };
        canvas.refreshFieldsForPages = (...args: any[]) => { fields++; return refresh(...args); };
        const off = editor.subscribe(() => states++);
        states = 0;
        await agent.insertText("p79", 0, "remote");
        await agent.insertText("p79", 0, "repeat");
        await session.idle();
        await new Promise(requestAnimationFrame); await new Promise(requestAnimationFrame);
        off();
        const counts = { structures, fields, states };
        const invalidated = !canvas.measurePool.get(last);
        await canvas.jumpToNode("p79", last); await editor.idle();
        const visible = [...canvas.stage.querySelectorAll("[data-word-v3-hunk]")].map(el => el.firstChild.textContent).sort();
        await agent.insertText("p79", 0, "again"); await editor.idle();
        const updated = canvas.stage.querySelectorAll("[data-word-v3-hunk]").length;
        return { retained, unmounted, counts, invalidated, visible, updated };
      } finally { await agent.dispose(); await editor.dispose(); await session.dispose(); }
    }, await wordStoreData(await syntheticWordV3EditorStore(80)));
    expect(result).toEqual({ retained: true, unmounted: true, counts: { structures: 0, fields: 0, states: 0 },
      invalidated: true, visible: ["remote", "repeat"], updated: 3 });
  } finally { await harness.close(); }
}, 20000);
