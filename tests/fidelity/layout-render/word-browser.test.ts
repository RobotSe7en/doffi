import { measureTable, plan, store } from "../shared/word-table.js";
import { completeDocxFixture } from "../shared/docx-complete-fixture.js";
import { nativeTextBoxGridFixture } from "../macos-1to1/word-producer-drawing-fixture.js";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";
import { readFile } from "node:fs/promises";
import { InMemoryChunkStore } from "@doffi/core";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { readDocumentZip, importDocxToChunkedPackage } from "@doffi/office";
import { createWordBrowser, wordStoreData, startWordMeasureTrace } from "../shared/word-browser-harness.mjs";
vi.setConfig({ testTimeout: 5000 });
const enc = new TextEncoder(), dec = new TextDecoder();
let harness: Awaited<ReturnType<typeof createWordBrowser>>;
beforeAll(async () => { harness = await createWordBrowser(); }, 120000);
afterAll(async () => { await harness?.close(); });
async function install(source: InMemoryChunkStore): Promise<void> {
  await harness.page.evaluate(async data => {
    const w = window as unknown as { wordStore(data: unknown): Promise<unknown>; testStore: unknown };
    w.testStore = await w.wordStore(data);
  }, await wordStoreData(source));
}
describe("Word actual Chromium", () => {
  it.each(["fixed", "autofit"])("reuses complete floating batches around an edit and repaginates a 120-row %s table", async layout => {
    const files = new Map(readDocumentZip(completeDocxFixture({ images: true, tableRows: 120 })));
    const xml = dec.decode(files.get("word/document.xml")!);
    const drawing = xml.match(/<w:drawing.*?<\/w:drawing>/s)![0]
      .replace("<wp:inline>", '<wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>1800000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>')
      .replace("<wp:docPr", '<wp:wrapSquare wrapText="bothSides"/><wp:docPr').replace("</wp:inline>", "</wp:anchor>");
    const floating = (id: number) => '<w:p><w:r>' + drawing.replace('id="1"', 'id="' + id + '"') + '</w:r></w:p>';
    const table = xml.match(/<w:tbl>.*?<\/w:tbl>/s)![0].replace('w:type="fixed"', 'w:type="' + layout + '"')
      .replaceAll('<w:gridBefore w:val="1"/>', "").replace(/<w:tr>.*?<\/w:tr>/gs, row => row.includes("tblHeader") ? row :
        row.replace("<w:tc>", '<w:tc><w:tcPr><w:vMerge w:val="' + (row.includes("表格行 1-") ? "restart" : "continue") + '"/></w:tcPr><w:p/></w:tc><w:tc>'));
    const para = (text: string, properties = "") => '<w:p><w:pPr>' + properties + '</w:pPr><w:r><w:t>' + text + '</w:t></w:r></w:p>';
    const body = floating(1) + para("wrap") + para("middle", "<w:pageBreakBefore/>") + floating(2) + para("suffix") +
      table + para("tail") + xml.match(/<w:sectPr>.*?<\/w:sectPr>/s)![0];
    files.set("word/document.xml", enc.encode(xml.replace(/<w:body>.*?<\/w:body>/s, "<w:body>" + body + "</w:body>")));
    const source = new InMemoryChunkStore({ formatVersion: 2, documentId: "units", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(writeOpcZip(files), source, { documentId: "units", blocksPerChunk: 40, tableRowsPerChunk: 120 });
    await install(source);
    const result = await harness.page.evaluate(async () => {
      const w = window as any, api = w.doffiWord, host = document.getElementById("host");
      const session = api.createWordKernelSession({ actorId: "units", store: w.testStore, clientOptions: { inlineFallback: true } });
      await session.open();
      const id = "s0.c0", view = session.getChunk(id), table = view.blocks.find((b: any) => b.tagName === "table");
      const node = (text: string) => [...view.nodes.values()].find((n: any) => n.text === text).nodeId;
      let mode = "all";
      const create = (reuseUnchangedSuffix: boolean) => new api.OffscreenMeasurePool(host, session, new api.WordLayoutIndex(session.getStyles().word),
        { reuseUnchangedSuffix, fonts: w.wordFonts, revisionDisplay: () => mode });
      const pool = create(true);
      const equivalent: boolean[] = [];
      const check = async () => {
        pool.invalidate([id]);
        const actual = await pool.request(id, "viewport"), fresh = create(false);
        try {
          const expected = await fresh.request(id, "viewport");
          const html = (measurement: any) => measurement.fragments.map((f: any) => api.instantiateWordDomData(document, f.data).outerHTML);
          equivalent.push(JSON.stringify(actual) === JSON.stringify(expected) && JSON.stringify(html(actual)) === JSON.stringify(html(expected)));
          return actual.fragments;
        } finally { fresh.dispose(); }
      };
      try {
        const initial = (await pool.request(id, "viewport")).fragments;
        const floats = initial.filter((f: any) => f.blockId.startsWith("float:"));
        const slices = initial.filter((f: any) => f.blockId === table.nodeId);
        await session.insertText(node("middle"), 1, "X");
        const middle = await check();
        const hit = [...floats, ...slices].every(f => middle.includes(f));
        const cell = node("表格行 1-0"), versions = session.layoutBlockVersions(session.getChunk(id));
        await session.insertText(cell, 0, "edit");
        const changed = session.layoutBlockVersions(session.getChunk(id)).flatMap((v: symbol, i: number) => v === versions[i] ? [] : [view.blocks[i].tagName]);
        const edited = await check();
        const tables = edited.filter((f: any) => f.blockId === table.nodeId).map((f: any) => api.instantiateWordDomData(document, f.data));
        const widths = (t: HTMLTableElement) => [...t.rows[0]!.cells].map(c => c.style.width);
        const headers = tables.slice(1).every((t: HTMLTableElement) => t.querySelector('[data-word-repeated-header="true"]')?.textContent?.includes("重复表头"));
        const tail = node("tail");
        await session.formatText(tail, 0, 2, { bold: true });
        const formatted = await check();
        const split = await session.splitParagraph(tail, 2);
        const splitFragments = await check();
        await session.mergeParagraphs(tail, split); await check();
        await session.undo(); await check();
        await session.redo(); await check();
        await session.setWordOptions({ trackChanges: true });
        const recording = await check();
        await session.insertText(tail, 0, "tracked");
        const tracked = await check();
        for (mode of ["original", "none", "simple", "all"]) await check();
        // Pagination adds one gap row inside the spanning cell per page break.
        const merged = table.children[0].children[1].children[0].attributes.rowspan === "119" &&
          tables[0].rows[1].cells[0].rowSpan === 119 + tables.length - 1;
        return { equivalent, hit, changed, floats: floats.length, ordinary: !session.getStyles().word.chunks[0].tableRows,
          merged, headers, pages: tables.length,
          edited: tables[0].textContent.includes("edit表格行"), widths: widths(tables[0]), allMode: JSON.stringify(tracked).includes("tracked"),
          retained: formatted.filter((f: any) => f.blockId === table.nodeId).every((f: any) => splitFragments.includes(f) && edited.includes(f) && recording.includes(f) && tracked.includes(f)) };
      } finally { pool.dispose(); await session.dispose(); }
    });
    expect(result).toMatchObject({ hit: true, changed: ["table"], floats: 2, ordinary: true, merged: true, headers: true, edited: true, allMode: true, retained: true });
    expect(result.pages).toBeGreaterThan(1);
    expect(result.widths).toEqual(["120pt", "120pt", "120pt"]);
    expect(result.equivalent).toEqual(Array(13).fill(true));
  }, 30000);

  it("rechecks a keep-next probe and collapsed margins across a measurement boundary", async () => {
    await install(await store(plan(Array.from({ length: 18 }, (_, i) =>
      '<p data-node-id="p' + i + '" style="' + (i === 7 ? "break-after:avoid;margin-bottom:12pt" : "margin-top:16pt") + '">body ' + i + '</p>').join(""), 20)));
    const results = await harness.page.evaluate(async () => {
      const w = window as any, api = w.doffiWord, id = "s0.c0";
      const session = api.createWordKernelSession({ actorId: "keep", store: w.testStore, clientOptions: { inlineFallback: true } });
      await session.open();
      const create = (reuseUnchangedSuffix: boolean) => new api.OffscreenMeasurePool(document.getElementById("host"),
        session, new api.WordLayoutIndex(session.getStyles().word), { reuseUnchangedSuffix, fonts: w.wordFonts });
      const pool = create(true);
      try {
        const old = await pool.request(id, "viewport");
        const check = async () => {
          pool.invalidate([id]);
          const next = await pool.request(id, "viewport"), fresh = create(false);
          try { return { equal: JSON.stringify(next) === JSON.stringify(await fresh.request(id)), next }; }
          finally { fresh.dispose(); }
        };
        await session.insertText("p8", 0, "Z");
        const probe = await check();
        await session.setParagraphProperties("p7", { properties: { "margin-bottom": "4pt" } });
        const margin = await check();
        const at = (result: any, block: string) => result.fragments.find((f: any) => f.blockId === block);
        return { probe: probe.equal, margin: margin.equal, rechecked: at(old, "p7") !== at(probe.next, "p7"),
          collapsed: at(probe.next, "p8").data.attrs.style !== at(margin.next, "p8").data.attrs.style };
      } finally { pool.dispose(); await session.dispose(); }
    });
    expect(results).toEqual({ probe: true, margin: true, rechecked: true, collapsed: true });
  });

  it("preserves native merged-table row advances in the 12pt CJK paragraph grid",async()=>{
    const files=new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/docx/02-table-merges.docx",import.meta.url)))));
    files.set("word/styles.xml",enc.encode(dec.decode(files.get("word/styles.xml")).replaceAll("Noto Sans CJK SC","DengXian")));
    const source=new InMemoryChunkStore({formatVersion:2,documentId:"merges",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
    await importDocxToChunkedPackage(writeOpcZip(files),source,{documentId:"merges"});
    await install(source);
    const result=await harness.page.evaluate(async()=>{
      const w=window as unknown as Record<string,any>,api=w.doffiWord,s=api.createWordKernelSession({actorId:"merges",store:w.testStore,clientOptions:{inlineFallback:true}});
      await s.open(); const canvas=new api.VirtualizedWordCanvas(document.getElementById("host"),s,{background:false,fonts:w.wordFonts});
      try {
        await canvas.ready;await canvas.measureAll();
        const rows=[...canvas.stage.querySelectorAll("tr")] as HTMLTableRowElement[];
        const tops=rows.map(row=>row.getBoundingClientRect().top*.75);
        return {pages:canvas.layout.pageCount(),local:w.wordFonts.some((face:any)=>face.family==="DengXian"),tops};
      } finally {canvas.dispose();await s.dispose()}
    });
    expect(result.pages).toBe(1);
    expect(result.tops).toHaveLength(3);
    if (result.local) {
      expect(result.tops[1]!-result.tops[0]!).toBeCloseTo(27.4,0);
      expect(result.tops[2]!-result.tops[1]!).toBeCloseTo(27.1,0);
    }
  },30000);
  it.each([true,false])("keeps split-cell anchor paragraphs alongside a floating textbox, grid %s", async grid => {
    const source = new InMemoryChunkStore({formatVersion:2,documentId:"mixed",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
    await importDocxToChunkedPackage(nativeTextBoxGridFixture({grid}),source,{documentId:"mixed"});
    await install(source);
    const result = await harness.page.evaluate<Record<string,any>>(`(async()=>{
      const api=window.doffiWord,s=api.createWordKernelSession({actorId:"mixed",store:window.testStore,clientOptions:{inlineFallback:true}});
      await s.open();
      const canvas=new api.VirtualizedWordCanvas(document.getElementById("host"),s,{background:false,fonts:window.wordFonts});
      try {
        await canvas.ready;await canvas.measureAll();
        const pages=canvas.layout.pageCount(), local=window.wordFonts.some(face=>face.family==="SimSun");
        await canvas.jumpToPage(pages-1);await canvas.syncViewport();
        const final=canvas.stage.querySelector('[data-word-page-index="'+(pages-1)+'"]').textContent.trim();
        return {pages,final,local};
      }finally{canvas.dispose();await s.dispose()}
    })()`);
    expect(result.pages).toBeGreaterThan(1);
    expect(result.final).toMatch(/区。$/);
    if (result.local) {
      expect(result.pages).toBe(6);
      expect(result.final).toBe("区。");
    }
  },30000);
  it.each([["nextPage",1],["continuous",0],["oddPage",2],["evenPage",1]] as const)("paginates %s inside one physical chunk", async (kind, page) => {
    await install(await store(plan('<p data-node-id="p0">abcd</p><p data-node-id="p1">more</p>')));
    const result=await harness.page.evaluate(async kind=>{
      const w=window as unknown as Record<string,any>,api=w.doffiWord,s=api.createWordKernelSession({actorId:"break",store:w.testStore,clientOptions:{inlineFallback:true}});
      await s.open();
      const split=await s.insertSectionBreak("p0",2,kind);
      const canvas=new api.VirtualizedWordCanvas(document.getElementById("host"),s,{background:false,fonts:w.wordFonts});
      try {
        await canvas.ready;await canvas.measureAll();
        const block=canvas.layout.getChunk("s0.c0").blocks.find((n:any)=>n.blockId===split.nodeId);
        return {start:block.startPage, section:canvas.layout.page(block.startPage).sectionIndex};
      } finally { canvas.dispose();await s.dispose(); }
    },kind);
    expect(result).toEqual({start:page,section:1});
  },30000);

  it("bounds background paint fragments and clean projections and rehydrates a revisit", async () => {
    await install(await store(plan(Array.from({length: 64}, (_,i) => `<p data-node-id="p${i}" style="break-before:page">cold page ${i}</p>`).join(""),1,1,true)));
    const result = await harness.page.evaluate<Record<string, number>>(`(async()=>{
      const api=window.doffiWord,session=api.createWordKernelSession({actorId:"eviction",store:window.testStore,clientOptions:{inlineFallback:true}});
      await session.open();
      const host=document.getElementById("host"),canvas=new api.VirtualizedWordCanvas(host,session,{fonts:window.wordFonts,background:false});
      try {
        await canvas.ready;
        for(const id of canvas.layout.chunkIds) await canvas.measurePool.request(id,"background");
        await session.idle();
        const loaded=session.loadedChunkIds.length, paint=canvas.measurePool.measuredChunkIds.length;
        const id=canvas.layout.chunkIds.find(id=>!session.getChunk(id));
        if(!id) throw new Error("No cold chunk left");
        await canvas.jumpToPage(canvas.layout.firstPageForChunk(id)); await canvas.syncViewport();
        return { loaded,paint,revisited:Number(!!session.getChunk(id)),nodes:canvas.stage.getRootNode().querySelectorAll("*").length, stories:canvas.stage.querySelectorAll(".sdk-page-story").length };
      }finally{canvas.dispose();await session.dispose();host.replaceChildren()}
    })()`);
    expect(result.loaded).toBeLessThan(48);
    expect(result.paint).toBeLessThanOrEqual(32);
    expect(result.revisited).toBe(1);
    expect(result.nodes).toBeLessThan(8000);
    expect(result.stories).toBe(0);
  }, 30000);

  it("does not pin estimated text while background measurements run ahead of the next paint", async () => {
    const html = Array.from({length: 64}, (_, i) =>
      `<p data-node-id="p${i}" style="break-before:page;font-weight:bold">Heading ${i}</p>`).join("");
    await install(await store(plan(html,1,1,true)));
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string,any>, api = w.doffiWord;
      const session = api.createWordKernelSession({actorId:"ahead",store:w.testStore,clientOptions:{inlineFallback:true}});
      await session.open();
      const host = document.getElementById("host")!;
      const canvas = new api.VirtualizedWordCanvas(host,session,{fonts:w.wordFonts,background:false});
      const frame = window.requestAnimationFrame;
      try {
        // Paint with only the first source ready. Hold this frame while the
        // remaining estimates are resolved by background message tasks.
        window.requestAnimationFrame = () => 0;
        await canvas.measurePool.request(canvas.layout.chunkIds[0],"viewport");
        await canvas.syncViewport();
        await canvas.ready;
        for (const id of canvas.layout.chunkIds) await canvas.measurePool.request(id,"background");
        await session.idle();
        return { loaded:session.loadedChunkIds.length, paint:canvas.measurePool.measuredChunkIds.length,
          first:!!session.getChunk(canvas.layout.chunkIds[0]), text:canvas.stage.textContent };
      } finally {
        window.requestAnimationFrame = frame;
        canvas.dispose();
        await session.dispose();
        host.replaceChildren();
      }
    });
    expect(result.loaded).toBeLessThan(48);
    expect(result.paint).toBeLessThanOrEqual(32);
    expect(result.first).toBe(true);
    expect(result.text).toContain("Heading 0");
  }, 30000);

  it("composes words-only underline through section flows before and after an edit", async () => {
    const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url)))));
    files.set("word/document.xml", enc.encode(dec.decode(files.get("word/document.xml")!).replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body><w:p><w:r><w:rPr><w:u w:val="words"/></w:rPr><w:t>Alpha Beta</w:t></w:r></w:p></w:body>')));
    const source = new InMemoryChunkStore({ formatVersion: 2, documentId: "words-native", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(writeOpcZip(files), source, { documentId: "words-native" });
    await install(source);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const w=window.doffiWord,session=w.createWordKernelSession({actorId:'words',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const host=document.getElementById('host'),id=session.getChunk('s0.c0').blocks[0].nodeId,canvas=new w.VirtualizedWordCanvas(host,session,{background:false,fonts:window.wordFonts});
      const read=()=>{const p=canvas.stage.querySelector('[data-node-id="'+id+'"]');return {flow:p.closest('section')!==null,paragraph:getComputedStyle(p).textDecorationLine,textRuns:p.querySelectorAll('.sdk-word-text-run').length,words:[...p.querySelectorAll('.sdk-word-text-run')].some(n=>n.style.getPropertyValue('--word-underline-style')==='words')}};
      try{await canvas.ready;await canvas.measureAll();await canvas.syncViewport();const before=read();
        await session.insertText(id,5,' New');await canvas.invalidateChunks(['s0.c0']);await canvas.measureAll();await canvas.syncViewport();
        return {before,after:read(),source:session.getChunk('s0.c0').nodes.get(id).text};
      }finally{canvas.dispose();await session.dispose();host.replaceChildren();}
    })()`);
    for (const state of [result.before, result.after]) {
      expect(state.flow).toBe(true); expect(state.paragraph).toBe("none"); expect(state.textRuns).toBeGreaterThan(0);
      expect(state.words).toBe(true);
    }
    expect(result.source).toBe("Alpha New Beta");
  });

  it("recomposes only changed plain paragraphs while preserving cached siblings and keep-next lookahead", async () => {
    await install(await store(plan(Array.from({ length: 9 }, (_, i) => `<p data-node-id="p${i}" class="word-normal"${i === 7 ? ' style="break-after:avoid"' : ''}>中文 ABC 𠀀️ ${i}</p>`).join(""))));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const w=window.doffiWord,session=w.createWordKernelSession({actorId:'mixed-language',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();window.__wordDigestCalls=0;
      const host=document.getElementById('host'),index=new w.WordLayoutIndex(session.getStyles().word),pool=new w.OffscreenMeasurePool(host,session,index,{fonts:window.wordFonts,onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)});let fresh;
      try{await pool.measureAll();const before=pool.languageCache.stats.restoredBlocks,id=index.chunkIds[0];
        await session.formatText('p0',0,2,{bold:true,eastAsia:'"Doffi Kai SC"'});pool.invalidate([id]);await pool.measureAll();
        const restored=pool.languageCache.stats.restoredBlocks-before,actual=pool.get(id),freshIndex=new w.WordLayoutIndex(session.getStyles().word);
        fresh=new w.OffscreenMeasurePool(host,session,freshIndex,{fonts:window.wordFonts,onMeasured:r=>freshIndex.updateChunkMetrics(r.chunkId,r.metrics)});await fresh.measureAll();
        const expected=fresh.get(id);return {restored,fragments:JSON.stringify(actual.fragments)===JSON.stringify(expected.fragments),metrics:JSON.stringify(actual.metrics)===JSON.stringify(expected.metrics),digest:window.__wordDigestCalls};
      }finally{fresh?.dispose();pool.dispose();await session.dispose();host.replaceChildren();}
    })()`);
    expect(result.restored).toBeGreaterThanOrEqual(7); expect(result.fragments).toBe(true); expect(result.metrics).toBe(true); expect(result.digest).toBe(0);
  });

  it("keeps language projections for unchanged siblings when another chunk materializes tab stops", async () => {
    await install(await store(plan('<p data-node-id="p0">标题</p><p data-node-id="p1">中文 ABC</p><p data-node-id="p2">其他段落</p>', 2)));
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, api = w.doffiWord;
      const session = api.createWordKernelSession({ actorId: "tab-projection", store: w.testStore, clientOptions: { inlineFallback: true } });
      await session.open();
      const create = () => {
        const index = new api.WordLayoutIndex(session.getStyles().word);
        return new api.OffscreenMeasurePool(document.getElementById("host"), session, index, {
          fonts: w.wordFonts, onMeasured: (r: any) => index.updateChunkMetrics(r.chunkId, r.metrics),
        });
      };
      const pool = create();
      let cold;
      try {
        await pool.measureAll();
        const before = pool.languageCache.stats.restoredBlocks, tabs = session.getStyles().word.metadata.word.tabs;
        await session.setParagraphTabStops("p2", { defaultInterval: 40, stops: [{ position: 60, alignment: "left", leader: "dot" }] });
        await session.formatText("p0", 0, 1, { bold: true });
        pool.invalidate(["s0.c0", "s0.c1"]);
        const actual = await pool.request("s0.c0", "viewport");
        cold = create();
        return {
          changed: tabs !== session.getStyles().word.metadata.word.tabs,
          restored: pool.languageCache.stats.restoredBlocks - before,
          actual, expected: await cold.request("s0.c0", "viewport"),
        };
      } finally { cold?.dispose(); pool.dispose(); await session.dispose(); }
    });
    expect(result.changed).toBe(true);
    expect(result.restored).toBe(1);
    expect(result.actual).toEqual(result.expected);
  });

  it("reuses captured font requests on exact source hits and refreshes changed font roles", async () => {
    await install(await store(plan('<p data-node-id="p0" class="word-normal">首段</p><p data-node-id="p1" class="word-normal">中文ABC</p>', 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const w=window.doffiWord,session=w.createWordKernelSession({actorId:'font-cache',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const host=document.getElementById('host'),index=new w.WordLayoutIndex(session.getStyles().word),pool=new w.OffscreenMeasurePool(host,session,index,{reuseUnchangedSuffix:true,fonts:window.wordFonts,onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)});
      try{await pool.measureAll();const id=index.chunkIds[1],first=index.chunkIds[0],before=pool.get(id),restored=pool.languageCache.stats.restoredBlocks;pool.fontState.requests.clear();
        index.updateChunkMetrics(first,{...index.getChunk(first),heightPx:index.getChunk(first).heightPx+3});await pool.request(id,'viewport');
        const reused=pool.languageCache.stats.restoredBlocks>restored,requestEntries=pool.fontState.requests.size,reprojected=pool.get(id)!==before;
        await session.formatText('p1',0,5,{eastAsia:'"Doffi Kai SC"'});pool.invalidate([id]);await pool.request(id,'viewport');
        return {reused,requestEntries,reprojected,resolved:pool.get(id).fonts.some(f=>f.requestedFamily.toLowerCase()==='doffi kai sc'),newRole:[...pool.fontState.requests.values()].some(names=>names.has('doffi kai sc'))};
      }finally{pool.dispose();await session.dispose();host.replaceChildren();}
    })()`);
    expect(result).toEqual({ reused: true, requestEntries: 0, reprojected: true, resolved: true, newRole: true });
  });

  it("physically evicts body DOM across 2,000 pages, retains pins, and invalidates one edited chunk", async () => {
    await install(await store(plan(Array.from({ length: 2000 }, (_, i) => `<p class="word-normal" data-node-id="p${i}" style="break-before:page">中文 ABC ${i}</p>`).join(""))));
    const result = await harness.page.evaluate<{ cold: string[]; first: boolean; invalidateReads: string[]; pinned: boolean; rangeStill: boolean; released: boolean; noOld: boolean; tail: boolean; nodes: number; pages: number; poolEmpty: boolean; digest: number; disposed: number[]; splitMounted: boolean; preserved: boolean; protectedDuringRefinement: boolean }>(`(async () => {
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord, store=window.testStore, reads=[], slices=[];
      const read=store.readChunk.bind(store); store.readChunk=async id=>{reads.push(id);return read(id)};
      const session=createWordKernelSession({actorId:'test',store,clientOptions:{inlineFallback:true}});await session.open();window.__wordDigestCalls=0;
      const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false,onSlice:ms=>slices.push(ms)});await canvas.ready;
      const cold=[...reads], first=canvas.stage.querySelector('[data-node-id="p0"]'),earlyPin=canvas.pinBlock('s0.c0','p0');
      await session.insertText('p0',0,'改'); const before=reads.length; await canvas.invalidateChunks(['s0.c0']); const invalidateReads=reads.slice(before);
      await canvas.measureAll(); const protectedDuringRefinement=first===canvas.stage.querySelector('[data-node-id="p0"]');canvas.unpin(earlyPin);await canvas.syncViewport(); const firstStable=canvas.stage.querySelector('[data-node-id="p0"]');
      const blockPin=canvas.pinBlock('s0.c0','p0'),pagePin=canvas.pinPageRange(0,0);await canvas.syncViewport();
      await canvas.jumpToPage(1500);const pinned=firstStable.isConnected&&canvas.stage.contains(firstStable), noOld=canvas.stage.querySelector('[data-node-id="p30"]')===null;
      canvas.unpin(blockPin);await canvas.syncViewport();const rangeStill=canvas.stage.contains(firstStable);
      canvas.unpin(pagePin);await canvas.syncViewport();const released=!canvas.stage.contains(firstStable);
      await canvas.jumpToPage(1999); const tail=Boolean(canvas.stage.querySelector('[data-node-id="p1999"]'));
      const nodes=canvas.stage.querySelectorAll('*').length,pages=canvas.layout.pageCount();
      const preservePin=canvas.pinPageRange(0,0);await canvas.syncViewport();const unchanged=canvas.stage.querySelector('[data-node-id="p0"]');
      const split=await session.splitParagraph('p1999',1);await canvas.invalidateChunks(['s0.c99']);await canvas.syncViewport();
      const splitMounted=Boolean(canvas.stage.querySelector('[data-node-id="'+split+'"]')),preserved=unchanged===canvas.stage.querySelector('[data-node-id="p0"]');canvas.unpin(preservePin);
      const poolEmpty=canvas.measurePool.element.childNodes.length===0;
      const stage=canvas.stage,pool=canvas.measurePool.element;canvas.dispose();await session.dispose();
      return {cold,first:Boolean(first),invalidateReads,pinned,rangeStill,released,noOld,tail,nodes,pages,poolEmpty,splitMounted,preserved,protectedDuringRefinement,digest:window.__wordDigestCalls,disposed:[stage.childNodes.length,pool.childNodes.length]};
    })()`);
    expect(result.cold).toEqual(["s0.c0"]); expect(result.first).toBe(true);
    expect(result.invalidateReads).toEqual([]); expect(result.pinned).toBe(true); expect(result.rangeStill).toBe(true); expect(result.released).toBe(true);
    expect(result.noOld).toBe(true); expect(result.tail).toBe(true); expect(result.pages).toBe(2000); expect(result.nodes).toBeLessThan(8000);
    expect(result.protectedDuringRefinement).toBe(true); expect(result.splitMounted).toBe(true); expect(result.preserved).toBe(true); expect(result.poolEmpty).toBe(true); expect(result.digest).toBe(0); expect(result.disposed).toEqual([0, 0]);
  });
  it("slices a 520-row table before mounting and repeats native headers", async () => {
    const result = await measureTable(harness);
    expect(result.units).toBeLessThan(50); expect(result.pages).toBeGreaterThan(5); expect(result.rows).toBeLessThan(520); expect(result.peakRows).toBeLessThan(520); expect(result.headers).toBeGreaterThan(0); expect(result.placeholders).toBeGreaterThan(0); expect(result.last).toBe(true);
  });
  it("remeasures a cached continuation after a subpixel prefix advance changes", async () => {
    await install(await store(plan('<p class="word-normal" data-node-id="p0">前段</p><p class="word-normal" data-node-id="p1">后段</p>', 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const w=window.doffiWord,session=w.createWordKernelSession({actorId:'subpixel',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const index=new w.WordLayoutIndex(session.getStyles().word),pool=new w.OffscreenMeasurePool(document.getElementById('host'),session,index,{fonts:window.wordFonts,onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)});
      try{await pool.measureAll();const [first,last]=index.chunkIds,before=pool.get(last),prefix=index.getChunk(first);index.updateChunkMetrics(first,{...prefix,heightPx:prefix.heightPx+.02});
      const expected=index.chunkStartInset(last),after=await pool.request(last,'background'),unchanged=await pool.request(last,'background');
      return {remeasured:after!==before,inset:after.metrics.startInsetPx,expected,cached:unchanged===after};}finally{pool.dispose();await session.dispose()}
    })()`);
    expect(result.remeasured).toBe(true); expect(result.cached).toBe(true); expect(result.inset).toBeCloseTo(result.expected, 6);
  });
  it("isolates body variables across section units and never mutates the reusable pool style or theme", async () => {
    await install(await store(plan('<p class="word-normal" data-node-id="p0">第一节</p><p class="word-normal" data-node-id="p1">第二节</p>', 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,WordLayoutIndex,OffscreenMeasurePool}=window.doffiWord;
      const session=createWordKernelSession({actorId:'isolation',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const original=session.getStyles(),section=original.word.metadata.sections[0];
      const styles={...original,word:{...original.word,metadata:{...original.word.metadata,sections:[section,{...section,sectionId:'second'}]},chunks:original.word.chunks.map((d,i)=>({...d,sectionIndex:i}))}};
      session.getStyles=()=>styles;const ensure=session.ensureChunksLoaded.bind(session);
      session.ensureChunksLoaded=async ids=>(await ensure(ids)).map(v=>{const d=styles.word.chunks.find(d=>d.chunkId===v.chunkId),root=v.nodes.get(d.rootNodeId),nodes=new Map(v.nodes);nodes.set(d.rootNodeId,{...root,properties:{...root.properties,styleAncestry:[{kind:'element',tagName:'body',attributes:{style:d.sectionIndex===0?'--section-value:red;--only-first:11':'--section-value:blue'},children:[]},...(root.properties.styleAncestry??[]).filter(a=>a.tagName!=='body')]}});return {...v,nodes}});
      const host=document.createElement('div');document.body.append(host);const root=host.attachShadow({mode:'open'}),measure=document.createElement('div');root.append(measure);
      const values=[],computed=window.getComputedStyle;window.getComputedStyle=function(e,...args){const css=computed.call(window,e,...args);if(e.matches('p[data-node-id]'))values.push([e.dataset.nodeId,css.getPropertyValue('--section-value').trim(),css.getPropertyValue('--only-first').trim()]);return css};
      const index=new WordLayoutIndex(styles.word),pool=new OffscreenMeasurePool(measure,session,index,{fonts:window.wordFonts,onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)}),before=pool.element.style.cssText,theme=root.querySelector('style[data-sdk-source-styles]');
      let themeMutations=0;const observer=new MutationObserver(rs=>{for(const r of rs)for(const n of [...r.addedNodes,...r.removedNodes])if(n===theme||n.nodeType===1&&n.matches('style[data-sdk-source-styles]'))themeMutations++});observer.observe(root,{childList:true,subtree:true});
      try{await pool.measureAll();pool.invalidate(index.chunkIds);await pool.measureAll();return {values,unchanged:before===pool.element.style.cssText,empty:pool.element.childNodes.length,themes:root.querySelectorAll('style[data-sdk-source-styles]').length,themeMutations};}
      finally{window.getComputedStyle=computed;observer.disconnect();pool.dispose();host.remove();await session.dispose()}
    })()`);
    expect(result.unchanged).toBe(true); expect(result.empty).toBe(0); expect(result.themes).toBe(1); expect(result.themeMutations).toBe(0);
    expect(result.values.some(([id, value]: string[]) => id === "p0" && value === "red")).toBe(true);
    expect(result.values.some(([id]: string[]) => id === "p1")).toBe(true);
    expect(result.values.filter(([id]: string[]) => id === "p1").every(([, value, inherited]: string[]) => value === "blue" && inherited === "")).toBe(true);
  });
  it("positions h4 and table margins exactly once in viewport fragments", async () => {
    await install(await store(plan('<h4 data-node-id="heading" style="margin-top:30px;margin-bottom:10px">四级标题</h4><table data-node-id="table" style="margin-top:25px;margin-bottom:10px"><tbody><tr data-node-id="row"><td data-node-id="cell"><p class="word-normal" data-node-id="text">表格</p></td></tr></tbody></table>')));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;const session=createWordKernelSession({actorId:'margins',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;await canvas.measureAll();await canvas.syncViewport();const fragments=canvas.measurePool.get('s0.c0').fragments;const result=['heading','table'].map(id=>{const e=canvas.stage.querySelector('[data-node-id="'+id+'"]'),body=e.closest('.doffi-word-body');return {id,expected:fragments.find(f=>f.blockId===id).topPx,actual:e.getBoundingClientRect().top-body.getBoundingClientRect().top,margin:getComputedStyle(e).marginTop}});canvas.dispose();await session.dispose();return result})()`);
    for (const item of result as unknown as { expected: number; actual: number; margin: string }[]) { expect(item.actual).toBeCloseTo(item.expected, 1); expect(item.margin).toBe("0px"); }
  });
  it("shrinks dense overscan before the DOM limit and rejects excessive explicit pins", async () => {
    const tables = Array.from({ length: 10 }, (_, i) => `<table data-node-id="t${i}" style="break-before:page"><tbody><tr data-node-id="r${i}">${Array.from({ length: 260 }, (_, j) => `<td data-node-id="c${i}-${j}"><p class="word-normal" data-node-id="p${i}-${j}">x</p></td>`).join("")}</tr></tbody></table>`).join("");
    await install(await store(plan(tables, 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;const session=createWordKernelSession({actorId:'dense',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const host=document.getElementById('host'),height=host.style.height;host.style.height='1300px';const errors=[];
      const canvas=mountVirtualizedWordCanvas(host,session,{fonts:window.wordFonts,overscan:8,background:false,onError:e=>errors.push(e.code)});await canvas.ready;await canvas.measureAll();await canvas.jumpToPage(4);await canvas.syncViewport();
      const query=canvas.stage.querySelectorAll.bind(canvas.stage);canvas.stage.querySelectorAll=function(s){if(s==='*')throw Error('whole-stage scan');return query(s)};
      await canvas.syncViewport();const count=query('*').length,mountedWindow=canvas.window(),visible=[canvas.layout.pageAtScrollY(canvas.element.scrollTop),canvas.layout.pageAtScrollY(canvas.element.scrollTop+canvas.element.clientHeight)],visibleMounted=visible.every(i=>canvas.stage.querySelector('[data-word-page-index="'+i+'"]'));
      const before=[...errors];canvas.pinPageRange(0,9);let rejection;try{await canvas.syncViewport()}catch(e){rejection=e.code}for(let i=0;i<4;i++)await new Promise(r=>requestAnimationFrame(r));rejection??=errors.find(e=>e==='ResourceLimitExceeded');canvas.dispose();host.style.height=height;await session.dispose();return {count,mounted:mountedWindow.mountedPages.length,visibleMounted,before,rejection};
    })()`);
    expect(result.count).toBeLessThan(8000); expect(result.mounted).toBeLessThan(10); expect(result.visibleMounted).toBe(true); expect(result.before).toEqual([]); expect(result.rejection).toBe("ResourceLimitExceeded");
  });
  it.each([false, true])("batches paragraphs (page breaks: %s) without background progress and bounds the keep probe", async pageBreaks => {
    await install(await store(plan(Array.from({ length: 24 }, (_, i) => `<p class="word-normal" data-node-id="p${i}"${pageBreaks ? ' style="break-before:page"' : ''}>正文 ${i}</p>`).join(""), 24)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,WordLayoutIndex,OffscreenMeasurePool,createWordChunkDom,wordTableRowSlice,releaseWordChunkScope}=window.doffiWord;const session=createWordKernelSession({actorId:'batches',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();let units=0,progress=0;const index=new WordLayoutIndex(session.getStyles().word),pool=new OffscreenMeasurePool(document.getElementById('host'),session,index,{fonts:window.wordFonts,onProgress:()=>progress++,onUnitStart:()=>units++});const measured=await pool.request('s0.c0','background');
      const view=session.getChunk('s0.c0'),descriptor=index.descriptor('s0.c0'),p=view.blocks[0],row=i=>({nodeId:'r'+i,kind:'row',tagName:'tr',attributes:{'data-node-id':'r'+i},properties:{},children:[]}),table={nodeId:'big',kind:'table',tagName:'table',attributes:{'data-node-id':'big'},properties:{},children:Array.from({length:520},(_,i)=>row(i))};let probes=0;
      const probe=()=>{probes++;return wordTableRowSlice(table,0,1,false)};const options={limits:pool.limits,fonts:window.wordFonts,scope:pool.element,sharedThemeStyle:document.querySelector('style[data-sdk-source-styles]'),blocks:[p],lookahead:probe};let dom=await createWordChunkDom(document,pool.element,view,session.getStyles(),descriptor,options);const normalRows=dom.flow.querySelectorAll('tr').length;dom.dispose();
      const keep={...p,attributes:{...p.attributes,style:'break-after:avoid'}};dom=await createWordChunkDom(document,pool.element,view,session.getStyles(),descriptor,{...options,blocks:[keep]});const keepRows=dom.flow.querySelectorAll('tr').length;dom.dispose();pool.dispose();await session.dispose();return {units,progress,blocks:measured.metrics.blocks.length,pageCount:measured.metrics.pageCount,starts:measured.metrics.blocks.map(block=>block.startPage),normalRows,keepRows,probes};
    })()`);
    expect(result.units).toBeLessThanOrEqual(4); expect(result.progress).toBe(0); expect(result.blocks).toBe(24); expect(result.normalRows).toBe(0); expect(result.keepRows).toBe(1); expect(result.probes).toBe(1);
    if (pageBreaks) { expect(result.pageCount).toBe(24); expect(result.starts).toEqual(Array.from({ length: 24 }, (_, i) => i)); }
  });
  it("captures whole children without Range geometry and keeps UTF-16 offsets on a clipped ancestor", async () => {
    // Four monospace glyphs fit across platforms without assuming a system font's pixel advance.
    const result = await harness.page.evaluate<Record<string, any>>(`(()=>{
      const {fragmentData}=window.doffiWord,box=document.createElement('div');box.style.cssText='position:absolute;top:0;left:0;display:flow-root;width:100px;padding-top:20px;font:10px/20px monospace';box.dataset.wordFrom='10';box.dataset.wordTo='22';
      box.innerHTML='<span style="display:block;height:20px">😀ab</span><span style="display:block;width:4.1ch;overflow-wrap:anywhere">ccccdddd</span>';document.body.append(box);const top=box.getBoundingClientRect().top,whole=box.firstElementChild;
      let calls=0;const rect=Range.prototype.getBoundingClientRect;Range.prototype.getBoundingClientRect=function(){calls++;return rect.call(this)};
      try{const full=fragmentData(whole,top+20,top+40,document),fullCalls=calls,partial=fragmentData(box,top+20,top+60,document),text=n=>typeof n==='string'?n:n.children.map(text).join('');return {full:text(full),fullCalls,partial:text(partial),from:partial.attrs['data-word-from'],to:partial.attrs['data-word-to'],partialCalls:calls-fullCalls}}
      finally{Range.prototype.getBoundingClientRect=rect;box.remove()}
    })()`);
    expect(result.full).toBe("😀ab"); expect(result.fullCalls).toBe(0);
    expect(result.partial).toBe("😀abcccc"); expect(result.from).toBe("10"); expect(result.to).toBe("18"); expect(result.partialCalls).toBeGreaterThan(0);
  });
  it.each(["02-table-merges", "03-images", "04-styles-sections", "07-fields", "08-comments-revisions", "09-chinese-fonts"])("shares physical page count and first/last ownership with print: %s", async name => {
    const s = new InMemoryChunkStore({ formatVersion: 2, documentId: name, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(new Uint8Array(await readFile(new URL(`../../../examples/docx/${name}.docx`, import.meta.url))), s, { documentId: name, blocksPerChunk: 2 });
    await install(s);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas,renderWordPrint}=window.doffiWord;
      const session=createWordKernelSession({actorId:'parity',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;await canvas.measureAll();
      const print=await renderWordPrint(session,{fonts:window.wordFonts});const ownership=p=>{const nodes=[...p.querySelectorAll('.doffi-word-body [data-node-id]')];return [nodes[0]?.dataset.nodeId??null,nodes[nodes.length-1]?.dataset.nodeId??null]};
      const pairs=[];for(let i=0;i<print.pages.length;i++){await canvas.jumpToPage(i);await canvas.syncViewport();pairs.push([ownership(canvas.stage.querySelector('[data-word-page-index="'+i+'"]')),ownership(print.pages[i])]);}
      const result={canvas:canvas.layout.pageCount(),print:print.pages.length,pairs};print.dispose();canvas.dispose();await session.dispose();return result;
    })()`);
    expect(result.canvas).toBe(result.print); for (const [preview, printed] of result.pairs) expect(preview).toEqual(printed);
  });
  it("uses the shared column flow and carries a partially filled column across chunks", async () => {
    await install(await store(plan(Array.from({ length: 20 }, (_, i) => `<p class="word-normal" data-node-id="p${i}">段 ${i}</p>`).join(""), 4, 2)));
    const result = await harness.page.evaluate<{ pages: number; left: number; right: number; splitLines: number }>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;
      const session=createWordKernelSession({actorId:'columns',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();
      const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;await canvas.measureAll();await canvas.jumpToPage(0);await canvas.syncViewport();
      const textRect=id=>{const node=canvas.stage.querySelector('[data-node-id="'+id+'"]'),walker=document.createTreeWalker(node,4),range=document.createRange();range.selectNodeContents(walker.nextNode());return range.getBoundingClientRect()};
      const result={pages:canvas.layout.pageCount(),left:textRect('p0').left,right:textRect('p5').left,splitLines:canvas.stage.querySelectorAll('p .sdk-page-gap').length};canvas.dispose();await session.dispose();return result;
    })()`);
    expect(result.pages).toBe(2); expect(result.right).toBeGreaterThan(result.left + 100);
    expect(result.splitLines).toBe(0);
  });
  it.each(["column", "page", "header", "column with taller CJK"] as const)("keeps one mixed-size visual line together at a %s boundary", async boundary => {
    const table = boundary === "header", columns = boundary.startsWith("column") ? 2 : 1;
    const prefix = table ? "" : "abc<br/>".repeat(4);
    // Leave 24 px of the 128 px body for the 30 px mixed line. With
    // 32 px remaining, a platform font can fit without crossing the edge.
    const leading = boundary === "column" || boundary === "page" ? 26 : 24;
    const mixed = '<p data-node-id="mix" style="margin:0;line-height:' + leading + 'px;font-size:12px;widows:1;orphans:1">' + prefix +
      '<span data-node-id="latin" style="font-size:10px;line-height:10px">LATIN</span>' +
      '<span data-node-id="cjk" style="font-size:30px;line-height:30px">中文</span></p>';
    // The small run clears the repeated header while the taller run starts
    // inside its reserved area. Both must stay on the second page.
    const body = table ? '<table data-node-id="tab" style="border-collapse:collapse;width:300px">' +
      '<thead data-node-id="thead"><tr data-node-id="head" data-word-repeat-header="true"><td data-node-id="cellH">' +
      '<p data-node-id="label" style="margin:0;line-height:22px">标题</p></td></tr></thead>' +
      '<tbody data-node-id="body"><tr data-node-id="row" style="break-inside:avoid"><td data-node-id="cell" style="vertical-align:top">' +
      '<p data-node-id="first" style="height:165px;line-height:20px">first</p>' + mixed + '</td></tr></tbody></table>' : mixed;
    // Negative leading puts the taller run above the short run even when
    // the short run has already cleared the next column's top edge.
    const source = boundary === "column with taller CJK" ? body.replace("font-size:30px", "font-size:32px") : body;
    await install(await store(plan(source, 20, columns, true)));
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>;
      const session = w.doffiWord.createWordKernelSession({ actorId: "mixed-flow", store: w.testStore, clientOptions: { inlineFallback: true } });
      await session.open();
      const canvas = new w.doffiWord.VirtualizedWordCanvas(document.getElementById("host"), session, { fonts: w.wordFonts, background: false });
      try {
        await canvas.ready; await canvas.measureAll(); await canvas.syncViewport();
        const pages = [...(canvas.stage as HTMLElement).querySelectorAll(".doffi-word-page")];
        const run = (id: string) => {
          const item = pages.flatMap(page => [...page.querySelectorAll('[data-node-id="' + id + '"]')]).find(n => n.textContent)!;
          const page = item.closest(".doffi-word-page")!, text = document.createTreeWalker(item, NodeFilter.SHOW_TEXT).nextNode()!;
          const range = document.createRange(); range.selectNodeContents(text);
          const rect = range.getBoundingClientRect();
          return { page: pages.indexOf(page), left: rect.left - page.getBoundingClientRect().left, top: rect.top, bottom: rect.bottom, text };
        };
        const latin = run("latin"), cjk = run("cjk"), between = document.createRange();
        between.setStartAfter(latin.text); between.setEndBefore(cjk.text);
        return {
          pages: canvas.layout.pageCount(), positions: [latin.page, cjk.page], left: latin.left, right: cjk.left,
          overlap: Math.min(latin.bottom, cjk.bottom) - Math.max(latin.top, cjk.top),
          split: !!between.cloneContents().querySelector(".sdk-page-gap"),
          text: pages.map(page => page.querySelector('[data-node-id="mix"]')?.textContent ?? ""),
        };
      } finally { canvas.dispose(); await session.dispose(); }
    });
    expect(result.pages).toBe(columns === 2 ? 1 : 2);
    expect(result.positions).toEqual(columns === 2 ? [0, 0] : [1, 1]);
    expect(result.text).toEqual(columns === 2 ? ["abcabcabcabcLATIN中文"] : [table ? "" : "abcabcabcabc", "LATIN中文"]);
    if (columns === 2) expect(result.left).toBeGreaterThan(200);
    expect(result.right).toBeGreaterThan(result.left);
    expect(result.overlap).toBeGreaterThan(0);
    expect(result.split).toBe(false);
  });
  it("joins cross-chunk logical paragraphs without a second visual paragraph", async () => {
    await install(await store(plan('<p class="word-normal" data-node-id="p0">甲乙</p><p class="word-normal" data-node-id="p1">丙丁</p>', 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;
      const session=createWordKernelSession({actorId:'continuation',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();await session.mergeParagraphs('p0','p1');
      const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;await canvas.measureAll();await canvas.syncViewport();
      const result={paragraphs:canvas.stage.querySelectorAll('p').length,text:canvas.stage.querySelector('p')?.textContent,projection:canvas.stage.querySelector('[data-word-source-node="p1"]')?.dataset.wordFrom};canvas.dispose();await session.dispose();return result;
    })()`);
    expect(result).toEqual({ paragraphs: 1, text: "甲乙丙丁", projection: "0" });
  });
  it("preempts stale background work, prioritizes the target, empties the pool and cancels on disposal", async () => {
    await install(await store(plan(Array.from({ length: 4 }, (_, i) => `<p class="word-normal" data-node-id="p${i}">段 ${i}</p>`).join(""), 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,WordLayoutIndex,OffscreenMeasurePool}=window.doffiWord,reads=[],slices=[];
      const store=window.testStore,read=store.readChunk.bind(store);store.readChunk=async id=>{reads.push(id);return read(id)};
      const session=createWordKernelSession({actorId:'pool',store,clientOptions:{inlineFallback:true}});await session.open();reads.length=0;
      const index=new WordLayoutIndex(session.getStyles().word),pool=new OffscreenMeasurePool(document.getElementById('host'),session,index,{fonts:window.wordFonts,sliceBudgetMs:5,onSlice:ms=>slices.push(ms),onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)});
      const stale=pool.request('s0.c1','background').catch(e=>e.code);pool.preempt();const cancelled=await stale;
      const near=pool.request('s0.c2','nearby'),target=pool.request('s0.c3','viewport');await Promise.all([near,target]);
      const empty=pool.element.childNodes.length;const pending=pool.request('s0.c1','background').catch(e=>e.code);pool.dispose();const disposed=await pending;
      await session.dispose();return {cancelled,disposed,reads,empty,pending:pool.pendingCount,slices:slices.length};
    })()`);
    expect(result.cancelled).toBe("OperationCancelled"); expect(result.disposed).toBe("OperationCancelled");
    expect(result.reads).toEqual(["s0.c3", "s0.c2"]); expect(result.empty).toBe(0); expect(result.pending).toBe(0); expect(result.slices).toBeGreaterThan(0);
  });
  it("preempts an active stalled read without letting its late completion touch the next DOM job", async () => {
    await install(await store(plan(Array.from({ length: 4 }, (_, i) => `<p class="word-normal" data-node-id="p${i}">段 ${i}</p>`).join(""), 1)));
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const {createWordKernelSession,WordLayoutIndex,OffscreenMeasurePool}=window.doffiWord,store=window.testStore,read=store.readChunk.bind(store);
      let release,started;const waiting=new Promise(r=>{started=r}),gate=new Promise(r=>{release=r});
      store.readChunk=async id=>{if(id==='s0.c1'){started();await gate}return read(id)};
      const session=createWordKernelSession({actorId:'cancel-active',store,clientOptions:{inlineFallback:true}});await session.open();
      const index=new WordLayoutIndex(session.getStyles().word),pool=new OffscreenMeasurePool(document.getElementById('host'),session,index,{fonts:window.wordFonts,onMeasured:r=>index.updateChunkMetrics(r.chunkId,r.metrics)});
      const stale=pool.request('s0.c1','viewport').catch(e=>e.code);await waiting;pool.preempt(true);
      const target=await Promise.race([pool.request('s0.c3','viewport'),new Promise((_,reject)=>setTimeout(()=>reject(new Error('target remained blocked behind old read')),1000))]);
      const cancelled=await stale;release();await session.ensureChunksLoaded(['s0.c1']);await new Promise(r=>setTimeout(r,0));
      const result={cancelled,target:target.chunkId,empty:pool.element.childNodes.length};pool.dispose();await session.dispose();return result;
    })()`);
    expect(result).toEqual({ cancelled: "OperationCancelled", target: "s0.c3", empty: 0 });
  });
  it("settles a genuinely empty section and releases its blank page", async () => {
    await install(await store(plan("")));
    const result = await harness.page.evaluate<{ pages: number; dom: number }>(`(async()=>{const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;const session=createWordKernelSession({actorId:'empty',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;const result={pages:canvas.layout.pageCount(),dom:canvas.stage.querySelectorAll('[data-word-page-index]').length};canvas.dispose();await session.dispose();return result;})()`);
    expect(result).toEqual({ pages: 1, dom: 1 });
  });
  it("lets a newer canvas jump own the target window while the older read is still pending", async () => {
    await install(await store(plan(Array.from({ length: 2000 }, (_, i) => `<p class="word-normal" data-node-id="p${i}" style="break-before:page">段 ${i}</p>`).join(""))));
    const result = await harness.page.evaluate<{ stale: string; target: boolean; finalNode: boolean; sequential: boolean }>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord,store=window.testStore,read=store.readChunk.bind(store);
      let release,started;const waiting=new Promise(r=>{started=r}),gate=new Promise(r=>{release=r});
      store.readChunk=async id=>{if(id==='s0.c90'){started();await gate}return read(id)};
      const session=createWordKernelSession({actorId:'jump-race',store,clientOptions:{inlineFallback:true}});await session.open();
      const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;
      const old=canvas.jumpToNode('p1800','s0.c90').then(()=> 'unexpected success',e=>e.code);await waiting;
      await canvas.jumpToNode('p1999','s0.c99');await canvas.syncViewport();const target=Boolean(canvas.stage.querySelector('[data-node-id="p1999"]'));
      const stale=await old;release();await session.ensureChunksLoaded(['s0.c90']);await new Promise(r=>setTimeout(r,0));await canvas.syncViewport();
      const finalNode=Boolean(canvas.stage.querySelector('[data-node-id="p1999"]'));
      await canvas.jumpToNode('p1000','s0.c50');await canvas.jumpToNode('p1999','s0.c99');await canvas.syncViewport();
      const sequential=Boolean(canvas.stage.querySelector('[data-node-id="p1999"]'));canvas.dispose();await session.dispose();return {stale,target,finalNode,sequential};
    })()`);
    expect(result).toEqual({ stale: "OperationCancelled", target: true, finalNode: true, sequential: true });
  });
  it("uses authored paragraph-mark formatting through run wrappers and after insert/undo", async () => {
    await install(await store(plan('<p class="word-normal" data-node-id="p0"><span data-node-id="mark0" data-word-paragraph-mark="true" style="font-size:24pt"></span></p>')));
    const result = await harness.page.evaluate<{ empty: number; edited: number; undo: number }>(`(async()=>{
      const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;const session=createWordKernelSession({actorId:'mark-format',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;await canvas.measureAll();const size=()=>parseFloat(getComputedStyle(canvas.stage.querySelector('p[data-node-id="p0"]')).fontSize);const empty=size();await session.insertText('p0',0,'x');await canvas.invalidateChunks(['s0.c0']);const edited=size();await session.undo();await canvas.invalidateChunks(['s0.c0']);const undo=size();canvas.dispose();await session.dispose();return {empty,edited,undo};})()`);
    expect(result.empty).toBe(32); expect(result.edited).toBe(16); expect(result.undo).toBe(32);
  });
  it("releases its private metric face from the shared host document", async () => {
    await install(await store(plan('<p class="word-normal" data-node-id="p0">中文字体</p>')));
    const result = await harness.page.evaluate<{ before: number; during: number; after: number }>(`(async()=>{const {createWordKernelSession,mountVirtualizedWordCanvas}=window.doffiWord;const count=()=>[...document.fonts].filter(f=>f.family.startsWith('Doffi Metric Probe ')).length;const before=count();const session=createWordKernelSession({actorId:'font-dispose',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const canvas=mountVirtualizedWordCanvas(document.getElementById('host'),session,{fonts:window.wordFonts,background:false});await canvas.ready;const during=count();canvas.dispose();await session.dispose();return {before,during,after:count()};})()`);
    expect(result.during).toBe(result.before + 1); expect(result.after).toBe(result.before);
  });
  it("calibrates trace occupancy independently of asynchronous waiting", async () => {
    const stop = await startWordMeasureTrace(harness.browser);
    await harness.page.evaluate(() => { performance.mark("doffi-word-unit-start"); const start = performance.now(); while (performance.now() - start < 20) { /* known synchronous workload */ } performance.mark("doffi-word-unit-end"); });
    const trace = await stop(); expect(trace.maxMeasureTaskMs).toBeGreaterThanOrEqual(18); expect(trace.measuredTasks).toBeGreaterThan(0);
  });
  it("rejects executable source and keeps scoped document queries inside the chunk", async () => {
    const result = await harness.page.evaluate(`(()=>{const {instantiateWordNode,scopedWordDocument}=window.doffiWord;const scope=document.createElement('div'),inside=document.createElement('p'),outside=document.createElement('p');scope.append(inside);document.body.append(scope,outside);const scoped=scopedWordDocument(document,scope);let rejected=0;for(const [tagName,attributes] of [['script',{}],['span',{onclick:'alert(1)'}],['img',{src:'https://evil.test/image.png'}],['p',{style:'background:url(https://evil.test/a)'}]]){try{instantiateWordNode(document,{nodeId:'x',kind:'paragraph',tagName,attributes,properties:{},children:[]},new Map())}catch{rejected++}}const found=scoped.querySelectorAll('p').length;scope.remove();outside.remove();return {rejected,found};})()`);
    expect(result).toEqual({ rejected: 4, found: 1 });
  });
});


it("repaints native run shading on a retained page without overriding highlights",async()=>{
 await install(await store(plan('<p data-node-id="p0">shading sample</p>')));
 const result=await harness.page.evaluate<Record<string,any>>(`(async()=>{const w=window.doffiWord,session=w.createWordKernelSession({actorId:'retained-shading',store:window.testStore,clientOptions:{inlineFallback:true}});await session.open();const host=document.getElementById('host'),canvas=new w.VirtualizedWordCanvas(host,session,{background:false,fonts:window.wordFonts});try{await canvas.ready;await canvas.measureAll();await canvas.syncViewport();const page=canvas.stage.querySelector('.doffi-word-page');const update=async(format)=>{await session.formatText('p0',0,7,format);await canvas.invalidateChunks(['s0.c0']);await canvas.measureAll();await canvas.syncViewport();const run=canvas.stage.querySelector('.sdk-word-text-run');return{background:getComputedStyle(run).backgroundColor,authored:run.style.getPropertyValue('--sdk-word-authored-background'),same:page===canvas.stage.querySelector('.doffi-word-page')}};return{shaded:await update({runShading:'#aabbcc'}),highlighted:await update({background:'#ffff00'})};}finally{canvas.dispose();await session.dispose();host.replaceChildren();}})()`);
 expect(result.shaded).toMatchObject({background:"rgb(170, 187, 204)",authored:"#aabbcc",same:true});expect(result.highlighted).toMatchObject({background:"rgb(255, 255, 0)",same:true});
});
