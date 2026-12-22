import { expect, it } from "vitest";
import { projectWordRevisionView } from "../../../packages/core/src/word-v3/index.js";
import {wordStoreData} from "../shared/word-browser-harness.mjs";
import {createWordV3EditorBrowser} from "../../performance/stress/word-editor-benchmark.mjs";
import {dailyWord} from "../shared/word-v3-parity-fixture.js";

it("repaginates four revision views, keeps visible permanent endpoints and lazily navigates the source directory",async()=>{
  const {store,session}=await dailyWord(Array.from({length:100},(_,i)=>'<p data-node-id="p'+i+'">original '+i+" 内容</p>").join(""),1);
  try{
    await session.setWordOptions({trackChanges:true});
    await session.insertText("p90",0,"末尾修订");
    await session.flush();
  }finally{await session.dispose();}
  const browser=await createWordV3EditorBrowser();
  try{
    const value=await browser.page.evaluate(async data=>{
      const w=window as unknown as Record<string,any>;
      const session=w.wordV3.createWordKernelSession({actorId:"display",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});
      await session.open();
      const editor=w.WordEditorController.mountWordEditor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts}});
      try{
        await editor.ready;
        const canvas=editor.canvas,stage=canvas.stage as HTMLElement,id="s0.c0";
        const size=()=>canvas.measurePool.get(id).metrics.heightPx;
        const text=()=>Array.from(stage.querySelectorAll('[data-word-source-node="p0"]')).map(node=>node.textContent).join("");
        const original=size(),oldText=text();
        await editor.run(async()=>{
          await session.insertText("p0",0,"新增段落");
          await session.deleteText("p0",4,12);
          await session.setParagraphProperties("p0",{lineHeight:"44pt"});
          await session.insertTable("p0",3,2);
        });
        await editor.idle();
        editor.selection.set({chunkId:id,nodeId:"p0",offset:2});
        const vector=session.getVersionVector();
        const values=[];
        for(const mode of ["original","none","simple","all"]){
          await editor.setRevisionDisplay(mode);await editor.idle();
          const focus=editor.selection.range.focus;
          const spans=stage.querySelectorAll<HTMLElement>('[data-word-source-node="p0"]');
          values.push({mode,text:text(),height:size(),rows:stage.querySelectorAll("tr").length,offset:focus.offset,
            endpoint:[...spans].some(span=>Number(span.dataset.wordFrom)<=focus.offset&&Number(span.dataset.wordTo)>=focus.offset),
            markup:!!stage.querySelector("[data-word-simple-revision]")});
        }
        const after=session.getVersionVector();
        await editor.review.open();
        const cold=!session.loadedChunkIds.includes("s0.c90");
        await editor.review.navigate(-1);
        const last=editor.selection.range.focus.nodeId;
        await editor.review.current("reject");
        const remaining=session.getChunk("s0.c90").nodes.get("p90").text;
        await editor.review.navigate(1);
        const first=editor.selection.range.focus.nodeId;
        const count=canvas.element.shadowRoot.querySelectorAll("*").length;
        return {values,original,oldText,vector,after,cold,last,first,count,remaining};
      }finally{await editor.dispose();await session.dispose();}
    },await wordStoreData(store));
    const [before,final,simple,all]=value.values;
    expect(value.after).toEqual(value.vector);
    expect(before).toMatchObject({text:value.oldText,height:value.original,rows:0,offset:4});
    expect(final).toMatchObject({text:"新增段落 0 内容",rows:3,markup:false});
    expect(simple).toMatchObject({text:final!.text,rows:3,markup:true,height:final!.height});
    expect(all).toMatchObject({text:"新增段落"+value.oldText,rows:3,markup:false});
    expect(final!.height).toBeGreaterThan(before!.height);
    expect(value.values.every(mode=>mode.endpoint)).toBe(true);
    expect(value.cold).toBe(true);
    expect(value.last).toBe("p90");
    expect(value.remaining).toBe("original 90 内容");
    expect(value.first).toBe("p0");
    expect(value.count).toBeLessThan(8000);
  }finally{await browser.close();}
},30000);

it("restores only the tracked key and keeps later, orthogonal overrides through rejection and undo", async () => {
  const { session } = await dailyWord();
  const marks = (original = false) => {
    const view = session.getChunk("s0.c0")!;
    return (original ? projectWordRevisionView(view, "original") : view).nodes.get("p0")!.runs![0]!.marks;
  };
  try {
    await session.formatText("p0", 0, 2, { color: "#123456", ascii: '"Arial"' });
    await session.setWordOptions({ trackChanges: true });
    await session.formatText("p0", 0, 2, { bold: true });
    const revision = session.getChunk("s0.c0")!.records.find(r => r.field === "revisions")!;
    expect(revision.value).toMatchObject({ before: { properties: { "font-weight": "normal" } } });
    await session.setWordOptions({ trackChanges: false });
    const independent = {
      color: "#234567", ascii: '"Calibri"', eastAsia: '"FandolSong"', hyperlink: "https://example.com/",
      underline: true, underlineStyle: "double", underlineColor: "#456789", strike: true,
    };
    await session.formatText("p0", 0, 2, independent);
    expect(marks(true)).toMatchObject({ ...independent, bold: false });
    expect(marks()).toMatchObject({ ...independent, bold: true });
    await session.reviewRevisions("all", "reject");
    expect(marks()).toMatchObject({ ...independent, bold: false });
    await session.undo();
    expect(marks()).toMatchObject({ ...independent, bold: true });
    expect(marks(true)).toMatchObject({ ...independent, bold: false });
  } finally { await session.dispose(); }
});

it("honors native style and language before attributes without resetting unrelated marks", async () => {
  const { session } = await dailyWord('<p data-node-id="p0"><span data-node-id="run" style="font-style:italic" lang="en-US">Text</span></p>', 1, files => {
    const metadata = JSON.parse(new TextDecoder().decode(files.get("metadata.json")));
    metadata.word.revisions = [{
      nodeId: "run", sourceId: "1", revisionId: "format-run", kind: "format", property: "run",
      before: { attributes: { style: "font-style:normal", lang: "fr-FR" } },
    }];
    files.set("metadata.json", new TextEncoder().encode(JSON.stringify(metadata)));
  });
  try {
    const independent = { ascii: '"Arial"', color: "#123456", hyperlink: "https://example.com/", strike: true, underline: true };
    await session.formatText("p0", 0, 4, { ...independent, langVal: "de-DE" });
    const view = session.getChunk("s0.c0")!;
    const run = projectWordRevisionView(view, "original").nodes.get("p0")!.runs![0]!;
    expect(run.marks).toMatchObject({ ...independent, italic: false, langVal: "fr-FR" });
    expect(run.path[0]?.attributes).toMatchObject({ style: "font-style:normal", lang: "fr-FR" });
    expect(view.nodes.get("p0")!.runs![0]!.marks).toMatchObject({ ...independent, italic: true, langVal: "de-DE" });
  } finally { await session.dispose(); }
});

it("restores a tracked underline while retaining an independently edited strike and underline color", async () => {
  const { session } = await dailyWord();
  try {
    await session.formatText("p0", 0, 2, { underline: true, underlineStyle: "double" });
    await session.setWordOptions({ trackChanges: true });
    await session.formatText("p0", 0, 2, { underline: false });
    await session.setWordOptions({ trackChanges: false });
    await session.formatText("p0", 0, 2, { strike: true, underlineColor: "#123456" });
    const expected = { underline: true, underlineStyle: "double", strike: true, underlineColor: "#123456" };
    const view = projectWordRevisionView(session.getChunk("s0.c0")!, "original");
    expect(view.nodes.get("p0")!.runs![0]!.marks).toMatchObject(expected);
    await session.reviewRevisions("all", "reject");
    expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks).toMatchObject(expected);
  } finally { await session.dispose(); }
});
