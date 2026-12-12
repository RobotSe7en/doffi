import { expect, it } from "vitest";
import {wordStoreData} from "../../../scripts/word-v3-browser-harness.mjs";
import {createWordV3EditorBrowser} from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import {dailyWord} from "../../core/tests/word-v3-parity-fixture.js";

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
      const editor=w.WordV3Editor.mountWordV3Editor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts}});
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
