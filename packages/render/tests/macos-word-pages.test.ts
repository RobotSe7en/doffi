import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";

it("MAC-PAGES preserves every paragraph and the inline manual page break in preview, editing and physical print", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-pages", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(new Uint8Array(readFileSync("examples/docx/05-long-page-break.docx")), store, { documentId: "mac-pages" });
  const h = await createMacosWordBrowser();
  try {
    const result = await h.page.evaluate(async data => {
      const w = window as any, s = w.wordV3.createWordKernelSession({ actorId: "pages", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } });
      await s.open();
      const fonts = w.wordV3Fonts, editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session:s, mode:"readonly", canvas:{background:false,fonts} });
      await editor.ready;
      await editor.canvas.measureAll();
      const pages = async () => {
        const texts: string[] = [];
        for (let i=0;i<editor.canvas.layout.pageCount();i++) {
          await editor.canvas.jumpToPage(i); await editor.idle();
          const page = editor.canvas.stage.querySelector('[data-word-page-index="'+i+'"]');
          texts.push(page.querySelector(".word-v3-body").innerText);
        }
        return texts;
      };
      const preview=await pages(); editor.setMode("edit"); await editor.idle();
      const edit=await pages(), print=await w.wordV3.renderWordV3Print(s,{fonts});
      const paper=print.pages.map((page:HTMLElement)=>page.querySelector<HTMLElement>(".word-v3-body")!.innerText);
      const undo=s.canUndo;
      print.dispose(); await editor.dispose(); await s.dispose();
      return {preview,edit,paper,undo};
    },await wordStoreData(store));
    expect(result.undo).toBe(false);
    for (const texts of [result.preview,result.edit,result.paper]) {
      expect(texts.join("").replace(/\s/g, "").match(/第\d+段/g)).toEqual(Array.from({length:40},(_,i)=>"第"+(i+1)+"段"));
      expect(texts.length).toBeGreaterThanOrEqual(3);
      expect(texts.at(-2)).toContain("明确分页前");
      expect(texts.at(-1)).toContain("明确分页后");
      expect(texts.at(-1)).not.toContain("明确分页前");
    }
  } finally {await h.close();}
});
