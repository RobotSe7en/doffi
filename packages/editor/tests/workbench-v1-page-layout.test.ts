import { mkdir, readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import {
  createWorkbenchV3Browser,
  workbenchRepository,
  reactWorkbenchTestHelpers,
} from "./workbench-v3-harness.js";

it("keeps source paragraph spacing and list indents exactly once in preview, editing and print", async () => {
  const bytes = await readFile(
    workbenchRepository + "/examples/docx/01-text-numbering.docx",
  );
  const h = await createWorkbenchV3Browser({
    viewport: { width: 768, height: 960 },
    entry: `
${reactWorkbenchTestHelpers}
import {InMemoryChunkStore,createWordKernelSession} from "@doffi/core";
import {importDocxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/docx-chunk-codec.ts")};
import {WordWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};
import {renderWordV3Print} from "@doffi/render";
window.start=async()=>{
 const store=new InMemoryChunkStore({formatVersion:2,documentId:"visual-source",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
 await importDocxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(bytes.toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"visual-source"});
 const session=createWordKernelSession({store,actorId:"visual",clientOptions:{inlineFallback:true}});await session.open();
 const fonts=[{family:"Doffi Sans SC",aliases:["Noto Sans CJK SC"],fallbackOnly:true,load:()=>fetch("/fonts/sans-regular.woff2").then(r=>r.arrayBuffer())}];
 const adapter=mountReactWorkbench(document.getElementById("host"),WordWorkbench,{session,mode:"readonly",fonts});await adapter.handle.ready;
 window.visual={store,session,adapter,fonts,renderWordV3Print};
};`,
  });
  try {
    await h.page.evaluate(async () => {
      await (window as any).start();
    });
    for (const mode of ["readonly", "edit"]) {
      const geometry = await h.page.evaluate(async (mode) => {
        const { adapter } = (window as any).visual;
        adapter.update({ mode });
        const wb = adapter.handle;
        await wb.editor.idle();
        const stage = wb.editor.canvas.stage,
          paper = stage.querySelector(".word-v3-page").getBoundingClientRect();
        const paragraphs = [
          ...stage.querySelectorAll("h1[data-node-id],p[data-node-id]"),
        ].map((node: any) => {
          const r = node.getBoundingClientRect();
          return {
            text: node.textContent,
            x: r.x - paper.x,
            y: r.y - paper.y,
            h: r.height,
            w: r.width,
            font: getComputedStyle(node).font,
          };
        });
        const bold = stage.querySelector('[data-node-id="n11"]'),
          italic = stage.querySelector('[data-node-id="n12"]');
        return {
          paper: { x: paper.x, y: paper.y, w: paper.width },
          paragraphs,
          bold: getComputedStyle(bold).fontWeight,
          italic: getComputedStyle(italic).fontStyle,
        };
      }, mode);
      expect(geometry.paper.x).toBe(24);
      expect(geometry.paragraphs[0]!.x).toBe(96);
      expect(geometry.paragraphs[0]!.y).toBe(96);
      expect(
        geometry.paragraphs[1]!.y -
          geometry.paragraphs[0]!.y -
          geometry.paragraphs[0]!.h,
      ).toBeCloseTo(8, 1);
      expect(geometry.paragraphs[2]!.x).toBe(144);
      expect(geometry.paragraphs[3]!.x).toBe(168);
      expect(geometry.paragraphs[2]!.w).toBeCloseTo(
        geometry.paragraphs[0]!.w - 48,
        1,
      );
      expect(geometry.bold).toBe("700");
      expect(geometry.italic).toBe("italic");
    }
    await mkdir(workbenchRepository + "/.cache/v1-full-page", {
      recursive: true,
    });
    await h.page.screenshot({
      path: workbenchRepository + "/.cache/v1-full-page/word-layout.jpg",
      type: "jpeg",
      quality: 90,
    });
    const print = await h.page.evaluate(async () => {
      const v = (window as any).visual;
      const result = await v.renderWordV3Print(v.session, {
        document,
        fonts: v.fonts,
      });
      try {
        const page = result.pages[0],
          b = page.getBoundingClientRect(),
          p = page
            .querySelector('[data-node-id="n13"]')
            .getBoundingClientRect();
        return { pages: result.pages.length, indent: p.x - b.x };
      } finally {
        result.dispose();
      }
    });
    expect(print.pages).toBe(1);
    expect(print.indent).toBeCloseTo(144, 1);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
}, 60000);

it("keeps one slide mounted while the Office plane shows native notes, document comments and replies", async () => {
  const bytes = await readFile(
    workbenchRepository + "/examples/pptx/13-multi-slide.pptx",
  );
  const h = await createWorkbenchV3Browser({
    viewport: { width: 768, height: 960 },
    entry: `
 ${reactWorkbenchTestHelpers}
 import {InMemoryChunkStore,createPresentationKernelSession} from "@doffi/core";
 import {importPptxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/pptx-chunk-codec.ts")};
 import {PresentationWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx")};
 window.start=async()=>{const store=new InMemoryChunkStore({formatVersion:2,documentId:"visual-ppt",kind:"presentation",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importPptxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(bytes.toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"visual-ppt"});const session=createPresentationKernelSession({store,actorId:"visual",clientOptions:{inlineFallback:true}});await session.open();const adapter=mountReactWorkbench(document.getElementById("host"),PresentationWorkbench,{session,mode:"edit"});await adapter.handle.ready;window.visual={session,adapter};};`,
  });
  try {
    await h.page.evaluate(async () => {
      await (window as any).start();
    });
    const result = await h.page.evaluate(() => {
      const stage = (window as any).visual.adapter.handle.editor.stage,
        paper = stage.slide.getBoundingClientRect(),
        plane = stage.root.querySelector(".presentation-v3-document"),
        notes = stage.root.querySelector(".sdk-ppt-notes");
      return {
        count: stage.mountedSlideCount,
        scale: stage.scale,
        width: paper.width,
        height: paper.height,
        notes: !!notes,
        classic: plane.textContent.includes("经典批注：补充交付细节。"),
        modern: plane.textContent.includes("现代批注：object"),
        reply: plane.textContent.includes("回复：已记录。"),
        notesGap: notes.getBoundingClientRect().top - paper.bottom,
      };
    });
    expect(result).toEqual({
      count: 1,
      scale: 0.5,
      width: 640,
      height: 360,
      notes: true,
      classic: true,
      modern: true,
      reply: true,
      notesGap: 12,
    });
    await h.page
      .getByRole("slider", { name: "幻灯片缩放", exact: true })
      .press("End");
    expect(
      await h.page.evaluate(
        () => (window as any).visual.adapter.handle.editor.stage.scale,
      ),
    ).toBe(4);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
}, 60000);
