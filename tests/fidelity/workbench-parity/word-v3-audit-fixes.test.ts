import { expect, it } from "vitest";
import { createWorkbenchV3Browser, reactWorkbenchTestHelpers, workbenchRepository } from "../shared/workbench-v3-harness.js";

it("repaints only affected thumbnails after typing, repagination, theme and margin changes", async () => {
  const harness = await createWorkbenchV3Browser({ entry: `
    ${reactWorkbenchTestHelpers}
    import * as sdk from "@doffi/core"; import * as source from "@doffi/core/internal"; const core = { ...sdk, ...source };
    import { WordWorkbench } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};
    window.mountWord = async () => {
      const files = new Map(core.createWordDocumentSource({documentId:"word-preview"}));
      const html = new TextDecoder().decode(files.get("content.html"));
      const body = Array.from({length:220}, (_,i)=>'<p style="break-before:page" data-node-id="p'+i+'">Page-'+i+'</p>').join("");
      files.set("content.html", new TextEncoder().encode(html.replace(/<p data-node-id="paragraph-1"[^>]*><\\/p>/,body)));
      const plan = core.createWordChunkPlan(core.openDocument(files,{kind:"document"}),{blocksPerChunk:1});
      const store = new core.InMemoryChunkStore(plan.manifest);
      await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);
      for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),0);
      const session = core.createWordKernelSession({actorId:"preview",store,clientOptions:{inlineFallback:true}});
      await session.open();
      const errors=[];
      const adapter = mountReactWorkbench(document.getElementById("host"),WordWorkbench,{
        session,mode:"edit",canvas:{background:false},onError:error=>errors.push(error.message),
      });
      const wb = adapter.handle;
      await wb.ready;
      await wb.executeCommand("outline");
      const editor = wb.editor;
      await editor.idle();
      window.word = { adapter, editor, session, errors };
    };
  ` });
  try {
    const { page } = harness;
    await page.evaluate(() => (window as any).mountWord());
    await page.getByRole("tablist", { name: "导航窗格" }).getByRole("tab", { name: "页面" }).click();
    await page.getByRole("navigation", { name: "页面缩略图" }).locator("canvas").first().waitFor();
    const result = await page.evaluate(async () => {
      const { adapter, editor, session, errors } = (window as any).word;
      const canvas = editor.canvas;
      const frames = () => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));
      const settle = async () => {
        await editor.idle();
        // A newly measured band can request another chunk on the next
        // React pass. Wait for the mounted thumbnails to settle as well.
        let version;
        do {
          version = canvas.layout.version;
          await frames();
          await frames();
        } while (canvas.measurePool.pendingCount || canvas.layout.version !== version ||
          visible().some((_, i) => canvas.layout.page(i).chunkSlices.some((s: any) =>
            !canvas.measurePool.get(s.chunkId))));
      };
      const paints = new Set<number>();
      const visible = () => [...document.querySelectorAll(".wb-word-page-preview canvas")];
      const fill = CanvasRenderingContext2D.prototype.fillRect;
      const query = Element.prototype.querySelectorAll;
      let scans = 0;
      try {
        await settle();
        const cold = Array.from({ length: 100 }, (_, i) => "s0.c" + (i + 120));
        await session.ensureChunksLoaded(cold);
        Element.prototype.querySelectorAll = function(this: Element, selector: string) {
          if (selector === "[data-word-chunk-id]") scans++;
          return query.call(this, selector);
        } as typeof query;
        const start = performance.now();
        const released = (await session.releaseReadChunks([...cold, "s0.c1"])).length;
        const releaseMs = performance.now() - start;
        Element.prototype.querySelectorAll = query;
        CanvasRenderingContext2D.prototype.fillRect = function(...args) {
          if (this.canvas.closest(".wb-word-page-preview")) paints.add(visible().indexOf(this.canvas));
          fill.apply(this, args);
        };
        const edit = async (action: () => Promise<void>) => {
          paints.clear();
          await editor.run(action);
          await settle();
          return [...paints].sort((a, b) => a - b);
        };
        const mapping = () => visible().map((_, i) => canvas.layout.page(i).chunkSlices.map((s: any) =>
          [s.chunkId, i - canvas.layout.firstPageForChunk(s.chunkId), s.offsetPx, s.topPx, s.heightPx]));
        const before = mapping();
        const typing = await edit(() => session.insertText("p0", 0, "A"));
        const after = mapping();
        const flow = await edit(() => session.insertText("p0", 0, "长文跨页 ".repeat(900)));
        const shifted = mapping();
        const theme = await edit(() => session.setWordOptions({ theme: { minorLatin: "Georgia" } }));
        const metadata = session.getStyles().word.metadata, section = metadata.sections[0];
        const setup = section.pageSetup ?? metadata.pageSetup;
        const margins = await edit(() => session.setWordSection(section.sectionId, {
          pageSetup: { ...setup, margins: { ...setup.margins, left: setup.margins.left + 10 } },
        }));
        return { before, after, shifted, typing, flow, theme, margins, errors, scans, released, releaseMs };
      } finally {
        Element.prototype.querySelectorAll = query;
        CanvasRenderingContext2D.prototype.fillRect = fill;
        await adapter.dispose();
        await session.dispose();
      }
    });
    const { typing, flow, theme, margins, scans, released, releaseMs } = result;
    console.log("Word preview audit", { typing, flow, theme, margins, scans, released, releaseMs });
    expect(harness.errors).toEqual([]);
    expect(result.errors).toEqual([]);
    expect(result.scans).toBe(0);
    expect(result.released).toBe(100);
    expect(result.before.length).toBeGreaterThan(2);
    expect(result.after).toEqual(result.before);
    const containing = result.before.flatMap((slices, i) => slices.some((s: string[]) => s[0] === "s0.c0") ? [i] : []);
    expect(containing.length).toBeLessThan(result.before.length);
    expect(result.typing).toEqual(containing);
    const shifted = result.shifted.flatMap((slices, i) => JSON.stringify(slices) !== JSON.stringify(result.after[i]) ? [i] : []);
    expect(shifted.some(i => !containing.includes(i))).toBe(true);
    expect(result.flow).toEqual(expect.arrayContaining(shifted));
    const visible = result.shifted.map((_, i) => i);
    expect(result.theme).toEqual(visible);
    expect(result.margins).toEqual(visible);
  } finally { await harness.close(); }
}, 30_000);
