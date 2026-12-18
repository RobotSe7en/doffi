import { readFile } from "node:fs/promises";
import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { createPresentationV3Browser, presentationV3Fixture, presentationV3StoreData } from "../shared/presentation-v3-harness.mjs";
let harness: Awaited<ReturnType<typeof createPresentationV3Browser>>;
beforeAll(async () => { harness = await createPresentationV3Browser(); }, 120000);
afterAll(async () => { await harness?.close(); });

describe("presentation v3 complete print", () => {
  it("prints current surviving slides at native dimensions, excludes comment UI and releases media without hashing", async () => {
    await harness.install((await presentationV3Fixture(3)).store);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const p=window.presentationV3, s=p.createPresentationKernelSession({actorId:'print',allowDirectCommit:true,store:testStore,clientOptions:{inlineFallback:true}});
      await s.open(); await s.deleteSlide('slide.1'); await s.addAnnotation('slide.0',{kind:'node-item',nodeId:'text-0'},'Print without comment buttons');
      const made=[],revoked=[],create=URL.createObjectURL,revoke=URL.revokeObjectURL;
      URL.createObjectURL=function(blob){const url=create.call(this,blob);made.push(url);return url};
      URL.revokeObjectURL=function(url){revoked.push(url);return revoke.call(this,url)};
      try {
        const print=await p.renderPresentationV3Print(s,{container:document.getElementById('host')}), size=s.getStyles().presentation.metadata.presentation.size;
        const result={count:print.pages.length,slideIds:print.slides.map(slide=>slide.slideId),size,
          dimensions:print.pages.map(page=>[page.getBoundingClientRect().width,page.getBoundingClientRect().height]),
          decoded:print.pages.every(page=>[...page.querySelectorAll('img')].every(image=>image.complete&&image.naturalWidth===64)),
          comments:print.element.shadowRoot.querySelectorAll('.presentation-v3-comment').length,
          inherited:print.nodePages['master-logo'],rootPages:print.nodePages['slide-root-0'],fonts:print.fonts.length,
          resident:s.assetCache.residentBytes,sha:window.__presentationV3DigestCalls};
        print.dispose();print.dispose();Object.assign(result,{made:made.length,revoked:revoked.length,remaining:s.assetCache.residentBytes,attached:print.element.isConnected});
        return result;
      } finally {URL.createObjectURL=create;URL.revokeObjectURL=revoke;await s.dispose()}
    })()`);
    expect(result.count).toBe(2); expect(result.slideIds).toEqual(["s-0", "s-2"]);
    for (const [width, height] of result.dimensions) { expect(width).toBeCloseTo(result.size.width * 4 / 3); expect(height).toBeCloseTo(result.size.height * 4 / 3); }
    expect(result.decoded).toBe(true); expect(result.comments).toBe(0); expect(result.inherited).toEqual(["presentation-v3-0", "presentation-v3-1"]);
    expect(result.rootPages).toEqual(["presentation-v3-0"]); expect(result.resident).toBeGreaterThan(0); expect(result.made).toBe(1);
    expect(result.revoked).toBe(result.made); expect(result.remaining).toBe(0); expect(result.attached).toBe(false); expect(result.sha).toBe(0);
  });
  it("enforces page, per-slide and cumulative DOM budgets and cleans a failed print", async () => {
    await harness.install((await presentationV3Fixture(3)).store);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      const p=window.presentationV3,s=p.createPresentationKernelSession({actorId:'limits',store:testStore,clientOptions:{inlineFallback:true}});await s.open();
      try {const errors=[];for(const limits of [{maxPages:2},{maxNodes:1},{maxPrintNodes:1}])try{await p.renderPresentationV3Print(s,{container:document.getElementById('host'),limits})}catch(error){errors.push(error.code)}
      await new Promise(resolve=>setTimeout(resolve,0));return {errors,children:document.getElementById('host').childElementCount,sha:window.__presentationV3DigestCalls,resident:s.assetCache.residentBytes};}finally{await s.dispose()}
    })()`);
    expect(result.errors).toEqual(["ResourceLimitExceeded", "ResourceLimitExceeded", "ResourceLimitExceeded"]);
    expect(result.children).toBe(0); expect(result.resident).toBe(0); expect(result.sha).toBe(0);
  });
  it("exposes the Presentation v3 browser bridge with physical print pages and page clips", async () => {
    const fixture = await presentationV3Fixture(3), data = await presentationV3StoreData(fixture.store), page = await harness.browser.newPage();
    try {
      await page.setContent('<!doctype html><meta charset="utf-8"><body></body>');
      await page.addScriptTag({ content: await readFile(new URL("../../../packages/render/dist/browser-script.js", import.meta.url), "utf8") });
      const result = await page.evaluate<Record<string, any>, any>(async input => {
        const bridge = (window as any).__doffiRender, mounted = await bridge.mountPresentationV3(input);
        if (!mounted.ok) return mounted;
        const prepared = await bridge.preparePrint(), clip = bridge.pageClip(1), rules = [...document.head.querySelectorAll("style")].map(style => style.textContent).join("");
        bridge.dispose(); return { ok: true, report: mounted.report, prepared: prepared.ok, clip, rules, attached: document.querySelectorAll(".presentation-v3-print").length };
      }, { manifestBase64: data.manifest, ...data.styles, chunks: data.chunks.map(chunk => ({ chunkId: chunk.id, snapshotBase64: chunk.snapshot, opLogBase64: chunk.opLog })), assets: data.assets.map(asset => ({ sha256: asset.sha256, bytesBase64: asset.data })) });
      expect(result.ok, JSON.stringify(result)).toBe(true); expect(result.prepared).toBe(true); expect(result.report.kind).toBe("presentation");
      expect(result.report.pages).toHaveLength(3); expect(result.report.slides).toHaveLength(3); expect(result.clip.width).toBeGreaterThan(0);
      expect(result.clip.height).toBeGreaterThan(0); expect(result.rules).toContain("@page presentation-v3-2"); expect(result.attached).toBe(0);
    } finally { await page.close(); }
  });
});
