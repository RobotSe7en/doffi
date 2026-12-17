import { afterAll, beforeAll, describe, expect, it } from "vitest";
import { createPresentationV3Browser, presentationV3Fixture } from "../../editor/tests/presentation-v3-harness.mjs";
import type { KernelValue, PresentationSharedData, PresentationSourceNode } from "@doffi/core";
let harness: Awaited<ReturnType<typeof createPresentationV3Browser>>;
beforeAll(async () => { harness = await createPresentationV3Browser(); }, 120000);
afterAll(async () => { await harness?.close(); });
describe("presentation v3 native background and textbox fit", () => {
  it("inherits wipes only in the show, advances on click and removes the old surface on exit", async () => {
    const fixture = await presentationV3Fixture(3), styles = await fixture.store.readStyles();
    const extension = styles.tokens.presentation!, shared = structuredClone(extension.data) as unknown as PresentationSharedData;
    const wipe = (node: PresentationSourceNode): PresentationSourceNode => node.kind !== "element" ? node : ({
      ...node, children: node.children.map(wipe),
      attributes: node.attributes["data-office-kind"] === "layout"
        ? { ...node.attributes, "data-office-wipe": "r" } : node.attributes,
    });
    await fixture.store.writeStyles({ ...styles.tokens, presentation: { ...extension,
      data: { ...shared, shell: wipe(shared.shell) } as unknown as KernelValue } }, styles.themeCss);
    await harness.install(fixture.store);
    const result = await harness.page.evaluate(`(async () => {
      const p = window.presentationV3, s = p.createPresentationKernelSession({actorId:'show',store:testStore,clientOptions:{inlineFallback:true}});
      await s.open();
      const e = p.mountPresentationV3Editor(document.getElementById('host'), s);
      const stage = e.stage, old = () => stage.root.querySelector('.presentation-v3-outgoing');
      try {
        await e.ready;
        await e.showSlide(1);
        const editing = !!old();
        await e.showSlide(0);
        await e.setPresentationMode(true);
        const next = new Promise(resolve => stage.onSlide(resolve));
        stage.slide.click();
        await next;
        const animation = old()?.getAnimations()[0];
        const result = { editing, index: e.getState().activeSlideIndex, inert: old()?.inert,
          duration: animation?.effect.getTiming().duration, active: stage.mountedSlideCount };
        await e.showSlide(0);
        result.back = !!old();
        await e.showSlide(1);
        await e.setPresentationMode(false);
        result.exit = !!old();
        return result;
      } finally { e.dispose(); await s.dispose(); }
    })()`);
    expect(result).toEqual({editing:false, index:1, inert:true, duration:500, active:1, back:false, exit:false});
  });
  it("reports a failed automatic slide change once and preserves its rejection for settled", async () => {
    await harness.install((await presentationV3Fixture(13)).store);
    const result = await harness.page.evaluate(`(async () => {
      const p = window.presentationV3, s = p.createPresentationKernelSession({ actorId: 'stage', store: testStore, clientOptions: { inlineFallback: true } });
      await s.open();
      const errors = [], stage = p.mountPresentationV3Stage(document.getElementById('host'), s, {
        prewarm: false, initialSlide: 1, onError: e => errors.push(e.message)
      });
      try {
        await stage.ready;
        for (let i = 2; i <= 12; i++) await stage.showSlide(i);
        stage.builder.build = () => { throw new Error('slide failed'); };
        // Losing the selected page schedules a refresh on the first page.
        await s.deleteSlide('slide.12');
        const rejection = await stage.settled().then(() => 'resolved', e => e.message);
        await new Promise(resolve => setTimeout(resolve, 0));
        return { rejection, errors };
      } finally { stage.dispose(); await s.dispose(); }
    })()`);
    expect(result).toEqual({ rejection: "slide failed", errors: ["slide failed"] });
  });
  it("paints the inherited direct-image master background using its authorized CAS reference", async () => {
    const fixture = await presentationV3Fixture(3), styles = await fixture.store.readStyles(), extension = styles.tokens.presentation!, shared = structuredClone(extension.data) as unknown as PresentationSharedData;
    const add = (node: PresentationSourceNode): PresentationSourceNode => node.kind === "element" ? { ...node, children: node.attributes["data-node-id"] === "master-root-default" ? [...node.children, { kind: "element", tagName: "img", attributes: { "data-office-background-image": "true", src: "assets/image.png" }, children: [] }] : node.children.map(add) } : node;
    await fixture.store.writeStyles({ ...styles.tokens, presentation: { ...extension, data: { ...shared, shell: add(shared.shell) } as unknown as KernelValue } }, styles.themeCss + '\n[data-node-id="master-root-default"]{--office-fill-kind:image}'); await harness.install(fixture.store);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{const p=window.presentationV3,s=p.createPresentationKernelSession({actorId:'background',store:testStore,clientOptions:{inlineFallback:true}});await s.open();const stage=p.mountPresentationV3Stage(document.getElementById('host'),s,{prewarm:false});await stage.ready;await stage.settled();const image=stage.slide.querySelector('img[data-presentation-background]');const result={present:!!image,width:image?.naturalWidth,source:stage.scene.background?.sha256,sha:window.__presentationV3DigestCalls};stage.dispose();await s.dispose();return result})()`);
    expect(result.present).toBe(true); expect(result.width).toBe(64); expect(result.source).toBe(fixture.imageSha256); expect(result.sha).toBe(0);
  });
  it("applies native fontScale and lineSpacingReduction without changing source properties", async () => {
    await harness.install((await presentationV3Fixture(3)).store);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{const p=window.presentationV3,s=p.createPresentationKernelSession({actorId:'scale',store:testStore,clientOptions:{inlineFallback:true}});await s.open();const id=await s.insertObject('slide.0',{object:{kind:'text',nodeId:'scaled-text',text:{autoFit:'none',fontScale:.5,lineSpacingReduction:.25}},text:'字号与行距',attributes:{style:'font-size:32px;line-height:40px'},geometry:{x:20,y:20,width:300,height:120}});const stage=p.mountPresentationV3Stage(document.getElementById('host'),s,{prewarm:false});await stage.ready;const content=stage.objectElement(id).querySelector('[data-presentation-text-object]'),run=content.querySelector('span')??content.querySelector('p'),style=getComputedStyle(run),source=s.getSlide('slide.0').nodes.get(id).properties.object;const result={size:parseFloat(style.fontSize),line:parseFloat(style.lineHeight),source,scale:Number(content.dataset.presentationFontScale),sha:window.__presentationV3DigestCalls};stage.dispose();await s.dispose();return result})()`);
    expect(result.scale).toBe(.5); expect(result.size).toBe(16); expect(result.line).toBeGreaterThan(0); expect(result.line).toBeLessThan(20); expect(result.source.text).toMatchObject({ autoFit: "none", fontScale: .5, lineSpacingReduction: .25 }); expect(result.sha).toBe(0);
  });
  it("shrinks normal-fit text and expands shape-fit geometry through view-only layout", async () => {
    await harness.install((await presentationV3Fixture(3)).store);
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{const p=window.presentationV3,s=p.createPresentationKernelSession({actorId:'fit',store:testStore,clientOptions:{inlineFallback:true}});await s.open();for(const mode of ['normal','shape'])await s.insertObject('slide.0',{object:{kind:'text',nodeId:'fit-'+mode,text:{autoFit:mode,fontScale:1,lineSpacingReduction:0}},text:'长文本自动适配 ABC '.repeat(30),attributes:{style:'font-size:28px;line-height:36px'},geometry:{x:20,y:20,width:120,height:30}});const stage=p.mountPresentationV3Stage(document.getElementById('host'),s,{prewarm:false});await stage.ready;const normal=stage.objectElement('fit-normal'),shape=stage.objectElement('fit-shape'),content=normal.querySelector('[data-presentation-text-object]');const result={normalScale:Number(content.dataset.presentationFontScale),shapeHeight:parseFloat(shape.style.height),sourceHeight:s.getSlide('slide.0').nodes.get('fit-shape').attributes['data-office-height'],sha:window.__presentationV3DigestCalls};stage.dispose();await s.dispose();return result})()`);
    expect(result.normalScale).toBeLessThan(1); expect(result.shapeHeight).toBeGreaterThan(30); expect(result.sourceHeight).toBe("30"); expect(result.sha).toBe(0);
  });
});
