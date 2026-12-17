import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";

it("uses the exact local GB2312 face before a hosted modern alias on a Chinese source run", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { resolvePreviewFontsInScope } from "@doffi/render";
    window.probe = async () => {
      const bytes = await (await fetch("/fonts/serif-regular.woff2")).arrayBuffer();
      document.fonts.add(await new FontFace("FangSong_GB2312", bytes).load());
      const span = document.createElement("span");
      span.style.fontFamily = '"仿宋_GB2312"';
      span.textContent = "中文字体";
      document.body.append(span);
      const hosted = new Map([["仿宋_gb2312", {family:"FangSong", equivalentAliases:true}]]);
      return resolvePreviewFontsInScope(document,document.body,"span",undefined,hosted);
    };`});
  try {
    const fonts = await h.page.evaluate(() => (window as any).probe());
    expect(fonts).toContainEqual(expect.objectContaining({
      requestedFamily:"仿宋_GB2312", selectedFamily:"FangSong_GB2312", substituted:false,
    }));
  } finally { await h.close(); }
});

it("paints single-weight Song script in the run's ink without thickening normal or Latin text", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { decorate } from ${JSON.stringify(workbenchRepository + "/packages/render/src/decorate.ts")};
    window.probe = () => {
      const story = document.createElement("section");
      story.dataset.officeStory = "textBox";
      story.innerHTML =
        '<p><span data-word-run style="font:700 35pt SimSun;color:red;letter-spacing:4pt">通知</span>' +
        '<span data-word-run style="font:400 35pt SimSun;color:red">普通</span>' +
        '<span data-word-run style="font:700 18px SimSun"><span data-sdk-word-script-view>标题</span>' +
        '<span data-sdk-word-script-view style="font-family:Arial">ABC</span></span>' +
        '<span data-word-run style="font:700 35pt SimSun;--word-run-native-w:90;letter-spacing:-1pt">测试</span>' +
        '<span data-word-run style="font:700 22pt SimSun;--word-run-native-w:110">测试</span></p>';
      document.body.append(story);
      decorate(document, {tables:[],stories:[],fields:[]}, story);
      return [...story.querySelectorAll("span")].map(s => {
        const c = getComputedStyle(s);
        return { ink:c.webkitTextStrokeColor, stroke:parseFloat(c.webkitTextStrokeWidth),
          spacing:parseFloat(c.letterSpacing), weight:c.fontWeight, text:s.textContent };
      });
    };`});
  try {
    const values = await h.page.evaluate(() => (window as any).probe());
    expect(values[0]).toMatchObject({ink:"rgb(255, 0, 0)",weight:"700",text:"通知"});
    expect(values[0].stroke).toBeCloseTo(1.1, 1);
    expect(values[0].spacing).toBeCloseTo(11.6, 1);
    expect(values[1].stroke).toBe(0);
    expect(values[2].stroke).toBe(0);
    expect(values[3].stroke).toBeCloseTo(.63, 1);
    expect(values[4].stroke).toBe(0);
    expect((35 * 4 / 3 + values[5].spacing) * .9).toBeCloseTo(39.99, 2);
    expect((22 * 4 / 3 + values[6].spacing) * 1.1).toBeCloseTo(32.656, 2);
  } finally { await h.close(); }
});
