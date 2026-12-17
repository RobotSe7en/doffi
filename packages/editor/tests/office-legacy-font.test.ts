import { expect, it } from "vitest";
import { createWorkbenchV3Browser } from "./workbench-v3-harness.js";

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
