import type { Page } from "@playwright/test";
import { expect } from "vitest";

export async function checkMacOfficeChrome(page: Page, word = false): Promise<void> {
  await page.setViewportSize({ width:1920, height:1080 });
  const measured = await page.evaluate(()=> {
    const box = (selector:string) => document.querySelector(selector)?.getBoundingClientRect();
    return { title:box(".wb-titlebar")?.height, tabs:box(".wb-tabs")?.height, ribbon:box(".wb-ribbon")?.height,
      paste:box('[aria-label="粘贴"] svg')?.width, font:box(".font-group")?.width, paragraph:box(".paragraph-group")?.width };
  });
  expect(measured).toMatchObject({ title:40, tabs:32, ribbon:74, paste:32 });
  if (word) {
    expect(measured).toMatchObject({ font:375, paragraph:338 });
    await page.setViewportSize({ width:1100, height:900 });
    await page.locator(".wb-style-gallery").waitFor({state:"hidden",timeout:3000});
    await page.getByRole("button",{ name:"更多样式", exact:true }).locator("svg").first().waitFor({state:"visible",timeout:3000});
  }
}
