import { afterAll, beforeAll, expect, it } from "vitest";
import { createServer } from "vite";
import type { ViteDevServer } from "vite";
import { chromium } from "@playwright/test";
import type { Browser, Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { resolve } from "node:path";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { InMemoryChunkStore, InMemoryWorkbookChunkStore, createWordKernelSession, createWorkbookKernelSession, createPresentationKernelSession } from "@doffi/core";
import { importDocxToChunkedPackage, importXlsxToChunkedPackage, importPptxToChunkedPackage } from "@doffi/office";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { tinyPng } from "../shared/tiny-png.js";

const repository = fileURLToPath(new URL("../../../", import.meta.url));
let server: ViteDevServer, browser: Browser, origin = "";
beforeAll(async () => {
  const host = process.env.DOFFI_LAN_HOST?.trim() || "doffi.lan";
  server = await createServer({ root: resolve(repository, "apps/playground"), configFile: resolve(repository, "apps/playground/vite.config.ts"), logLevel: "error", server: { host: host === "doffi.lan" ? "127.0.0.1" : host, allowedHosts: [host], port: 0 } });
  await server.listen();
  const address = server.httpServer!.address(); if (!address || typeof address === "string") throw new Error("Missing Playground listener.");
  origin = `http://${host}:${address.port}`;
  const executablePath = resolveLocalBrowserExecutable();
  browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}), args: ["--no-proxy-server", "--host-resolver-rules=MAP doffi.lan 127.0.0.1"] });
}, 120000);
afterAll(async () => { await browser?.close(); await server?.close(); });

it.each([
  ["Word", "docx", "examples/docx/01-text-numbering.docx"],
  ["Excel", "xlsx", "examples/xlsx/03-structure.xlsx"],
  ["PPT", "pptx", "examples/pptx/13-multi-slide.pptx"],
] as const)("opens %s files from the header and from a closing file menu", async (kind, extension, path) => {
  const {page,errors}=await open(kind);
  try {
    const bytes=await readFile(resolve(repository,path));
    const headerChooser=page.waitForEvent("filechooser");
    await page.getByRole("button",{name:"选择本地文件",exact:true}).click();
    const header=await headerChooser;
    expect(await header.element().evaluate(element=>element.isConnected)).toBe(true);
    await header.setFiles({name:`header-open.${extension}`,mimeType:"application/octet-stream",buffer:bytes});
    await expect.poll(()=>page.locator(".wb-title-heading h1").textContent()).toBe(`header-open.${extension}`);
    await expect.poll(async()=>({enabled:await page.locator(".wb-open").isEnabled(),alerts:await page.getByRole("alert").allTextContents(),errors}),{timeout:10000}).toEqual({enabled:true,alerts:[],errors:[]});
    await page.getByRole("button",{name:"文件菜单",exact:true}).click();
    const menuChooser=page.waitForEvent("filechooser");
    await page.getByRole("menu",{name:"文件菜单",exact:true}).locator('[data-command-id="open"]').click();
    const menu=await menuChooser;
    expect(await menu.element().evaluate(element=>element.isConnected)).toBe(true);
    await menu.setFiles({name:`menu-open.${extension}`,mimeType:"application/octet-stream",buffer:bytes});
    await expect.poll(()=>page.locator(".wb-title-heading h1").textContent()).toBe(`menu-open.${extension}`);
    await expect.poll(async()=>({enabled:await page.locator(".wb-open").isEnabled(),alerts:await page.getByRole("alert").allTextContents(),errors}),{timeout:10000}).toEqual({enabled:true,alerts:[],errors:[]});
    expect(errors).toEqual([]);
  } finally {await page.close();}
});

it("keeps the first two thumbnails clickable while the slide actions are visible", async () => {
  const { page, errors } = await open("PPT");
  try {
    const nav = page.locator(".doffi-presentation-thumbnails");
    await page.getByLabel("Presentation 打开本地 PPTX", { exact: true }).setInputFiles(resolve(repository, "examples/pptx/13-multi-slide.pptx"));
    await expect.poll(() => page.locator(".wb-title-heading h1").textContent()).toBe("13-multi-slide.pptx");
    const actions = page.locator(".wb-ppt-rail-actions");
    for (const index of [2, 1]) {
      const button = nav.getByRole("button", { name: "幻灯片 " + index, exact: true });
      await button.hover();
      await expect.poll(() => actions.evaluate(element => getComputedStyle(element).opacity)).toBe("1");
      await button.click({ timeout: 3000 });
      await expect.poll(() => button.getAttribute("aria-current")).toBe("true");
    }
    expect(errors).toEqual([]);
  } finally { await page.close(); }
});

it("drags and undoes a slide object when its imported notes also contain placeholders", async () => {
  const { page, errors } = await open("PPT");
  try {
    await page.getByLabel("Presentation 打开本地 PPTX", { exact: true }).setInputFiles(resolve(repository, "examples/pptx/13-multi-slide.pptx"));
    await expect.poll(() => page.locator(".wb-title-heading h1").textContent()).toBe("13-multi-slide.pptx");
    await page.locator(".wb-open:enabled").waitFor({ timeout: 10000 });
    const body = page.locator(".doffi-presentation-slide .doffi-presentation-text").first();
    await body.waitFor();
    const start = await body.boundingBox();
    if (!start) throw new Error("The body text object is not visible");
    const x = start.x + start.width / 2, y = start.y + start.height / 2;
    await page.mouse.move(x, y);
    await page.mouse.down();
    await page.mouse.move(x + 24, y + 12, { steps: 4 });
    await page.mouse.up();
    const undo = quickAction(page, "撤销");
    await expect.poll(() => undo.isEnabled()).toBe(true);
    const offset = () => body.evaluate((element, left) => element.getBoundingClientRect().left - left, start.x);
    await expect.poll(offset).toBeCloseTo(24, 0);
    await undo.click();
    await expect.poll(offset).toBeCloseTo(0, 0);
    expect(await page.getByRole("alert").allTextContents()).toEqual([]);
    expect(errors).toEqual([]);
  } finally { await page.close(); }
});

it("opens a PPTX with a handout master in the Playground and preserves it on download", async () => {
  const parts = new Map(readDocumentZip(await readFile(resolve(repository, "examples/pptx/01-rich-text.pptx"))));
  const encoder = new TextEncoder(), decoder = new TextDecoder();
  const relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const insert = (path: string, before: string, xml: string) => {
    const source = decoder.decode(parts.get(path));
    expect(source).toContain(before);
    parts.set(path, encoder.encode(source.replace(before, xml + before)));
  };
  insert("ppt/presentation.xml", "<p:sldIdLst>", '<p:handoutMasterIdLst><p:handoutMasterId r:id="print"/></p:handoutMasterIdLst>');
  insert("ppt/_rels/presentation.xml.rels", "</Relationships>", `<Relationship Id="print" Type="${relationships}/handoutMaster" Target="print/print.xml"/>`);
  insert("[Content_Types].xml", "</Types>", '<Override PartName="/ppt/print/print.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml"/>');
  parts.set("ppt/print/print.xml", encoder.encode('<p:handoutMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:handoutMaster>'));
  parts.set("ppt/print/_rels/print.xml.rels", encoder.encode(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="theme" Type="${relationships}/theme" Target="../theme/theme1.xml"/></Relationships>`));
  const buffer = Buffer.from(writeOpcZip(parts));
  const empty = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "handout", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await expect(importPptxToChunkedPackage(buffer, empty(), { documentId: "handout" })).rejects.toThrow(/handout/i);
  const { page, errors } = await open("PPT");
  try {
    await page.getByLabel("Presentation 打开本地 PPTX", { exact: true }).setInputFiles({ name: "handout.pptx", mimeType: "application/octet-stream", buffer });
    await expect.poll(() => page.locator(".wb-title-heading h1").textContent()).toBe("handout.pptx");
    await page.locator(".wb-open:enabled").waitFor({ timeout: 10000 });
    await page.locator(".doffi-presentation-slide .doffi-presentation-text").first().waitFor();
    const bytes = await download(page, "PPTX");
    await importPptxToChunkedPackage(bytes, empty(), { documentId: "handout", mode: "compatible" });
    const saved = readDocumentZip(bytes);
    expect(decoder.decode(saved.get("ppt/_rels/presentation.xml.rels"))).toContain(relationships + "/handoutMaster");
    expect([...saved.values()].some(part => decoder.decode(part).includes("<p:handoutMaster "))).toBe(true);
    expect(await page.getByRole("alert").allTextContents()).toEqual([]);
    expect(errors).toEqual([]);
  } finally { await page.close(); }
});

it("keeps homepage navigation and GitHub clickable and announces one file error",async()=>{
  const page=await browser.newPage();
  try {
    await page.goto(origin);
    for(const width of [1440,1140,768,390]){
      await page.setViewportSize({width,height:960});
      expect(await page.locator('.source-link').evaluate(element=>{const r=element.getBoundingClientRect();return document.elementFromPoint(r.x+r.width/2,r.y+r.height/2)?.closest('a')===element;})).toBe(true);
      for(const link of await page.getByRole('navigation',{name:'工作台'}).getByRole('link').all()) expect(await link.isVisible()).toBe(true);
    }
    await page.getByLabel("打开 Office 文件",{exact:true}).setInputFiles({name:"unsupported.zip",mimeType:"application/zip",buffer:Buffer.from("unsupported")});
    await expect.poll(()=>page.getByRole("alert").count()).toBe(1);
    const error=await page.getByRole("alert").textContent();
    expect(await page.getByText(error!,{exact:true}).count()).toBe(1);
  } finally {await page.close();}
});
async function disableSecureContextApis(page: Page): Promise<void> {
  await page.addInitScript(() => {
    Object.defineProperty(crypto, "randomUUID", { configurable: true, value: undefined });
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined });
  });
}
async function open(kind: "Word" | "Excel" | "PPT"): Promise<{ page: Page; errors: string[] }> {
  const page = await browser.newPage({ viewport: { width: 1600, height: 1100 } }); page.setDefaultTimeout(30000); await disableSecureContextApis(page);
  const errors: string[] = []; page.on("pageerror", error => errors.push(error.message));
  await page.goto(origin); if(kind === "Excel") {await page.getByRole("link",{name:"试用 Workbook",exact:true}).click();} else await page.getByRole("button", { name: "新建 " + kind, exact: true }).click();
  await page.waitForFunction(() => (document.querySelector('header button[aria-label="返回首页"]') as HTMLButtonElement | null)?.disabled === false);
  expect(await page.evaluate(() => isSecureContext)).toBe(false);
  if(await page.getByRole("button", { name: "切换编辑", exact: true }).isVisible()) await page.getByRole("button", { name: "切换编辑", exact: true }).click();
  await expect.poll(() => page.locator(".wb-ribbon").isVisible()).toBe(true);
  const geometry = await page.locator(".wb-ribbon").evaluate(element => ({ height: element.getBoundingClientRect().height, nativeGroups: element.querySelectorAll("fieldset.wb-group").length, compactFontLabels: [...element.querySelectorAll(".font-group .ribbon-font-selects .ribbon-tool > span:last-child")].every(label => getComputedStyle(label).display === "none") }));
  expect(geometry.height).toBeLessThanOrEqual(90); expect(geometry.nativeGroups).toBe(0); expect(geometry.compactFontLabels).toBe(true);
  if (kind === "Word") {
    expect(await page.locator("[data-doffi-word-new-annotation]").isVisible()).toBe(false);
    const cards = await page.locator(".wb-style-gallery > button").evaluateAll(elements => elements.map(element => { const sample = element.querySelector(".wb-style-sample"); const card = element.getBoundingClientRect(), text = sample?.getBoundingClientRect(); return { width: card.width, fits: !text || text.left >= card.left && text.right <= card.right }; }));
    expect(cards.length).toBeGreaterThan(1); expect(cards.every(card => card.width <= 77 && card.fits)).toBe(true);
    await wordCaret(page);
    await expect.poll(() => page.locator('.wb-style-gallery [data-word-style="Quote"]').isEnabled()).toBe(true);
  }
  return { page, errors };
}
async function workbenchTab(page: Page, name: string): Promise<void> { await page.getByRole("tablist", { name: "功能区", exact: true }).getByRole("tab", { name, exact: true }).click(); }
function quickAction(page: Page, name: string) { return page.getByRole("toolbar", { name: "快速访问", exact: true }).getByRole("button", { name, exact: true }); }
async function download(page: Page, extension: string): Promise<Uint8Array> {
  const waiting = page.waitForEvent("download"); await page.getByRole("button", { name: "下载 " + extension, exact: true }).click();
  const downloaded = await Promise.race([waiting, page.getByRole("alert").first().waitFor({ state: "visible" }).then(async () => { throw new Error("Export failed: " + await page.getByRole("alert").allTextContents()); })]);
  const path = await downloaded.path(); if (!path) throw new Error("Missing Office download."); return new Uint8Array(await readFile(path));
}
async function wordCaret(page: Page, text = "", end = true, cell = false, all = false): Promise<void> {
  await page.waitForFunction(options => { const stage = document.querySelector("[data-doffi-word-canvas]")?.shadowRoot?.querySelector('[role="textbox"]'); return !!stage && [...stage.querySelectorAll(options.cell ? "td p,td h1" : ".doffi-word-body p,.doffi-word-body h1,.doffi-word-body h2")].some(node => !options.text || node.textContent?.includes(options.text)); }, { text, cell });
  await page.locator("[data-doffi-word-canvas]").evaluate((element, options) => {
    const root = element.shadowRoot!, stage = root.querySelector<HTMLElement>('[role="textbox"]')!;
    const candidates = [...stage.querySelectorAll<HTMLElement>(options.cell ? "td p,td h1" : ".doffi-word-body p,.doffi-word-body h1,.doffi-word-body h2")];
    const target = candidates.find(node => !options.text || node.textContent?.includes(options.text)); if (!target) throw new Error("Word paragraph unavailable.");
    stage.focus(); const range = document.createRange(), walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT), texts: Text[] = [];
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.parentElement?.closest("[data-word-source-node]")) texts.push(node as Text);
    if (texts.length) {
      const first = texts[0]!, last = texts[texts.length - 1]!;
      range.setStart(options.all || !options.end ? first : last, options.all || !options.end ? 0 : last.length);
      range.setEnd(options.all || options.end ? last : first, options.all || options.end ? last.length : 0);
    } else { range.selectNodeContents(target); if (!options.all) range.collapse(!options.end); }
    const selection = (root as ShadowRoot & { getSelection?: () => Selection }).getSelection?.() ?? document.getSelection()!; selection.removeAllRanges(); selection.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, { text, end, cell, all });
}
async function wordText(page: Page): Promise<string> { return page.locator("[data-doffi-word-canvas]").evaluate(element => element.shadowRoot!.querySelector(".doffi-word-stage")!.textContent ?? ""); }
async function workbookAddress(page: Page, address: string): Promise<void> {
  const input = page.getByRole("textbox", { name: "名称框", exact: true });
  await input.fill(address); await input.press("Enter");
  await expect.poll(() => page.locator('[data-doffi-workbench="workbook"] footer[role="status"]').textContent()).toContain("选区 " + address);
  await page.waitForFunction(() => document.activeElement?.matches("[data-doffi-workbook]") === true && !(document.querySelector('[data-doffi-workbench="workbook"] [aria-label="名称框"]') as HTMLInputElement | null)?.disabled);
}
async function workbookFormula(page: Page, value: string): Promise<void> {
  const input = page.getByRole("textbox", { name: "公式栏", exact: true });
  await input.fill(value); await input.press("Enter");
  await page.waitForFunction(() => document.activeElement?.matches("[data-doffi-workbook]") === true && !(document.querySelector('[data-doffi-workbench="workbook"] [aria-label="公式栏"]') as HTMLInputElement | null)?.disabled);
}
async function clipboard(page: Page, type: "copy" | "paste", text = ""): Promise<string> {
  return page.locator("[data-doffi-workbook-editor]").evaluate((element, data) => { const transfer = new DataTransfer(); if (data.text) transfer.setData("text/plain", data.text); element.querySelector<HTMLElement>("[data-doffi-workbook]")!.dispatchEvent(new ClipboardEvent(data.type, { bubbles: true, cancelable: true, clipboardData: transfer })); return transfer.getData("text/plain"); }, { type, text });
}

// Browser workflows below exercise the real host and native downloads; no React
// component imports, hidden session hooks or test-only editing APIs are used.
it("edits Word text, lists and tables, replaces atomically and reopens the DOCX on LAN HTTP", async () => {
  const { page, errors } = await open("Word");
  try {
    await wordCaret(page); await page.keyboard.type("Workbench title");
    await page.locator('.wb-style-gallery [data-word-style="Heading1"]').click();
    await expect.poll(() => page.locator('[data-doffi-word-canvas] [data-word-style="Heading1"]').count()).toBeGreaterThan(0);
    await wordCaret(page, "Workbench title"); await page.keyboard.press("Enter"); await page.keyboard.type("needle needle");
    await page.getByRole("button", { name: "无序列表", exact: true }).click();
    await wordCaret(page, "needle needle"); await page.keyboard.press("Enter");
    await page.getByRole("button", { name: "有序列表", exact: true }).click();
    await page.keyboard.type("decimal item");
    await workbenchTab(page, "插入");
    await page.getByRole("button", { name: "表格", exact: true }).click();
    await page.getByRole("menuitem", { name: "插入表格…", exact: true }).click();
    await page.getByRole("spinbutton", { name: "表格行数", exact: true }).fill("2");
    await page.getByRole("spinbutton", { name: "表格列数", exact: true }).fill("2");
    await page.getByRole("button", { name: "插入表格", exact: true }).click();
    await page.locator("[data-doffi-word-canvas] .doffi-word-stage td").first().waitFor();
    await wordCaret(page, "", false, true); await workbenchTab(page, "表格布局"); await page.getByRole("button", { name: "在下方插入行", exact: true }).click();
    await expect.poll(() => page.locator("[data-doffi-word-canvas] .doffi-word-stage table tr").count()).toBe(3);
    await wordCaret(page, "", false, true); await workbenchTab(page, "表格布局"); await page.getByRole("button", { name: "删除行", exact: true }).click();
    await expect.poll(() => page.locator("[data-doffi-word-canvas] .doffi-word-stage table tr").count()).toBe(2);
    await wordCaret(page, "", false, true); await workbenchTab(page, "表格布局"); await page.getByRole("button", { name: "在右侧插入列", exact: true }).click();
    await expect.poll(() => page.locator("[data-doffi-word-canvas] .doffi-word-stage table tr").first().locator("td").count()).toBe(3);
    await wordCaret(page, "", false, true); await workbenchTab(page, "表格布局"); await page.getByRole("button", { name: "删除列", exact: true }).click();
    await expect.poll(() => page.locator("[data-doffi-word-canvas] .doffi-word-stage table tr").first().locator("td").count()).toBe(2);
    await page.locator("[data-doffi-word-canvas]").evaluate(element => {
      const root = element.shadowRoot!, stage = root.querySelector<HTMLElement>('[role="textbox"]')!, cells = stage.querySelectorAll("td p"); stage.focus();
      const range = document.createRange(); range.setStart(cells[0]!, 0); range.setEnd(cells[1]!, 0);
      const selection = (root as ShadowRoot & { getSelection?: () => Selection }).getSelection?.() ?? document.getSelection()!; selection.removeAllRanges(); selection.addRange(range); document.dispatchEvent(new Event("selectionchange"));
    });
    await workbenchTab(page, "表格布局");
    await page.getByRole("button", { name: "合并单元格", exact: true }).click();
    await workbenchTab(page, "表格布局");
    await page.getByRole("button", { name: "拆分单元格", exact: true }).click();
    await expect.poll(() => page.locator("[data-doffi-word-canvas] .doffi-word-stage table tr").first().locator("td").count()).toBe(2);
    // Resolve and measure in one browser task: a locator's captured table can
    // detach when the virtual page replaces its inner fragments before evaluate.
    const tableGeometry = () => page.evaluate(() => {
      const table = document.querySelector("[data-doffi-word-canvas]")?.shadowRoot?.querySelector(".doffi-word-stage table"), cell = table?.querySelector("td");
      return table && cell ? { width: table.getBoundingClientRect().width, border: parseFloat(getComputedStyle(cell).borderTopWidth) } : { width: 0, border: 0 };
    });
    await expect.poll(async () => (await tableGeometry()).width).toBeGreaterThan(200); expect((await tableGeometry()).border).toBeGreaterThan(0);
    await page.getByRole("button", { name: "切换查看", exact: true }).click();
    await expect.poll(async () => (await tableGeometry()).width).toBeGreaterThan(200); expect((await tableGeometry()).border).toBeGreaterThan(0);
    if(await page.getByRole("button", { name: "切换编辑", exact: true }).isVisible()) await page.getByRole("button", { name: "切换编辑", exact: true }).click();
    await workbenchTab(page, "开始");
    await page.getByRole("button", { name: "替换", exact: true }).click();
    await page.getByRole("textbox", { name: "Word 查找内容", exact: true }).fill("needle");
    await page.getByRole("textbox", { name: "Word 替换内容", exact: true }).fill("replaced");
    await page.getByRole("button", { name: "全部替换", exact: true }).click();
    await expect.poll(() => wordText(page)).toContain("replaced replaced");
    await quickAction(page, "撤销").click(); await expect.poll(() => wordText(page)).toContain("needle needle");
    await page.getByRole("button", { name: "关闭查找", exact: true }).click(); await wordCaret(page, "needle needle");
    const nativePaste = await page.locator("[data-doffi-word-canvas]").evaluate(element => {
      const stage = element.shadowRoot!.querySelector<HTMLElement>('[role="textbox"]')!;
      const key = new KeyboardEvent("keydown", { key: "v", ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }); stage.dispatchEvent(key);
      const data = new DataTransfer(); data.setData("text/plain", " LAN plain"); data.setData("text/html", "<b>RICH_HTML</b>");
      stage.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data })); return !key.defaultPrevented;
    });
    expect(nativePaste).toBe(true); await expect.poll(() => wordText(page)).toContain("LAN plain"); expect(await wordText(page)).not.toContain("RICH_HTML");
    await wordCaret(page, "Workbench title", true, false, true);
    await workbenchTab(page, "插入");
    await page.getByRole("button", { name: "链接", exact: true }).click();
    await page.getByRole("textbox", { name: "链接地址", exact: true }).fill("https://example.com/workbench");
    await page.getByRole("button", { name: "应用链接", exact: true }).click();
    const bytes = await download(page, "DOCX"), store = new InMemoryChunkStore({ formatVersion: 2, documentId: "word-e2e", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "word-e2e" });
    const session = createWordKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try {
      await session.ensureChunksLoaded(session.getStyles().word.chunks.map(chunk => chunk.chunkId));
      const nodes = session.loadedChunkIds.flatMap(id => [...session.getChunk(id)!.nodes.values()]), text = nodes.map(node => node.text ?? "").join(" ");
      expect(text).toContain("Workbench title"); expect(nodes.some(node => node.attributes["data-word-style"] === "Heading1")).toBe(true); expect(text).toContain("needle needle LAN plain"); expect(nodes.some(node => node.kind === "table")).toBe(true);
      const formats = nodes.flatMap(node => { const id = node.attributes["data-word-numbering"]; return id ? session.getStyles().word.metadata.word!.numbering.find(definition => definition.numberingId === id)?.levels.map(level => level.format) ?? [] : []; });
      expect(formats).toContain("bullet"); expect(formats).toContain("decimal");
      expect(nodes.flatMap(node => node.runs ?? []).some(run => ({ ...run.sourceMarks, ...run.marks }).hyperlink === "https://example.com/workbench")).toBe(true);
    } finally { await session.dispose(); }
    await page.getByRole("button",{name:"文件菜单",exact:true}).click();
    await page.getByLabel("Word 打开本地 DOCX", { exact: true }).setInputFiles({ name: "roundtrip.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(bytes) });
    await expect.poll(() => page.locator('[data-doffi-workbench="document"] header h1').textContent()).toBe("roundtrip.docx");
    await page.waitForFunction(() => !(document.querySelector('header button[aria-label="返回首页"]') as HTMLButtonElement).disabled);
    await expect.poll(async () => (await tableGeometry()).width).toBeGreaterThan(200); expect((await tableGeometry()).border).toBeGreaterThan(0);
    expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);
it("creates a local workbook, preserves styled formulas and relative copies, then reopens XLSX", async () => {
  const page = await browser.newPage({ viewport: { width: 1600, height: 1100 } }), errors: string[] = [], downloads: string[] = [];
  page.setDefaultTimeout(30000); await disableSecureContextApis(page); page.on("pageerror", error => errors.push(error.message)); page.on("request", request => { if (/\.xlsx(?:\?|$)/i.test(request.url())) downloads.push(request.url()); });
  try {
    await page.goto(origin);await page.getByRole("link",{name:"试用 Workbook",exact:true}).click();
    await page.waitForFunction(() => (document.querySelector('header button[aria-label="返回首页"]') as HTMLButtonElement | null)?.disabled === false); expect(downloads).toEqual([]);
    if(await page.getByRole("button", { name: "切换编辑", exact: true }).isVisible()) await page.getByRole("button", { name: "切换编辑", exact: true }).click();
    await workbookAddress(page, "A1:B3");
    for (const [address, value] of [["A1", "10"], ["A2", "20"], ["A3", "30"], ["B1", "1"], ["B2", "2"], ["B3", "=SUM(A1:A2)"]]) { await workbookAddress(page, address!); await workbookFormula(page, value!); }
    await workbookAddress(page, "B3"); await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("=SUM(A1:A2)");
    await workbookAddress(page, "A1:B3");
    await page.getByRole("button",{name:"命名单元格样式",exact:true}).click();
    const styles = page.getByRole("combobox", { name: "工作簿样式", exact: true });
    const styleId = await styles.locator("option").evaluateAll(options => (options as HTMLOptionElement[]).find(option => /^\d+$/.test(option.value) && option.value !== "0")?.value); expect(styleId).toBeDefined(); await styles.selectOption(styleId!); await page.getByRole("button", { name: "应用样式", exact: true }).click();
    await workbookAddress(page, "B3"); await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("=SUM(A1:A2)");
    await expect.poll(() => page.locator('[data-doffi-workbench="workbook"] footer[role="status"]').textContent()).toContain("选区 B3");
    const tsv = await clipboard(page, "copy"); expect(tsv).toBe("30"); await workbookAddress(page, "C3"); await clipboard(page, "paste", tsv);
    await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("=SUM(B1:B2)");
    await quickAction(page, "撤销").click(); await workbookAddress(page, "C3"); await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("");
    await quickAction(page, "重做").click();
    await workbookAddress(page, "A1:B3"); await workbenchTab(page, "数据"); await page.getByRole("button", { name: "降序", exact: true }).click();
    await page.getByRole("button", { name: "筛选", exact: true }).click();
    await page.getByRole("button", { name: "按活动列筛选", exact: true }).click();
    const sheetXml = (file: Uint8Array) => new TextDecoder().decode(readDocumentZip(file).get("xl/worksheets/sheet1.xml"));
    expect(sheetXml(await download(page, "XLSX"))).toMatch(/<([\w]+:)?autoFilter\b/);
    await page.getByRole("button", { name: "清除", exact: true }).click();
    const counts = await page.locator("[data-doffi-workbook-editor]").evaluate(element => ({ nodes: element.querySelectorAll("*").length, canvases: element.querySelectorAll("canvas").length, cells: element.querySelectorAll("td,th,[data-row][data-column]").length }));
    expect(counts.nodes).toBeLessThan(100); expect(counts.canvases).toBe(2); expect(counts.cells).toBe(0);
    const bytes = await download(page, "XLSX"), store = new InMemoryWorkbookChunkStore(); await importXlsxToChunkedPackage(bytes, store, { documentId: "workbook" });
    expect(sheetXml(bytes)).not.toMatch(/<([\w]+:)?autoFilter\b/);
    const session = createWorkbookKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const sheet = session.getStyles().workbook.sheets[0]!; expect(sheet.rowCount).toBeGreaterThan(3); expect(sheet.columnCount).toBeGreaterThan(3);
      expect((await session.getCell(sheet.sheetId, 2, 2)).formula).toBe("=SUM(B1:B2)");
      expect((await session.getCell(sheet.sheetId, 2, 2)).styleId).toBe(Number(styleId));
      const cells = await Promise.all([0, 1, 2].map(row => session.getCell(sheet.sheetId, row, 1)));
      expect(cells.some(cell => cell.formula?.startsWith("=SUM("))).toBe(true); expect(cells.every(cell => cell.styleId === Number(styleId))).toBe(true);
    } finally { await session.dispose(); }
    expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);
// Append after the existing Workbook test. Uses only this file's existing imports/helpers.
it("edits presentation objects and notes, clones atomically, exits fullscreen and reopens PPTX", async () => {
  const { page, errors } = await open("PPT");
  const objects = () => page.locator(".doffi-presentation-stage [data-presentation-object]");
  const fullscreen = async () => {
    await page.waitForFunction(() => !!document.fullscreenElement);
    await page.locator(".wb-ppt-rail").waitFor({state:"hidden"});
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => !document.fullscreenElement);
    expect(await page.locator(".doffi-presentation-editor [role=toolbar]").count()).toBe(0);
  };
  try {
    await page.getByRole("button",{name:"文件菜单",exact:true}).click(); expect(await page.getByRole("menuitem",{name:"切换查看",exact:true}).count()).toBe(1); await page.keyboard.press("Escape");
    await workbenchTab(page,"视图"); await page.getByRole("button",{name:"备注",exact:true}).click();
    expect(await page.getByRole("textbox", { name: "演讲者备注", exact: true }).count()).toBe(1);
    const stage = await page.locator(".doffi-presentation-stage").elementHandle();
    const paper = await page.locator(".doffi-presentation-stage .doffi-presentation-slide").elementHandle();
    await page.getByRole("button",{name:"文件菜单",exact:true}).click(); await page.getByRole("menuitem",{name:"切换查看",exact:true}).click();
    await page.getByRole("button",{name:"文件菜单",exact:true}).click(); await page.getByRole("menuitem",{name:"切换编辑",exact:true}).click();
    expect(await stage!.evaluate(element => element === document.querySelector(".doffi-presentation-stage"))).toBe(true);
    expect(await paper!.evaluate(element => element === document.querySelector(".doffi-presentation-stage")!.shadowRoot!.querySelector(".doffi-presentation-slide"))).toBe(true);

    await workbenchTab(page, "插入");
    await page.getByRole("button", { name: "文本框", exact: true }).click();
    await page.locator('[data-presentation-object="text"]').first().dblclick();
    await page.locator('[data-presentation-editing="true"]').fill("工作台文字𠀀");
    // Text input stops bubbling keyboard events; the host capture listener must still handle F5.
    await page.keyboard.press("F5"); await fullscreen();
    await workbenchTab(page,"插入"); await page.getByRole("button",{name:"形状",exact:true}).click();
    await page.getByLabel("形状预设", { exact: true }).selectOption("rightArrow");
    await page.getByRole("button", { name: "插入形状", exact: true }).click();
    await workbenchTab(page,"对象格式"); await page.getByRole("button",{name:"对象属性",exact:true}).click();
    for (const [label, value] of [["填充色", "#123456"], ["填充不透明度", "0.35"], ["描边色", "#ff0000"], ["描边线宽", "3"]] as const) {
      await page.getByLabel(label, { exact: true }).fill(value);
      await page.getByLabel(label, { exact: true }).press("Enter");
    }
    await workbenchTab(page,"插入"); await page.getByRole("button",{name:"表格",exact:true}).click();
    await page.getByRole("button", { name: "插入表格", exact: true }).click();
    await workbenchTab(page, "表格布局");
    await page.getByRole("button", { name: "下方插入行", exact: true }).click();
    await page.getByRole("button", { name: "右侧插入列", exact: true }).click();
    await page.getByRole("button", { name: "合并单元格", exact: true }).click();
    await page.getByRole("button", { name: "拆分单元格", exact: true }).click();
    await page.getByRole("button", { name: "删除行", exact: true }).click();
    await page.getByRole("button", { name: "删除列", exact: true }).click();

    await workbenchTab(page, "插入");
    await page.getByRole("button",{name:"图表",exact:true}).click();
    await page.getByRole("button", { name: "插入图表", exact: true }).click();
    const chartNodeId = await page.locator('[data-presentation-object="chart"]').getAttribute("data-node-id");
    expect(chartNodeId).toBeTruthy();
    await expect.poll(() => page.getByLabel("选择对象", { exact: true }).evaluate(element => [...(element as HTMLSelectElement).selectedOptions].map(option => option.value))).toEqual([chartNodeId]);
    // These controls only exist for the selected chart, detecting chartId/nodeId confusion.
    await page.getByLabel("图表系列 1 数值 1", { exact: true }).fill("4");
    await page.getByLabel("图表系列 1 数值 2", { exact: true }).fill("9");
    await page.getByRole("button", { name: "应用图表数据", exact: true }).click();
    await page.getByLabel("插入图片文件", { exact: true }).setInputFiles({ name: "pending.png", mimeType: "image/png", buffer: Buffer.from(tinyPng()) });
    await expect.poll(() => page.locator('[data-presentation-object="image"] img').evaluateAll(images => images.filter(image => (image as HTMLImageElement).naturalWidth > 0).length)).toBe(1);
    await workbenchTab(page, "审阅");
    await page.locator('.wb-ribbon button[data-command-id="comments"]').click();
    await page.getByLabel("新批注", { exact: true }).fill("图片批注");
    await page.getByRole("button", { name: "添加批注", exact: true }).click();
    await page.getByRole("button", { name: "解决批注", exact: true }).click();
    await page.getByRole("button", { name: "重新打开批注", exact: true }).click();
    await workbenchTab(page, "开始");
    await page.getByRole("button",{name:"排列",exact:true}).click();
    await page.getByRole("button", { name: "全选对象", exact: true }).click();
    const before = await objects().count(); expect(before).toBe(5);
    // No save/download/flush before cloning: image bytes remain in the session's pending CAS.
    await page.getByRole("button",{name:"排列",exact:true}).click();
    await page.getByRole("button", { name: "克隆对象", exact: true }).click();
    await expect.poll(() => objects().count()).toBe(before * 2);
    await expect.poll(() => page.locator('[data-presentation-object="image"] img').evaluateAll(images => images.filter(image => (image as HTMLImageElement).naturalWidth > 0).length)).toBe(2);
    await quickAction(page, "撤销").click();
    await expect.poll(() => objects().count()).toBe(before);
    await expect.poll(() => page.locator('[data-presentation-object="image"] img').evaluateAll(images => images.filter(image => (image as HTMLImageElement).naturalWidth > 0).length)).toBe(1);

    const notes = page.getByRole("textbox", { name: "演讲者备注", exact: true });
    await notes.fill("宿主备注𠀀"); await notes.blur();
    await workbenchTab(page, "幻灯片放映");
    await page.getByRole("button", { name: "从头播放", exact: true }).click(); await fullscreen();
    await notes.click(); await expect.poll(()=>notes.evaluate(element=>element===element.ownerDocument.activeElement)).toBe(true); await page.keyboard.press("F5"); await fullscreen();
    expect(await page.getByRole("textbox", { name: "演讲者备注", exact: true }).count()).toBe(1);
    expect(await page.getByRole("alert").count()).toBe(0);

    const bytes = await download(page, "PPTX"), store = new InMemoryChunkStore({ formatVersion: 2, documentId: "presentation-e2e", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importPptxToChunkedPackage(bytes, store, { documentId: "presentation-e2e" });
    const session = createPresentationKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } });
    await session.open();
    try {
      expect(session.getSlides()).toHaveLength(1);
      const slide = session.getSlide(session.getSlides()[0]!.chunkId)!;
      // Notes are represented by additional text objects outside the slide root; exclude them.
      const rootObjects = slide.objects.filter(object => slide.nodes.get(object.nodeId)?.parentId === slide.descriptor.rootNodeId);
      expect(rootObjects).toHaveLength(before);
      expect(rootObjects.map(object => object.kind).sort()).toEqual(["chart", "geometry", "image", "table", "text"]);
      const texts = [...slide.nodes.values()].map(node => node.text ?? "");
      expect(texts).toContain("工作台文字𠀀"); expect(texts).toContain("宿主备注𠀀");
      expect(slide.annotations).toEqual(expect.arrayContaining([expect.objectContaining({ body: "图片批注", status: "open" })]));
      const shape = rootObjects.find(object => object.kind === "geometry")!;
      expect(shape).toMatchObject({ preset: "rightArrow" });
      const paint = slide.nodes.get(shape.nodeId)!.attributes["style"] ?? "";
      expect(paint).toContain("--office-fill-color:#123456"); expect(paint).toContain("--office-fill-alpha:0.35");
      expect(paint).toContain("--office-line-color:#ff0000"); const width = /--office-line-width:([\d.]+)(pt|px)/.exec(paint)!; expect(Number(width[1]) * (width[2] === "pt" ? 4 / 3 : 1)).toBeCloseTo(3);
      expect(slide.records["dataSets"]).toEqual(expect.arrayContaining([expect.objectContaining({ series: expect.arrayContaining([expect.objectContaining({ values: [4, 9, 30] })]) })]));
    } finally { await session.dispose(); }
    expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);

it("clears chart diagnostics when switching to an existing blank worksheet and restores them on return", async () => {
  const { page, errors } = await open("Excel");
  try {
    await page.getByRole("button",{name:"文件菜单",exact:true}).click();
    await page.getByRole("combobox", { name: "工作簿示例", exact: true }).selectOption("07-three-charts.xlsx");
    await page.waitForFunction(() => (document.querySelector('header button[aria-label="返回首页"]') as HTMLButtonElement | null)?.disabled === false);
    if(await page.getByRole("button", { name: "切换编辑", exact: true }).isVisible()) await page.getByRole("button", { name: "切换编辑", exact: true }).click();
    const sheetTabs = page.getByRole("tablist", { name: "工作表", exact: true }).getByRole("tab");
    const original = (await sheetTabs.first().textContent())!;
    await page.getByRole("tablist",{name:"工作表",exact:true}).click({button:"right"}); await page.getByRole("button", { name: "新增工作表", exact: true }).click(); await expect.poll(()=>page.getByRole("menu",{name:"工作表操作",exact:true}).count()).toBe(0);
    await expect.poll(() => sheetTabs.count()).toBe(2);
    const blank = (await sheetTabs.last().textContent())!;
    await page.getByRole("tablist", { name: "工作表", exact: true }).getByRole("tab", { name: original, exact: true }).click();
    await workbookAddress(page, "B2"); await workbookFormula(page, "=DOFFI_UNSUPPORTED(1)");
    const messages = () => page.locator("[data-doffi-workbook-diagnostics] p").allTextContents();
    await expect.poll(messages).toContain("部分图表数据无法计算。");
    await page.getByRole("tablist", { name: "工作表", exact: true }).getByRole("tab", { name: blank, exact: true }).click();
    await expect.poll(messages).not.toContain("部分图表数据无法计算。");
    await page.getByRole("tablist", { name: "工作表", exact: true }).getByRole("tab", { name: original, exact: true }).click();
    await expect.poll(messages).toContain("部分图表数据无法计算。");
    expect(errors).toEqual([]);
  } finally { await page.close(); }
});

it("uses Word key tips, body/table context menus and transactional link dialogs through the SDK host", async () => {
  const { page, errors } = await open("Word");
  try {
    await wordCaret(page); await page.keyboard.type("SDK link text");
    const seed = await download(page, "DOCX");
    await page.getByRole("button",{name:"文件菜单",exact:true}).click();
    await page.getByLabel("Word 打开本地 DOCX", { exact: true }).setInputFiles({ name: "seed.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(seed) });
    await expect.poll(() => page.locator('[data-doffi-workbench="document"] header h1').textContent()).toBe("seed.docx");
    if(await page.getByRole("button", { name: "切换编辑", exact: true }).isVisible()) await page.getByRole("button", { name: "切换编辑", exact: true }).click(); await wordCaret(page, "SDK link text", true, false, true);
    expect(await quickAction(page, "撤销").isEnabled()).toBe(false);
    await page.keyboard.press("Alt"); expect(await page.locator(".office-keytip").count()).toBeGreaterThan(0); await page.keyboard.press("n");
    expect(await page.getByRole("tablist", { name: "功能区", exact: true }).getByRole("tab", { selected: true }).textContent()).toBe("插入");
    await page.getByRole("button", { name: "链接", exact: true }).click(); const address = page.getByRole("textbox", { name: "链接地址", exact: true }); await address.fill("https://example.com/cancel"); await address.press("Escape");
    expect(await page.getByRole("dialog").count()).toBe(0); expect(await quickAction(page, "撤销").isEnabled()).toBe(false);
    await wordCaret(page, "SDK link text", true, false, true); await page.getByRole("button", { name: "链接", exact: true }).click(); await address.fill("https://example.com/sdk"); await address.press("Enter");
    await expect.poll(() => page.getByRole("dialog").count()).toBe(0); await expect.poll(() => quickAction(page, "撤销").isEnabled()).toBe(true);
    const bytes = await download(page, "DOCX"), store = new InMemoryChunkStore({ formatVersion: 2, documentId: "sdk-link", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage(bytes, store, { documentId: "sdk-link" });
    const session = createWordKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try { expect(session.loadedChunkIds.flatMap(id => Array.from(session.getChunk(id)!.nodes.values())).flatMap(node => node.runs ?? []).some(run => ({ ...run.sourceMarks, ...run.marks }).hyperlink === "https://example.com/sdk")).toBe(true); } finally { await session.dispose(); }
    await page.locator("[data-doffi-word-canvas] .doffi-word-body p").first().click({ button: "right" }); const context = page.getByRole("menu", { name: "Word 上下文菜单", exact: true }); await context.waitFor(); expect(await context.getByRole("menuitem", { name: "复制", exact: true }).count()).toBe(1); await page.keyboard.press("Escape"); expect(await context.count()).toBe(0);
    await wordCaret(page, "SDK link text"); await page.getByRole("button", { name: "表格", exact: true }).click(); await page.getByRole("menuitem", { name: "2 行 2 列", exact: true }).click();
    await page.locator("[data-doffi-word-canvas] td").first().click({ button: "right" }); await context.waitFor(); expect(await context.getByRole("menuitem", { name: "在下方插入行", exact: true }).count()).toBe(1); await page.keyboard.press("Escape");
    await page.keyboard.press("Alt"); await page.keyboard.press("j"); await page.keyboard.press("l"); expect(await page.getByRole("tablist", { name: "功能区", exact: true }).getByRole("tab", { selected: true }).textContent()).toBe("表格布局");
    expect(errors).toEqual([]);
  } finally { await page.close(); }
});

it("runs Word daily formatting, lists, tab stops and paste-special through the thin host and reopens DOCX", async () => {
  const { page, errors } = await open("Word");
  try {
    await wordCaret(page); await page.keyboard.type("Daily Workflow");
    await wordCaret(page, "Daily Workflow", true, false, true);
    await page.locator('.wb-style-gallery [data-word-style="Quote"]').click();
    await page.getByRole("button", { name: "项目符号选项", exact: true }).click();
    await page.getByRole("menuitem", { name: "○ 空心圆点", exact: true }).click();
    await wordCaret(page, "Daily Workflow", true, false, true);
    await page.locator('button[data-command-id="font-dialog"]:visible').first().click();
    const font = page.getByRole("dialog", { name: "字体", exact: true });
    await font.getByLabel("字符字号（磅）", { exact: true }).fill("14.5");
    await font.getByLabel("字符下划线", { exact: true }).selectOption("dashDotHeavy");
    await font.getByLabel("双删除线", { exact: true }).check();
    await font.getByRole("button", { name: "确定", exact: true }).click(); await font.waitFor({ state: "hidden" });
    await quickAction(page, "撤销").click(); await quickAction(page, "重做").click();
    await wordCaret(page, "Daily Workflow", true, false, true);
    await page.locator('button[data-command-id="paragraph-dialog"]:visible').first().click();
    const paragraph = page.getByRole("dialog", { name: "段落", exact: true });
    await paragraph.getByLabel("对齐方式", { exact: true }).selectOption("center");
    await paragraph.getByLabel("左缩进（磅）", { exact: true }).fill("12");
    await paragraph.getByRole("tab", { name: "换行和分页", exact: true }).click();
    await paragraph.getByRole("checkbox", { name: "与下段同页", exact: true }).check();
    await paragraph.getByRole("button", { name: "确定", exact: true }).click(); await paragraph.waitFor({ state: "hidden" });
    await wordCaret(page, "Daily Workflow");
    await page.locator('button[data-command-id="paragraph-dialog"]:visible').first().click();
    await paragraph.getByRole("button", { name: "制表位…", exact: true }).click();
    const tabs = page.getByRole("dialog", { name: "制表位", exact: true });
    await tabs.getByLabel("默认制表位（磅）", { exact: true }).fill("48");
    await tabs.getByLabel("制表位位置（磅）", { exact: true }).fill("72");
    await tabs.getByLabel("对齐方式", { exact: true }).selectOption("right");
    await tabs.getByLabel("前导符", { exact: true }).selectOption("dot");
    await tabs.getByRole("button", { name: "设置", exact: true }).click();
    await tabs.getByRole("button", { name: "确定", exact: true }).click(); await tabs.waitFor({ state: "hidden" });
    await paragraph.getByRole("button", { name: "取消", exact: true }).click(); await paragraph.waitFor({ state: "hidden" });
    await wordCaret(page, "Daily Workflow"); await page.keyboard.press("Tab"); await page.keyboard.type(" Tail");
    await expect.poll(() => page.locator('[data-doffi-word-canvas] [data-word-tab="true"]').count()).toBeGreaterThan(0);
    await wordCaret(page, "Daily Workflow"); await page.keyboard.press("Control+A");
    await page.locator('button[data-command-id="copy"]:visible').first().click();
    await wordCaret(page, "Daily Workflow");
    await page.getByRole("button", { name: "粘贴选项", exact: true }).click();
    await page.getByRole("menuitem", { name: /选择性粘贴/ }).click();
    const paste = page.getByRole("dialog", { name: "选择性粘贴", exact: true });
    expect(await paste.getByLabel("粘贴为", { exact: true }).locator("option").count()).toBe(5);
    await paste.getByLabel("粘贴为", { exact: true }).selectOption("unicode");
    await paste.getByRole("button", { name: "确定", exact: true }).click(); await paste.waitFor({ state: "hidden" });
    const bytes = await download(page, "DOCX"), store = new InMemoryChunkStore({ formatVersion: 2, documentId: "daily-word-host", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "daily-word-host" });
    const session = createWordKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try {
      await session.ensureChunksLoaded(session.getStyles().word.chunks.map(chunk => chunk.chunkId));
      const nodes = session.loadedChunkIds.flatMap(id => [...session.getChunk(id)!.nodes.values()]), runs = nodes.flatMap(node => node.runs ?? []);
      expect(nodes.map(node => node.text ?? "").join(" ")).toContain("Daily Workflow");
      expect(runs.some(run => run.embed?.kind === "tab")).toBe(true);
      expect(runs.some(run => ({ ...run.sourceMarks, ...run.marks }).underlineStyle === "dashDotHeavy")).toBe(true);
      expect(runs.some(run => ({ ...run.sourceMarks, ...run.marks }).dstrike === true)).toBe(true);
      expect(session.getStyles().word.metadata.word!.numbering.some(definition => definition.levels.some(level => level.format === "bullet"))).toBe(true);
      expect(session.getStyles().word.metadata.word!.tabs.some(config => config.stops.some(stop => stop.position === 72 && stop.alignment === "right"))).toBe(true);
    } finally { await session.dispose(); }
    expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);

async function ribbonMenu(page: Page, label: string): Promise<void> {
  const button = page.getByRole("button", { name: label, exact: true });
  await button.scrollIntoViewIfNeeded();
  await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  await button.click();
}
it("runs Excel appearance, named styles, fill/clear and copied hidden sheets and reopens XLSX", async () => {
  const { page, errors } = await open("Excel");
  try {
    for (const [address, value] of [["A1", "10"], ["A2", "20"], ["C1", "=SUM(A1:A2)"]]) { await workbookAddress(page, address!); await workbookFormula(page, value!); }
    await workbookAddress(page, "A1:A2");
    await page.locator('button[data-command-id="format-字体"]:visible').first().click();
    const format = page.getByRole("dialog", { name: "设置单元格格式", exact: true });
    expect(await format.getByRole("tab").count()).toBe(6);
    await format.getByLabel("字号（磅）", { exact: true }).fill("14.5");
    await format.getByLabel("字形", { exact: true }).selectOption("boldItalic");
    await format.getByLabel("下划线", { exact: true }).selectOption("doubleAccounting");
    await format.getByLabel("文字颜色", { exact: true }).fill("#003366");
    await format.getByRole("tab", { name: "对齐", exact: true }).click();
    await format.getByLabel("水平对齐", { exact: true }).selectOption("distributed");
    await format.getByLabel("自动换行", { exact: true }).selectOption("true");
    await format.getByRole("tab", { name: "数字", exact: true }).click();
    await format.getByLabel("数字格式代码", { exact: true }).fill("0.000");
    await format.getByRole("tab", { name: "填充", exact: true }).click();
    await format.getByLabel("填充方式", { exact: true }).selectOption("solid");
    await format.getByLabel("填充前景色", { exact: true }).fill("#ddeeff");
    await format.getByRole("tab", { name: "保护", exact: true }).click();
    expect(await format.getByLabel("锁定", { exact: true }).isDisabled()).toBe(true);
    expect(await format.getByLabel("隐藏", { exact: true }).isDisabled()).toBe(true);
    await format.getByRole("button", { name: "确定", exact: true }).click(); await format.waitFor({ state: "hidden" });
    await expect.poll(() => page.getByRole("combobox", { name: "字号", exact: true }).inputValue()).toBe("14.5");
    await quickAction(page, "撤销").click();
    await expect.poll(() => page.getByRole("combobox", { name: "字号", exact: true }).inputValue()).not.toBe("14.5");
    await quickAction(page, "重做").click();
    await expect.poll(() => page.getByRole("combobox", { name: "字号", exact: true }).inputValue()).toBe("14.5");
    await page.getByRole("button", { name: "增加小数位数", exact: true }).click();
    await page.getByRole("button", { name: "减少小数位数", exact: true }).click();
    await ribbonMenu(page, "命名单元格样式");
    await page.getByRole("menuitem", { name: "新建命名单元格样式…", exact: true }).click();
    const style = page.getByRole("dialog", { name: "新建命名单元格样式", exact: true });
    await style.getByLabel("样式名称", { exact: true }).fill("DailyAccent");
    await style.getByRole("button", { name: "确定", exact: true }).click(); await style.waitFor({ state: "hidden" });
    await ribbonMenu(page, "命名单元格样式"); await page.getByRole("menuitem", { name: "应用：DailyAccent", exact: true }).click();
    await workbookAddress(page, "A1:A3"); await ribbonMenu(page, "填充");
    await page.getByRole("menuitem", { name: "向下填充", exact: true }).click();
    await workbookAddress(page, "A3"); await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("10");
    await workbookAddress(page, "A2"); await ribbonMenu(page, "清除");
    await page.getByRole("menuitem", { name: "清除内容", exact: true }).click();
    await expect.poll(() => page.getByRole("textbox", { name: "公式栏", exact: true }).inputValue()).toBe("");
    const manage = async (): Promise<void> => { await ribbonMenu(page, "格式"); await page.getByRole("menuitem", { name: "工作表管理…", exact: true }).click(); };
    await manage(); const sheets = page.getByRole("dialog", { name: "工作表管理", exact: true });
    await sheets.getByLabel("工作表操作", { exact: true }).selectOption("copy");
    await sheets.getByLabel("工作表名称", { exact: true }).fill("Daily Copy");
    await sheets.getByRole("button", { name: "确定", exact: true }).click(); await sheets.waitFor({ state: "hidden" });
    await expect.poll(() => page.getByRole("tab", { name: "Daily Copy", exact: true }).count()).toBe(1);
    await manage(); await sheets.getByLabel("工作表可见性", { exact: true }).selectOption("hidden");
    await sheets.getByRole("button", { name: "确定", exact: true }).click(); await sheets.waitFor({ state: "hidden" });
    await expect.poll(() => page.getByRole("tab", { name: "Daily Copy", exact: true }).count()).toBe(0);
    const bytes = await download(page, "XLSX"), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "daily-excel-host", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(bytes, store, { documentId: "daily-excel-host" });
    const session = createWorkbookKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const shared = session.getStyles().workbook, copy = shared.sheets.find(sheet => sheet.name === "Daily Copy")!;
      expect(copy).toBeDefined(); expect((copy.metadata as unknown as { visibility: string }).visibility).toBe("hidden");
      expect((await session.getCell(copy.sheetId, 0, 0)).value).toBe(10); expect((await session.getCell(copy.sheetId, 1, 0)).value).toBeNull(); expect((await session.getCell(copy.sheetId, 2, 0)).value).toBe(10);
      expect((await session.getCell(copy.sheetId, 0, 2)).value).toBe(10);
      expect(shared.cellStyles?.names.some(name => name.name === "DailyAccent")).toBe(true);
      expect(session.getStyles().themeCss.toLowerCase()).toContain("#ddeeff");
    } finally { await session.dispose(); }
    const dom = await page.locator("[data-doffi-workbook-editor]").evaluate(element => ({ canvases: element.querySelectorAll("canvas").length, cells: element.querySelectorAll("td,th,[data-row][data-column]").length }));
    expect(dom).toEqual({ canvases: 2, cells: 0 }); expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);

it("formats multiple PPT text objects, edits paragraphs and reopens the current native presentation", async () => {
  const { page, errors } = await open("PPT");
  try {
    await workbenchTab(page, "插入"); await page.getByRole("button", { name: "文本框", exact: true }).click();
    const object = page.locator('[data-presentation-object="text"]').first(); await object.dblclick();
    const editing = page.locator('[data-presentation-editing="true"]'); await editing.fill("Alpha"); await editing.press("End"); await editing.press("Enter"); await page.keyboard.type("Beta");
    await expect.poll(() => editing.locator("p,li").count()).toBeGreaterThanOrEqual(2);
    await editing.press("Escape"); await workbenchTab(page, "开始");
    await page.getByRole("button",{name:"排列",exact:true}).click();
    await page.locator('button[data-command-id="clone"]:visible').first().click();
    await expect.poll(() => page.locator('[data-presentation-object="text"]').count()).toBe(2);
    await page.getByRole("button",{name:"排列",exact:true}).click();
    await page.locator('button[data-command-id="select-all"]:visible').first().click();
    await page.locator('button[data-command-id="font-dialog"]:visible').first().click();
    const font = page.getByRole("dialog", { name: "字体", exact: true });
    await font.getByLabel("西文字体", { exact: true }).fill("Arial");
    await font.getByLabel("中文字体", { exact: true }).fill("Noto Serif CJK SC");
    await font.getByLabel("字号（磅）", { exact: true }).fill("22.5");
    await font.getByLabel("字体颜色", { exact: true }).fill("#123456");
    await font.getByLabel("下划线样式", { exact: true }).selectOption("dotted");
    await font.getByLabel("删除线", { exact: true }).check();
    await font.getByRole("tab", { name: "字符间距", exact: true }).click();
    await font.getByLabel("间距（磅）", { exact: true }).fill("1.2");
    await font.getByRole("button", { name: "确定", exact: true }).click(); await font.waitFor({ state: "hidden" });
    await expect.poll(() => page.getByRole("combobox", { name: "字号", exact: true }).inputValue()).toBe("22.5");
    await quickAction(page, "撤销").click(); await quickAction(page, "重做").click();
    await page.locator('button[data-command-id="paragraph-dialog"]:visible').first().click();
    const paragraph = page.getByRole("dialog", { name: "段落和文本布局", exact: true });
    await paragraph.getByLabel("水平对齐", { exact: true }).selectOption("center");
    await paragraph.getByLabel("列表类型", { exact: true }).selectOption("bullet");
    await paragraph.getByLabel("行距倍数", { exact: true }).fill("1.5");
    await paragraph.getByLabel("段前间距（磅）", { exact: true }).fill("10");
    await paragraph.getByRole("tab", { name: "文本布局", exact: true }).click();
    await paragraph.getByLabel("文本自适应", { exact: true }).selectOption("normal");
    await paragraph.getByLabel("文本换行", { exact: true }).selectOption("true");
    await paragraph.getByLabel("垂直对齐", { exact: true }).selectOption("ctr");
    await paragraph.getByRole("button", { name: "确定", exact: true }).click(); await paragraph.waitFor({ state: "hidden" });
    await expect.poll(() => page.locator(".doffi-presentation-stage li").count()).toBeGreaterThanOrEqual(4);
    const bytes = await download(page, "PPTX"), store = new InMemoryChunkStore({ formatVersion: 2, documentId: "daily-ppt-host", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importPptxToChunkedPackage(bytes, store, { documentId: "daily-ppt-host", mode: "compatible" });
    const session = createPresentationKernelSession({ store, actorId: "verify", clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const slide = session.getSlide(session.loadedChunkIds[0]!)!, nodes = [...slide.nodes.values()], styles = nodes.map(node => node.attributes.style ?? "").join(";");
      expect(slide.objects.filter(item => item.kind === "text")).toHaveLength(2);
      expect(nodes.map(node => node.text ?? "").join(" ")).toContain("Alpha"); expect(nodes.map(node => node.text ?? "").join(" ")).toContain("Beta");
      expect(styles.toLowerCase()).toContain("#123456"); expect(styles).toContain("Arial"); expect(styles).toContain("22.5pt");
      expect(nodes.some(node => !!node.attributes["data-office-bullet"] || node.tagName === "li")).toBe(true);
      expect(slide.objects.filter(item => item.kind === "text").every(item => item.text?.autoFit === "normal")).toBe(true);
    } finally { await session.dispose(); }
    expect(errors).toEqual([]);
  } finally { await page.close(); }
}, 120000);

it("edits modern threads and classic notes through the Excel ribbon and reopens their native export", async()=>{
  const {page,errors}=await open("Excel");
  const button=(name:string)=>page.getByRole("button",{name,exact:true});
  const panel=page.getByRole("complementary",{name:"批注与备注"});
  const submit=async(text:string)=>{
    await panel.getByRole("textbox",{name:"批注正文"}).fill(text);
    await button("保存批注").click();
    await expect.poll(()=>panel.innerText()).toContain(text);
  };
  try {
    if (await button("切换编辑").isVisible()) await button("切换编辑").click();
    await workbookAddress(page,"B2:C3");
    await workbenchTab(page,"审阅");
    await button("新建批注").click();
    await submit("预算核查");
    await button("回复").click();
    await submit("确认金额");
    await button("解决线程").click();
    await button("重新打开").click();
    await button("编辑正文").click();
    await submit("核查完成");
    await workbookAddress(page,"F8");
    await button("新建备注").click();
    await submit("明细");
    await button("上一条").click();
    await expect.poll(()=>panel.innerText()).toContain("B2:C3");
    await button("关闭批注窗格").click();
    const bytes=await download(page,"XLSX");
    const store=new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook"});
    const s=createWorkbookKernelSession({store,actorId:"reader",clientOptions:{inlineFallback:true}});
    try {
      await s.open();
      const threads=s.getStyles().workbook.sheets[0]!.commentThreads!;
      expect(threads).toHaveLength(2);
      expect(threads.find(t=>t.format==="modern")).toMatchObject({status:"open",root:{text:"核查完成"},replies:[{text:"确认金额"}]});
      expect(threads.find(t=>t.format==="classic")?.root.text).toBe("明细");
    }finally{await s.dispose();}
    expect(errors).toEqual([]);
  }finally{await page.close();}
},90000);

it("writes page setup from the Workbook dialog through the real XLSX Worker",async()=>{
  const {page,errors}=await open("Excel");
  try{
    await workbookAddress(page,"B2:F30");
    await workbenchTab(page,"页面布局");
    await page.getByRole("button",{name:"打印区域",exact:true}).click();
    const panel=page.getByRole("dialog",{name:"页面设置"});
    await panel.getByLabel("纸张大小").selectOption("Letter");
    await panel.getByLabel("打印方向").selectOption("landscape");
    await panel.getByRole("button",{name:"使用当前选区"}).click();
    await panel.getByLabel("顶端标题行").fill("1:2");
    await panel.getByLabel("左端标题列").fill("A:B");
    await panel.getByLabel("分页前行号").fill("21");
    await panel.getByLabel("打印网格线").check();
    await panel.getByLabel("调整为指定页数").check();
    await panel.getByRole("button",{name:"确定",exact:true}).click();
    await panel.waitFor({state:"hidden"});
    const bytes=await download(page,"XLSX"), store=new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook"});
    const s=createWorkbookKernelSession({store,actorId:"reader",clientOptions:{inlineFallback:true}});
    try{
      await s.open();
      expect(s.getStyles().workbook.sheets[0]!.metadata).toMatchObject({print:{
        orientation:"landscape",gridLines:true,scale:{kind:"fit",width:1,height:0},paper:{widthPt:612,heightPt:792},
        areas:[{from:{row:1,column:1},to:{row:29,column:5}}],repeatRows:{from:0,to:1},repeatColumns:{from:0,to:1},rowBreaks:[{before:20}]}});
    }finally{await s.dispose();}
    expect(errors).toEqual([]);
  }finally{await page.close();}
},90000);
