import { expect as browserExpect } from "@playwright/test";
import { afterAll, beforeAll, beforeEach, describe, expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";
import type { WorkbenchBrowser } from "./workbench-v3-harness.js";

let harness: WorkbenchBrowser;
beforeAll(async () => {
  harness = await createWorkbenchV3Browser({ hostname: "doffi.lan", entry: `
import * as core from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")};
import { mountWordV3Workbench } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/word-workbench.ts")};
import { wordV3SelectionFormat } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/word-v3/state.ts")};
import { parseWordV3Clipboard } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/word-v3/clipboard.ts")};
import { printWordV3Session } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/word-print.ts")};
window.wordSDK = { ...core, mountWordV3Workbench, printWordV3Session, wordV3SelectionFormat, parseWordV3Clipboard };
window.wordMounts = [];
window.openWordWorkbench = async (options = {}) => {
 const a = window.wordSDK, id = 'word-sdk-' + window.wordMounts.length, enc = new TextEncoder(), dec = new TextDecoder(), files = new Map(a.createWordDocument({documentId:id}));
 const paragraphs = options.paragraphs ?? ['<span data-node-id="bold-run" style="font-weight:bold">AB</span>CD', 'second alpha', 'cold alpha'];
 files.set('content.html',enc.encode(dec.decode(files.get('content.html')).replace(/<p data-node-id="paragraph-1"[^>]*><\\/p>/,paragraphs.map((text,i)=>'<p data-node-id="p'+i+'">'+text+'</p>').join(''))));
 const plan = a.createWordChunkPlan(a.openDocument(files,{kind:'document'}),{blocksPerChunk:1}), store=new a.InMemoryChunkStore(plan.manifest);
 await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);for(const snap of plan.snapshots)await store.commitChunkSnapshot(snap.chunkId,a.encodeChunkSnapshot(snap),Math.max(0,...snap.operations.map(op=>op.clock)));
 const session=a.createWordKernelSession({actorId:id,store,clientOptions:{inlineFallback:true}});await session.open();
 const host=options.container??document.createElement('div');if(!options.container){host.style.cssText='height:800px;width:100%;min-width:0';document.getElementById('host').append(host);}
 const errors=[],wb=a.mountWordV3Workbench(host,{session,mode:options.mode??'edit',title:'Word SDK',onError:error=>errors.push(error.message),...(options.workbench??{})});await wb.ready;
 const e=wb.editor;e.selection.set({chunkId:'s0.c0',nodeId:'p0',offset:0},{chunkId:'s0.c0',nodeId:'p0',offset:4});e.changedSelection();await e.idle();
 const mounted={wb,e,session,store,errors,host};window.wordMounts.push(mounted);window.currentWord=mounted;return mounted;
};` });
});
afterAll(async () => { await harness?.close(); });
beforeEach(async () => { await harness.page.evaluate(async () => { const w = window as unknown as Record<string, any>; for (const mounted of w.wordMounts) { await mounted.wb.dispose(); await mounted.session.dispose(); } w.wordMounts = []; document.getElementById("host")!.replaceChildren(); }); harness.errors.splice(0); });

async function open(): Promise<void> { await harness.page.evaluate(async () => { await (window as unknown as Record<string, any>).openWordWorkbench(); }); }
async function command(id: string): Promise<void> { await harness.page.evaluate(async id => { const m = (window as unknown as Record<string, any>).currentWord; await m.wb.executeCommand(id); await m.e.idle(); }, id); }

describe("Word v3 public SDK workbench", () => {
  it("keeps two instances, ShadowRoot styles and host buttons isolated while mode changes retain the canvas", async () => {
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, outside = document.createElement("button"); outside.textContent = "outside"; document.body.append(outside); const before = getComputedStyle(outside).padding;
      const first = await w.openWordWorkbench(), shadowHost = document.createElement("div"); document.getElementById("host")!.append(shadowHost); const shadow = shadowHost.attachShadow({ mode: "open" }), secondHost = document.createElement("div"); secondHost.style.cssText = "height:600px;width:100%"; shadow.append(secondHost); const second = await w.openWordWorkbench({ container: secondHost });
      const canvas = first.e.canvas.element, page = first.e.canvas.stage.querySelector(".word-v3-page"); first.wb.setTab("insert"); first.wb.setMode("readonly");
      const fallback = first.wb.element.querySelector('[role="tab"][aria-selected="true"]')?.textContent, collapsed = first.wb.element.querySelector(".wb-ribbon")?.getAttribute("data-collapsed"); first.wb.setTab("view"); const expanded = !(first.wb.element.querySelector(".wb-ribbon") as HTMLElement).hidden; first.wb.setMode("edit");
      const ids = Array.from(document.querySelectorAll("[id]")).map(node => node.id).concat(Array.from(shadow.querySelectorAll("[id]")).map(node => node.id));
      const styles = shadow.querySelectorAll('style[data-doffi-style="doffi-workbench-chrome"]').length, wordStyles = shadow.querySelectorAll('style[data-doffi-style="doffi-workbench-word"]').length;
      const result = { secure: isSecureContext, sameCanvas: canvas === first.e.canvas.element && page === first.e.canvas.stage.querySelector(".word-v3-page"), fallback, collapsed, expanded, isolatedIds: new Set(ids).size === ids.length, styles, wordStyles, outsideUnchanged: before === getComputedStyle(outside).padding, secondMode: second.e.mode }; outside.remove(); return result;
    });
    expect(result).toEqual({ secure: false, sameCanvas: true, fallback: "开始", collapsed: "true", expanded: true, isolatedIds: true, styles: 1, wordStyles: 1, outsideUnchanged: true, secondMode: "edit" }); expect(harness.errors).toEqual([]);
  });
  it("shows mixed formatting and turns all selected text bold without warming cold chunks", async () => {
    await open();
    expect(await harness.page.getByRole("button", { name: "加粗", exact: true }).getAttribute("aria-pressed")).toBe("mixed"); await command("bold");
    const result = await harness.page.evaluate(async () => {
      const m = (window as unknown as Record<string, any>).currentWord; const format = m.e.getState().selection; await m.session.ensureChunksLoaded(["s0.c2"]); const before = m.session.loadedChunkIds.slice(); m.e.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c2", nodeId: "p2", offset: 4 }); m.e.changedSelection(); const cold = m.e.getState().selection; return { bold: format.bold, mixed: !!format.mixed.bold, cold: cold.mixed.bold, loaded: before.join() === m.session.loadedChunkIds.join() };
    }); expect(result).toEqual({ bold: true, mixed: false, cold: true, loaded: true });
  });
  it("scopes Alt key tips to the focused workbench and suppresses them for dialogs and composition", async () => {
    await open(); await harness.page.evaluate(async () => { const w = window as unknown as Record<string, any>; const first = w.currentWord; await w.openWordWorkbench(); first.e.canvas.stage.focus(); w.currentWord = first; });
    await harness.page.keyboard.press("Alt"); expect(await harness.page.locator(".office-keytip").count()).toBe(6); await harness.page.keyboard.press("n"); expect(await harness.page.getByRole("tab", { name: "插入", exact: true }).first().getAttribute("aria-selected")).toBe("true");
    await command("link"); await harness.page.keyboard.press("Alt"); expect(await harness.page.locator(".office-keytip").count()).toBe(0); await harness.page.keyboard.press("Escape");
    await harness.page.evaluate(() => { const e = (window as unknown as Record<string, any>).currentWord.e; e.canvas.stage.focus(); e.input.restore(); e.canvas.stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); });
    await harness.page.keyboard.press("Alt"); expect(await harness.page.locator(".office-keytip").count()).toBe(0); expect(await harness.page.getByRole("button", { name: "切换查看", exact: true }).first().isDisabled()).toBe(true);
    await harness.page.evaluate(async () => { const e = (window as unknown as Record<string, any>).currentWord.e; e.canvas.stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); await e.idle(); });
  });
  it("uses native link and table dialogs with validation, Enter undo and Esc cancellation", async () => {
    await open(); await command("link"); const link = harness.page.getByRole("dialog", { name: "编辑链接", exact: true }); await link.getByLabel("链接地址", { exact: true }).fill("javascript:bad"); await link.getByLabel("链接地址", { exact: true }).press("Enter"); await expect.poll(() => link.getByRole("alert").textContent()).toContain("链接必须"); expect(await link.isVisible()).toBe(true);
    await link.getByLabel("链接地址", { exact: true }).fill("https://example.com"); await link.getByLabel("链接地址", { exact: true }).press("Enter"); await link.waitFor({ state: "detached" });
    expect(await harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.getState().selection.hyperlink)).toBe("https://example.com"); await command("undo");
    await command("link"); await harness.page.keyboard.press("Escape"); expect(await harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.session.canUndo)).toBe(false);
    await command("table-dialog"); const dialog = harness.page.getByRole("dialog", { name: "插入表格", exact: true }); await dialog.getByLabel("表格行数", { exact: true }).fill("0"); await dialog.getByLabel("表格行数", { exact: true }).press("Enter"); expect(await dialog.isVisible()).toBe(true); await dialog.getByLabel("表格行数", { exact: true }).fill("2"); await dialog.getByLabel("表格列数", { exact: true }).fill("3"); await dialog.getByLabel("表格列数", { exact: true }).press("Enter"); await dialog.waitFor({ state: "detached" });
    expect(await harness.page.getByRole("tab", { name: "表格布局", exact: true }).isVisible()).toBe(true); await harness.page.keyboard.press("Alt"); await harness.page.keyboard.press("j"); await harness.page.keyboard.press("l"); expect(await harness.page.getByRole("tab", { name: "表格布局", exact: true }).getAttribute("aria-selected")).toBe("true");
    expect(await harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.canvas.stage.querySelectorAll("td,th").length)).toBe(6); await command("undo"); expect(await harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.canvas.stage.querySelectorAll("td,th").length)).toBe(0);
  });
  it("offers the 8 by 8 quick table grid and real contextual table operations", async () => {
    await open(); await harness.page.getByRole("tab", { name: "插入", exact: true }).click(); await harness.page.getByRole("button", { name: "表格", exact: true }).click(); expect(await harness.page.getByRole("group", { name: "快速插入表格", exact: true }).getByRole("menuitem").count()).toBe(64); await harness.page.getByRole("menuitem", { name: "2 行 2 列", exact: true }).click(); await expect.poll(() => harness.page.getByRole("tab", { name: "表格布局", exact: true }).count()).toBe(1);
    await harness.page.evaluate(() => { const e = (window as unknown as Record<string, any>).currentWord.e, cell = e.canvas.stage.querySelector("td"); cell.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, composed: true, clientX: 500, clientY: 300 })); }); const menu = harness.page.getByRole("menu", { name: "Word 上下文菜单", exact: true }); expect(await menu.getByRole("menuitem", { name: "在下方插入行", exact: true }).isEnabled()).toBe(true); await menu.getByRole("menuitem", { name: "在下方插入行", exact: true }).click(); await expect.poll(() => harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.canvas.stage.querySelectorAll("tr").length)).toBe(3); await command("undo");
    const shifted = await harness.page.evaluate(() => { const e = (window as unknown as Record<string, any>).currentWord.e, event = new MouseEvent("contextmenu", { bubbles: true, composed: true, cancelable: true, shiftKey: true }); e.canvas.stage.dispatchEvent(event); return !event.defaultPrevented; }); expect(shifted).toBe(true);
  });
  it("preserves selected image clipboard and deletion as one undo step and protects readonly menus", async () => {
    await open();
    await harness.page.evaluate(async () => { const m = (window as unknown as Record<string, any>).currentWord; m.e.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }); m.e.changedSelection(); const bytes = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="), value => value.charCodeAt(0)); await m.e.commands.insertImageFile(new File([bytes], "pixel.png", { type: "image/png" })); await m.e.idle(); const image = m.e.canvas.stage.querySelector("img[data-word-asset-sha256]"); image.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, composed: true, clientX: 400, clientY: 250 })); });
    const menu = harness.page.getByRole("menu", { name: "Word 上下文菜单", exact: true }); expect(await menu.getByRole("menuitem", { name: "删除图片", exact: true }).isEnabled()).toBe(true); await menu.getByRole("menuitem", { name: "删除图片", exact: true }).click(); await expect.poll(() => harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.canvas.stage.querySelectorAll("img[data-word-asset-sha256]").length)).toBe(0); await command("undo"); expect(await harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.canvas.stage.querySelectorAll("img[data-word-asset-sha256]").length)).toBe(1);
    await harness.page.evaluate(() => { const m = (window as unknown as Record<string, any>).currentWord; m.wb.setMode("readonly"); m.e.canvas.stage.querySelector("img[data-word-asset-sha256]").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, composed: true, clientX: 400, clientY: 250 })); }); expect(await menu.getByRole("menuitem", { name: "删除图片", exact: true }).isDisabled()).toBe(true); expect(await menu.getByRole("menuitem", { name: "复制", exact: true }).isEnabled()).toBe(true); await harness.page.keyboard.press("Escape"); expect(await menu.count()).toBe(0);
  });
  it("retains source clipboard marks and input drafts while find and print requests use the shared session", async () => {
    await open();
    const input = harness.page.getByLabel("字号", { exact: true }); await input.fill("18"); await input.blur();
    await expect.poll(() => harness.page.evaluate(() => (window as unknown as Record<string, any>).currentWord.e.getState().selection.fontSize)).toBe(18);
    const result = await harness.page.evaluate(async () => {
      const m = (window as unknown as Record<string, any>).currentWord;
      await m.e.commands.toggleMark("strike"); await m.e.commands.setHighlightColor("#ffff00"); await m.wb.executeCommand("copy");
      await m.session.ensureChunksLoaded(["s0.c1"]); m.e.selection.set({ chunkId: "s0.c1", nodeId: "p1", offset: 0 }); m.e.changedSelection(); await m.wb.executeCommand("paste"); await m.e.idle();
      const paragraph = m.session.getChunk("s0.c1").nodes.get("p1"), pasted = paragraph.text.startsWith("ABCD"), marked = paragraph.runs.filter((run: any) => run.from < 4).every((run: any) => run.marks.strike === true && run.marks.background === "#ffff00");
      await m.wb.executeCommand("undo"); const restored = m.session.getChunk("s0.c1").nodes.get("p1").text === "second alpha";
      let prints = 0; m.wb.update({ hostActions: { onPrint: () => { prints++; } } }); m.e.canvas.stage.focus(); m.e.input.restore(); m.e.canvas.stage.dispatchEvent(new KeyboardEvent("keydown", { key: "p", ctrlKey: true, bubbles: true, cancelable: true })); await Promise.resolve();
      return { pasted, marked, restored, prints };
    }); expect(result).toEqual({ pasted: true, marked: true, restored: true, prints: 1 });
    await command("find"); await harness.page.getByLabel("Word 查找内容", { exact: true }).fill("alpha"); await harness.page.getByRole("button", { name: "查找", exact: true }).last().click(); await expect.poll(() => harness.page.locator('[data-doffi-word-find] [role="status"]').textContent()).toContain("项");
    await harness.page.getByRole("button", { name: "关闭查找", exact: true }).click(); expect(await harness.page.locator("[data-doffi-word-find]").isHidden()).toBe(true);
  });
  it("routes all supported V1 shortcuts to the v3 commands including cumulative font sizes and page breaks", async () => {
    await open();
    const result = await harness.page.evaluate(async () => {
      const m = (window as unknown as Record<string, any>).currentWord, e = m.e, stage = e.canvas.stage;
      e.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }); e.changedSelection(); stage.focus(); e.input.restore();
      const key = async (value: string, extra: Record<string, boolean> = {}): Promise<void> => { stage.dispatchEvent(new KeyboardEvent("keydown", { key: value, ctrlKey: true, bubbles: true, cancelable: true, ...extra })); await e.idle(); };
      const alignments: string[] = []; for (const value of ["e", "l", "r", "j"]) { await key(value); alignments.push(e.getState().selection.align); }
      await e.commands.setFontSize("16px"); await key("]"); await key("]"); const size = e.getState().selection.fontSize; await key("["); const smaller = e.getState().selection.fontSize;
      stage.dispatchEvent(new KeyboardEvent("keydown", { key: "¡", code: "Digit1", ctrlKey: true, altKey: true, bubbles: true, cancelable: true })); await e.idle(); const digitHeading = e.getState().selection.styleId;
      const styles: string[] = []; for (const value of ["1", "2", "3"]) { await key(value, { altKey: true }); styles.push(e.getState().selection.styleId); } await key("n", { shiftKey: true }); styles.push(e.getState().selection.styleId);
      const lines: unknown[] = []; for (const value of ["1", "2", "5"]) { await key(value); const point = e.selection.range.focus; lines.push(m.session.getChunk(point.chunkId).nodes.get(point.nodeId).properties["css:line-height"]); }
      await key("Enter"); const pageBreak = Array.from(m.session.getChunk("s0.c0").nodes.values()).some((node: any) => node.runs?.some((run: any) => run.embed?.source.attributes["data-word-break"] === "page"));
      const multi = await (window as unknown as Record<string, any>).openWordWorkbench({ paragraphs: Array.from({ length: 60 }, (_, i) => "line " + i) });
      await multi.e.canvas.measureAll(); multi.e.canvas.stage.focus(); multi.e.input.restore();
      multi.e.canvas.stage.dispatchEvent(new KeyboardEvent("keydown", { key: "g", ctrlKey: true, bubbles: true, cancelable: true }));
      const pages = multi.e.getState().pageCount, gotoFocused = pages >= 2 && document.activeElement?.getAttribute("aria-label") === "目标页码";
      return { digitHeading, alignments, size, smaller, styles, lines, pageBreak, pages, gotoFocused };
    });
    expect(result).toMatchObject({ digitHeading: "Heading1", alignments: ["center", "left", "right", "justify"], size: 14, smaller: 13, styles: ["Heading1", "Heading2", "Heading3", "Normal"], lines: ["1", "2", "1.5"], pageBreak: true, gotoFocused: true });
    expect((result as { pages: number }).pages).toBeGreaterThanOrEqual(2);
  });
  it("prints live shadow pages into the destination iframe, cleans afterprint, previews, and rejects zero budgets", async () => {
    await open();
    const result = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, m = w.currentWord; let captured: unknown;
      const pending = w.wordSDK.printWordV3Session(m.session, { mode: "system", document });
      const frame = document.querySelector<HTMLIFrameElement>("[data-doffi-print-frame]")!; frame.contentWindow!.print = () => { const host = frame.contentDocument!.body.firstElementChild as HTMLElement; captured = { pages: host.shadowRoot!.querySelectorAll(".word-v3-page").length, pageRule: /@page doffi_print_0\{size:[\d.]+pt [\d.]+pt;margin:0\}/.test(frame.contentDocument!.head.textContent!) }; frame.contentWindow!.dispatchEvent(new Event("afterprint")); };
      await pending; let budget = ""; try { await w.wordSDK.printWordV3Session(m.session, { maxPages: 0 }); } catch (error) { budget = (error as { code: string }).code; } let nodes = ""; try { await w.wordSDK.printWordV3Session(m.session, { maxPrintNodes: 1 }); } catch (error) { nodes = (error as { code: string }).code; } return { captured, budget, nodes, frames: document.querySelectorAll("[data-doffi-print-frame]").length };
    }); expect(result.captured).toMatchObject({ pageRule: true }); expect((result.captured as { pages: number }).pages).toBeGreaterThan(0); expect(result).toMatchObject({ budget: "InvalidOperation", nodes: "ResourceLimitExceeded", frames: 0 });
    const popupEvent = harness.page.waitForEvent("popup"); await harness.page.getByRole("button", { name: "打印预览", exact: true }).click(); const popup = await popupEvent; await popup.locator("[data-print-pages]").waitFor(); expect(Number(await popup.locator("[data-print-pages]").getAttribute("data-print-pages"))).toBeGreaterThan(0); await popup.close();
  });
  it("stays within a narrow viewport, preserves focus and releases every command and owned DOM on dispose", async () => {
    await harness.page.setViewportSize({ width: 390, height: 844 }); await open(); await command("link");
    const dialog = harness.page.getByRole("dialog", { name: "编辑链接", exact: true }), bounds = await dialog.boundingBox(); expect(bounds!.x).toBeGreaterThanOrEqual(0); expect(bounds!.x + bounds!.width).toBeLessThanOrEqual(390); await harness.page.keyboard.press("Escape");
    const result = await harness.page.evaluate(async () => { const m = (window as unknown as Record<string, any>).currentWord, session = m.session, scrollWidth = document.documentElement.scrollWidth; await m.wb.dispose(); const allDisabled = m.wb.commands().every((command: any) => !command.enabled); let error = ""; try { await m.wb.executeCommand("bold"); } catch (reason) { error = (reason as { code: string }).code; } return { scrollWidth, allDisabled, error, roots: m.host.querySelectorAll(".doffi-wb-root").length, dialogs: document.querySelectorAll(".doffi-wb-dialog").length, menus: document.querySelectorAll(".doffi-wb-menu").length, externalAlive: session.getStyles().word.chunks.length > 0 }; }); expect(result).toEqual({ scrollWidth: 390, allDisabled: true, error: "InvalidOperation", roots: 0, dialogs: 0, menus: 0, externalAlive: true }); expect(harness.errors).toEqual([]); await harness.page.setViewportSize({ width: 1280, height: 900 });
  });
});

it("releases pending clipboard guards immediately on disposal and rejects the late read", async () => {
  await open();
  const result = await harness.page.evaluate(async () => {
    const m = (window as unknown as Record<string, any>).currentWord, subscribe = m.session.subscribe.bind(m.session); let listeners = 0, finish: ((items: ClipboardItem[]) => void) | undefined;
    m.session.subscribe = (listener: (ids: readonly string[]) => void) => { listeners++; const off = subscribe(listener); return () => { listeners--; off(); }; };
    const previous = Object.getOwnPropertyDescriptor(navigator, "clipboard");
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read: () => new Promise<ClipboardItem[]>(yes => { finish = yes; }) } });
    try {
      const pending = m.e.pasteWithMode("plainText").then(() => "applied", (error: { code: string }) => error.code), before = listeners;
      await m.wb.dispose(); const afterDispose = listeners; finish?.([]); const late = await pending;
      return { before, afterDispose, afterRead: listeners, late };
    } finally { if (previous) Object.defineProperty(navigator, "clipboard", previous); else delete (navigator as unknown as Record<string, unknown>).clipboard; }
  });
  expect(result).toEqual({ before: 1, afterDispose: 0, afterRead: 0, late: "RevisionConflict" }); expect(harness.errors).toEqual([]);
});

it("ignores cold non-body stories, preserves external strike/highlight and gates zoom and single-page navigation", async () => {
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, m = await w.openWordWorkbench({ paragraphs: ["same", "same"] }), a = w.wordSDK;
    await m.session.ensureChunksLoaded(["s0.c0", "s0.c1"]);
    const styles = m.session.getStyles(), descriptors = styles.word.chunks, story = { ...descriptors[0], chunkId: "cold-header", sectionIndex: undefined };
    const facade = new Proxy(m.session, { get(target, key) { if (key === "getStyles") return () => ({ ...styles, word: { ...styles.word, chunks: [descriptors[0], story, ...descriptors.slice(1)] } }); const value = Reflect.get(target, key); return typeof value === "function" ? value.bind(target) : value; } });
    const before = m.session.loadedChunkIds.slice(), format = a.wordV3SelectionFormat(facade, { anchor: { chunkId: "s0.c0", nodeId: "p0", offset: 0 }, focus: { chunkId: "s0.c1", nodeId: "p1", offset: 4 } });
    const content = a.parseWordV3Clipboard({ html: '<p><s>A</s><del>B</del><strike>C</strike><span style="text-decoration:line-through;background-color:#ffff00">D</span><span style="background-color:transparent">E</span><span style="background-color:rgba(0,0,0,0)">F</span></p>' }, document);
    const runs = content.blocks[0].runs, strike = runs.slice(0, 4).every((run: any) => run.marks.strike), highlight = runs[3].marks.background, clear = runs.slice(4).every((run: any) => !run.marks.background);
    m.e.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }); m.e.changedSelection();
    const data = new DataTransfer(); data.setData("text/html", '<p><s style="background-color:#ffff00">paste</s></p>'); data.setData("text/plain", "paste"); m.e.canvas.stage.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: data })); await m.e.idle();
    const pasted = m.session.getChunk("s0.c0").nodes.get("p0").runs.find((run: any) => run.text.includes("paste"));
    const single = m.wb.element.querySelector('[aria-label="目标页码"]').disabled && m.wb.element.querySelector('form[aria-label="转到页面"] button').disabled;
    await m.e.setZoom(.25); const min = m.wb.element.querySelector('[aria-label="缩小"]').disabled; await m.e.setZoom(3); const max = m.wb.element.querySelector('[aria-label="放大"]').disabled;
    m.wb.setTab("view"); m.wb.update({ busy: true }); const busy = ["Word 缩放", "文档缩放百分比", "缩小", "放大"].every(label => m.wb.element.querySelector('[aria-label="' + label + '"]').disabled);
    return { mixed: format.mixed, unchanged: before.join() === m.session.loadedChunkIds.join(), strike, highlight, clear, pasted: pasted?.marks, single, min, max, busy };
  });
  expect(result).toMatchObject({ mixed: {}, unchanged: true, strike: true, highlight: "rgb(255, 255, 0)", clear: true, pasted: { strike: true, background: "rgb(255, 255, 0)" }, single: true, min: true, max: true, busy: true });
});

it("keeps body Alt tips accessible and counts ShadowRoot instances while leaving native menus gated", async () => {
  await open(); await harness.page.evaluate(() => { (document.activeElement as HTMLElement)?.blur(); });
  await harness.page.keyboard.press("Alt");
  expect(await harness.page.getByRole("tab", { name: "开始", exact: true }).count()).toBe(1);
  expect(await harness.page.locator('.office-keytip[aria-hidden="true"]').count()).toBe(6);
  await harness.page.keyboard.press("Escape");
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, m = w.currentWord;
    const node = m.e.canvas.stage.querySelector('[data-node-id="p0"]'), native = document.createElement("span"); native.dataset.wordNativeObject = ""; native.textContent = "native"; node.append(native);
    native.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, composed: true, clientX: 30, clientY: 30 })); m.wb.update({ title: "Refresh menu" });
    const menuDisabled = Array.from(m.wb.element.querySelectorAll('.doffi-wb-menu [data-command-id]')).filter((button: any) => button.dataset.commandId !== "copy").every((button: any) => button.disabled);
    await m.e.commands.insertTableAtSelection(1, 1); await m.e.idle();
    let table = m.e.canvas.stage.querySelector("td");
    const tableId = table.getAttribute("data-node-id"), cellSource = m.session.getChunk("s0.c0").nodes.get(tableId), paragraph = cellSource.children.find((node: any) => node.text !== undefined);
    await m.session.insertText(paragraph.nodeId, 0, "cell"); await m.e.idle(); table = m.e.canvas.stage.querySelector("td"); table.prepend(document.createTextNode(" "));
    m.e.selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }); m.e.changedSelection(); table.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, composed: true, clientX: 50, clientY: 100 }));
    const cellHit = !!table && m.e.getState().inTable?.cellNodeId === table.getAttribute("data-node-id") && m.e.selection.range.focus.offset === 0;
    const shadowHost = document.createElement("div"); document.body.append(shadowHost); const shadow = shadowHost.attachShadow({ mode: "open" }), container = document.createElement("div"); container.style.height = "600px"; shadow.append(container); await w.openWordWorkbench({ container });
    (document.activeElement as HTMLElement)?.blur(); document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "Alt", bubbles: true })); document.body.dispatchEvent(new KeyboardEvent("keyup", { key: "Alt", bubbles: true }));
    return { menuDisabled, cellHit, multiTips: document.querySelectorAll(".office-keytip").length + shadow.querySelectorAll(".office-keytip").length, icons: Array.from(m.wb.element.querySelectorAll("svg")).every((icon: any) => icon.getAttribute("aria-hidden") === "true" && icon.textContent === "") };
  });
  expect(result).toMatchObject({ menuDisabled: true, cellHit: true, multiTips: 0, icons: true });
});

it("labels TOC caption directories and updates their disabled state without rebuilding options", async () => {
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, m = await w.openWordWorkbench(), styles = m.session.getStyles();
    const original = m.session.getStyles.bind(m.session), modified = { ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word, fields: [{ nodeId: "caption-toc", instruction: 'TOC \\c "Figure"' }] } } } };
    m.session.getStyles = () => modified; m.wb.setTab("references"); const select = m.wb.element.querySelector('[aria-label="文档目录"]'), option = select.firstElementChild;
    const label = option.textContent; m.wb.update({ busy: true }); const disabled = select.disabled; m.wb.update({ busy: false }); const enabled = !select.disabled, stable = option === select.firstElementChild; m.session.getStyles = original;
    return { label, disabled, enabled, stable };
  });
  expect(result).toEqual({ label: "图表目录 1", disabled: true, enabled: true, stable: true });
});

it("opens every daily native dialog on LAN HTTP and submits advanced font properties as one undo",async()=>{
 await open();await harness.page.evaluate(()=>{Object.defineProperty(crypto,"randomUUID",{configurable:true,value:undefined});});
 for(const id of["font-dialog","paragraph-dialog","tabs-dialog","paragraph-borders","paste-special"]){await command(id);expect(await harness.page.getByRole("dialog").isVisible()).toBe(true);await harness.page.keyboard.press("Escape");}
 await command("font-dialog");const ui=harness.page.getByRole("dialog",{name:"字体",exact:true});await ui.getByLabel("字符下划线",{exact:true}).selectOption("dashed");await ui.getByLabel("双删除线",{exact:true}).check();await ui.getByRole("tab",{name:"高级",exact:true}).click();await ui.getByLabel("字符缩放（百分比）",{exact:true}).fill("125");await ui.getByLabel("使用上下文替换",{exact:true}).check();await ui.getByRole("button",{name:"确定",exact:true}).click();await ui.waitFor({state:"detached"});
 const values=await harness.page.evaluate(()=>{const m=(window as any).currentWord,run=m.session.getChunk("s0.c0").nodes.get("p0").runs.find((r:any)=>r.text.includes("AB"));return {marks:run.marks,errors:m.errors};});expect(values.marks).toMatchObject({underlineStyle:"dash",dstrike:true,charScale:125,openTypeContextualAlternates:true});expect(values.errors).toEqual([]);await command("undo");expect(await harness.page.evaluate(()=>(window as any).currentWord.session.canUndo)).toBe(false);
});
it("edits 1.15 line spacing, negative indent, tabs and paragraph marks through native windows",async()=>{
 await open();await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.e.commands.setParagraphProperties({lineHeight:1.15});});await command("paragraph-dialog");const ui=harness.page.getByRole("dialog",{name:"段落",exact:true});await ui.getByLabel("对齐方式",{exact:true}).selectOption("right");await ui.getByLabel("左缩进（磅）",{exact:true}).fill("-24");await ui.getByRole("button",{name:"确定",exact:true}).click();await ui.waitFor({state:"detached"});
 const properties=await harness.page.evaluate(()=>{const m=(window as any).currentWord;return m.session.getChunk("s0.c0").nodes.get("p0").properties;});expect(properties).toMatchObject({"css:line-height":"1.15","css:text-align":"right","css:margin-left":"-24pt"});await command("undo");expect(await harness.page.evaluate(()=>(window as any).currentWord.session.getChunk("s0.c0").nodes.get("p0").properties["css:line-height"])).toBe("1.15");
 await command("tabs-dialog");const tabs=harness.page.getByRole("dialog",{name:"制表位",exact:true});await tabs.getByLabel("制表位位置（磅）",{exact:true}).fill("72");await tabs.getByRole("button",{name:"设置",exact:true}).click();await tabs.getByRole("button",{name:"确定",exact:true}).click();await tabs.waitFor({state:"detached"});await harness.page.evaluate(()=>{const m=(window as any).currentWord;m.e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:2});m.e.changedSelection();m.e.canvas.stage.focus();m.e.input.restore();});await harness.page.keyboard.press("Tab");await expect.poll(()=>harness.page.evaluate(()=>(window as any).currentWord.session.getChunk("s0.c0").nodes.get("p0").runs.some((r:any)=>r.embed?.kind==="tab"))).toBe(true);
});
it("keeps hover and formatting marks out of source/history and preserves real typing",async()=>{
 await open();const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e,source=m.session.getChunk("s0.c0"),undo=m.session.canUndo,reads=m.session.loadedChunkIds.join(),before=e.canvas.stage.textContent;let children=0;const observer=new MutationObserver(records=>children+=records.filter(r=>r.type==="childList").length);observer.observe(e.canvas.stage,{childList:true,subtree:true});e.livePreview.format({color:"#ff0000",fontSize:18});const span=e.canvas.stage.querySelector('[data-word-source-node="p0"]'),changed=getComputedStyle(span).color==="rgb(255, 0, 0)";e.livePreview.clear();e.canvas.setShowFormattingMarks(true);e.canvas.setShowFormattingMarks(false);await Promise.resolve();observer.disconnect();return{sameSource:source===m.session.getChunk("s0.c0"),sameUndo:undo===m.session.canUndo,reads:reads===m.session.loadedChunkIds.join(),sameText:before===e.canvas.stage.textContent,children,changed,restored:!span.style.color};});expect(result).toEqual({sameSource:true,sameUndo:true,reads:true,sameText:true,children:0,changed:true,restored:true});await harness.page.evaluate(()=>{const e=(window as any).currentWord.e;e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0});e.changedSelection();e.canvas.stage.focus();e.input.restore();});await harness.page.keyboard.type("X");await expect.poll(()=>harness.page.evaluate(()=>(window as any).currentWord.session.getChunk("s0.c0").nodes.get("p0").text)).toBe("XABCD");
});
it("cancels imported ancestor decorations only on selected text and clears all advanced direct properties",async()=>{
 await harness.page.evaluate(async()=>{await(window as any).openWordWorkbench({paragraphs:['<span data-node-id="decoration" style="text-decoration-line:underline line-through;--word-run-native-w:125;--word-run-native-vanish:0">ABCD</span>']});const m=(window as any).currentWord;m.e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:1},{chunkId:"s0.c0",nodeId:"p0",offset:3});m.e.changedSelection();await m.e.commands.format({underline:false,strike:false});});
 const result=await harness.page.evaluate(()=>{const e=(window as any).currentWord.e;return Array.from(e.canvas.stage.querySelectorAll('[data-word-source-node="p0"]')).map((span:any)=>({text:span.textContent,line:getComputedStyle(span.querySelector(".sdk-word-text-run")??span).textDecorationLine,ancestors:(()=>{let parent=span.parentElement;const lines:string[]=[];while(parent&&parent!==e.canvas.stage){lines.push(getComputedStyle(parent).textDecorationLine);parent=parent.parentElement;}return lines;})()}));});expect(result.find((r:any)=>r.text==="BC")?.line).toBe("none");expect(result.find((r:any)=>r.text==="BC")?.ancestors.every((line:string)=>line==="none")).toBe(true);expect(result.find((r:any)=>r.text==="A")?.line).toContain("underline");expect(result.find((r:any)=>r.text==="D")?.line).toContain("line-through");await command("clear-format");const clear=await harness.page.evaluate(()=>{const m=(window as any).currentWord;return m.session.getChunk("s0.c0").nodes.get("p0").runs.find((r:any)=>r.text==="BC").marks;});expect(clear.charScale).toBe(100);await command("undo");expect(harness.errors).toEqual([]);
});
it("refreshes visible source CSS on style edits/undo and exposes locked and single-use format painting",async()=>{
 await open();const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e;await m.session.defineWordStyle({styleId:"Daily",kind:"paragraph",basedOn:"Normal",font:{color:"#123456"}});await e.commands.applyStyle("Daily");await e.idle();const theme=e.canvas.element.shadowRoot.querySelector('style[data-sdk-source-styles]'),before=theme.textContent;await m.session.defineWordStyle({styleId:"Daily",kind:"paragraph",font:{color:"#654321"}});await e.idle();const updated=theme.textContent===m.session.getStyles().themeCss&&theme.textContent!==before;await e.commands.undo();await e.idle();const restored=theme.textContent===before;e.commands.setFormatPainter("once");e.selection.set({chunkId:"s0.c1",nodeId:"p1",offset:0},{chunkId:"s0.c1",nodeId:"p1",offset:3});e.changedSelection();await e.commands.applyFormatPainter();const once=e.commands.formatPainterMode;e.commands.setFormatPainter("sticky");await e.commands.applyFormatPainter();const sticky=e.commands.formatPainterMode;e.canvas.stage.dispatchEvent(new KeyboardEvent("keydown",{key:"Escape",bubbles:true}));return{updated,restored,once,sticky,off:e.commands.formatPainterMode,errors:m.errors};});expect(result).toEqual({updated:true,restored:true,once:"off",sticky:"sticky",off:"off",errors:[]});
});
it("reports a genuinely missing selected source font without changing its authored family",async()=>{await open();await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.e.commands.setFontFamily("Doffi Missing Daily Font");await m.e.idle();});await harness.page.getByRole("combobox",{name:"字体",exact:true}).press("ArrowDown");await expect.poll(()=>harness.page.getByRole("option",{name:"Doffi Missing Daily Font（字体缺失）",exact:true}).count()).toBe(1);await harness.page.keyboard.press("Escape");expect(await harness.page.evaluate(()=>(window as any).currentWord.e.getState().selection.fontFamily)).toContain("Doffi Missing Daily Font");});
it("locks the format painter with a real double click and releases it with Escape",async()=>{await open();await harness.page.getByRole("button",{name:"格式刷",exact:true}).dblclick();expect(await harness.page.evaluate(()=>(window as any).currentWord.e.commands.formatPainterMode)).toBe("sticky");await harness.page.evaluate(()=>(window as any).currentWord.e.canvas.stage.focus());await harness.page.keyboard.press("Escape");expect(await harness.page.evaluate(()=>(window as any).currentWord.e.commands.formatPainterMode)).toBe("off");expect(await harness.page.getByRole("button",{name:"格式刷",exact:true}).getAttribute("aria-pressed")).toBe("false");});
it("shrinks an imported ancestor font strut after direct font-size edits and clear formatting",async()=>{const result=await harness.page.evaluate(async()=>{const m=await(window as any).openWordWorkbench({paragraphs:['<span data-node-id="large" style="font-size:48pt">ABCD</span>']}),e=m.e;const height=()=>e.canvas.stage.querySelector('[data-node-id="p0"]').getBoundingClientRect().height,before=height();await e.commands.setFontSize(12);await e.idle();const edited=height();await e.commands.clearFormatting();await e.idle();return{before,edited,cleared:height()};});expect(result.edited).toBeLessThan(30);expect(result.edited).toBeLessThan(result.before*.5);expect(result.cleared).toBeLessThan(30);});


it("loads fonts added through update before direct ribbon and dialog commits without replacing the canvas", async () => {
  await open();
  await harness.page.evaluate(() => { const w = window as any, m = w.currentWord; w.dailyCanvas = m.e.canvas; w.lateFontLoads = [0, 0]; m.wb.update({ fonts: ["Late Daily Ribbon", "Late Daily Dialog"].map((family, index) => ({ family, aliases: [], load: async () => { w.lateFontLoads[index]++; return (await fetch("/fonts/sans-regular.woff2")).arrayBuffer(); } })) }); });
  const combo = harness.page.getByRole("combobox", { name: "字体", exact: true }); await combo.fill("Late Daily Ribbon"); await combo.press("Enter");
  await expect.poll(() => harness.page.evaluate(async () => { const w = window as any; await w.currentWord.e.idle(); return { loads: w.lateFontLoads[0], font: w.currentWord.e.getState().selection.fontFamily, same: w.dailyCanvas === w.currentWord.e.canvas, available: document.fonts.check('12px "Late Daily Ribbon"') }; })).toMatchObject({ loads: 1, font: '"Late Daily Ribbon"', same: true, available: true });
  await command("font-dialog"); const dialog = harness.page.getByRole("dialog", { name: "字体", exact: true }); await dialog.getByLabel("ASCII 字体", { exact: true }).fill("Late Daily Dialog"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" });
  const result = await harness.page.evaluate(async () => { const w = window as any; await w.currentWord.e.idle(); return { loads: w.lateFontLoads, ascii: w.currentWord.e.getState().selection.ascii, same: w.dailyCanvas === w.currentWord.e.canvas, available: document.fonts.check('12px "Late Daily Dialog"'), errors: w.currentWord.errors }; }); expect(result).toMatchObject({ loads: [1, 1], ascii: '"Late Daily Dialog"', same: true, available: true, errors: [] }); expect(harness.errors).toEqual([]);
});

it("creates a quick style from the selected formatting through a native dialog in one undo step", async () => { await open(); await command("style-from-selection"); const dialog = harness.page.getByRole("dialog", { name: "根据格式创建新样式", exact: true }); await dialog.getByLabel("样式名称", { exact: true }).fill("日常选区样式"); await dialog.getByRole("button", { name: "确定", exact: true }).click(); await dialog.waitFor({ state: "detached" }); const result = await harness.page.evaluate(async () => { const m = (window as any).currentWord; await m.e.idle(); const added = m.session.getStyles().word.metadata.word.styles.find((style: any) => style.name === "日常选区样式"), gallery = m.wb.element.querySelector('[data-word-style="' + added.styleId + '"]')?.textContent; await m.e.commands.undo(); return { kind: added.kind, gallery, noUndo: !m.session.canUndo, removed: !m.session.getStyles().word.metadata.word.styles.some((style: any) => style.styleId === added.styleId), errors: m.errors }; }); expect(result).toEqual({ kind: "paragraph", gallery: "日常选区样式", noUndo: true, removed: true, errors: [] }); });

it("opens real choosers for every parameter command and gates all of them during readonly and IME", async () => {
 await open(); const ids = ["font-family", "font-size", "text-color", "highlight", "line-height", "paragraph-style"];
 for (const id of ids) { await command(id); const opened = await harness.page.evaluate(id => { const m = (window as any).currentWord, root = m.wb.element; return id === "font-family" || id === "font-size" ? root.querySelector('[data-command-id="' + id + '"][role="combobox"]')?.getAttribute("aria-expanded") === "true" : id === "text-color" || id === "highlight" ? !!root.querySelector('[role="menu"]:not([hidden])') : id === "line-height" ? !!root.querySelector('dialog[open]') : !!root.querySelector('.wb-dock-pane[aria-label="样式管理"]'); }, id); expect(opened, id).toBe(true); await harness.page.keyboard.press("Escape"); }
 const result = await harness.page.evaluate(async ids => { const m = (window as any).currentWord, blocked: string[] = []; m.wb.setMode("readonly"); for (const id of ids) { if (m.wb.commands().find((command: any) => command.id === id).enabled) throw new Error("readonly enabled " + id); try { await m.wb.executeCommand(id); } catch { blocked.push("readonly:" + id); } } m.wb.setMode("edit"); m.e.canvas.stage.focus(); m.e.input.restore(); m.e.canvas.stage.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true })); for (const id of ids) { if (m.wb.commands().find((command: any) => command.id === id).enabled) throw new Error("IME enabled " + id); try { await m.wb.executeCommand(id); } catch { blocked.push("IME:" + id); } } m.e.canvas.stage.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); await m.e.idle(); return { blocked, noUndo: !m.session.canUndo, errors: m.errors }; }, ids); expect(result.blocked).toHaveLength(ids.length * 2); expect(result.noUndo).toBe(true); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
});
it("uses real gated split controls for paste, underline, bullets and numbering", async () => { await open(); for (const [id, label] of [["paste", "粘贴选项"], ["underline", "下划线线型"], ["list-bullet", "项目符号选项"], ["list-decimal", "编号选项"]]) { expect(await harness.page.evaluate(id => { const button = (window as any).currentWord.wb.element.querySelector('.wb-split-button > button[data-command-id="' + id + '"]'); return !!button && button.parentElement.children[1].dataset.commandId === id && button.parentElement.children[1].getAttribute("aria-haspopup") === "menu"; }, id)).toBe(true); await harness.page.getByRole("button", { name: label!, exact: true }).click(); await expect.poll(() => harness.page.getByRole("menu", { name: label!, exact: true }).count()).toBe(1); await harness.page.keyboard.press("Escape"); } await command("underline"); expect(await harness.page.evaluate(()=>(window as any).currentWord.e.getState().selection.underline)).toBe(true); await command("undo"); expect(await harness.page.evaluate(()=>(window as any).currentWord.session.canUndo)).toBe(false); });
it("transports authorized inline PNG bytes through system HTML clipboard into another Word document", async () => { const clipboardPage = await harness.browser.newPage(); try { await clipboardPage.goto(harness.url.replace("doffi.lan", "127.0.0.1")); await clipboardPage.evaluate(async () => { await (window as any).openWordWorkbench(); }); const result = await clipboardPage.evaluate(async () => { const w = window as any, source = w.currentWord, previous = Object.getOwnPropertyDescriptor(navigator,"clipboard"); let items: ClipboardItem[] = []; Object.defineProperty(navigator,"clipboard",{configurable:true,value:{write:async (next:ClipboardItem[])=>{items=next;},read:async()=>items}}); try { const binary=atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="), bytes=new Uint8Array(binary.length);for(let i=0;i<bytes.length;i++)bytes[i]=binary.charCodeAt(i);await source.e.commands.insertImage({chunkId:"s0.c0",nodeId:"p0"},0,bytes,"image/png");source.e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0},{chunkId:"s0.c0",nodeId:"p0",offset:1});source.e.changedSelection();await source.e.copySelection();const html=await(await items[0]!.getType("text/html")).text(), target=await w.openWordWorkbench();target.e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0});target.e.changedSelection();await target.e.pasteWithMode("keepSource");await target.e.idle();const pasted=target.session.getChunk("s0.c0").nodes.get("p0").runs.find((run:any)=>run.embed?.kind==="img"), ref=Object.values(target.session.getStyles().word.assets)[0] as any, actual=(await target.session.loadAsset(ref.sha256)).bytes;await target.e.commands.undo();return {encoded:html.includes("wordBytes"),image:!!pasted,match:Array.from(actual).join()===Array.from(bytes).join(),undone:!target.session.canUndo,errors:[...source.errors,...target.errors]};}finally{if(previous)Object.defineProperty(navigator,"clipboard",previous);else delete(navigator as any).clipboard;}});expect(result).toEqual({encoded:true,image:true,match:true,undone:true,errors:[]});expect(harness.errors).toEqual([]); } finally { await clipboardPage.close(); } });


it("reenables underline with Ctrl+U after clearing and after explicit none", async () => {
 await open(); await command("clear-format");
 await harness.page.evaluate(() => { const e=(window as any).currentWord.e; e.canvas.stage.focus(); e.input.restore(); });
 await harness.page.keyboard.press("Control+u");
 await expect.poll(()=>harness.page.evaluate(()=>(window as any).currentWord.e.getState().selection.underline)).toBe(true);
 await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.e.commands.format({underlineStyle:"none"});m.e.canvas.stage.focus();m.e.input.restore();});
 await harness.page.keyboard.press("Control+u");
 await expect.poll(()=>harness.page.evaluate(()=>(window as any).currentWord.e.getState().selection.underlineStyle)).toBe("single");
 expect(harness.errors).toEqual([]);
});

it("keeps font form values after failure, preserves the position mode and paints native run shading", async () => {
 await open(); await harness.page.evaluate(async()=>{await(window as any).currentWord.e.commands.format({charPosition:-6,runShading:"#ddeeff"});});
 await command("font-dialog"); const dialog=harness.page.getByRole("dialog",{name:"字体",exact:true});
 await browserExpect(dialog.getByLabel("字符底纹",{exact:true})).toHaveValue("#ddeeff");
 await dialog.getByRole("tab",{name:"高级",exact:true}).click();
 const amount=dialog.getByLabel("位置磅值",{exact:true}); await amount.evaluate((field:HTMLInputElement)=>{field.step="any";}); await amount.fill("3.25");
 await dialog.getByRole("button",{name:"确定",exact:true}).click();
 await browserExpect(dialog.getByRole("alert")).toBeVisible(); await browserExpect(dialog.getByLabel("字符位置偏移",{exact:true})).toHaveValue("lowered");
 await browserExpect(amount).toHaveValue("3.25"); await amount.fill("4.5"); await dialog.getByText("其他语言设置",{exact:true}).click(); await dialog.getByLabel("字符底纹",{exact:true}).fill("#bbccdd");
 await dialog.getByRole("button",{name:"确定",exact:true}).click(); await dialog.waitFor({state:"detached"});
 const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.e.idle(); const run=m.session.getChunk("s0.c0").nodes.get("p0").runs[0],span=m.e.canvas.stage.querySelector('[data-word-source-node="p0"]');return{position:run.marks.charPosition,shading:run.marks.runShading,paint:getComputedStyle(span.querySelector(".sdk-word-text-run")??span).backgroundColor,highlight:run.marks.background,errors:m.errors};});
 expect(result).toEqual({position:-9,shading:"#bbccdd",paint:"rgb(187, 204, 221)",highlight:undefined,errors:[]}); expect(harness.errors).toEqual([]);
});

it("initializes paragraph/border defaults and submits only the changed border or fill group", async () => {
 await open(); await command("paragraph-dialog"); let dialog=harness.page.getByRole("dialog",{name:"段落",exact:true}); await browserExpect(dialog.getByLabel("特殊格式",{exact:true})).toHaveValue("none"); await dialog.getByRole("button",{name:"取消",exact:true}).click(); await dialog.waitFor({state:"detached"});
 await harness.page.evaluate(async()=>{await(window as any).currentWord.e.commands.setParagraphProperties({properties:{"border-top":"0pt none #000000","border-bottom":"2pt double #112233","background-color":"#aabbcc"}});});
 await command("paragraph-borders"); dialog=harness.page.getByRole("dialog",{name:"边框和底纹",exact:true}); await browserExpect(dialog.getByLabel("上框线",{exact:true})).not.toBeChecked();await browserExpect(dialog.getByLabel("下框线",{exact:true})).toBeChecked();
 await dialog.getByRole("tab",{name:"底纹",exact:true}).click();await browserExpect(dialog.getByLabel("段落底纹颜色",{exact:true})).toHaveValue("#aabbcc");await browserExpect(dialog.getByLabel("无颜色",{exact:true})).not.toBeChecked();await dialog.getByLabel("段落底纹颜色",{exact:true}).fill("#ddeeff"); await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"detached"});
 expect(await harness.page.evaluate(()=>(window as any).currentWord.session.getChunk("s0.c0").nodes.get("p0").properties)).toMatchObject({"css:border-bottom":"2pt double #112233","css:background-color":"#ddeeff"});
 await command("paragraph-borders");dialog=harness.page.getByRole("dialog",{name:"边框和底纹",exact:true});await dialog.getByLabel("上框线",{exact:true}).check();await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"detached"});
 expect(await harness.page.evaluate(()=>(window as any).currentWord.session.getChunk("s0.c0").nodes.get("p0").properties["css:background-color"])).toBe("#ddeeff");expect(harness.errors).toEqual([]);
});

it("keeps gallery selection pressed after shell tracking, hides qFormat false and previews character formatting", async () => {
 await open();
 const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e; await m.session.defineWordStyle({styleId:"Quote",kind:"paragraph",qFormat:false});await m.session.defineWordStyle({styleId:"CharacterPreview",kind:"character",qFormat:true,font:{"font-weight":"bold","font-style":"italic","text-decoration-line":"underline","--word-font-ascii":'"Arial"'}});await e.commands.applyStyle("Heading1");await e.idle();m.wb.update({busy:false});
 const root=m.wb.element,pressed=root.querySelector('[data-word-style="Heading1"]').getAttribute("aria-pressed"),hidden=!root.querySelector('[data-word-style="Quote"]');let format:any,paragraph=false;const original=e.livePreview.format.bind(e.livePreview),prior=e.livePreview.paragraph.bind(e.livePreview);e.livePreview.format=(value:any)=>{format=value;original(value);};e.livePreview.paragraph=(value:any)=>{paragraph=true;prior(value);};root.querySelector('[data-word-style="CharacterPreview"]').dispatchEvent(new PointerEvent("pointerenter"));e.livePreview.clear();e.livePreview.format=original;e.livePreview.paragraph=prior;return{pressed,hidden,format,paragraph,errors:m.errors};});
 expect(result).toMatchObject({pressed:"true",hidden:true,format:{bold:true,italic:true,underline:true,ascii:'"Arial"'},paragraph:false,errors:[]});expect(harness.errors).toEqual([]);
});

it("refreshes based-on choices when changing style kind and refreshes the pane after deletion", async () => {
 await open();await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.session.defineWordStyle({styleId:"CharacterBase",kind:"character"});await m.session.defineWordStyle({styleId:"RemoveMe",kind:"paragraph"});});await command("styles-pane");const pane=harness.page.locator('[aria-label="样式管理"]');
 await pane.getByLabel("文档样式",{exact:true}).selectOption("RemoveMe");await pane.getByLabel("样式类型",{exact:true}).selectOption("character");await browserExpect(pane.getByLabel("基于样式",{exact:true}).locator('option[value="CharacterBase"]')).toHaveCount(1);await browserExpect(pane.getByLabel("基于样式",{exact:true}).locator('option[value="Normal"]')).toHaveCount(0);
 await pane.getByLabel("样式类型",{exact:true}).selectOption("paragraph");await pane.getByLabel("删除后的替代样式",{exact:true}).selectOption("Normal");await pane.getByRole("button",{name:"删除并替换全文引用",exact:true}).click();await browserExpect(pane.getByLabel("文档样式",{exact:true})).toHaveValue("Normal");await browserExpect(pane.getByLabel("文档样式",{exact:true}).locator('option[value="RemoveMe"]')).toHaveCount(0);expect(harness.errors).toEqual([]);
});

it("draws whitespace and paragraph marks from contents runs, last wrapped line and empty paragraphs at multiple zooms", async () => {
 await harness.page.evaluate(async()=>{const {e}=await(window as any).openWordWorkbench({paragraphs:['<span data-node-id="contents-run">one two three four five six seven eight nine ten eleven twelve</span>','']});await e.canvas.measureAll();await e.idle();});
 await expect.poll(()=>harness.page.evaluate(()=>{const e=(window as any).currentWord.e;return["p0","p1"].every(id=>{const paragraph=e.canvas.stage.querySelector('[data-node-id="'+id+'"]');return paragraph&&paragraph.getBoundingClientRect().height>0;});})).toBe(true);
 const results=await harness.page.evaluate(async()=>{const e=(window as any).currentWord.e,original=CanvasRenderingContext2D.prototype.fillText,results:any[]=[];let labels:any[]=[];CanvasRenderingContext2D.prototype.fillText=function(text:string,x:number,y:number,...rest:any[]){if(this.canvas.dataset.wordV3FormattingMarks!==undefined)labels.push({text,x,y});return original.call(this,text,x,y,...rest as []);};
 try{for(const zoom of[1,.75,1.5]){await e.canvas.setZoom(zoom);await new Promise<void>(yes=>requestAnimationFrame(()=>requestAnimationFrame(()=>yes())));const p=e.canvas.stage.querySelector('[data-node-id="p0"]');p.style.width="180px";const span=p.querySelector('[data-word-source-node="p0"]');span.style.display="contents";const text=(()=>{const w=document.createTreeWalker(span,NodeFilter.SHOW_TEXT);let last:Text;for(let n=w.nextNode();n;n=w.nextNode())last=n as Text;return last!;})();const range=document.createRange();range.setStart(text,text.length-1);range.setEnd(text,text.length);const last=Array.from(range.getClientRects()).pop()!;labels=[];e.canvas.setShowFormattingMarks(true);const canvas=e.canvas.stage.querySelector('[data-word-v3-formatting-marks]'),box=canvas.getBoundingClientRect(),pilcrow=labels.filter(l=>l.text==="¶")[0];results.push({zoom,whitespace:labels.some(l=>l.text==="·"),paragraphs:labels.filter(l=>l.text==="¶").length,endError:Math.abs(pilcrow.x-(last.right-box.left)),lineError:Math.abs(pilcrow.y-(last.bottom-box.top-2)),wrapped:last.top>p.getBoundingClientRect().top+10*zoom});e.canvas.setShowFormattingMarks(false);}}finally{CanvasRenderingContext2D.prototype.fillText=original;}return results;});
 for(const result of results){expect(result.whitespace).toBe(true);expect(result.paragraphs).toBe(2);expect(result.wrapped).toBe(true);expect(result.endError).toBeLessThan(2);expect(result.lineError).toBeLessThan(2);}expect(harness.errors).toEqual([]);
});


it("reads native list level CSS and preserves per-level picture bullets on save", async () => {
 await open();await harness.page.evaluate(async()=>{const m=(window as any).currentWord;const png=Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="),c=>c.charCodeAt(0));await m.session.defineWordNumbering({numberingId:"PictureList",levels:[{level:0,start:1,format:"bullet",text:"•",suffix:"tab",font:"Arial",indent:42,hanging:9,pictureBullet:true},{level:1,start:2,format:"decimal",text:"%2.",suffix:"space",font:"serif",indent:60,hanging:12}]},{bytes:png,mimeType:"image/png"},undefined,0);await m.e.commands.setSelectedList("PictureList");});
 await command("list-pane");const pane=harness.page.locator('[aria-label="列表设置"]');await browserExpect(pane.getByLabel("文本缩进（磅）",{exact:true})).toHaveValue("42");await browserExpect(pane.getByLabel("悬挂缩进（磅）",{exact:true})).toHaveValue("9");await browserExpect(pane.getByLabel("编号字体",{exact:true})).toHaveValue("Arial");
 await pane.getByLabel("级别",{exact:true}).selectOption({value:"1"});await browserExpect(pane.getByLabel("文本缩进（磅）",{exact:true})).toHaveValue("60");await pane.getByLabel("起始编号",{exact:true}).fill("3");await pane.getByRole("button",{name:"保存并应用",exact:true}).click();
 await expect.poll(()=>harness.page.evaluate(()=>(window as any).currentWord.session.getStyles().word.metadata.word.numbering.find((n:any)=>n.numberingId==="PictureList").levels[1].start)).toBe(3);
 const result=await harness.page.evaluate(()=>{const m=(window as any).currentWord,levels=m.session.getStyles().word.metadata.word.numbering.find((n:any)=>n.numberingId==="PictureList").levels;return{first:!!levels[0].pictureBulletAssetPath,second:!!levels[1].pictureBulletAssetPath,width:levels[0].pictureBulletWidthPt,errors:m.errors};});expect(result).toEqual({first:true,second:false,width:9,errors:[]});expect(harness.errors).toEqual([]);
});


it("does not restore a stale Word range when selection changes inside a native dialog", async () => {
 await open();
 for(const id of["font-dialog","paragraph-dialog","tabs-dialog","paragraph-borders"]){await command(id);const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e;e.selection.set({chunkId:"s0.c1",nodeId:"p1",offset:2});e.changedSelection();e.input.restore();const dialog=m.wb.element.querySelector("dialog[open]") as HTMLDialogElement;Array.from(dialog.querySelectorAll("button")).find((b:any)=>b.textContent==="取消")!.click();const immediate=e.selection.range;await new Promise(yes=>setTimeout(yes,30));return{immediate,after:e.selection.range};});expect(result.immediate.focus).toMatchObject({chunkId:"s0.c1",nodeId:"p1",offset:2});expect(result.after).toEqual(result.immediate);}
 expect(harness.errors).toEqual([]);
});


it("keeps adjacent unselected runs outside a character preview and marks mixed color inputs without empty values", async () => {
 await open();const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e;await e.commands.format({color:"#ff0000"});await m.session.formatText("p0",0,2,{color:"#0000ff"});e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:2},{chunkId:"s0.c0",nodeId:"p0",offset:4});e.changedSelection();await e.idle();const spans=Array.from(e.canvas.stage.querySelectorAll('[data-word-source-node="p0"]')) as HTMLElement[],first=spans.find(span=>span.textContent==="AB")!,before=first.getAttribute("style");e.livePreview.format({color:"#00ff00"});const adjacent=first.getAttribute("style")===before;e.livePreview.clear();e.selection.set({chunkId:"s0.c0",nodeId:"p0",offset:0},{chunkId:"s0.c0",nodeId:"p0",offset:4});e.changedSelection();e.canvas.stage.focus();e.input.restore();return{adjacent};});expect(result.adjacent).toBe(true);
 await command("font-dialog");const color=harness.page.getByRole("dialog",{name:"字体",exact:true}).getByLabel("字符颜色",{exact:true});await browserExpect(color).toHaveAttribute("data-mixed","true");expect(await color.inputValue()).toMatch(/^#[0-9a-f]{6}$/);await harness.page.keyboard.press("Escape");expect(harness.errors).toEqual([]);
});


it("keeps inline highlight above native run shading in the preview and editing canvas", async () => {
 await open();const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord,e=m.e;await e.commands.format({runShading:"#bbccdd",background:"#ffff00"});await e.idle();const paint=()=>getComputedStyle(e.canvas.stage.querySelector('[data-word-source-node="p0"] .sdk-word-text-run')).backgroundColor,edit=paint();m.wb.setMode("readonly");await e.idle();const preview=paint();m.wb.setMode("edit");await e.commands.format({background:"transparent"});await e.idle();return{edit,preview,shading:paint(),marks:m.session.getChunk("s0.c0").nodes.get("p0").runs[0].marks,errors:m.errors};});expect(result).toMatchObject({edit:"rgb(255, 255, 0)",preview:"rgb(255, 255, 0)",shading:"rgb(187, 204, 221)",marks:{runShading:"#bbccdd",background:"transparent"},errors:[]});expect(harness.errors).toEqual([]);
});


it("preserves unchanged font fields after a rejected format transaction and allows correcting it", async () => {
 await open();await harness.page.evaluate(async()=>{await(window as any).currentWord.e.commands.format({charPosition:-6,runShading:"#bbccdd"});});await command("font-dialog");const dialog=harness.page.getByRole("dialog",{name:"字体",exact:true}),ascii=dialog.getByLabel("ASCII 字体",{exact:true}),original=await ascii.inputValue();await dialog.getByRole("tab",{name:"高级",exact:true}).click();await dialog.getByText("其他语言设置",{exact:true}).click();await dialog.getByLabel("西文语言",{exact:true}).fill("en-US;display:none");await dialog.getByRole("button",{name:"确定",exact:true}).click();await browserExpect(dialog.getByRole("alert")).toBeVisible();await browserExpect(ascii).toHaveValue(original);await browserExpect(dialog.getByLabel("字符位置偏移",{exact:true})).toHaveValue("lowered");await browserExpect(dialog.getByLabel("位置磅值",{exact:true})).toHaveValue("3");await dialog.getByLabel("西文语言",{exact:true}).fill("en-US");await dialog.getByLabel("字符底纹",{exact:true}).fill("");await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"detached"});const result=await harness.page.evaluate(async()=>{const m=(window as any).currentWord;await m.e.idle();return m.session.getChunk("s0.c0").nodes.get("p0").runs[0].marks;});expect(result).toMatchObject({charPosition:-6,langVal:"en-US",runShading:"transparent"});expect(harness.errors).toEqual([]);
});
