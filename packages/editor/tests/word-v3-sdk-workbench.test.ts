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
