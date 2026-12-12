import { afterAll, beforeAll, beforeEach, expect, it } from "vitest";
import { macosWordDocx, wordParagraph, wordRun } from "../../../tests/office-parity-v3/word-showcase-fixture.js";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";

let h: Awaited<ReturnType<typeof createWorkbenchV3Browser>>;
const key = "doffi.word.autoText.v3";
beforeAll(async () => {
  const prefix = workbenchRepository;
  h = await createWorkbenchV3Browser({ plugins: [{ name: "macos-auto-text-current-sdk", enforce: "pre", resolveId(id) {
    if (id === "@doffi/editor") return prefix + "/packages/editor/src/index.ts";
    if (id === "@doffi/editor/react") return "\0macos-auto-text-react";
    if (id === "@doffi/office") return prefix + "/packages/office/src/index.ts";
    if (id === "./word-web-fonts.js") return "\0macos-auto-text-fonts";
    return undefined;
  }, load(id) {
    if (id === "\0macos-auto-text-react") return `import{createElement}from"react";import{WordWorkbench as Current}from${JSON.stringify(prefix + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};export function WordWorkbench(props){return createElement(Current,{...props,onError:error=>{(window.autoTextErrors??=[]).push(error?.stack??String(error));props.onError?.(error);},onWorkbenchChange:value=>{if(value&&value!==window.autoTextWorkbench)window.autoTextMounts=(window.autoTextMounts??0)+1;window.autoTextWorkbench=value;props.onWorkbenchChange?.(value);}});}`;
    if (id === "\0macos-auto-text-fonts") return 'export const wordWebFonts=[{family:"Doffi Sans SC",aliases:["Noto Sans CJK SC","等线","DengXian","Microsoft YaHei","微软雅黑","Segoe UI"],fallbackOnly:true,load:()=>fetch("/fonts/sans-regular.woff2").then(r=>r.arrayBuffer())}];';
    return undefined;
  } }], entry: `import{createElement}from"react";import{createRoot}from"react-dom/client";import{WordV3Playground}from${JSON.stringify(prefix + "/apps/playground/src/WordV3Playground.tsx")};import{createWordKernelSession,InMemoryChunkStore,wordNativeText,wordNodeHtml}from"@doffi/core";import{exportChunkedPackageToDocx,importDocxToChunkedPackage}from${JSON.stringify(prefix + "/packages/office/src/docx-chunk-codec.ts")};Object.assign(window,{autoTextNative:{createWordKernelSession,InMemoryChunkStore,wordNativeText,wordNodeHtml,exportChunkedPackageToDocx,importDocxToChunkedPackage}});window.start=()=>{window.appRoot=createRoot(document.getElementById("host"));window.appRoot.render(createElement(WordV3Playground,{onBack(){}}));};` });
}, 120000);
afterAll(async () => { await h?.close(); });
async function ready(): Promise<void> {
  await h.page.waitForFunction(() => { const value = (window as any).autoTextWorkbench; return !!value && !value.disposed && value.loaded; });
  await h.page.getByRole("button", { name: "切换查看", exact: true }).waitFor();
}
beforeEach(async () => { await h.page.reload(); await h.page.evaluate(() => { localStorage.clear(); (window as any).start(); }); await ready(); });
async function snapshot() {
  return h.page.evaluate(async () => {
    const e = (window as any).autoTextWorkbench.editor, s = e.session; await e.idle();
    const chunks = s.getStyles().word.chunks.filter((chunk: any) => chunk.sectionIndex !== undefined); await s.ensureChunksLoaded(chunks.map((chunk: any) => chunk.chunkId));
    const styles = s.getStyles(), { word: _wordTokens, ...tokens } = styles.tokens;
    const source = { metadata: styles.word.metadata, themeCss: styles.themeCss, tokens, chunks: chunks.map((chunk: any) => { const view = s.getChunk(chunk.chunkId); return { chunkId: chunk.chunkId, html: view.blocks.map((node: any) => (window as any).autoTextNative.wordNodeHtml(node)), records: view.records }; }) };
    return { texts: chunks.flatMap((chunk: any) => [...s.getChunk(chunk.chunkId).nodes.values()].filter((node: any) => node.text !== undefined).map((node: any) => node.text)), source, styles: JSON.stringify(styles), vector: s.getVersionVector(), undo: s.canUndo, redo: s.canRedo };
  });
}
async function parts() {
  await h.page.getByRole("tab", { name: "插入", exact: true }).click(); await h.page.getByRole("button", { name: "文档部件", exact: true }).click();
  const dialog = h.page.getByRole("dialog", { name: "文档部件与自动图文集", exact: true }); await dialog.waitFor(); return dialog;
}
async function selectAll(): Promise<string> {
  await h.page.locator(".word-v3-body p").first().click(); await h.page.keyboard.press("Control+a");
  return h.page.evaluate(async () => { const e = (window as any).autoTextWorkbench.editor; await e.idle(); return (await e.selection.text()).trim(); });
}

it("macOS AutoText saves a real 260-paragraph cross-chunk Ctrl+A selection, escapes it, inserts it into Playground New and preserves exact source through native reopens and Undo", async () => {
  const values = Array.from({ length: 260 }, (_, index) => (index === 0 ? "  " : "") + `第${index}段 中文 <&> \"引号\" '单引号' 😀𠀀` + (index === 259 ? "  " : "")), expected = values.join("\n").trim(), page = h.page;
  await page.getByLabel("Word v3 打开 DOCX", { exact: true }).setInputFiles({ name: "auto-text-260.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(macosWordDocx(values.map(value => wordParagraph(wordRun(value))).join(""))) });
  await page.waitForFunction(() => (window as any).autoTextWorkbench?.editor.session.getStyles().word.chunks.filter((chunk: any) => chunk.sectionIndex !== undefined).length > 1); await ready();
  const selected = await selectAll(); expect(selected).toBe(expected);
  const range = await page.evaluate(() => (window as any).autoTextWorkbench.editor.selection.range); expect(range.anchor.chunkId).not.toBe(range.focus.chunkId);
  const dialog = await parts(); await dialog.getByLabel("新建自动图文集名称", { exact: true }).fill("跨分块中文签名"); await dialog.getByRole("button", { name: "将所选内容保存到自动图文集", exact: true }).click();
  await page.waitForFunction(storageKey => { const entries = JSON.parse(localStorage.getItem(storageKey) ?? "[]"), blocks = (window as any).autoTextWorkbench.editor.session.getStyles().word.metadata.word?.buildingBlocks ?? []; return entries.length === 1 && blocks.some((block: any) => block.id === entries[0].id); }, key);
  const saved = await page.evaluate(storageKey => JSON.parse(localStorage.getItem(storageKey)!), key); expect(saved).toHaveLength(1); expect(Object.keys(saved[0]).sort()).toEqual(["id", "name", "text"]); expect(saved[0]).toMatchObject({ name: "跨分块中文签名", text: expected });
  const block = await page.evaluate(id => (window as any).autoTextWorkbench.editor.session.getStyles().word.metadata.word.buildingBlocks.find((value: any) => value.id === id), saved[0].id);
  const escaped = expected.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;").replaceAll("'", "&#39;"); expect(block.html).toBe('<p style="white-space:pre-wrap">' + escaped + "</p>");
  await dialog.getByRole("button", { name: "取消", exact: true }).click();
  const mounts = await page.evaluate(() => (window as any).autoTextMounts); await page.getByRole("button", { name: "文件菜单", exact: true }).click(); await page.getByRole("menuitem", { name: "新建", exact: true }).click(); await page.waitForFunction(previous => (window as any).autoTextMounts > previous, mounts); await ready();
  const empty = await snapshot(); expect(empty.texts).toEqual([""]); expect(empty.undo).toBe(false);
  const insertion = await parts(); await insertion.getByLabel("文档部件", { exact: true }).selectOption(saved[0].id); await insertion.getByRole("button", { name: "插入所选部件", exact: true }).click(); await insertion.waitFor({ state: "hidden" });
  const inserted = await snapshot(); expect(inserted.texts).toEqual([expected]); expect(inserted.undo).toBe(true);
  const native = await page.evaluate(async () => {
    const w = window as any, s = w.autoTextWorkbench.editor.session, api = w.autoTextNative; await s.flush(); let current = s.options.store; const texts: string[][] = [];
    for (let pass = 0; pass < 2; pass++) {
      const bytes = (await api.exportChunkedPackageToDocx(current)).bytes, store = new api.InMemoryChunkStore({ formatVersion: 2, documentId: "auto-text-native-" + pass, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      await api.importDocxToChunkedPackage(bytes, store, { documentId: "auto-text-native-" + pass, unsupportedContent: "reject" }); const next = api.createWordKernelSession({ actorId: "auto-text-native", store, clientOptions: { inlineFallback: true } }); await next.open();
      try { const chunks = next.getStyles().word.chunks.filter((chunk: any) => chunk.sectionIndex !== undefined); await next.ensureChunksLoaded(chunks.map((chunk: any) => chunk.chunkId)); texts.push(chunks.flatMap((chunk: any) => [...next.getChunk(chunk.chunkId).nodes.values()].filter((node: any) => node.text !== undefined).map((node: any) => api.wordNativeText(node)))); }
      finally { await next.dispose(); } current = store;
    }
    return texts;
  });
  expect(native).toEqual([[expected], [expected]]);
  await page.getByRole("button", { name: "撤销", exact: true }).first().click(); const undone = await snapshot(); expect(undone.texts).toEqual(empty.texts); expect(undone.source).toEqual(empty.source); expect(undone.undo).toBe(false); expect(undone.redo).toBe(true);
  const deletion = await parts(); await deletion.getByLabel("文档部件", { exact: true }).selectOption(saved[0].id); await deletion.getByRole("button", { name: "删除所选自动图文集", exact: true }).click(); await page.waitForFunction(storageKey => localStorage.getItem(storageKey) === "[]", key); expect(await snapshot()).toEqual(undone); await deletion.getByRole("button", { name: "取消", exact: true }).click();
  expect(await page.getByRole("alert").allInnerTexts(), JSON.stringify(await page.evaluate(() => (window as any).autoTextErrors))).toEqual([]); expect(h.errors).toEqual([]);
}, 120000);

it("macOS AutoText rejects an invalid local library and storage write failures without changing current source, version or history", async () => {
  const page = h.page; await page.locator(".word-v3-body p").first().click(); await page.keyboard.insertText("不能污染 <&> 中文 😀𠀀"); await selectAll(); const before = await snapshot();
  await page.evaluate(storageKey => localStorage.setItem(storageKey, JSON.stringify([{ id: "bad-entry", name: "非法条目", text: "private", html: '<img src="x" onerror="window.injected=true">' }])), key);
  const dialog = await parts(); expect(await dialog.getByRole("alert").innerText()).toContain("无效"); expect(await dialog.getByRole("option", { name: "非法条目", exact: true }).count()).toBe(0);
  await dialog.getByLabel("新建自动图文集名称", { exact: true }).fill("合法选择"); await dialog.getByRole("button", { name: "将所选内容保存到自动图文集", exact: true }).click(); await page.waitForFunction(() => !(window as any).autoTextWorkbench.busy); expect(await snapshot()).toEqual(before); expect(await page.evaluate(() => (window as any).injected)).toBeUndefined();
  await dialog.getByRole("button", { name: "清除无效本地库", exact: true }).click(); expect(await page.evaluate(storageKey => localStorage.getItem(storageKey), key)).toBeNull(); expect(await snapshot()).toEqual(before);
  await page.evaluate(storageKey => { const original = Storage.prototype.setItem; (window as any).restoreAutoTextStorage = () => { Storage.prototype.setItem = original; }; Storage.prototype.setItem = function (name, value) { if (name === storageKey) throw new DOMException("full", "QuotaExceededError"); original.call(this, name, value); }; }, key);
  try {
    await dialog.getByRole("button", { name: "将所选内容保存到自动图文集", exact: true }).click(); await page.waitForFunction(() => [...document.querySelectorAll('[role="alert"]')].some(node => node.textContent?.includes("无法保存本地自动图文集"))); expect(await snapshot()).toEqual(before); expect(await page.evaluate(storageKey => localStorage.getItem(storageKey), key)).toBeNull();
  } finally { await page.evaluate(() => (window as any).restoreAutoTextStorage()); }
  await dialog.getByRole("button", { name: "取消", exact: true }).click(); expect(await snapshot()).toEqual(before); expect(h.errors).toEqual([]);
}, 60000);

it("macOS AutoText rejects a save whose asynchronous source selection became readonly before storage or Kernel writes", async () => {
  const page = h.page; await page.locator(".word-v3-body p").first().click(); await page.keyboard.insertText("过期选择 中文 <&> 😀𠀀"); await selectAll(); const before = await snapshot(), dialog = await parts();
  await dialog.getByLabel("新建自动图文集名称", { exact: true }).fill("过期自动图文集");
  await page.evaluate(() => {
    const selection = (window as any).autoTextWorkbench.editor.selection, original = selection.text;
    let release!: () => void; const barrier = new Promise<void>(yes => { release = yes; });
    (window as any).releaseAutoTextSelection = release; (window as any).restoreAutoTextSelection = () => { selection.text = original; };
    selection.text = async function () { const value = await original.call(this); (window as any).autoTextSelectionCaptured = true; await barrier; return value; };
  });
  try {
    await dialog.getByRole("button", { name: "将所选内容保存到自动图文集", exact: true }).click(); await page.waitForFunction(() => (window as any).autoTextSelectionCaptured);
    await page.evaluate(() => { (window as any).autoTextWorkbench.editor.setMode("readonly"); (window as any).releaseAutoTextSelection(); });
    await page.waitForFunction(() => [...document.querySelectorAll('[role="alert"]')].some(node => node.textContent?.includes("当前不能保存或删除自动图文集")));
    expect(await page.evaluate(storageKey => localStorage.getItem(storageKey), key)).toBeNull(); expect(await snapshot()).toEqual(before);
  } finally { await page.evaluate(() => { (window as any).releaseAutoTextSelection(); (window as any).restoreAutoTextSelection(); (window as any).autoTextWorkbench.editor.setMode("edit"); }); }
  await dialog.getByRole("button", { name: "取消", exact: true }).click(); expect(await snapshot()).toEqual(before); expect(h.errors).toEqual([]);
}, 60000);
