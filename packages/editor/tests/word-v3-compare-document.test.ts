import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "../../../tests/office-parity-v3/word-zip.js";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";
import { macosWordDocx, wordParagraph, wordRun } from "../../../tests/office-parity-v3/word-showcase-fixture.js";

it("macOS comparison reads a real revised DOCX through its host, exports native tracked changes and undoes once; invalid and stale imports preserve source", async () => {
  const prefix = workbenchRepository;
  const h = await createWorkbenchV3Browser({ plugins: [{ name: "macos-current-docx-compare", enforce: "pre", resolveId(id) {
    if (id === "@doffi/editor") return prefix + "/packages/editor/src/index.ts";
    if (id === "@doffi/editor/react") return "\0macos-compare-react";
    if (id === "./word-web-fonts.js") return "\0macos-compare-fonts";
    if (id === "./word-v3-comparison.js") return "\0macos-compare-reader";
    return undefined;
  }, load(id) {
    if (id === "\0macos-compare-react") return `import{createElement}from"react";import{WordWorkbench as Current}from${JSON.stringify(prefix + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};export function WordWorkbench(props){return createElement(Current,{...props,onWorkbenchChange:wb=>{if(wb)window.compareWorkbench=wb;props.onWorkbenchChange?.(wb);}});}`;
    if (id === "\0macos-compare-fonts") return 'export const wordWebFonts=[{family:"Doffi Sans SC",aliases:["Noto Sans CJK SC","等线","DengXian","Microsoft YaHei","微软雅黑","Segoe UI"],fallbackOnly:true,load:()=>fetch("/fonts/sans-regular.woff2").then(r=>r.arrayBuffer())}];';
    if (id === "\0macos-compare-reader") return `import{readWordV3ComparisonDocument as read}from${JSON.stringify(prefix + "/apps/playground/src/word-v3-comparison.ts")};export async function readWordV3ComparisonDocument(file,signal){const text=await read(file,signal);if(window.compareHold){window.compareEntered=true;window.compareSignal=signal;await new Promise(yes=>window.releaseCompare=yes);}return text;}`;
    return undefined;
  }}], entry: `import{createElement}from"react";import{createRoot}from"react-dom/client";import{WordV3Playground}from${JSON.stringify(prefix + "/apps/playground/src/WordV3Playground.tsx")};window.start=()=>createRoot(document.getElementById("host")).render(createElement(WordV3Playground,{onBack(){}}));` });
  const page = h.page, original = macosWordDocx(wordParagraph(wordRun("第一段 old text")) + wordParagraph(wordRun("第二段 unchanged"))), revised = macosWordDocx(wordParagraph(wordRun("第一段 new text")) + wordParagraph(wordRun("第二段 unchanged")) + wordParagraph(wordRun("新增中文 😀𠀀")));
  const file = (bytes: Uint8Array, name = "revised.docx") => ({ name, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(bytes) });
  const snapshot = () => page.evaluate(() => { const w = (window as any).compareWorkbench, s = w.editor.session, styles = s.getStyles(), {word: _index, ...tokens} = styles.tokens; return { source: JSON.stringify({ metadata: styles.word.metadata, themeCss: styles.themeCss, tokens, chunks: s.loadedChunkIds.map((id: string) => [id, s.getChunk(id)]) }, (_, value) => value instanceof Map ? [...value] : value), indexes: JSON.stringify(styles), title: styles.word.metadata.title, undo: s.canUndo, vector: s.getVersionVector() }; });
  const dialog = async () => { await page.getByRole("tab", { name: "审阅", exact: true }).click(); await page.getByRole("button", { name: "比较", exact: true }).click(); return page.getByRole("dialog", { name: "比较文档", exact: true }); };
  try {
    await page.evaluate(() => (window as any).start()); await page.waitForFunction(() => (window as any).compareWorkbench?.loaded);
    await page.getByLabel("Word v3 打开 DOCX", { exact: true }).setInputFiles(file(original, "original.docx"));
    await page.waitForFunction(() => { const w = (window as any).compareWorkbench; return w?.loaded && !w.disposed && w.config.title === "original.docx"; });
    const before = await snapshot(); expect(before.undo).toBe(false);
    let form = await dialog(); await form.getByLabel("修订版 DOCX 文件", { exact: true }).setInputFiles(file(new Uint8Array([1, 2, 3]))); await form.getByRole("button", { name: "确定", exact: true }).click(); await form.getByRole("alert").waitFor(); expect(await snapshot()).toEqual(before); await form.getByRole("button", { name: "取消", exact: true }).click(); await form.waitFor({ state: "detached" });
    form = await dialog(); await form.getByLabel("修订版 DOCX 文件", { exact: true }).setInputFiles(file(revised)); await form.getByLabel("修订作者", { exact: true }).fill("比较者"); await form.getByRole("button", { name: "确定", exact: true }).click(); await form.waitFor({ state: "detached" });
    const changed = await snapshot(); expect(changed.undo).toBe(true); expect(changed.title).toBe("original.docx vs revised.docx");
    const revisions = await page.evaluate(() => { const s = (window as any).compareWorkbench.editor.session; return s.loadedChunkIds.flatMap((id: string) => s.getChunk(id).records.filter((record: any) => record.field === "revisions").map((record: any) => record.value)); });
    expect(revisions.some((revision: any) => revision.kind === "insert")).toBe(true); expect(revisions.some((revision: any) => revision.kind === "delete")).toBe(true); expect(revisions.every((revision: any) => revision.author === "比较者")).toBe(true);
    const downloaded = page.waitForEvent("download"); await page.getByRole("button", { name: "文件菜单", exact: true }).click(); await page.getByRole("menuitem", { name: "导出 DOCX", exact: true }).click(); const download = await downloaded, path = await download.path(); if (!path) throw new Error("Missing current host DOCX download."); const bytes = new Uint8Array(await readFile(path)), parts = unzipSync(bytes), xml = strFromU8(parts["word/document.xml"]!); expect(xml).toContain("<w:ins"); expect(xml).toContain("<w:del"); expect(xml).toContain('w:author="比较者"'); expect(xml).toContain("新增中文 😀𠀀"); expect(strFromU8(parts["docProps/core.xml"]!)).toContain("original.docx vs revised.docx");
    const reopened = new InMemoryChunkStore({ formatVersion: 2, documentId: "macos-compared", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage(bytes, reopened, { documentId: "macos-compared", unsupportedContent: "reject" });
    await page.evaluate(async () => { const e = (window as any).compareWorkbench.editor; await e.commands.undo(); await e.idle(); }); const undone = await snapshot(); expect(JSON.parse(undone.source)).toEqual(JSON.parse(before.source)); expect(undone.undo).toBe(false);
    form = await dialog(); await form.getByLabel("修订版 DOCX 文件", { exact: true }).setInputFiles(file(revised)); await page.evaluate(() => { (window as any).compareHold = true; }); await form.getByRole("button", { name: "确定", exact: true }).click(); await page.waitForFunction(() => (window as any).compareEntered);
    await page.evaluate(async () => { const e = (window as any).compareWorkbench.editor, s = e.session, chunk = s.getStyles().word.chunks.find((item: any) => item.sectionIndex !== undefined), p = s.getChunk(chunk.chunkId).blocks.find((node: any) => node.text !== undefined); await s.insertText({ chunkId: chunk.chunkId, nodeId: p.nodeId }, 0, "并发编辑 "); await e.idle(); }); const concurrent = await snapshot();
    await page.evaluate(() => { (window as any).compareHold = false; (window as any).releaseCompare(); }); await form.getByRole("alert").waitFor(); expect(await snapshot()).toEqual(concurrent); await form.getByRole("button", { name: "取消", exact: true }).click(); await form.waitFor({ state: "detached" });
    expect(await page.getByRole("alert").allInnerTexts()).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
}, 120000);
