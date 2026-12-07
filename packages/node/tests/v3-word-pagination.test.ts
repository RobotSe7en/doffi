import { expect, it } from "vitest";
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import type { WordRenderReport } from "@doffi/render/contracts";
import type { NodeWebFont } from "../src/render.js";
import { renderToPdfPng } from "../src/v3/render-pdf-png.js";
import { completeDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { createWordV3Browser, wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

const root = fileURLToPath(new URL("../../../", import.meta.url));

it("matches every live physical page and fragment boundary with Node PDF for a complex native DOCX and a Chinese native fixture", async () => {
  const harness = await createWordV3Browser(), results: unknown[] = [];
  try {
    const definitions = await harness.page.evaluate(() => (window as unknown as Record<string, any>).wordV3Fonts.map(({ load: _load, ...definition }: Record<string, unknown>) => definition)), webFonts: NodeWebFont[] = (definitions as Omit<NodeWebFont, "path" | "load">[]).map((definition, index) => ({ ...definition, path: resolve(root, harness.fontEvidence[index]!.file) }));
    const browserExecutable = process.env.DOFFI_BROWSER_EXECUTABLE ?? process.env.DOFFI_CHROMIUM_EXECUTABLE ?? (existsSync("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome") ? "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" : undefined);
    for (const [name, bytes] of [["complex-native-toc-table-notes", completeDocxV3Fixture({ headings: 42, revisions: 12, tableRows: 100, complexToc: true, tocRows: 12, tocSharedText: true, images: true })], ["native-chinese-fonts", new Uint8Array(await readFile(resolve(root, "examples/docx/09-chinese-fonts.docx")))]] as const) {
      const store = new InMemoryChunkStore({ formatVersion: 2, documentId: name, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
      await importDocxToChunkedPackage(bytes, store, { documentId: name, blocksPerChunk: 4, tableRowsPerChunk: 32 });
      const live = await harness.page.evaluate(async data => {
        const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "live-pages", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
        const canvas = new w.wordV3.VirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordV3Fonts });
        try { await canvas.ready; await canvas.measureAll(); const pages = []; w.__wordV3DigestCalls = 0;
          for (let index = 0; index < canvas.layout.pageCount(); index++) { await canvas.jumpToPage(index); await canvas.syncViewport(); const page = canvas.stage.querySelector('[data-word-page-index="' + index + '"]'); if (!page) throw new Error("Missing live page"); pages.push(w.wordV3.readWordV3PageBoundary(page)); }
          return { pages, digest: w.__wordV3DigestCalls };
        } finally { canvas.dispose(); await session.dispose(); }
      }, await wordStoreData(store));
      const lifecycle: string[] = [], output = await renderToPdfPng(store, { ...(browserExecutable ? { browserExecutable } : {}), webFonts, timeoutMs: 60000, maxPixels: 256 * 1024 * 1024, maxInputBytes: 256 * 1024 * 1024, onLifecycle: event => lifecycle.push(event) });
      const report = output.report as WordRenderReport, pdfPages = Buffer.from(output.bytes).toString("latin1").match(/\/Type\s*\/Page\b/g)?.length ?? 0;
      results.push({ name, livePages: live.pages.length, pdfPages, reportPages: report.pages.length, liveBoundaries: live.pages, nodeBoundaries: report.v3PageBoundaries, lifecycle, digest: live.digest, bytes: output.bytes.length });
      expect(live.digest).toBe(0); expect(pdfPages).toBe(live.pages.length); expect(report.v3PageBoundaries).toEqual(live.pages); expect(lifecycle).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
    }
  } finally { await harness.close(); await mkdir(resolve(root, ".cache/v3-wave-b"), { recursive: true }); await writeFile(resolve(root, ".cache/v3-wave-b/node-browser-pagination.json"), JSON.stringify({ results }, null, 2) + "\n"); }
}, 120000);
