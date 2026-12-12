// Local acceptance after build:packages. Supply DOCX paths explicitly to
// keep private fonts and the native comparison corpus outside the package.
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { basename } from "node:path";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { wordStoreData } from "../../../../scripts/word-v3-browser-harness.mjs";
import { createWordV3EditorBrowser } from "../../../../scripts/phase2-3-word-editor-benchmark.mjs";

const inputs = process.argv.slice(2);
assert(inputs.length);
const harness = await createWordV3EditorBrowser();
try {
  for (const input of inputs) {
    const documentId = "word-pages";
    const store = new InMemoryChunkStore({
      formatVersion: 2,
      documentId,
      kind: "document",
      outline: [],
      chunkIndex: {},
      assetIndex: {},
      versionVector: {},
    });
    await importDocxToChunkedPackage(
      new Uint8Array(await readFile(input)),
      store,
      { documentId, unsupportedContent: "reject" },
    );
    const result = await harness.page.evaluate(
      async (data) => {
        const w = window,
          fonts = w.wordV3Fonts;
        const session = w.wordV3.createWordKernelSession({
          store: await w.wordV3Store(data),
          actorId: "pages",
          clientOptions: { inlineFallback: true },
        });
        await session.open();
        const host = document.getElementById("host"),
          errors = [];
        const editor = w.WordV3Editor.mountWordV3Editor(host, {
          session,
          mode: "readonly",
          canvas: { background: false, fonts },
          onError: (e) => errors.push(e.message),
        });
        try {
          await editor.ready;
          const canvas = editor.canvas,
            stage = canvas.stage;
          await canvas.measureAll();
          await editor.idle();
          const pageInfo = (page) => {
            const rect = page.getBoundingClientRect();
            const body = page.querySelector(".word-v3-body");
            return {
              width: Math.round(rect.width),
              height: Math.round(rect.height),
              rows: [...body.querySelectorAll("tr")].map((el) =>
                Math.round(el.getBoundingClientRect().height * 10),
              ),
              blocks: [...body.querySelectorAll("p,h1,h2,h3")].map((el) => {
                const r = el.getBoundingClientRect();
                return [
                  el.dataset.nodeId,
                  el.textContent,
                  Math.round((r.top - rect.top) * 10),
                  Math.round(r.height * 10),
                ];
              }),
            };
          };
          const capture = async () => {
            const pages = [];
            for (let i = 0; i < canvas.layout.pageCount(); i++) {
              await canvas.jumpToPage(i);
              await editor.idle();
              pages.push(
                pageInfo(
                  stage.querySelector(
                    '.word-v3-page[data-word-page-index="' + i + '"]',
                  ),
                ),
              );
            }
            return pages;
          };
          const preview = await capture();
          editor.setMode("edit");
          await editor.idle();
          const edit = await capture();
          const printed = await w.wordV3.renderWordV3Print(session, { fonts });
          try {
            const print = printed.pages.map(pageInfo);
            return {
              preview,
              edit,
              print,
              errors,
              sameCanvas:
                canvas === editor.canvas && stage === editor.canvas.stage,
            };
          } finally {
            printed.dispose();
          }
        } finally {
          await editor.dispose();
          await session.dispose();
        }
      },
      await wordStoreData(store),
    );
    console.log({
      name: basename(input),
      modes: [result.preview.length, result.edit.length, result.print.length],
      blocks: result.preview.map((p) => p.blocks.length),
      firstRows: result.preview[0]?.rows,
      sameCanvas: result.sameCanvas,
      errors: result.errors,
    });
    assert(result.sameCanvas);
    assert.deepEqual(result.errors, []);
    assert(
      result.preview.length && result.preview.some((p) => p.blocks.length),
    );
    assert.deepEqual(result.preview, result.edit);
    assert.deepEqual(result.edit, result.print);
  }
} finally {
  await harness.close();
}
