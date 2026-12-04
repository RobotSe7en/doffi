import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { syntheticWordV3EditorStore } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import { createWordV3Browser, wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

let harness: Awaited<ReturnType<typeof createWordV3Browser>>;
let pages: Awaited<ReturnType<typeof wordStoreData>>, notes: typeof pages;
beforeAll(async () => {
  pages = await wordStoreData(await syntheticWordV3EditorStore(5));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "print-limits-notes", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 1, revisions: 0, tableRows: 2 }), store, { documentId: "print-limits-notes", blocksPerChunk: 4 });
  notes = await wordStoreData(store);
  harness = await createWordV3Browser();
}, 120000);
afterAll(async () => { await harness?.close(); });

async function printWithBudget(budget: Record<string, number>, source = pages, fieldEntries = 0) {
  return harness.page.evaluate(async ({ budget, source, fieldEntries }) => {
    const w = window as unknown as Record<string, any>, host = document.getElementById("host")!;
    const session = w.wordV3.createWordKernelSession({ actorId: "print-budget", store: await w.wordV3Store(source), clientOptions: { inlineFallback: true } });
    await session.open();
    if (fieldEntries) {
      await session.ensureChunksLoaded(session.getStyles().word.chunks.map((chunk: { chunkId: string }) => chunk.chunkId));
      const fields = [...session.getStyles().word.metadata.word.fields, ...session.loadedChunkIds.flatMap((id: string) => session.getChunk(id).records.filter((record: any) => record.field === "fields").map((record: any) => record.value))];
      await session.refreshTocField(fields.find((field: { instruction: string }) => /^\s*TOC\b/i.test(field.instruction)).nodeId,
        Array.from({ length: fieldEntries }, (_, index) => ({ targetNodeId: session.readOutline()[0].nodeId, text: "目录项 " + index, level: 1, pageLabel: "1" })));
    }
    // Keep detached elements too: observing attached DOM alone would miss a
    // page constructed and discarded before the budget error was reported.
    const created: HTMLElement[] = [], original = document.createElement;
    document.createElement = function (this: Document, tag: string, options?: ElementCreationOptions) {
      const element = original.call(this, tag, options); created.push(element); return element;
    } as typeof document.createElement;
    let code: string | undefined, message: string | undefined, pageCount = 0;
    try {
      const print = await w.wordV3.renderWordV3Print(session, { container: host, fonts: w.wordV3Fonts, ...budget });
      pageCount = print.pages.length; print.dispose(); print.dispose();
    } catch (error) { code = (error as { code?: string }).code; message = String((error as Error).message); }
    finally { document.createElement = original; await session.dispose(); }
    const pools = created.filter(element => element.hasAttribute("data-word-measure-pool"));
    return { code, message, pageCount, createdPages: created.filter(element => element.classList.contains("word-v3-page")).length,
      createdFieldLines: created.filter(element => element.classList.contains("sdk-field-line")).length,
      hostChildren: host.childNodes.length, connectedCreated: created.filter(element => element.isConnected).length,
      poolCount: pools.length, poolChildren: pools.reduce((total, element) => total + element.childNodes.length, 0),
      shadowChildren: created.reduce((total, element) => total + (element.shadowRoot?.childNodes.length ?? 0), 0) };
  }, { budget, source, fieldEntries });
}

function expectClean(result: Awaited<ReturnType<typeof printWithBudget>>): void {
  expect(result.hostChildren).toBe(0); expect(result.connectedCreated).toBe(0);
  expect(result.poolChildren).toBe(0); expect(result.shadowChildren).toBe(0);
}

it("checks the complete physical page budget before constructing print pages", async () => {
  // An individual measurement unit may cross a page boundary; two local
  // pages are allowed so this specifically exercises the final global check.
  const result = await printWithBudget({ maxPages: 2 });
  expect(result.code).toBe("ResourceLimitExceeded"); expect(result.message).toBe("Word print exceeds its explicit page budget.");
  expect(result.poolCount).toBe(1); expect(result.createdPages).toBe(0); expectClean(result);
});

it("applies the node budget to bounded measurement units and cleans rejected output", async () => {
  const result = await printWithBudget({ maxNodes: 1 });
  expect(result.code).toBe("ResourceLimitExceeded"); expect(result.poolCount).toBe(1);
  expect(result.createdPages).toBe(0); expectClean(result);
});

it("counts a large embedded field cache before instantiating any of its source DOM", async () => {
  const result = await printWithBudget({ maxNodes: 100 }, notes, 1000);
  expect(result.code).toBe("ResourceLimitExceeded"); expect(result.message).toBe("Word measurement unit exceeds its explicit node budget.");
  expect(result.createdFieldLines).toBe(0); expect(result.createdPages).toBe(0); expectClean(result);
});

it("forwards the footnote layout pass budget and releases its measurement DOM", async () => {
  const result = await printWithBudget({ maxLayoutPasses: 1 }, notes);
  expect(result.code).toBe("ResourceLimitExceeded"); expect(result.message).toBe("Chunk footnote pagination did not converge.");
  expect(result.createdPages).toBe(0); expectClean(result);
});

it("keeps the cumulative print node budget separate from measurement and cleans constructed pages", async () => {
  const result = await printWithBudget({ maxPrintNodes: 1 });
  expect(result.code).toBe("ResourceLimitExceeded"); expect(result.message).toBe("Word print exceeds its explicit node budget.");
  expect(result.createdPages).toBe(1); expectClean(result);
});

it.each(["maxNodes", "maxPages", "maxLayoutPasses", "maxPrintNodes"])("rejects invalid %s before creating DOM", async key => {
  const result = await printWithBudget({ [key]: 0 });
  expect(result.code).toBe("InvalidOperation"); expect(result.poolCount).toBe(0);
  expect(result.createdPages).toBe(0); expectClean(result);
});

it("returns complete physical pages within the explicit limits and disposes idempotently", async () => {
  const result = await printWithBudget({ maxNodes: 7900, maxPages: 5, maxLayoutPasses: 8, maxPrintNodes: 20000 });
  expect(result.code).toBeUndefined(); expect(result.pageCount).toBe(5); expect(result.createdPages).toBe(5); expectClean(result);
});
