import * as internal from "@doffi/core/internal";
import { readFileSync } from "node:fs";
import { Worker } from "node:worker_threads";
import { describe, expect, it, vi } from "vitest";
import * as core from "@doffi/core";
import type { KernelMessageEndpoint, WordChunkView } from "@doffi/core";
import { strFromU8, strToU8 } from "fflate";
import {
  exportChunkedPackageToDocx, exportDocxInWorker, exportPptxInWorker,
  importDocxInWorker, importDocxToChunkedPackage, importPptxInWorker, importPptxToChunkedPackage,
} from "../../../packages/office/src/index.js";
import { importDocx, importDocxWithReport } from "../../../packages/office/src/docx-import.js";
import { importPptx } from "../../../packages/office/src/pptx-import.js";
import { body, mutateDocx } from "../shared/regression-fixtures.js";

const documentId = "native-stream";
const source = (file: string) => new Uint8Array(readFileSync(new URL("../../../examples/" + file, import.meta.url)));
function empty(kind: "document" | "presentation") {
  return new core.InMemoryChunkStore({ formatVersion: 2, documentId, kind, outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
}

// Use a real structured-clone boundary. The browser host has a dedicated
// acceptance run, while this adapter also exercises transfers in Node CI.
function launch(format: "docx" | "pptx", failure = false) {
  const worker = new Worker(`
    const { parentPort, workerData } = require("node:worker_threads");
    if (workerData.failure) throw new Error("codec startup failed");
    import(workerData.module).then(api => {
      const listeners = new Map();
      api[workerData.start]({
        postMessage: (data, transfers) => parentPort.postMessage(data, transfers),
        addEventListener: (_, callback) => {
          const relay = data => callback({ data });
          listeners.set(callback, relay);
          parentPort.on("message", relay);
        },
        removeEventListener: (_, callback) => parentPort.off("message", listeners.get(callback)),
      });
    });
  `, { eval: true, workerData: {
    module: new URL("../../../packages/office/dist/index.js", import.meta.url).href,
    start: format === "docx" ? "startDocxCodecWorker" : "startPptxCodecWorker", failure,
  } });
  const listeners = new Map<string, (event: { data: unknown }) => void>();
  let progressMessages = 0;
  worker.on("message", message => { if (message.kind === "progress") progressMessages++; });
  const exit = new Promise<void>(resolve => worker.on("exit", () => resolve()));
  for (const name of ["message", "error", "messageerror"])
    worker.on(name, (data: unknown) => listeners.get(name)?.({ data }));
  const endpoint = {
    onerror: null,
    postMessage(data: unknown, transfer?: readonly ArrayBuffer[]) { worker.postMessage(data, transfer); },
    addEventListener(type: string, listener: (event: { data: unknown }) => void) { listeners.set(type, listener); },
    removeEventListener(type: string, listener: (event: { data: unknown }) => void) {
      if (listeners.get(type) === listener) listeners.delete(type);
    },
    terminate: vi.fn(() => { void worker.terminate(); }),
  } satisfies KernelMessageEndpoint & { onerror: null };
  return {
    endpoint,
    get progressMessages() { return progressMessages; },
    async closed() {
      expect(endpoint.terminate).toHaveBeenCalledTimes(1);
      expect(listeners.size).toBe(0);
      await exit;
    },
  };
}

for (const format of ["docx", "pptx"] as const) {
  const word = format === "docx", kind = word ? "document" : "presentation";
  const load = word ? importDocxInWorker : importPptxInWorker;
  const save = word ? exportDocxInWorker : exportPptxInWorker;
  const input = () => source(word ? "docx/03-images.docx" : "pptx/07-images.pptx");
  describe(format + " dedicated native codec", () => {
    it("transfers a whole archive, persists its media and strictly reopens the export", async () => {
      const store = empty(kind), bytes = input(), importing = launch(format);
      const result = load(importing.endpoint, bytes, store, { documentId });
      expect(bytes.buffer.byteLength).toBe(0);
      const { manifest, chunkIds } = await result;
      await importing.closed();
      expect(importing.progressMessages).toBe(0);
      expect(chunkIds.length).toBeGreaterThan(0);
      expect(Object.keys(manifest.assetIndex).length).toBeGreaterThan(0);
      const exporting = launch(format), read = store.readChunk.bind(store);
      const borrowed = (await read(chunkIds[0]!)).snapshot!;
      store.readChunk = id => id === chunkIds[0] ? Promise.resolve({ snapshot: borrowed }) : read(id);
      const output = await save(exporting.endpoint, store);
      await exporting.closed();
      expect(exporting.progressMessages).toBe(0);
      expect(borrowed.byteLength).toBeGreaterThan(0);
      const files = word ? importDocx(output.bytes, { documentId, unsupportedContent: "reject" })
        : importPptx(output.bytes, { documentId, mode: "strict" });
      expect(internal.openDocument(files, { kind }).snapshot().manifest.assets.length).toBeGreaterThan(0);
    });
    it("cancels during a store write, isolates slices and releases the superseded worker", async () => {
      const stale = launch(format), controller = new AbortController(), store = empty(kind);
      const original = input(), shared = new Uint8Array(original.length + 10);
      shared.set(original, 5);
      let release!: () => void;
      const held = new Promise<void>(resolve => { release = resolve; });
      store.writeManifest = async () => { controller.abort(); await held; };
      const pending = load(stale.endpoint, shared.subarray(5, 5 + original.length), store, { documentId, signal: controller.signal });
      await expect(pending).rejects.toMatchObject({ code: "OperationCancelled" });
      const next = launch(format);
      const fresh = load(next.endpoint, original, empty(kind), { documentId });
      release();
      expect(shared.byteLength).toBeGreaterThan(10);
      await stale.closed();
      await expect(fresh).resolves.toMatchObject({ manifest: { kind } });
      await next.closed();
    });
    it("propagates storage failures and worker startup errors, then terminates", async () => {
      const store = empty(kind), failingStore = launch(format);
      store.writeStyles = async () => { throw new Error("store refused styles"); };
      await expect(load(failingStore.endpoint, input(), store, { documentId })).rejects.toThrow("store refused styles");
      await failingStore.closed();
      const failingWorker = launch(format, true);
      await expect(save(failingWorker.endpoint, store)).rejects.toMatchObject({ code: "HostSubmissionFailed" });
      await failingWorker.closed();
    });
    it("rejects storage writes during export and cleans up pre-cancelled requests", async () => {
      const store = empty(kind), denied = vi.spyOn(store, "writeStyles"), controller = new AbortController();
      let receive!: (event: { data: unknown }) => void;
      const endpoint: KernelMessageEndpoint = {
        postMessage() { receive({ data: { protocol: "doffi/" + format + "/1", kind: "store", id: 1, method: "writeStyles", args: [] } }); },
        addEventListener(_, listener) { receive = listener; }, removeEventListener() {}, terminate: vi.fn(),
      };
      await expect(save(endpoint, store)).rejects.toMatchObject({ code: "InvalidOperation" });
      expect(denied).not.toHaveBeenCalled();
      controller.abort();
      const bytes = input();
      await expect(load(endpoint, bytes, store, { documentId, signal: controller.signal })).rejects.toMatchObject({ code: "OperationCancelled" });
      expect(bytes.byteLength).toBeGreaterThan(0);
      expect(endpoint.terminate).toHaveBeenCalledTimes(2);
    });
  });
}

it("validates only once on each native chunk import and retains public package behavior", async () => {
  const docx = source("docx/03-images.docx"), pptx = source("pptx/07-images.pptx");
  const { files, report } = importDocxWithReport(docx, { documentId });
  expect(Object.isFrozen(report)).toBe(true);
  expect(files).toEqual(importDocx(docx, { documentId }));
  expect(() => importPptx(pptx, { documentId, kind: "document" })).toThrow(/kind/);
  const opened = vi.spyOn(internal, "openDocument"), direct = vi.spyOn(internal, "openContentModelFromTree");
  try {
    const result = await importDocxToChunkedPackage(docx, empty("document"), { documentId });
    expect(result.report).toEqual(report);
    expect(direct).toHaveBeenCalledTimes(1);
    expect(direct.mock.results[0]!.value.serialize()).toEqual(files);
    direct.mockClear();
    await importPptxToChunkedPackage(pptx, empty("presentation"), { documentId });
    expect(direct).toHaveBeenCalledTimes(1);
    expect(opened).not.toHaveBeenCalled();
    expect(direct.mock.results[0]!.value.serialize()).toEqual(importPptx(pptx, { documentId }));
  } finally { opened.mockRestore(); direct.mockRestore(); }
});

async function compareAssembly(files: ReadonlyMap<string, Uint8Array>) {
  const model = internal.openDocument(files, { kind: "document" });
  const plan = internal.createWordChunkPlan(model, { blocksPerChunk: 1 });
  const stream = internal.createWordChunkPlan(model, { blocksPerChunk: 1 }, true);
  const snapshots = [...stream.snapshots];
  expect(snapshots).toEqual(plan.snapshots);
  const views = snapshots.map(snapshot => {
    const kernel = core.createDocumentKernel({ actorId: "native-read" });
    kernel.loadDecodedChunk(snapshot);
    return core.projectWordChunk(kernel.projectChunk(snapshot.chunkId), stream.styles);
  });
  const before = structuredClone(stream.styles.word.metadata);
  const sync = internal.assembleWordPackage(documentId, stream.styles, views, new Map());
  async function* chunks(): AsyncGenerator<WordChunkView> { yield* views; }
  const assembled = await internal.assembleWordPackage(documentId, stream.styles, chunks(), new Map());
  expect(assembled).toEqual(sync);
  expect(stream.styles.word.metadata).toEqual(before);
  return { styles: stream.styles.word, assembled };
}

it("preserves nested table text and direct paragraphs through both assembly paths and strict DOCX reopen", async () => {
  const bytes = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": xml => body(xml, '<w:p><w:r><w:t>before</w:t></w:r></w:p>' +
      '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="2400"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2400"/></w:tcPr><w:p><w:r><w:t>表格𠀀</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '<w:p><w:r><w:t>after</w:t></w:r></w:p>'),
  });
  const options = { documentId, unsupportedContent: "reject" as const, blocksPerChunk: 1 };
  const { assembled } = await compareAssembly(importDocx(bytes, options));
  expect(strFromU8(assembled.get("content.html")!)).toContain("表格𠀀");
  const store = empty("document");
  await importDocxToChunkedPackage(bytes, store, options);
  const output = await exportChunkedPackageToDocx(store);
  const reopened = internal.openDocument(importDocx(output.bytes, options), { kind: "document" });
  const table = reopened.snapshot().metadata.word!.tables[0]!;
  expect(reopened.getNode(table.nodeId)?.text).toBe("表格𠀀");
  expect(reopened.snapshot().html).toContain("before");
  expect(reopened.snapshot().html).toContain("after");
});

it("indexes linked revisions and multi-chunk comment fragments before releasing each kernel", async () => {
  const input = mutateDocx("08-comments-revisions.docx", {
    "word/document.xml": xml => xml.replace("第三季度</w:t></w:r>", "第三季度</w:t></w:r></w:p><w:p>")
      .replace("</w:del><w:ins", "</w:del></w:p><w:p><w:ins"),
  });
  const files = new Map(importDocx(input, { documentId, unsupportedContent: "reject" }));
  const metadata = JSON.parse(strFromU8(files.get("metadata.json")!));
  for (const revision of metadata.word.revisions) revision.groupId = "linked";
  files.set("metadata.json", strToU8(JSON.stringify(metadata)));
  const { styles, assembled } = await compareAssembly(files);
  expect(Object.values(styles.revisionChunks)).toEqual([["s0.c2", "s0.c3"], ["s0.c2", "s0.c3"]]);
  expect(Object.values(styles.annotationFragments!)).toContainEqual(["s0.c0", "s0.c1"]);
  const model = internal.openDocument(assembled, { kind: "document" });
  const anchor = model.snapshot().annotations[0]!.anchor;
  expect(anchor.kind === "text-set" && anchor.ranges.map(range => range.quote)).toEqual(["第三季度", "完成项目"]);
});

it("relays DOCX progress without cloning the callback or abort signal", async () => {
  const worker = launch("docx"), controller = new AbortController(), progress = vi.fn();
  const store = empty("document");
  await importDocxInWorker(worker.endpoint, source("docx/03-images.docx"), store, {
    documentId, ...{ streamThresholdBytes: 1 }, signal: controller.signal, onProgress: progress,
  });
  expect(progress).toHaveBeenCalledWith(expect.objectContaining({ phase: "content" }));
  await worker.closed();
  expect(worker.progressMessages).toBe(progress.mock.calls.length);
});

it("relays DOCX export progress across the structured-clone boundary", async () => {
  const store = empty("document"), worker = launch("docx"), phases = new Set<string>();
  await importDocxToChunkedPackage(source("docx/03-images.docx"), store, {documentId});
  await exportDocxInWorker(worker.endpoint, store, {onProgress: event => phases.add(event.phase)});
  await worker.closed();
  expect([...phases]).toEqual(["metadata","content","zip"]);
  expect(worker.progressMessages).toBeGreaterThan(0);
});
