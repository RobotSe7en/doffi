import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
import { WordWorkbench, WorkbookWorkbench, PresentationWorkbench } from "@doffi/editor/react";
import {
  InMemoryChunkStore,
  InMemoryWorkbookChunkStore,
  InMemorySyncRelay,
  decodeChunkManifest,
  createWordKernelSession,
  createWorkbookKernelSession,
  createPresentationKernelSession,
} from "@doffi/core";
import {
  importDocxToChunkedPackage,
  importXlsxToChunkedPackage,
  importPptxToChunkedPackage,
} from "@doffi/office";
import { wordWebFonts } from "../../../apps/playground/src/word-web-fonts.ts";
import { installProbe, painted } from "../shared/probe.mjs";
import { waitForEditor } from "../shared/timing.mjs";

const formats = {
  word: ["document", WordWorkbench, importDocxToChunkedPackage, createWordKernelSession],
  excel: ["workbook", WorkbookWorkbench, importXlsxToChunkedPackage, createWorkbookKernelSession],
  ppt: ["presentation", PresentationWorkbench, importPptxToChunkedPackage, createPresentationKernelSession],
};
let root, relay, imported, timer, peer, writing, writes;
const host = (window.daily = {
  reads: new Set(),
  background: new Set(),
  errors: [],
  error(error) {
    host.errors.push(error?.stack ?? String(error));
  },
  engineIdle: () => waitForEditor(host),
  async idle() {
    await host.wb?.registry?.queue?.settled();
    await host.wb?.settled?.();
    await host.editor?.idle?.();
    await host.editor?.surface?.settled?.();
    await host.editor?.stage?.settled?.();
    await host.session?.idle?.();
  },
  async start({ format, tier }) {
    host.format = format;
    const [kind, Component, decode, create] = formats[format];
    const book = format === "excel";
    const documentId = "daily-" + format;
    relay = new InMemorySyncRelay();
    root = createRoot(document.querySelector("#root"));
    const Store = book ? InMemoryWorkbookChunkStore : InMemoryChunkStore;
    // The first mount pays for the real OOXML import. Snapshot only the
    // adapter's data. Each new session gets independent maps, bytes and logs.
    const cold = !imported;
    const bytes = cold ? new Uint8Array(await (await fetch("/fixture")).arrayBuffer()) : null;
    if (cold) host.probe.begin();
    if (cold) {
      imported = new Store({
        formatVersion: 2,
        documentId,
        kind,
        outline: [],
        chunkIndex: {},
        assetIndex: {},
        versionVector: {},
      });
      await decode(bytes, imported, {
        documentId,
        ...(format === "ppt" ? { mode: "compatible" } : {}),
        ...(format === "word" ? { blocksPerChunk: tier === "ultra" ? 40 : 10, tableRowsPerChunk: 120 } : {}),
      });
    }
    host.connect = async (actor) => {
      const store = Object.assign(Object.create(Store.prototype), structuredClone(imported));
      const session = create({
        actorId: actor,
        store,
        transport: relay.createTransport(),
        allowDirectCommit: true,
        clientOptions: book ? { workerUrl: "/workbook-worker.js" } : { inlineFallback: true },
        ...(actor === "agent" && {
          actorKind: "agent",
          agentRunId: actor,
          collaborationMode: "suggestion_overlay",
        }),
      });
      if (actor === "human") {
        const read = store.readChunk.bind(store);
        store.readChunk = (id, ...rest) => {
          host.probe.read(id);
          return read(id, ...rest);
        };
        host.manifest = decodeChunkManifest(await store.readManifest());
        host.chunkCount = Object.keys(host.manifest.chunkIndex).length;
      }
      await session.open();
      return session;
    };
    const session = (host.session = await host.connect("human"));
    const options = {
      session,
      fonts: wordWebFonts,
      mode: "edit",
      title: "Daily editing",
      onError: host.error,
      canvas: { fonts: wordWebFonts },
      stage: { fonts: wordWebFonts },
      onFrame: host.probe.paint,
      onWorkbenchChange(value) {
        if (value) host.wb = value;
      },
    };
    flushSync(() => root.render(createElement(Component, options)));
    await host.wb.ready;
    host.editor = host.wb.editor;
    if (format === "word" && !host.editor.canvas.stage.isContentEditable)
      throw Error("Word body not editable");
    await host.idle();
    await document.fonts.ready;
    await painted();
    if (book) {
      const deadline = performance.now() + 5000;
      while (!document.querySelector('[aria-label="公式栏"]:enabled')) {
        if (performance.now() > deadline) throw Error("Formula bar not ready");
        await painted();
      }
    }
    if (format === "ppt" && !document.querySelector("[data-slide-chunk-id] canvas"))
      throw Error("Thumbnails not ready");
    const { editor } = host;
    const surface = () =>
      book
        ? [editor.element, ...editor.element.querySelectorAll("canvas")]
        : format === "word"
          ? [editor.canvas.element, editor.canvas.stage]
          : [editor.stage.element];
    const initial = surface();
    host.initialSlide = editor.stage?.slide;
    host.sameSurface = () =>
      host.wb.editor === editor && initial.every((node, i) => node.isConnected && node === surface()[i]);
    if (!cold) return;
    host.probe.observeDom();
    const ms = performance.now();
    const sample = await host.probe.finish(true);
    sample.coldOpenMs = ms - sample.start;
    return sample;
  },
  async prepareRemote() {
    peer = await host.connect("agent");
  },
  async startRemote() {
    peer ??= await host.connect("agent");
    const last = host.manifest.outline.at(-1);
    writes = 0;
    timer = setInterval(() => {
      if (writing) return;
      const edit =
        host.format === "word"
          ? peer.insertText(last.nodeId, 0, "远")
          : host.format === "ppt"
            ? peer.setNotes(last.chunkId, "协作备注 " + writes)
            : peer.setCell(last.nodeId, 1, 1, { value: writes + 1 });
      writing = edit
        .then(() => writes++)
        .catch(host.error)
        .finally(() => {
          writing = undefined;
        });
    }, 150);
  },
  async stopRemote() {
    clearInterval(timer);
    await writing;
    await peer?.dispose();
    peer = undefined;
    return writes;
  },
  async dispose() {
    if (peer) await host.stopRemote();
    const editor = host.editor;
    await host.wb.dispose();
    flushSync(() => root.unmount());
    await host.session.dispose();
    root = relay = undefined;
    host.editor = host.wb = host.session = host.strip = host.sameSurface = host.initialSlide = undefined;
    return {
      canvas: document.querySelectorAll("canvas").length,
      media: editor.stage?.media?.residentBytes,
      errors: host.errors,
    };
  },
});
host.probe = installProbe(host);
