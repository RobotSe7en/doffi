import { readWordPageBoundary } from "./word/page-projection.js";
import { paintWorkbookPrintVisuals } from "./workbook/canvas/print-visuals.js";
import { DocumentError, createWordKernelSession, createPresentationKernelSession, decodeChunkManifest } from "@doffi/core";
import { createWorkbookReadSession, openDocument } from "@doffi/core/internal";
import type { WordKernelSession, ChunkPackageStore, WorkbookKernelSession, PresentationKernelSession } from "@doffi/core";
import { renderWordPrint } from "./word/print.js";
import type { WordPrintDocument } from "./word/print.js";
import { renderPresentationPrint } from "./presentation/stage/print.js";
import type { PresentationPrintDocument } from "./presentation/stage/print.js";
import type { WordRenderReport, PresentationRenderReport, BrowserWordPackage } from "./contracts.js";
import type { BridgeWebFont, BrowserRenderBridge, BrowserRenderResult } from "./contracts.js";
import type { WordWebFont } from "./fonts.js";
import { captureWorkbookPrintSource } from "./workbook/print-source.js";
import { renderWorkbookPrint } from "./workbook/print.js";
import type { WorkbookPrintDocument } from "./workbook/print.js";

declare global { interface Window { __doffiRender: BrowserRenderBridge } }
let wordPrint: WordPrintDocument | undefined;
let wordSession: WordKernelSession | undefined;
let wordReport: WordRenderReport | undefined;
let wordPrintStyle: HTMLStyleElement | undefined;
let clearWorkbookVisuals: (() => void) | undefined;
let workbook: WorkbookPrintDocument | undefined;
let workbookJob: { session: WorkbookKernelSession; abort: AbortController } | undefined;
let presentationPrint: PresentationPrintDocument | undefined;
let presentationSession: PresentationKernelSession | undefined;
let presentationReport: PresentationRenderReport | undefined;
let presentationPrintStyle: HTMLStyleElement | undefined;
let activeWebFonts: readonly WordWebFont[] | undefined;

const nativeFromBase64 = (
  Uint8Array as unknown as { fromBase64?: (value: string) => Uint8Array }
).fromBase64;

function decodeBase64(base64: string): Uint8Array {
  if (typeof nativeFromBase64 === "function") return nativeFromBase64(base64);
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
  return bytes;
}

function toWordWebFonts(entries: readonly BridgeWebFont[] | undefined): readonly WordWebFont[] | undefined {
  if (!entries?.length) return undefined;
  return entries.map((entry) => {
    let pending: Promise<ArrayBuffer> | undefined;
    return {
      family: entry.family,
      aliases: entry.aliases,
      ...(entry.weight !== undefined ? { weight: entry.weight } : {}),
      ...(entry.style !== undefined ? { style: entry.style } : {}),
      ...(entry.equivalentAliases !== undefined ? { equivalentAliases: entry.equivalentAliases } : {}),
      ...(entry.fallbackOnly !== undefined ? { fallbackOnly: entry.fallbackOnly } : {}),
      load() {
        return pending ??= fetch(entry.url).then((response) => {
          if (!response.ok) throw new Error("Failed to load host font.");
          return response.arrayBuffer();
        }).catch((error) => {
          pending = undefined;
          throw error;
        });
      },
    };
  });
}

function failure(reason: unknown): BrowserRenderResult {
  const error = reason instanceof DocumentError ? reason : new DocumentError("ExportFailed", "Browser rendering failed.");
  return { ok: false, error: error.toJSON() };
}
function readOnlyPrintStore(input: BrowserWordPackage) {
  const manifestBytes = decodeBase64(input.manifestBase64), manifest = decodeChunkManifest(manifestBytes);
  const chunks = new Map(input.chunks.map(chunk => [chunk.chunkId, chunk])), assets = new Map(input.assets.map(asset => [asset.sha256, decodeBase64(asset.bytesBase64)]));
  const readonly = async (): Promise<never> => { throw new DocumentError("InvalidOperation", "The print package is read-only."); };
  const store: ChunkPackageStore = {
    readManifest: async () => manifestBytes,
    readStyles: async () => ({ tokens: input.tokens, themeCss: input.themeCss }),
    readChunk: async id => {
      if (!Object.prototype.hasOwnProperty.call(manifest.chunkIndex, id)) throw new DocumentError("InvalidDocument", "Unindexed print chunk.");
      const chunk = chunks.get(id);
      if (!chunk) throw new DocumentError("InvalidDocument", "Missing print chunk.");
      return { ...(chunk.snapshotBase64 === undefined ? {} : { snapshot: decodeBase64(chunk.snapshotBase64) }), ...(chunk.opLogBase64 === undefined ? {} : { opLog: decodeBase64(chunk.opLogBase64) }) };
    },
    readRange: async (sha, offset, length) => {
      const bytes = assets.get(sha), ref = manifest.assetIndex[sha];
      if (!bytes || !ref || bytes.length !== ref.byteLength) throw new DocumentError("AssetUnavailable", "Missing authorized print asset.");
      if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > bytes.length) throw new DocumentError("InvalidOperation", "Invalid print asset range.");
      return bytes.subarray(offset, offset + length);
    },
    writeManifest: readonly, writeStyles: readonly, writeChunkDelta: readonly, commitChunkSnapshot: readonly, putAsset: readonly,
  };
  return { manifest, store };
}

window.__doffiRender = {
  async mountPresentation(input, options) {
    try {
      window.__doffiRender.dispose();
      const { manifest, store } = readOnlyPrintStore(input);
      if (manifest.kind !== "presentation") throw new DocumentError("InvalidDocument", "Presentation print needs a presentation package.");
      document.body.style.margin = "0";
      const host = document.createElement("div"); document.body.replaceChildren(host);
      activeWebFonts = toWordWebFonts(options?.webFonts);
      presentationSession = createPresentationKernelSession({ actorId: "node-print", allowDirectCommit: true, store, clientOptions: { inlineFallback: true } });
      await presentationSession.open();
      presentationPrint = await renderPresentationPrint(presentationSession, { container: host,
        ...(activeWebFonts ? { fonts: activeWebFonts } : {}), ...(options?.limits ? { limits: options.limits } : {}) });
      presentationPrintStyle = document.createElement("style"); let printCss = "";
      const pages = presentationPrint.slides.map((slide, index) => {
        const pageId = "doffi-presentation-" + index, { width, height } = slide.rect;
        presentationPrint!.pages[index]!.style.setProperty("page", pageId);
        printCss += `@page ${pageId}{size:${width}pt ${height}pt;margin:0}`;
        return { pageId, index, sectionId: slide.slideId, number: slide.number, label: String(slide.number), rect: slide.rect,
          setup: { unit: "pt" as const, width, height, margins: { top: 0, right: 0, bottom: 0, left: 0 } }, blank: false };
      });
      presentationPrintStyle.textContent = printCss; document.head.append(presentationPrintStyle);
      presentationReport = { kind: "presentation", documentId: manifest.documentId, revision: 0, layout: "pages", pages,
        slides: presentationPrint.slides, nodePages: presentationPrint.nodePages, fields: presentationPrint.fields, diagnostics: [], fonts: presentationPrint.fonts };
      return { ok: true, report: presentationReport };
    } catch (reason) { window.__doffiRender.dispose(); return failure(reason); }
  },
  paintWorkbookVisuals(payload) {
    try {
      if (!workbook) throw new DocumentError("InvalidOperation", "Workbook printing must be mounted first.");
      clearWorkbookVisuals?.(); clearWorkbookVisuals = undefined;
      clearWorkbookVisuals = paintWorkbookPrintVisuals(document, payload);
      const diagnostics = payload.sheets.flatMap(sheet => sheet.issues.map(issue => ({ code: "NativeFormatting" as const, message: issue.reason, nodeId: issue.ruleId })));
      return { ok: true, report: { ...workbook.report, diagnostics: [...workbook.report.diagnostics, ...diagnostics] } };
    } catch (reason) { return failure(reason); }
  },
  async mountWord(input, options) {
    try {
      window.__doffiRender.dispose();
      const { manifest, store } = readOnlyPrintStore(input);
      if (manifest.kind !== "document") throw new DocumentError("InvalidDocument", "Word print needs a Word package.");
      document.body.style.margin = "0";
      const host = document.createElement("div"); document.body.replaceChildren(host);
      activeWebFonts = toWordWebFonts(options?.webFonts);
      wordSession = createWordKernelSession({ actorId: "node-print", allowDirectCommit: true, store, clientOptions: { inlineFallback: true } });
      await wordSession.open();
      wordPrint = await renderWordPrint(wordSession, { container: host, ...(activeWebFonts ? { fonts: activeWebFonts } : {}), maxPages: options?.limits?.maxPages ?? 10000, ...(options?.limits?.maxNodes === undefined ? {} : { maxNodes: options.limits.maxNodes }), ...(options?.limits?.maxPrintNodes === undefined ? {} : { maxPrintNodes: options.limits.maxPrintNodes }), ...(options?.limits?.maxLayoutPasses === undefined ? {} : { maxLayoutPasses: options.limits.maxLayoutPasses }) });
      if (wordPrint.pages.length > (options?.limits?.maxPages ?? 10000)) throw new DocumentError("ResourceLimitExceeded", "Word exceeds its page budget.");
      const layout = wordPrint.layout, nodePages: Record<string, string[]> = Object.create(null) as Record<string, string[]>;
      wordPrintStyle = document.createElement("style");
      let printCss = "";
      const pages = wordPrint.pages.map((page, index) => {
        const band = layout.page(index), pageId = "doffi-word-" + index;
        page.style.margin = "0"; page.style.setProperty("page", pageId);
        printCss += `@page ${pageId}{size:${band.setup.width}pt ${band.setup.height}pt;margin:0}`;
        for (const node of page.querySelectorAll<HTMLElement>("[data-node-id]")) {
          const id = node.dataset.nodeId!;
          if (!nodePages[id]) nodePages[id] = [];
          if (!nodePages[id]!.includes(pageId)) nodePages[id]!.push(pageId);
        }
        return { pageId, index, sectionId: wordSession!.getStyles().word.metadata.sections[band.sectionIndex]!.sectionId, number: index + 1, label: String(index + 1),
          rect: { x: 0, y: band.rect.y * .75, width: band.setup.width, height: band.setup.height }, setup: band.setup, blank: false };
      });
      wordPrintStyle.textContent = printCss; document.head.append(wordPrintStyle);
      wordReport = { documentId: manifest.documentId, revision: 0, layout: "pages", pages, nodePages, pageBoundaries: wordPrint.pages.map(readWordPageBoundary), fields: [], diagnostics: [], fonts: wordPrint.fonts };
      return { ok: true, report: wordReport };
    } catch (reason) { window.__doffiRender.dispose(); return failure(reason); }
  },
  async mountWorkbook(input, options = {}) {
    window.__doffiRender.dispose();
    const abort = new AbortController();
    try {
      const { manifest, store } = readOnlyPrintStore(input);
      if (manifest.kind !== "workbook") throw new DocumentError("InvalidDocument", "Workbook print needs a workbook package.");
      const session = createWorkbookReadSession(store);
      workbookJob = { session, abort };
      await session.open();
      const source = await captureWorkbookPrintSource(session, store, abort.signal);
      const host = document.createElement("div");
      document.body.style.margin = "0";
      document.body.replaceChildren(host);
      const webFonts = toWordWebFonts(options.webFonts);
      const result = await renderWorkbookPrint(host, source, { ...options.workbook, signal: abort.signal,
        ...(options.limits ? { limits: options.limits } : {}), ...(webFonts ? { webFonts } : {}) }, options);
      workbook = result;
      return { ok: true, report: result.report };
    } catch (reason) {
      if (abort.signal.aborted) return failure(new DocumentError("OperationCancelled", "Workbook printing was cancelled."));
      window.__doffiRender.dispose();
      return failure(reason);
    }
  },
  async mount(files, options) {
    try {
      window.__doffiRender.dispose();
      const input = new Map(files.map(([path, base64]) => [path, decodeBase64(base64)]));
      document.body.style.margin = "0";
      const host = document.createElement("div"); document.body.replaceChildren(host);
      const model = openDocument(input);
      activeWebFonts = toWordWebFonts(options?.webFonts);
      if (model.kind !== "workbook") throw new DocumentError("UnsupportedFormat", "This package print bridge supports workbook models only.");
      workbook = await renderWorkbookPrint(host, model, { ...options?.workbook,
        ...(options?.limits ? { limits: options.limits } : {}), ...(activeWebFonts ? { webFonts: activeWebFonts } : {}) });
      return { ok: true, report: workbook.report };
    } catch (reason) { window.__doffiRender.dispose(); return failure(reason); }
  },
  async preparePrint() {
    try {
      const report = wordReport ?? presentationReport ?? workbook?.report;
      if (!report) throw new DocumentError("InvalidOperation", "A document must be rendered before printing.");
      for (const page of wordPrint?.pages ?? presentationPrint?.pages ?? []) page.style.removeProperty("display");
      // Workbook paper resets all CSS. Removing display would collapse it to an inline box.
      for (const page of workbook?.pages ?? []) page.style.display = "block";
      return { ok: true, report };
    } catch (reason) { return failure(reason); }
  },
  pageClip(index) {
    const pages = wordPrint?.pages ?? presentationPrint?.pages ?? workbook?.pages, selected = pages?.[index];
    if (!selected) throw new DocumentError("InvalidOperation", "The requested page does not exist.");
    for (const page of pages!) page.style.display = page === selected ? "block" : "none";
    const { x, y, width, height } = selected.getBoundingClientRect();
    return { x, y, width, height };
  },
  dispose() {
    clearWorkbookVisuals?.(); clearWorkbookVisuals = undefined;
    wordPrint?.dispose(); wordPrint = undefined;
    if (wordSession) void wordSession.dispose().catch(() => {});
    wordSession = undefined; wordReport = undefined; wordPrintStyle?.remove(); wordPrintStyle = undefined;
    presentationPrint?.dispose(); presentationPrint = undefined;
    if (presentationSession) void presentationSession.dispose().catch(() => {});
    presentationSession = undefined; presentationReport = undefined; presentationPrintStyle?.remove(); presentationPrintStyle = undefined;
    workbookJob?.abort.abort();
    workbook?.dispose(); workbook = undefined; activeWebFonts = undefined;
    if (workbookJob) void workbookJob.session.dispose().catch(() => {});
    workbookJob = undefined;
  },
};
