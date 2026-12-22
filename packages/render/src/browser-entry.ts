import { readWordV3PageBoundary } from "./word-v3/page-projection.js";
import { paintWorkbookV3PrintVisuals } from "./workbook-v3/print-visuals.js";
import { DocumentError, createWordKernelSession, createPresentationKernelSession, decodeChunkManifest } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import type { WordKernelSession, WordPackageStore, PresentationKernelSession } from "@doffi/core";
import { renderWordV3Print } from "./word-v3/print-v3.js";
import type { WordV3PrintDocument } from "./word-v3/print-v3.js";
import { renderPresentationV3Print } from "./presentation-v3/print-v3.js";
import type { PresentationV3PrintDocument } from "./presentation-v3/print-v3.js";
import type { WordRenderReport, PresentationRenderReport, BrowserWordV3Package } from "./contracts.js";
import type { BridgeWebFont, BrowserRenderBridge, BrowserRenderResult } from "./contracts.js";
import type { WordWebFont } from "./fonts.js";
import { renderWorkbookPrint } from "./workbook/print.js";
import type { WorkbookPrintDocument } from "./workbook/print.js";

declare global { interface Window { __doffiRender: BrowserRenderBridge } }
let wordV3: WordV3PrintDocument | undefined;
let wordV3Session: WordKernelSession | undefined;
let wordV3Report: WordRenderReport | undefined;
let wordV3PrintStyle: HTMLStyleElement | undefined;
let clearWorkbookVisuals: (() => void) | undefined;
let workbook: WorkbookPrintDocument | undefined;
let presentationV3: PresentationV3PrintDocument | undefined;
let presentationV3Session: PresentationKernelSession | undefined;
let presentationV3Report: PresentationRenderReport | undefined;
let presentationV3PrintStyle: HTMLStyleElement | undefined;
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
function readOnlyPrintStore(input: BrowserWordV3Package) {
  const manifestBytes = decodeBase64(input.manifestBase64), manifest = decodeChunkManifest(manifestBytes);
  const chunks = new Map(input.chunks.map(chunk => [chunk.chunkId, chunk])), assets = new Map(input.assets.map(asset => [asset.sha256, decodeBase64(asset.bytesBase64)]));
  const readonly = async (): Promise<never> => { throw new DocumentError("InvalidOperation", "The print package is read-only."); };
  const store: WordPackageStore = {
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
  async mountPresentationV3(input, options) {
    try {
      window.__doffiRender.dispose();
      const { manifest, store } = readOnlyPrintStore(input);
      if (manifest.kind !== "presentation") throw new DocumentError("InvalidDocument", "Presentation v3 print needs a presentation package.");
      document.body.style.margin = "0";
      const host = document.createElement("div"); document.body.replaceChildren(host);
      activeWebFonts = toWordWebFonts(options?.webFonts);
      presentationV3Session = createPresentationKernelSession({ actorId: "node-print", allowDirectCommit: true, store, clientOptions: { inlineFallback: true } });
      await presentationV3Session.open();
      presentationV3 = await renderPresentationV3Print(presentationV3Session, { container: host,
        ...(activeWebFonts ? { fonts: activeWebFonts } : {}), ...(options?.limits ? { limits: options.limits } : {}) });
      presentationV3PrintStyle = document.createElement("style"); let printCss = "";
      const pages = presentationV3.slides.map((slide, index) => {
        const pageId = "presentation-v3-" + index, { width, height } = slide.rect;
        presentationV3!.pages[index]!.style.setProperty("page", pageId);
        printCss += `@page ${pageId}{size:${width}pt ${height}pt;margin:0}`;
        return { pageId, index, sectionId: slide.slideId, number: slide.number, label: String(slide.number), rect: slide.rect,
          setup: { unit: "pt" as const, width, height, margins: { top: 0, right: 0, bottom: 0, left: 0 } }, blank: false };
      });
      presentationV3PrintStyle.textContent = printCss; document.head.append(presentationV3PrintStyle);
      presentationV3Report = { kind: "presentation", documentId: manifest.documentId, revision: 0, layout: "pages", pages,
        slides: presentationV3.slides, nodePages: presentationV3.nodePages, fields: presentationV3.fields, diagnostics: [], fonts: presentationV3.fonts };
      return { ok: true, report: presentationV3Report };
    } catch (reason) { window.__doffiRender.dispose(); return failure(reason); }
  },
  paintWorkbookV3Visuals(payload) {
    try {
      if (!workbook) throw new DocumentError("InvalidOperation", "Workbook printing must be mounted first.");
      clearWorkbookVisuals?.(); clearWorkbookVisuals = undefined;
      clearWorkbookVisuals = paintWorkbookV3PrintVisuals(document, payload);
      const diagnostics = payload.sheets.flatMap(sheet => sheet.issues.map(issue => ({ code: "NativeFormatting" as const, message: issue.reason, nodeId: issue.ruleId })));
      return { ok: true, report: { ...workbook.report, diagnostics: [...workbook.report.diagnostics, ...diagnostics] } };
    } catch (reason) { return failure(reason); }
  },
  async mountWordV3(input, options) {
    try {
      window.__doffiRender.dispose();
      const { manifest, store } = readOnlyPrintStore(input);
      if (manifest.kind !== "document") throw new DocumentError("InvalidDocument", "Word v3 print needs a Word package.");
      document.body.style.margin = "0";
      const host = document.createElement("div"); document.body.replaceChildren(host);
      activeWebFonts = toWordWebFonts(options?.webFonts);
      wordV3Session = createWordKernelSession({ actorId: "node-print", allowDirectCommit: true, store, clientOptions: { inlineFallback: true } });
      await wordV3Session.open();
      wordV3 = await renderWordV3Print(wordV3Session, { container: host, ...(activeWebFonts ? { fonts: activeWebFonts } : {}), maxPages: options?.limits?.maxPages ?? 10000, ...(options?.limits?.maxNodes === undefined ? {} : { maxNodes: options.limits.maxNodes }), ...(options?.limits?.maxPrintNodes === undefined ? {} : { maxPrintNodes: options.limits.maxPrintNodes }), ...(options?.limits?.maxLayoutPasses === undefined ? {} : { maxLayoutPasses: options.limits.maxLayoutPasses }) });
      if (wordV3.pages.length > (options?.limits?.maxPages ?? 10000)) throw new DocumentError("ResourceLimitExceeded", "Word v3 exceeds its page budget.");
      const layout = wordV3.layout, nodePages: Record<string, string[]> = Object.create(null) as Record<string, string[]>;
      wordV3PrintStyle = document.createElement("style");
      let printCss = "";
      const pages = wordV3.pages.map((page, index) => {
        const band = layout.page(index), pageId = "word-v3-" + index;
        page.style.margin = "0"; page.style.setProperty("page", pageId);
        printCss += `@page ${pageId}{size:${band.setup.width}pt ${band.setup.height}pt;margin:0}`;
        for (const node of page.querySelectorAll<HTMLElement>("[data-node-id]")) {
          const id = node.dataset.nodeId!;
          if (!nodePages[id]) nodePages[id] = [];
          if (!nodePages[id]!.includes(pageId)) nodePages[id]!.push(pageId);
        }
        return { pageId, index, sectionId: wordV3Session!.getStyles().word.metadata.sections[band.sectionIndex]!.sectionId, number: index + 1, label: String(index + 1),
          rect: { x: 0, y: band.rect.y * .75, width: band.setup.width, height: band.setup.height }, setup: band.setup, blank: false };
      });
      wordV3PrintStyle.textContent = printCss; document.head.append(wordV3PrintStyle);
      wordV3Report = { documentId: manifest.documentId, revision: 0, layout: "pages", pages, nodePages, v3PageBoundaries: wordV3.pages.map(readWordV3PageBoundary), fields: [], diagnostics: [], fonts: wordV3.fonts };
      return { ok: true, report: wordV3Report };
    } catch (reason) { window.__doffiRender.dispose(); return failure(reason); }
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
      const report = wordV3Report ?? presentationV3Report ?? workbook?.report;
      if (!report) throw new DocumentError("InvalidOperation", "A document must be rendered before printing.");
      for (const page of wordV3?.pages ?? presentationV3?.pages ?? []) page.style.removeProperty("display");
      // Workbook paper resets all CSS. Removing display would collapse it to an inline box.
      for (const page of workbook?.pages ?? []) page.style.display = "block";
      return { ok: true, report };
    } catch (reason) { return failure(reason); }
  },
  pageClip(index) {
    const pages = wordV3?.pages ?? presentationV3?.pages ?? workbook?.pages, selected = pages?.[index];
    if (!selected) throw new DocumentError("InvalidOperation", "The requested page does not exist.");
    for (const page of pages!) page.style.display = page === selected ? "block" : "none";
    const { x, y, width, height } = selected.getBoundingClientRect();
    return { x, y, width, height };
  },
  dispose() {
    clearWorkbookVisuals?.(); clearWorkbookVisuals = undefined;
    wordV3?.dispose(); wordV3 = undefined;
    if (wordV3Session) void wordV3Session.dispose().catch(() => {});
    wordV3Session = undefined; wordV3Report = undefined; wordV3PrintStyle?.remove(); wordV3PrintStyle = undefined;
    presentationV3?.dispose(); presentationV3 = undefined;
    if (presentationV3Session) void presentationV3Session.dispose().catch(() => {});
    presentationV3Session = undefined; presentationV3Report = undefined; presentationV3PrintStyle?.remove(); presentationV3PrintStyle = undefined;
    workbook?.dispose(); workbook = undefined; activeWebFonts = undefined;
  },
};
