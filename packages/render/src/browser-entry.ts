import { readWordV3PageBoundary } from "./word-v3/page-projection.js";
import { paintWorkbookV3PrintVisuals } from "./workbook-v3/print-visuals.js";
import { DocumentError, openDocument, createWordKernelSession, decodeChunkManifest } from "@doffi/core";
import type { WordKernelSession, WordPackageStore } from "@doffi/core";
import { renderWordV3Print } from "./word-v3/print-v3.js";
import type { WordV3PrintDocument } from "./word-v3/print-v3.js";
import type { WordRenderReport } from "./contracts.js";
import type { BridgeWebFont, BrowserRenderBridge, BrowserRenderResult } from "./contracts.js";
import { collectDocumentFontNames, loadWordWebFonts, reuseLoadedWordWebFonts } from "./fonts.js";
import type { WordWebFont } from "./fonts.js";
import { mountPreview } from "./preview.js";
import { renderWorkbookPrint } from "./workbook/print.js";
import type { WorkbookPrintDocument } from "./workbook/print.js";

declare global { interface Window { __doffiRender: BrowserRenderBridge } }
let wordV3: WordV3PrintDocument | undefined;
let wordV3Session: WordKernelSession | undefined;
let wordV3Report: WordRenderReport | undefined;
let wordV3PrintStyle: HTMLStyleElement | undefined;
let clearWorkbookVisuals: (() => void) | undefined;
let workbook: WorkbookPrintDocument | undefined;
let renderer: ReturnType<typeof mountPreview> | undefined;
let activeWebFonts: readonly WordWebFont[] | undefined;
let activeRequestedFonts: ReadonlySet<string> | undefined;
let reusedPrintFaces: FontFace[] = [];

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
window.__doffiRender = {
  async mountPresentationV3() {
    return failure(new DocumentError("UnsupportedFormat", "Presentation v3 print is not mounted."));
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
      const manifestBytes = decodeBase64(input.manifestBase64), manifest = decodeChunkManifest(manifestBytes);
      if (manifest.kind !== "document") throw new DocumentError("InvalidDocument", "Word v3 print needs a Word package.");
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
      if (model.kind === "workbook") {
        workbook = await renderWorkbookPrint(host, model, { ...options?.workbook,
          ...(options?.limits ? { limits: options.limits } : {}), ...(activeWebFonts ? { webFonts: activeWebFonts } : {}) });
        return { ok: true, report: workbook.report };
      }
      activeRequestedFonts = activeWebFonts?.length ? collectDocumentFontNames(model.snapshot()) : undefined;
      renderer = mountPreview(host, model, {
        ...options,
        ...(activeWebFonts ? { wordWebFonts: activeWebFonts } : {}),
      });
      const report = await renderer.settled();
      // Renderer-owned labels are preview UI, never part of a PNG or PDF.
      const source = renderer.source();
      if (!source) throw new DocumentError("InvalidOperation", "The rendered source is unavailable.");
      const canvasDocument = source.root.ownerDocument;
      const clean = canvasDocument.createElement("style"); clean.textContent = ".sdk-ppt-hidden-label{display:none!important}"; canvasDocument.head.append(clean);
      return { ok: true, report };
    } catch (reason) { return failure(reason); }
  },
  async preparePrint() {
    try {
      if (wordV3Report) return { ok: true, report: wordV3Report };
      if (workbook) return { ok: true, report: workbook.report };
      if (!renderer) throw new DocumentError("InvalidOperation", "A document must be rendered before printing.");
      const report = await renderer.settled(), print = renderer.printDocument();
      const source = renderer.source();
      const reused = source ? reuseLoadedWordWebFonts(source.root.ownerDocument, document) : [];
      if (reused.length) reusedPrintFaces.push(...reused);
      else if (activeWebFonts?.length) await loadWordWebFonts(document, activeWebFonts, activeRequestedFonts);
      document.head.replaceWith(document.adoptNode(print.head));
      document.body.replaceWith(document.adoptNode(print.body));
      await document.fonts.ready;
      await Promise.all([...document.images].map(async (image) => { if (!image.complete || !image.naturalWidth) await image.decode(); }));
      return { ok: true, report };
    } catch (reason) { return failure(reason); }
  },
  pageClip(index) {
    if (wordV3) {
      const selected = wordV3.pages[index];
      if (!selected) throw new DocumentError("InvalidOperation", "The requested page does not exist.");
      for (const page of wordV3.pages) page.style.display = page === selected ? "block" : "none";
      const { x, y, width, height } = selected.getBoundingClientRect();
      return { x, y, width, height };
    }
    if (workbook) {
      const selected = workbook.pages[index];
      if (!selected) throw new DocumentError("InvalidOperation", "The requested page does not exist.");
      for (const page of workbook.pages) page.style.display = page === selected ? "block" : "none";
      const { x, y, width, height } = selected.getBoundingClientRect();
      return { x, y, width, height };
    }
    const page = renderer?.layout().pages[index], source = renderer?.source();
    if (!page || !source || !renderer) throw new DocumentError("InvalidOperation", "The requested page does not exist.");
    const outer = renderer.element.getBoundingClientRect(), inner = source.root.getBoundingClientRect();
    return { x: outer.left + inner.left + page.rect.x * 96 / 72, y: outer.top + inner.top + page.rect.y * 96 / 72,
      width: page.rect.width * 96 / 72, height: page.rect.height * 96 / 72 };
  },
  dispose() {
    clearWorkbookVisuals?.(); clearWorkbookVisuals = undefined;
    wordV3?.dispose(); wordV3 = undefined;
    if (wordV3Session) void wordV3Session.dispose().catch(() => {});
    wordV3Session = undefined; wordV3Report = undefined; wordV3PrintStyle?.remove(); wordV3PrintStyle = undefined;
    for (const face of reusedPrintFaces.splice(0)) document.fonts?.delete(face);
    workbook?.dispose(); workbook = undefined; renderer?.dispose(); renderer = undefined; activeWebFonts = undefined; activeRequestedFonts = undefined;
  },
};
