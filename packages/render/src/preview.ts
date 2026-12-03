import { wordCenterWrap } from "./word-center-wrap.js";
import { composeWordRowExceptions } from "./word-row-exceptions.js";
import { composeWordContextualSpacing } from "./word-contextual-spacing.js";
import { composeWordFloatingTables } from "./word-floating-tables.js";
import { wordFloatingPlacement } from "./word-floating-placement.js";
import { composeWordTextRuns } from "./word-text-runs.js";
import { composeWordRunDecorations } from "./word-run-decorations.js";
import { composeWordLanguages } from "./word-languages.js";
import { composeWordTypography, syncWordTypographySnapshot } from "./word-typography.js";
import { wordPunctuationLayout } from "./word-punctuation.js";
import { wordRunWidthLayout } from "./word-run-width.js";
import { wordTabLayout } from "./word-tabs.js";
import { composeWordNumbering } from "./word-numbering.js";
import type { WordTabLayout } from "./word-tabs.js";
import { retainFlowSelection } from "./flow-selection.js";
import { composeWordTableLayout } from "./word-table-layout.js";
import { composeWordContinuationCells } from "./word-continuation-cells.js";
import { composeWordTableBidi } from "./word-table-bidi.js";
import { composeWordTableSpacing } from "./word-table-spacing.js";
import { composeWordTableProperties } from "./word-table-properties.js";
import { composeWordTableIndent } from "./word-table-indent.js";
import { composeWordRowSpacing } from "./word-row-spacing.js";
import { composeWordParagraphMarks } from "./word-paragraph-marks.js";
import { composeWordNative } from "./word-native.js";
import { composeWordControls } from "./word-controls.js";
import { captureContentModel, DocumentError } from "@doffi/core";
import {
  collectDocumentFontNames,
  hasUnloadedWordWebFonts,
  loadWordWebFonts,
  resolvePreviewDefaultFont,
  resolvePreviewFonts,
  resolvePreviewFontsInScope,
} from "./fonts.js";
import type { FontResolution, HostedWordFonts } from "./fonts.js";
import { FontProbeCache } from "./font-probe-cache.js";
import { FNV1A_OFFSET, fnv1aStep, fnv1aString, fnv1aUint32 } from "./fnv1a.js";
import type { DeepReadonly, ContentDocumentModel, WordMetadata } from "@doffi/core";
import { PreviewSource } from "./source-index.js";
import { renderLimits } from "./contracts.js";
import type { DocumentRenderReport } from "./contracts.js";
import type { DocumentPreview, DocumentPreviewOptions } from "./preview-types.js";
import { createPreviewIframe, formatFontDiagnosticsNote, waitForPreviewImages } from "./preview-host.js";
import { packagePath, safeStyleText } from "./preview-package.js";
export type { DocumentPreview, DocumentPreviewOptions };
export { packagePath };
import { paginate } from "./pagination.js";
import type { Pagination } from "./pagination.js";
import { createPrintDocument } from "./print.js";
import { markViewNode, ownViewStyle, viewNodeRole } from "./view-nodes.js";
import { layoutFields } from "./fields.js";
import { composeWordDrawings } from "./word-drawings.js";
import { composeWordNotes } from "./word-notes.js";
import { composeWordMath } from "./word-math.js";
import type { LayoutFields } from "./fields.js";
import { SourceProjection } from "./projection.js";
import { copyPreviewSelection } from "./clipboard.js";
import { composeWordAutoLineSpacing } from "./word-line-spacing.js";
import { applyWordGrid } from "./word-grid.js";
import { loadWordFontProbe } from "./word-font-probe.js";
import { mountPresentationPreview } from "./presentation/preview.js";
import { mountWorkbookPreview } from "./workbook/preview.js";
import type {
  WorkbookPreview,
  WorkbookPreviewInput,
  WorkbookPreviewOptions,
} from "./workbook/preview-contracts.js";

export function decorate(
  document: Document,
  word: DeepReadonly<WordMetadata> | undefined,
  scope: ParentNode = document,
): void {
  if (!word) return;
  for (const object of scope.querySelectorAll<HTMLElement>("[data-word-native-object]")) {
    object.contentEditable = "false";
    object.setAttribute("aria-label", object.title || "保留的原生内容");
  }
  const byId = new Map(
    [...scope.querySelectorAll<HTMLElement>("[data-node-id]")].map((node) => [
      node.dataset.nodeId!,
      node,
    ]),
  );
  if ((scope as Node).nodeType === 1) {
    const root = scope as HTMLElement;
    if (root.dataset.nodeId) byId.set(root.dataset.nodeId, root);
  }
  const view = document.defaultView!;
  // Phase 1: read computed styles across cells, runs, and paragraphs before writing styles.
  const cellDirections: { cell: HTMLElement; direction: string }[] = [];
  for (const cell of scope.querySelectorAll<HTMLElement>("td,th")) {
    const direction =
      cell.dataset.wordTextDirection ||
      view.getComputedStyle(cell).getPropertyValue("--word-cell-text-direction").trim();
    if (direction && direction !== "lrTb") cellDirections.push({ cell, direction });
  }
  const kerningWrites: { run: HTMLElement; kerning: "normal" | "none" }[] = [];
  for (const run of scope.querySelectorAll<HTMLElement>("[data-word-run]")) {
    const computed = view.getComputedStyle(run);
    const threshold = parseFloat(computed.getPropertyValue("--word-kerning-threshold"));
    if (Number.isFinite(threshold))
      kerningWrites.push({
        run,
        kerning: (parseFloat(computed.fontSize) * 72) / 96 >= threshold ? "normal" : "none",
      });
  }
  const lineHeightWrites: { node: HTMLElement; lineHeight: string }[] = [];
  const paragraphWrites: {
    paragraph: HTMLElement;
    distributed: boolean;
    hyphens: "auto" | "manual";
  }[] = [];
  for (const paragraph of scope.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")) {
    const computed = view.getComputedStyle(paragraph);
    if (computed.getPropertyValue("--word-line-rule").trim() === "atLeast") {
      const minimum = parseFloat(computed.lineHeight) || 0;
      const paraSize = parseFloat(computed.fontSize) * 1.2;
      if (paraSize > minimum) lineHeightWrites.push({ node: paragraph, lineHeight: paraSize + "px" });
      for (const run of paragraph.querySelectorAll<HTMLElement>("span,strong,em")) {
        const size = parseFloat(view.getComputedStyle(run).fontSize) * 1.2;
        if (size > minimum) lineHeightWrites.push({ node: run, lineHeight: size + "px" });
      }
    }
    paragraphWrites.push({
      paragraph,
      distributed: computed.getPropertyValue("--word-distributed").trim() === "1",
      hyphens:
        computed.getPropertyValue("--word-suppress-auto-hyphens").trim() === "1"
          ? "manual"
          : word.automaticHyphenation
            ? "auto"
            : "manual",
    });
  }
  // Phase 2: apply batched style mutations.
  for (const { cell, direction } of cellDirections) {
    cell.style.writingMode = "vertical-rl";
    if (direction === "btLr") cell.style.transform = "rotate(180deg)";
  }
  for (const { run, kerning } of kerningWrites) run.style.fontKerning = kerning;
  for (const { node, lineHeight } of lineHeightWrites) node.style.lineHeight = lineHeight;
  for (const { paragraph, distributed, hyphens } of paragraphWrites) {
    if (distributed) {
      paragraph.style.textAlignLast = "justify";
      paragraph.style.textJustify = "inter-character";
    }
    paragraph.style.hyphens = hyphens;
  }
  composeWordAutoLineSpacing(document, scope);
  for (const table of word.tables) {
    const element = byId.get(table.nodeId);
    if (!element) continue;
    const columns = markViewNode(document.createElement("colgroup"));
    for (const width of table.grid) {
      const column = document.createElement("col");
      column.style.width = width + "pt";
      columns.append(column);
    }
    element.prepend(columns);
  }
  for (const section of scope.querySelectorAll<HTMLElement>('[data-office-story="main"] > section'))
    section.classList.add("sdk-section");
  for (const story of word.stories) {
    const root = byId.get(story.rootNodeId);
    if (!root) continue;
    if (story.kind !== "main") {
      const heading = markViewNode(document.createElement("h2"));
      heading.className = "sdk-story-label";
      heading.textContent =
        story.kind === "header"
          ? "页眉"
          : story.kind === "footer"
            ? "页脚"
            : story.kind === "footnote"
              ? "脚注"
              : story.kind === "endnote"
                ? "尾注"
                : story.kind === "textBox"
                  ? "对象文字"
                  : "批注";
      root.before(heading);
      root.classList.add("sdk-auxiliary");
    }
  }
  const fieldsByNodeId = new Map(word.fields.map((item) => [item.nodeId, item]));
  for (const field of word.fields) {
    for (const nested of field.instructionFields ?? []) {
      const definition = fieldsByNodeId.get(nested.fieldNodeId);
      for (const id of definition?.resultNodeIds ?? []) {
        const node = byId.get(id);
        if (node) {
          node.hidden = true;
          node.style.display = "none";
        }
      }
    }
  }
}

const wordFrameFont = '"Noto Sans CJK SC",serif';

interface PreparedWordPreview {
  model: ContentDocumentModel;
  document: Document;
  nativeUrls: Map<string, string>;
}

function releaseWordUrls(previous: ReadonlyMap<string, string>, next?: ReadonlyMap<string, string>): void {
  for (const [path, url] of previous)
    if (next?.get(path) !== url) URL.revokeObjectURL(url);
}

function prepareDocument(
  input: ContentDocumentModel,
  previous?: PreparedWordPreview,
  draft = false,
): PreparedWordPreview {
  const model = captureContentModel(input, "document");
  const snapshot = model.snapshot();
  if (snapshot.manifest.kind !== "document" || snapshot.metadata.presentation !== undefined)
    throw new DocumentError("UnsupportedFormat", "This renderer supports the document flow view.");
  const parsed = new DOMParser().parseFromString(snapshot.html, "text/html");
  for (const link of parsed.querySelectorAll("link")) link.remove();
  const policy = parsed.createElement("meta");
  policy.httpEquiv = "Content-Security-Policy";
  policy.content =
    "default-src 'none'; img-src blob:; style-src 'unsafe-inline'; font-src 'none'; base-uri 'none'; form-action 'none'";
  parsed.head.prepend(policy);
  const frameFont = parsed.createElement("style");
  frameFont.setAttribute("data-sdk-word-frame-font", "");
  frameFont.textContent = "body{font-family:" + wordFrameFont + "}";
  policy.after(frameFont);
  const style = parsed.createElement("style");
  style.setAttribute("data-sdk-source-styles", "");
  // outerHTML leaves raw style text intact. Escape the slash in HTML end tags
  // using CSS syntax, preserving the string's value and existing escapes.
  style.textContent = safeStyleText(snapshot.styles.map((item) => item.css).join("\n"));
  parsed.head.append(style);
  const frameStyle = parsed.createElement("style");
  frameStyle.setAttribute("data-sdk-frame-style", "");
  const setup = snapshot.metadata.pageSetup;
  const pageBg = snapshot.metadata.word?.pageBackground?.color
    ? "#" + snapshot.metadata.word.pageBackground.color
    : "white";
  frameStyle.textContent = `html{background:${draft ? "#fff" : "#eceef1"}}body{margin:0;padding:${draft ? "16px 28px" : "24px"};font-size:12pt}article{box-sizing:border-box;margin:${draft ? "0" : "0 auto"};width:${draft ? "100%" : setup.width + "pt"};background:${pageBg};padding:${draft ? "0" : `${setup.margins.top}pt ${setup.margins.right}pt ${setup.margins.bottom}pt ${setup.margins.left}pt`}}p,h1,h2,h3,h4,h5,h6{margin:0;font-size:inherit;font-weight:inherit;line-height:normal}td,th{padding:0;font-weight:inherit;text-align:inherit;vertical-align:top}p{min-height:1em}[data-word-script="eastAsia"]{font-family:var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="hAnsi"]{font-family:var(--word-font-hAnsi,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="cs"]{font-family:var(--word-font-cs,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="ascii"]{font-family:var(--word-font-ascii,var(--word-font-hAnsi,inherit))}.sdk-section{box-sizing:border-box}${draft ? ".sdk-section{width:100%!important;margin:0!important;padding:0!important}.sdk-section+.sdk-section{border-top:2px double #7a869a;margin-top:16px!important;padding-top:14px!important;position:relative}.sdk-section+.sdk-section::before{content:'分节符';position:absolute;top:-9px;left:50%;transform:translateX(-50%);background:#fff;padding:0 8px;color:#5c687a;font:11px sans-serif}.sdk-story-label,.sdk-auxiliary{display:none!important}[data-word-break=\"page\"]{position:relative;border-top:1px dashed #7a869a!important;margin:16px 0!important}[data-word-break=\"page\"]::after{content:'分页符';position:absolute;top:-9px;left:50%;transform:translateX(-50%);background:#fff;padding:0 8px;color:#5c687a;font:11px sans-serif}" : ".sdk-story-label{font:600 12px sans-serif!important;color:#58606b!important;margin:24px 0 8px!important;padding:12px 0 0!important;border-top:1px solid #ccc!important}.sdk-auxiliary{border-left:2px solid #ddd;padding-left:12px}[data-word-break=\"page\"]{display:block;border-top:1px dashed #bbb;margin:18px 0}"}[data-word-field]{background:#f5f4ee}ins{color:#006400;text-decoration:underline}del{color:#a00000;text-decoration:line-through}[data-sdk-word-text-review="insert"]{color:#006400!important;text-decoration-line:var(--sdk-word-authored-insert-decoration,underline)!important}[data-sdk-word-text-review="delete"]{color:#a00000!important;text-decoration-line:var(--sdk-word-authored-delete-decoration,line-through)!important}.sdk-number-marker{pointer-events:none}[data-word-native-object]{display:inline-block;min-width:6em;min-height:1.5em;border:1px dashed #8290a5;background:#f1f4f8;color:transparent;position:relative;vertical-align:middle}[data-word-native-object]::after{content:attr(title);position:absolute;inset:0;padding:2px 5px;color:#526175;font:10pt sans-serif;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}[data-sdk-native-preview]::after{display:none!important}[data-word-native-boundary]{display:none!important}[data-sdk-word-hidden="true"]{display:none}[data-doffi-show-marks] [data-sdk-word-hidden="true"]{display:inline;text-decoration-line:underline;text-decoration-style:dotted;text-decoration-color:#666}[data-word-review-view="simple"] ins,[data-word-review-view="simple"] [data-sdk-word-text-review="insert"]{color:inherit!important;text-decoration:none!important}[data-word-review-view="simple"] del,[data-word-review-view="simple"] [data-sdk-word-text-review="delete"]{display:none!important}[data-word-review-view="simple"] p:has(ins,del,[data-sdk-word-text-review]){border-left:2.5pt solid #c00000!important;padding-left:6pt!important}`;
  if (draft) parsed.documentElement.dataset.wordView = "draft";
  parsed.head.insertBefore(frameStyle, style);
  const byId = new Map(
    [...parsed.querySelectorAll<HTMLElement>("[data-node-id]")].map((node) => [
      node.dataset.nodeId!,
      node,
    ]),
  );
  let maximumWidth = setup.width;
  const sectionNodes: HTMLElement[] = [];
  for (const section of snapshot.metadata.sections) {
    const effectiveSetup = section.pageSetup ?? setup;
    const node = byId.get(section.rootNodeId);
    if (!node) continue;
    maximumWidth = Math.max(maximumWidth, effectiveSetup.width);
    const { width, margins } = effectiveSetup;
    node.classList.add("sdk-section");
    node.style.boxSizing = "border-box";
    node.style.width = width + "pt";
    node.style.margin = "0 auto";
    node.style.padding = `${margins.top}pt ${margins.right}pt ${margins.bottom}pt ${margins.left}pt`;
    sectionNodes.push(node);
  }
  const article = parsed.querySelector("article");
  if (article && sectionNodes.length && !sectionNodes.includes(article)) {
    article.style.width = maximumWidth + "pt";
    article.style.padding = "0";
    const auxiliary = parsed.createElement("div");
    auxiliary.style.padding = `0 ${setup.margins.right}pt ${setup.margins.bottom}pt ${setup.margins.left}pt`;
    const auxiliaryRoots = new Set(
      snapshot.metadata.word?.stories
        .filter((story) => story.kind !== "main")
        .map((story) => story.rootNodeId) ?? [],
    );
    for (const node of [...article.children])
      if (auxiliaryRoots.has(node.getAttribute("data-node-id") ?? "")) auxiliary.append(node);
    if (auxiliary.children.length) article.append(auxiliary);
  }
  const nativeUrls = new Map<string, string>(),
    assets = new Map(snapshot.manifest.assets.map(asset => [asset.path, asset])),
    previousAssets = new Map(previous?.model.snapshot().manifest.assets.map(asset => [asset.path, asset]));
  const imageUrl = (path: string): string => {
    const known = nativeUrls.get(path);
    if (known) return known;
    const asset = assets.get(path)!;
    const old = previousAssets.get(path), oldUrl = previous?.nativeUrls.get(path);
    if (oldUrl && old?.sha256 === asset.sha256 && old.mimeType === asset.mimeType) {
      nativeUrls.set(path, oldUrl);
      return oldUrl;
    }
    const bytes = model.getAsset!(path)!,
      buffer = new ArrayBuffer(bytes.length);
    new Uint8Array(buffer).set(bytes);
    const url = URL.createObjectURL(new Blob([buffer], { type: asset.mimeType }));
    nativeUrls.set(path, url);
    return url;
  };
  try {
    for (const fragment of snapshot.metadata.word?.nativeContent?.fragments ?? [])
      if (fragment.preview) imageUrl(fragment.preview.assetPath);
    for (const definition of snapshot.metadata.word?.numbering ?? [])
      for (const level of definition.levels)
        if (level.pictureBulletAssetPath) imageUrl(level.pictureBulletAssetPath);
    for (const image of parsed.querySelectorAll("img")) {
      const path = packagePath(image.getAttribute("src")!, snapshot.manifest.entrypoint);
      image.src = imageUrl(path);
    }
  } catch (error) {
    releaseWordUrls(nativeUrls, previous?.nativeUrls);
    throw error;
  }
  return { model, document: parsed, nativeUrls };
}

/** Mount a validated, scriptless read-only view. The iframe DOM is never serialized. */
export function mountDocumentPreview(
  container: HTMLElement,
  input: ContentDocumentModel,
  options?: DocumentPreviewOptions,
): DocumentPreview;
export function mountDocumentPreview(
  container: HTMLElement,
  input: WorkbookPreviewInput,
  options?: WorkbookPreviewOptions,
): WorkbookPreview;
export function mountDocumentPreview(
  container: HTMLElement,
  input: ContentDocumentModel | WorkbookPreviewInput,
  options?: DocumentPreviewOptions | WorkbookPreviewOptions,
): DocumentPreview | WorkbookPreview;
export function mountDocumentPreview(
  container: HTMLElement,
  input: ContentDocumentModel | WorkbookPreviewInput,
  options: DocumentPreviewOptions | WorkbookPreviewOptions = {},
): DocumentPreview | WorkbookPreview {
  return input.kind === "workbook"
    ? mountWorkbookPreview(container, input, options as WorkbookPreviewOptions)
    : mountPreview(container, input, options as DocumentPreviewOptions);
}

/** Internal renderer connection; source positions never become a public document model. */
export function mountPreview(
  container: HTMLElement,
  input: ContentDocumentModel,
  options: DocumentPreviewOptions = {},
): DocumentPreview & {
  source(): PreviewSource | undefined;
  projection?(): SourceProjection | undefined;
  pauseMeasurement?(paused: boolean): void;
  syncTextModel?(next: ContentDocumentModel): void;
  composeParagraph?(paragraph: HTMLElement, rawParagraph: HTMLElement, next: ContentDocumentModel): void;
  composeTable?(table: HTMLTableElement, rawTable: HTMLTableElement, next: ContentDocumentModel): void;
  reflow?(next: ContentDocumentModel): void;
  showCanvasSlide?(slideId: string, active?: boolean): boolean;
} {
  if (input.snapshot().manifest.kind === "presentation")
    return mountPresentationPreview(container, input, options);
  if (options.presentationSurfaceId)
    throw new DocumentError(
      "InvalidOperation",
      "Definition surfaces are available only for presentations.",
    );
  const limits = renderLimits({ maxPages: 1024, maxNodes: 300_000, ...options.limits }),
    hostDocument = container.ownerDocument;
  let prepared = prepareDocument(input, undefined, Boolean(options.draft)),
    model = prepared.model;
  const iframe = createPreviewIframe(hostDocument, options.title ?? "文档只读预览");
  let fontReport: readonly FontResolution[] = [],
    source: PreviewSource | undefined,
    pagination: Pagination | undefined;
  let baseFonts: readonly FontResolution[] = [],
    fields: LayoutFields | undefined;
  let projection: SourceProjection | undefined;
  let drawings: ReturnType<typeof composeWordDrawings> | undefined;
  let floatingTables: ReturnType<typeof composeWordFloatingTables> | undefined;
  let centeredWrap: ReturnType<typeof wordCenterWrap> | undefined;
  let continuationCells: (() => void) | undefined;
  let notes: ReturnType<typeof composeWordNotes> | undefined;
  let disposed = false,
    loaded = false,
    layoutClean = false,
    generation = 0,
    scheduled: number | undefined,
    viewportScheduled: number | undefined,
    observer: ResizeObserver | undefined;
  let measuredGeometry: string | undefined;
  let measuredFontEpoch = -1;
  let measureImage = false;
  let measurementPaused = false;
  let report: DocumentRenderReport = Object.freeze({
    documentId: model.snapshot().manifest.documentId,
    revision: model.snapshot().manifest.revision,
    layout: options.layout ?? "pages",
    pages: [],
    nodePages: {},
    fields: [],
    diagnostics: [],
    fonts: [],
  });
  let continuousPunctuation: ReturnType<typeof wordPunctuationLayout> | undefined;
  let runWidths: ReturnType<typeof wordRunWidthLayout> | undefined;
  let tabs: WordTabLayout | undefined;
  let hostedFonts: HostedWordFonts | undefined;
  const defaultFonts = new Map<string, string>();
  // The iframe and its FontFaceSet survive source updates.
  const fontProbes = new FontProbeCache();
  function setHostedFonts(next: HostedWordFonts): void {
    if (
      hostedFonts?.size === next.size &&
      [...next].every(([name, face]) => hostedFonts!.get(name) === face)
    ) return;
    // The loader mutates its alias map as more document fonts are requested.
    hostedFonts = new Map(next);
    defaultFonts.clear();
  }
  function defaultFont(stack: string): string {
    let resolved = defaultFonts.get(stack);
    if (resolved === undefined) {
      resolved = resolvePreviewDefaultFont(iframe.contentDocument!, stack, hostedFonts, fontProbes);
      defaultFonts.set(stack, resolved);
    }
    return resolved;
  }
  let resolveReady: () => void = () => {},
    rejectReady: (reason: unknown) => void = () => {};
  const ready = new Promise<void>((resolve, reject) => {
    resolveReady = resolve;
    rejectReady = reject;
  });
  function watchFonts(fonts: FontFaceSet | undefined): { readonly ready: boolean; readonly epoch: number } {
    if (!fonts || typeof (fonts as unknown as Iterable<unknown>)[Symbol.iterator] !== "function") {
      return { ready: fonts?.status !== "loading", epoch: measuredFontEpoch };
    }
    return fontProbes.watch(fonts);
  }
  function fontsStale(fonts: FontFaceSet | undefined): boolean {
    const state = watchFonts(fonts);
    return !state.ready || state.epoch !== measuredFontEpoch;
  }
  function imagesReady(frame: Document): boolean {
    for (const image of frame.images) {
      if (!image.complete || !image.naturalWidth) return false;
    }
    return true;
  }
  function headStyleSignature(frame: Document): string {
    const styles = frame.head.querySelectorAll("style");
    let hash = FNV1A_OFFSET;
    for (const style of styles) {
      hash = fnv1aStep(hash, style.disabled ? 1 : 0);
      hash = fnv1aString(hash, style.textContent ?? "");
      hash = fnv1aStep(hash, 0);
    }
    return `${styles.length}:${fnv1aUint32(hash)}`;
  }
  function geometry(): string {
    const frame = iframe.contentDocument!, body = frame.body.getBoundingClientRect();
    return [
      iframe.clientWidth,
      iframe.clientHeight,
      frame.documentElement.clientWidth,
      body.width,
      body.height,
      frame.documentElement.dataset.wordReviewView ?? "",
      source?.root.hasAttribute("data-doffi-show-marks") ? "1" : "0",
      frame.documentElement.dataset.wordGridlines ?? "",
      headStyleSignature(frame),
    ].join(",");
  }
  function fitHeight(): void {
    const body = iframe.contentDocument!.body;
    const height =
      Math.ceil(Math.max(200, body.scrollHeight, body.getBoundingClientRect().height)) + "px";
    if (iframe.style.height !== height) iframe.style.height = height;
    measuredGeometry = geometry();
  }
  function syncViewport(): void {
    if (!pagination || !source) return;
    if (!iframe.clientHeight) { pagination.syncViewport(); return; }
    const hostView = hostDocument.defaultView!, frame = iframe.getBoundingClientRect(),
      scale = frame.height / iframe.offsetHeight;
    if (!scale) { pagination.syncViewport(); return; }
    let top = Math.max(0, frame.top), bottom = Math.min(hostView.innerHeight, frame.bottom);
    for (let parent = iframe.parentElement; parent; parent = parent.parentElement) {
      if (!/^(auto|scroll|hidden|clip)$/.test(hostView.getComputedStyle(parent).overflowY)) continue;
      const clip = parent.getBoundingClientRect();
      top = Math.max(top, clip.top);
      bottom = Math.min(bottom, clip.bottom);
    }
    if (bottom <= top) { pagination.syncViewport(); return; }
    const origin = source.root.getBoundingClientRect().top;
    pagination.syncViewport(((top - frame.top) / scale - origin) * .75,
      ((bottom - frame.top) / scale - origin) * .75);
  }
  function scheduleViewportSync(): void {
    if (disposed || viewportScheduled !== undefined) return;
    viewportScheduled = hostDocument.defaultView!.requestAnimationFrame(() => {
      viewportScheduled = undefined;
      syncViewport();
    });
  }
  function scheduleMeasure(image = false): void {
    if (disposed) return;
    if (image) layoutClean = false;
    measureImage ||= image;
    if (scheduled !== undefined) return;
    scheduled = hostDocument.defaultView!.requestAnimationFrame(() => {
      scheduled = undefined;
      const forced = measureImage;
      measureImage = false;
      // ResizeObserver delivers an initial notification for each new body.
      // A completed layout of identical dimensions and review view already includes it.
      if (
        forced ||
        !layoutClean ||
        measuredGeometry !== geometry() ||
        fontsStale(iframe.contentDocument?.fonts)
      )
        measure();
    });
  }
  function measure(freshRender = false): void {
    if (disposed || !source) return;
    // A display:none host, paused observer, or active IME composition has no stable layout.
    if (measurementPaused || !iframe.clientWidth || !iframe.clientHeight || composing) {
      layoutClean = false;
      return;
    }
    const restoreSelection = retainFlowSelection(source.root, projection?.ignored);
    runWidths?.reset();
    if (!freshRender) {
      composeWordContextualSpacing(iframe.contentDocument!, model);
      composeWordTypography(iframe.contentDocument!, model, limits);
    }
    centeredWrap?.reset();
    drawings?.reset();
    if (continuousPunctuation) {
      continuousPunctuation.reset();
      continuousPunctuation.measure(source.root, false);
      runWidths?.measure(source.root);
      tabs?.measure(source.root);
    }
    if (!pagination && (centeredWrap?.active || continuousPunctuation)) source.reindex();
    const placeFloats = (
      pages: DocumentRenderReport["pages"],
      root: HTMLElement,
      storiesOnly = false,
    ): void => {
      const placement = wordFloatingPlacement(limits);
      const finish = drawings?.measure(pages, root, placement, storiesOnly);
      floatingTables?.measure(pages, root, placement, storiesOnly);
      placement.place();
      finish?.();
      const frame = iframe.contentDocument!, metadata = model.snapshot().metadata,
        drawingTexts = frame.querySelectorAll<HTMLElement>(".sdk-word-drawing-text");
      if (drawingTexts.length) {
        const origin = root.getBoundingClientRect(),
          pageById = new Map(pages.map((page) => [page.pageId, page])),
          sectionById = new Map(metadata.sections?.map((section) => [section.sectionId, section])),
          sectionByRootId = new Map(metadata.sections?.map((section) => [section.rootNodeId, section]));
        for (const text of drawingTexts) {
          if (!text.getClientRects().length || frame.defaultView!.getComputedStyle(text).visibility !== "visible") continue;
          const pageId = text.closest<HTMLElement>(".sdk-word-floating-page,.sdk-paper")?.dataset.pageId,
            y = (text.getBoundingClientRect().top - origin.top) * .75,
            page = pageId ? pageById.get(pageId) : pages.find(page => y >= page.rect.y && y < page.rect.y + page.rect.height),
            sourceId = text.closest<HTMLElement>("[data-sdk-word-object]")?.dataset.sdkWordObject;
          let section = page ? sectionById.get(page.sectionId) : undefined;
          for (let node = sourceId ? model.getNode(sourceId) : undefined; node; node = node.parentNodeId ? model.getNode(node.parentNodeId) : undefined) {
            const owner = sectionByRootId.get(node.nodeId);
            if (owner) { section = owner; break; }
          }
          if (section) {
            // A text box is its own text scope. Its outer table/object does not
            // suppress the line grid inherited from its physical section.
            const grid = applyWordGrid(frame, text, section, limits, metadata.word, undefined, false);
            grid?.measure(); grid?.dispose();
          }
          runWidths?.measure(text);
        }
      }
    };
    let pages: DocumentRenderReport["pages"] = [],
      nodePages: DocumentRenderReport["nodePages"] = {},
      results: DocumentRenderReport["fields"] = [],
      stable = !pagination;
    for (let pass = 0; pagination && pass < limits.maxLayoutPasses; pass++) {
      pages = pagination.measure();
      // Diagnostics need every story's exact fields and floating-object sizes.
      // Compose all pages through the same pass before detaching distant chrome.
      // Only floating stories require eager geometry; ordinary stories stay virtualized.
      if (pagination.hasStoryFloats) pagination.materializeAll();
      pages = notes?.measure(pages) ?? pages;
      placeFloats(pages, source.root);
      centeredWrap?.measure(pages, source.root);
      if (centeredWrap?.changed) source.reindex();
      nodePages = pagination.nodePages(pages);
      results = fields?.evaluate(pages, nodePages) ?? [];
      if (
        !fields?.changed &&
        !notes?.changed &&
        !drawings?.changed &&
        !floatingTables?.changed &&
        !centeredWrap?.changed
      ) {
        stable = true;
        break;
      }
      if (fields?.fontsChanged !== false) {
        const derivedFonts = resolvePreviewFonts(
          iframe.contentDocument!,
          ".sdk-field-display [data-word-script]",
          hostedFonts,
          fontProbes,
        );
        fontReport = Object.freeze([...baseFonts, ...derivedFonts]);
      }
    }
    if (!pagination && (centeredWrap?.active || drawings?.active || floatingTables?.active)) {
      const origin = source.root.getBoundingClientRect(),
        snapshot = model.snapshot();
      const canvases = (snapshot.metadata.sections ?? []).flatMap((section, index) => {
        const node = source!.root.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(section.rootNodeId) + '"]',
        );
        if (!node) return [];
        const bounds = node.getBoundingClientRect(),
          setup = section.pageSetup ?? snapshot.metadata.pageSetup;
        if (!setup) return [];
        return [
          {
            pageId: "continuous-" + section.sectionId,
            index,
            sectionId: section.sectionId,
            number: index + 1,
            label: String(index + 1),
            blank: false,
            setup,
            rect: {
              x: (bounds.left - origin.left) * 0.75,
              y: (bounds.top - origin.top) * 0.75,
              width: setup.width,
              height: Math.max(setup.height, bounds.height * 0.75),
            },
          },
        ];
      });
      stable = false;
      for (let pass = 0; pass < limits.maxLayoutPasses; pass++) {
        source.clearInstances();
        placeFloats(canvases, source.root);
        centeredWrap?.measure(canvases, source.root);
        if (centeredWrap?.changed) source.reindex();
        if (!drawings?.changed && !floatingTables?.changed && !centeredWrap?.changed) {
          stable = true;
          break;
        }
      }
    }
    if (!stable)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Document layout did not converge within the render pass budget.",
      );
    fields?.repeat(pages);
    if (tabs && fields)
      for (const story of iframe.contentDocument!.querySelectorAll(".sdk-page-story,.sdk-repeat-header"))
        tabs.measure(story);
    if (iframe.contentDocument!.querySelector(".sdk-page-story-paint")) {
      for (let pass = 0; pass < limits.maxLayoutPasses; pass++) {
        placeFloats(pages, source.root, true);
        centeredWrap?.measure(pages, source.root, true);
        if (!centeredWrap?.storiesChanged) break;
        if (pass + 1 === limits.maxLayoutPasses)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Repeated story layout did not converge within the render pass budget.",
          );
      }
    }
    continuationCells?.();
    restoreSelection();
    source.setPages(pages);
    report = Object.freeze({
      documentId: model.snapshot().manifest.documentId,
      revision: model.snapshot().manifest.revision,
      layout: options.layout ?? "pages",
      pages,
      nodePages,
      fields: results,
      diagnostics: Object.freeze([
        ...(pagination?.diagnostics ?? []),
        ...(pagination?.storyDiagnostics() ?? []),
        ...(fields?.diagnostics ?? []),
        ...(drawings?.diagnostics ?? []),
        ...(floatingTables?.diagnostics ?? []),
      ]),
      fonts: fontReport,
    });
    fitHeight();
    syncViewport();
    const frame = iframe.contentDocument!;
    const fontState = watchFonts(frame.fonts);
    measuredFontEpoch = fontState.epoch;
    layoutClean = fontState.ready && frame.fonts?.status !== "loading" && imagesReady(frame);
  }
  function render(): void {
    const frame = iframe.contentDocument!;
    measuredGeometry = undefined;
    measuredFontEpoch = -1;
    layoutClean = false;
    const frameFont = frame.head.querySelector<HTMLStyleElement>("style[data-sdk-word-frame-font]")!;
    frameFont.textContent = "body{font-family:" + defaultFont(wordFrameFont) + "}";
    runWidths?.reset();
    notes?.dispose();
    notes = undefined;
    pagination?.dispose();
    pagination = undefined;
    fields = undefined;
    source = undefined;
    const snapshot = model.snapshot();
    runWidths = snapshot.html.includes("--word-run-native-w") ||
      snapshot.styles.some(({ css }) => css.includes("--word-run-native-w"))
      ? wordRunWidthLayout(frame, limits)
      : undefined;
    composeWordTextRuns(frame, model, limits);
    composeWordParagraphMarks(frame, model);
    composeWordLanguages(frame, model, limits);
    composeWordRunDecorations(frame, model, limits);
    composeWordContextualSpacing(frame, model);
    const fontSelector = "[data-node-id],[data-sdk-word-script-view]";
    const hostedResolution = hostedFonts?.size
      ? resolvePreviewFonts(frame, fontSelector, hostedFonts, fontProbes)
      : undefined;
    composeWordTypography(frame, model, limits);
    const sourceFonts = hostedResolution ?? resolvePreviewFonts(frame, fontSelector, undefined, fontProbes);
    source = new PreviewSource(frame, model);
    // Empty paragraphs reserve a line in the main story and repeated headers
    // and footers. A blank line in a bottom-anchored footer raises the preceding
    // text. The derived break carries no source newline or identity.
    for (const paragraph of [
      ...source.root.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6"),
      ...frame.querySelectorAll<HTMLElement>(
        ':is([data-office-story="header"],[data-office-story="footer"]) :is(p,h1,h2,h3,h4,h5,h6)',
      ),
    ]) {
      if (paragraph.textContent || paragraph.querySelector("br,img,[data-word-tab]")) continue;
      const cell = paragraph.parentElement;
      if (
        cell?.matches("td,th") &&
        cell.lastElementChild === paragraph &&
        cell.style.getPropertyValue("--word-cell-hide-mark").trim() === "1" &&
        !paragraph.querySelector(
          "[data-word-drawing],[data-word-equation],[data-word-field],[data-word-note-reference],[data-word-native-object]:not([data-word-native-boundary])",
        )
      ) {
        // An empty final paragraph represents Word's end-of-cell marker.
        // Keep its source identity and formatting available for input.
        ownViewStyle(paragraph, "min-height", "line-height");
        paragraph.style.minHeight = "0";
        paragraph.style.lineHeight = "0";
      } else paragraph.append(markViewNode(frame.createElement("br")));
    }
    const word = snapshot.metadata.word;
    const numberingFonts = composeWordNumbering(
      frame,
      word,
      hostedFonts,
      fontProbes,
      prepared.nativeUrls,
    );
    decorate(frame, word);
    tabs = word?.tabs.length ? wordTabLayout(frame, word) : undefined;
    tabs?.measure(frame);
    composeWordTableProperties(frame, model);
    composeWordTableSpacing(frame, model);
    const rowSpacing = composeWordRowSpacing(frame, model, limits);
    composeWordTableBidi(frame, model);
    composeWordTableIndent(frame, model);
    composeWordRowExceptions(frame, model, limits);
    composeWordTableLayout(frame, limits, model);
    continuationCells = composeWordContinuationCells(frame, model, limits, rowSpacing);
    floatingTables = composeWordFloatingTables(frame, model, limits);
    composeWordNative(frame, model, prepared.nativeUrls, limits);
    composeWordControls(frame, model);
    composeWordMath(frame, model, limits, defaultFont);
    if ((options.layout ?? "pages") === "pages")
      fields = layoutFields(frame, source, snapshot.metadata.word, snapshot.metadata);
    if (options.showGridlines) frame.documentElement.dataset.wordGridlines = "true";
    drawings = composeWordDrawings(frame, model, limits, source);
    centeredWrap = wordCenterWrap(frame, model, limits);
    notes = composeWordNotes(frame, model, source, limits, (index) =>
      pagination?.contentBottom(index),
    );
    if ((options.layout ?? "pages") === "pages") {
      pagination = paginate(frame, source, snapshot.metadata, limits, notes, runWidths, tabs, pages => {
        fields?.repeat(pages);
        if (tabs && fields)
          for (const story of frame.querySelectorAll(".sdk-page-story")) tabs.measure(story);
      });
      continuousPunctuation = undefined;
    } else
      continuousPunctuation = wordPunctuationLayout(
        frame,
        snapshot.metadata.word,
        new Set(),
        limits,
        true,
      );
    baseFonts = Object.freeze([
      ...sourceFonts,
      ...numberingFonts,
      ...resolvePreviewFonts(
        frame,
        ".sdk-word-equation-view,.sdk-word-equation-view *,[data-sdk-word-chart] text,[data-sdk-word-chart] tspan",
        hostedFonts,
        fontProbes,
      ),
    ]);
    fontReport = baseFonts;
    report = Object.freeze({
      documentId: snapshot.manifest.documentId,
      revision: snapshot.manifest.revision,
      layout: options.layout ?? "pages",
      pages: [],
      nodePages: {},
      fields: [],
      diagnostics: [],
      fonts: fontReport,
    });
    measure(true);
    projection = new SourceProjection();
    const raw = new DOMParser()
      .parseFromString(snapshot.html, "text/html")
      .querySelector<HTMLElement>(
        '[data-node-id="' + CSS.escape(source.root.dataset.nodeId!) + '"]',
      )!;
    projection.capture(source.root, raw);
    const noteText = formatFontDiagnosticsNote(fontReport, true);
    if (noteText) {
      const note = frame.createElement("p");
      note.setAttribute("role", "note");
      note.style.cssText = "font:12px sans-serif;color:#694800;margin:16px auto;max-width:600px";
      note.textContent = noteText;
      frame.body.append(note);
      if (measuredGeometry !== undefined) fitHeight();
    }
    for (const image of frame.images)
      if (!image.complete || !image.naturalWidth)
        image.addEventListener("load", () => { if (image.isConnected) scheduleMeasure(true); }, { once: true });
    observer?.disconnect();
    observer = new ResizeObserver(() => {
      scheduleMeasure();
      scheduleViewportSync();
    });
    observer.observe(frame.body);
    observer.observe(iframe);
  }
  let composing = false;
  const load = (): void => {
    const frame = iframe.contentDocument;
    if (disposed || !frame) return;
    void frame.fonts.ready
      .then(async () => {
        if (model.snapshot().metadata.word) await loadWordFontProbe(frame);
        if (options.wordWebFonts?.length && !disposed)
          setHostedFonts(await loadWordWebFonts(frame, options.wordWebFonts, collectDocumentFontNames(model.snapshot())));
        if (!disposed) {
          loaded = true;
          frame.defaultView?.addEventListener?.("scroll", scheduleViewportSync, { passive: true });
          frame.defaultView?.addEventListener?.("resize", scheduleViewportSync);
          iframe.contentDocument!.addEventListener(
            "compositionstart",
            () => {
              composing = true;
            },
            true,
          );
          iframe.contentDocument!.addEventListener(
            "compositionend",
            () => {
              composing = false;
            },
            true,
          );
          iframe.contentDocument!.addEventListener("copy", (event) => {
            if (source && projection) copyPreviewSelection(event, source.root, projection, model);
          });
          render();
          resolveReady();
        }
      })
      .catch(rejectReady);
  };
  // Capture host scroll containers as well as internal iframe scrolling.
  hostDocument.addEventListener?.("scroll", scheduleViewportSync, true);
  hostDocument.defaultView?.addEventListener?.("resize", scheduleViewportSync);
  iframe.addEventListener("load", load, { once: true });
  iframe.srcdoc = "<!doctype html>" + prepared.document.documentElement.outerHTML;
  container.append(iframe);
  return {
    element: iframe,
    ready,
    fonts: () => fontReport,
    source: () => source,
    projection: () => projection,
    pauseMeasurement(paused) { measurementPaused = paused; },
    syncTextModel(next) {
      if (disposed || !loaded) return;
      const incoming = captureContentModel(next, "document");
      model = incoming;
      prepared = { ...prepared, model: incoming };
      layoutClean = false;
      report = Object.freeze({ ...report, revision: incoming.snapshot().manifest.revision });
      if (iframe.contentDocument) syncWordTypographySnapshot(iframe.contentDocument, model);
    },
    composeParagraph(paragraph, rawParagraph, next) {
      if (disposed || !loaded || !iframe.contentDocument || !paragraph.isConnected) return;
      const frame = iframe.contentDocument;
      const previousSnapshot = model.snapshot();
      const incoming = captureContentModel(next, "document");
      const snapshot = incoming.snapshot();
      if (
        snapshot.styles.length !== previousSnapshot.styles.length ||
        snapshot.styles.some((item, index) =>
          item.path !== previousSnapshot.styles[index]!.path ||
          item.css !== previousSnapshot.styles[index]!.css)
      ) {
        const styleEl = frame.head.querySelector<HTMLStyleElement>("style[data-sdk-source-styles]")!;
        styleEl.textContent = safeStyleText(snapshot.styles.map(item => item.css).join("\n"));
      }
      model = incoming;
      prepared = { ...prepared, model: incoming };
      layoutClean = false;
      report = Object.freeze({ ...report, revision: snapshot.manifest.revision });
      for (const prop of [
        "font-family",
        "font-size",
        "font-weight",
        "font-style",
        "text-decoration-line",
        "line-height",
        "min-height",
        "text-autospace",
        "line-break",
        "word-break",
      ]) {
        const authoredVal = rawParagraph.style.getPropertyValue(prop);
        const authoredPri = rawParagraph.style.getPropertyPriority(prop);
        if (authoredVal) paragraph.style.setProperty(prop, authoredVal, authoredPri);
        else paragraph.style.removeProperty(prop);
      }
      composeWordTextRuns(frame, model, limits, paragraph);
      composeWordParagraphMarks(frame, model, paragraph);
      composeWordLanguages(frame, model, limits, paragraph);
      resolvePreviewFontsInScope(
        frame,
        paragraph,
        "[data-node-id],[data-sdk-word-script-view]",
        fontProbes,
        hostedFonts,
      );
      composeWordTypography(frame, model, limits, paragraph);
      composeWordAutoLineSpacing(frame, paragraph);
      if (!paragraph.textContent && !paragraph.querySelector("br,img,[data-word-tab]")) {
        paragraph.append(markViewNode(frame.createElement("br")));
      }
      projection?.capture(paragraph, rawParagraph);
    },
    composeTable(table, rawTable, next) {
      if (disposed || !loaded || !iframe.contentDocument || !table.isConnected) return;
      const frame = iframe.contentDocument;
      const previousSnapshot = model.snapshot();
      const incoming = captureContentModel(next, "document");
      const snapshot = incoming.snapshot();
      if (
        snapshot.styles.length !== previousSnapshot.styles.length ||
        snapshot.styles.some((item, index) =>
          item.path !== previousSnapshot.styles[index]!.path ||
          item.css !== previousSnapshot.styles[index]!.css)
      ) {
        const styleEl = frame.head.querySelector<HTMLStyleElement>("style[data-sdk-source-styles]")!;
        styleEl.textContent = safeStyleText(snapshot.styles.map(item => item.css).join("\n"));
      }
      model = incoming;
      prepared = { ...prepared, model: incoming };
      layoutClean = false;
      report = Object.freeze({ ...report, revision: snapshot.manifest.revision });
      composeWordTextRuns(frame, model, limits, table);
      composeWordParagraphMarks(frame, model, table);
      composeWordLanguages(frame, model, limits, table);
      resolvePreviewFontsInScope(
        frame,
        table,
        "[data-node-id],[data-sdk-word-script-view]",
        fontProbes,
        hostedFonts,
      );
      composeWordTypography(frame, model, limits, table);
      for (const paragraph of table.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")) {
        if (paragraph.textContent || paragraph.querySelector("br,img,[data-word-tab]")) continue;
        const cell = paragraph.parentElement;
        if (
          cell?.matches("td,th") &&
          cell.lastElementChild === paragraph &&
          cell.style.getPropertyValue("--word-cell-hide-mark").trim() === "1" &&
          !paragraph.querySelector(
            "[data-word-drawing],[data-word-equation],[data-word-field],[data-word-note-reference],[data-word-native-object]:not([data-word-native-boundary])",
          )
        ) {
          ownViewStyle(paragraph, "min-height", "line-height");
          paragraph.style.minHeight = "0";
          paragraph.style.lineHeight = "0";
        } else paragraph.append(markViewNode(frame.createElement("br")));
      }
      for (const columns of table.querySelectorAll(":scope > colgroup"))
        if (viewNodeRole(columns) === "remove") columns.remove();
      const tableInfo = snapshot.metadata.word?.tables.find(item => item.nodeId === table.dataset.nodeId);
      if (tableInfo) {
        const columns = markViewNode(frame.createElement("colgroup"));
        for (const width of tableInfo.grid) {
          const column = frame.createElement("col");
          column.style.width = width + "pt";
          columns.append(column);
        }
        table.prepend(columns);
      }
      composeWordTableProperties(frame, model, table);
      composeWordTableSpacing(frame, model, table);
      composeWordRowSpacing(frame, model, limits, table);
      composeWordTableBidi(frame, model, table);
      composeWordTableIndent(frame, model, table);
      composeWordRowExceptions(frame, model, limits, table);
      composeWordTableLayout(frame, limits, model, table);
      projection?.capture(table, rawTable);
    },
    reflow(next) {
      if (disposed || !loaded || !iframe.contentDocument) return;
      const incoming = captureContentModel(next, "document");
      model = incoming;
      prepared = { ...prepared, model: incoming };
      layoutClean = false;
      if (!pagination && !centeredWrap?.active && !continuousPunctuation) source?.reindex();
      const wasPaused = measurementPaused;
      measurementPaused = false;
      try {
        measure();
      } finally {
        measurementPaused = wasPaused;
      }
    },
    layout: () => report,
    update(next) {
      if (disposed) throw new DocumentError("InvalidOperation", "The renderer has been disposed.");
      if (!loaded || !iframe.contentDocument)
        throw new DocumentError(
          "InvalidOperation",
          "Wait for renderer.ready before updating the view.",
        );
      const previous = prepared,
        incoming = prepareDocument(next, previous, Boolean(options.draft));
      generation++;
      observer?.disconnect();
      notes?.dispose();
      notes = undefined;
      pagination?.dispose();
      pagination = undefined;
      prepared = incoming;
      model = incoming.model;
      const frame = iframe.contentDocument;
      frame.head.replaceWith(frame.importNode(incoming.document.head, true));
      frame.body.replaceWith(frame.importNode(incoming.document.body, true));
      releaseWordUrls(previous.nativeUrls, incoming.nativeUrls);
      render();
      if (options.wordWebFonts?.length) {
        const requested = collectDocumentFontNames(model.snapshot());
        if (hasUnloadedWordWebFonts(frame, options.wordWebFonts, requested)) {
          const expected = generation;
          void loadWordWebFonts(frame, options.wordWebFonts, requested)
            .then((resolved) => {
              if (disposed || expected !== generation) return;
              setHostedFonts(resolved);
              if (options.onFontsReady) {
                layoutClean = false;
                options.onFontsReady();
                return;
              }
              observer?.disconnect();
              notes?.dispose();
              notes = undefined;
              pagination?.dispose();
              pagination = undefined;
              frame.head.replaceWith(frame.importNode(prepared.document.head, true));
              frame.body.replaceWith(frame.importNode(prepared.document.body, true));
              render();
            })
            .catch(() => {});
        }
      }
    },
    async settled() {
      const expected = generation;
      const current = (): void => {
        if (disposed || generation !== expected)
          throw new DocumentError(
            "InvalidOperation",
            "The pending render was disposed or replaced.",
          );
      };
      await ready;
      current();
      const frame = iframe.contentDocument!;
      await frame.fonts.ready;
      current();
      const decodedImages = await waitForPreviewImages(frame);
      current();
      if (
        !layoutClean ||
        decodedImages ||
        measuredGeometry !== geometry() ||
        fontsStale(frame.fonts)
      )
        measure();
      scheduleViewportSync();
      return report;
    },
    printDocument() {
      if (disposed || !loaded || !source)
        throw new DocumentError("InvalidOperation", "The renderer is not ready for printing.");
      if (report.layout !== "pages")
        throw new DocumentError("InvalidOperation", "PDF printing requires pages layout.");
      const frame = iframe.contentDocument!;
      if (!layoutClean || measuredGeometry !== geometry() || fontsStale(frame.fonts)) measure();
      pagination?.materializeAll();
      const printed = createPrintDocument(frame, source.root, report.pages, limits);
      syncViewport();
      return printed;
    },
    dispose() {
      if (disposed) return;
      disposed = true;
      generation++;
      observer?.disconnect();
      fontProbes.clear();
      notes?.dispose();
      notes = undefined;
      pagination?.dispose();
      source = undefined;
      projection = undefined;
      if (scheduled !== undefined) hostDocument.defaultView!.cancelAnimationFrame(scheduled);
      if (viewportScheduled !== undefined) hostDocument.defaultView!.cancelAnimationFrame(viewportScheduled);
      hostDocument.removeEventListener?.("scroll", scheduleViewportSync, true);
      hostDocument.defaultView?.removeEventListener?.("resize", scheduleViewportSync);
      iframe.contentWindow?.removeEventListener("scroll", scheduleViewportSync);
      iframe.contentWindow?.removeEventListener("resize", scheduleViewportSync);
      iframe.removeEventListener("load", load);
      iframe.remove();
      iframe.srcdoc = "";
      releaseWordUrls(prepared.nativeUrls);
      resolveReady();
    },
  };
}
