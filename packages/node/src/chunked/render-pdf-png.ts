import { readFile } from "node:fs/promises";
import { chromium } from "playwright-core";
import type { Browser, BrowserContext } from "playwright-core";
import { DocumentError, decodeChunkManifest, readPresentationStyles } from "@doffi/core";
import type { ChunkPackageStore, createWorkbookKernelSession } from "@doffi/core";
import { renderLimits } from "@doffi/render/contracts";
import type { BrowserRenderBridge, BrowserRenderResult, BrowserWordV3Package, BrowserPresentationV3Package, PortableRenderReport, RenderLimits, BridgeWebFont, WorkbookPrintSettings } from "@doffi/render/contracts";
import { ConversionError } from "../render.js";
import type { NodeWebFont } from "../render.js";
import { conversionEnvironment } from "../environment.js";
import { assembleWorkbookForRenderSession } from "./assembly.js";
import { prepareWorkbookPrintVisuals } from "./workbook-print-visuals.js";
import type { NodeWorkbookPrintVisualPayload, PrintedWorkbookCoordinates } from "./workbook-print-visuals.js";
export interface ChunkedRenderOptions {
    readonly format?: "pdf" | "png";
    /** Omit for all PNG pages; pageIndex selects exactly one physical page. */
    readonly pageIndex?: number;
    readonly scale?: number;
    readonly browserExecutable?: string;
    readonly browserChannel?: string;
    readonly webFonts?: readonly NodeWebFont[];
    readonly signal?: AbortSignal;
    readonly timeoutMs?: number;
    readonly maxInputBytes?: number;
    readonly maxOutputBytes?: number;
    readonly maxPixels?: number;
    readonly limits?: Partial<RenderLimits>;
    readonly workbook?: WorkbookPrintSettings;
    readonly onLifecycle?: (event: "browser-open" | "context-open" | "context-close" | "browser-close") => void;
}
export interface ChunkedRenderedOutput {
    readonly bytes: Uint8Array;
    readonly mimeType: "application/pdf" | "image/png";
    readonly pages?: readonly {
        readonly pageIndex: number;
        readonly bytes: Uint8Array;
    }[];
    readonly report: PortableRenderReport;
    readonly engine: {
        readonly name: "chromium";
        readonly version: string;
    };
}
const positive = (value: number, name: string): number => {
    if (!Number.isSafeInteger(value) || value < 1)
        throw new ConversionError("InvalidRequest", name + " must be a positive safe integer.");
    return value;
};
const checked = (result: BrowserRenderResult): PortableRenderReport => {
    if (!result.ok)
        throw new DocumentError(result.error.code, result.error.message, result.error.details);
    return result.report;
};
const b64 = (data: Uint8Array): string => Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString("base64");
/** One invocation owns one isolated managed Chromium. There is no shared document,
 * queue, principal, credential, transport, room or persistent browser state. */
export async function renderToPdfPng(store: ChunkPackageStore, options: ChunkedRenderOptions = {}): Promise<ChunkedRenderedOutput> {
    const format = options.format ?? "pdf", scale = options.scale ?? 1, timeout = positive(options.timeoutMs ?? 30000, "timeoutMs"), maxInput = positive(options.maxInputBytes ?? 64 * 1024 * 1024, "maxInputBytes"), maxOutput = positive(options.maxOutputBytes ?? 64 * 1024 * 1024, "maxOutputBytes"), maxPixels = positive(options.maxPixels ?? 64 * 1024 * 1024, "maxPixels"), limits = renderLimits({ maxNodes: 2000000, maxPages: 10000, maxPrintNodes: 2000000, ...options.limits });
    if (!["pdf", "png"].includes(format) || !Number.isFinite(scale) || scale < 1 || scale > 4 || options.pageIndex !== undefined && (!Number.isSafeInteger(options.pageIndex) || options.pageIndex < 0))
        throw new ConversionError("InvalidRequest", "Invalid output format, page or scale.");
    if (options.signal?.aborted)
        throw new ConversionError("Cancelled", "Document rendering was cancelled.");
    const controller = new AbortController();
    let timedOut = false, browser: Browser | undefined, context: BrowserContext | undefined, fontFailure: unknown;
    let contextOpen = false, browserOpen = false, closingContext: Promise<void> | undefined, closingBrowser: Promise<void> | undefined;
    let retainedWorkbookSession: ReturnType<typeof createWorkbookKernelSession> | undefined;
    const closeContext = (): Promise<void> => {
        if (!context || closingContext)
            return closingContext ?? Promise.resolve();
        closingContext = (async () => {
            try {
                await context.close();
            }
            catch {
                // Already closed during abort/timeout.
            }
            finally {
                if (contextOpen) {
                    contextOpen = false;
                    options.onLifecycle?.("context-close");
                }
            }
        })();
        return closingContext;
    };
    const closeBrowser = (): Promise<void> => {
        if (!browser || closingBrowser)
            return closingBrowser ?? Promise.resolve();
        closingBrowser = (async () => {
            await closeContext();
            try {
                await browser.close();
            }
            catch {
                // Already closed during abort/timeout.
            }
            finally {
                if (browserOpen) {
                    browserOpen = false;
                    options.onLifecycle?.("browser-close");
                }
            }
        })();
        return closingBrowser;
    };
    const closeAll = async (): Promise<void> => {
        await closeContext();
        await closeBrowser();
    };
    const abort = (): void => { controller.abort(); void closeAll(); }, timer = setTimeout(() => { timedOut = true; abort(); }, timeout);
    options.signal?.addEventListener("abort", abort, { once: true });
    const checkAbort = (): void => {
        if (controller.signal.aborted)
            throw new ConversionError(timedOut ? "Timeout" : "Cancelled", timedOut ? "Document rendering timed out." : "Document rendering was cancelled.");
    };
    const awaitRead = async <T>(pending: Promise<T>): Promise<T> => {
        checkAbort();
        let listener: () => void = () => { };
        const interrupted = new Promise<never>((_, reject) => { listener = () => reject(new ConversionError(timedOut ? "Timeout" : "Cancelled", "Document rendering was interrupted.")); controller.signal.addEventListener("abort", listener, { once: true }); });
        try {
            return await Promise.race([pending, interrupted]);
        }
        finally {
            controller.signal.removeEventListener("abort", listener);
        }
    };
    // Wrap storage reads too, so cancellation cannot strand a renderer waiting on
    // a host capability. The underlying host read owns its own cancellation.
    let sourceBytes = 0;
    const sourceSizes = new Map<string, number>();
    const admitSource = (key: string, size: number): void => {
        if (!Number.isSafeInteger(size) || size < 0)
            throw new ConversionError("InvalidRequest", "Invalid authorized source byte length.");
        const previous = sourceSizes.get(key) ?? 0;
        if (sourceBytes + Math.max(0, size - previous) > maxInput)
            throw new ConversionError("ResourceLimitExceeded", "Render source reads exceed their authorized input byte budget.");
        sourceBytes += Math.max(0, size - previous);
        sourceSizes.set(key, Math.max(previous, size));
    };
    let rangeSequence = 0;
    const controlled = new Proxy(store, { get(target, key) {
            const value = Reflect.get(target, key);
            if (typeof value !== "function")
                return value;
            return async (...args: unknown[]) => {
                // Admit the requested media size before invoking the host. A
                // huge pointer must not trigger a whole-asset allocation first.
                if (key === "readRange") admitSource("range:" + ++rangeSequence, args[2] as number);
                const result = await awaitRead(Promise.resolve(value.apply(target, args)));
                if (key === "readRange" && (!(result instanceof Uint8Array) || result.byteLength !== args[2]))
                    throw new DocumentError("AssetUnavailable", "The host returned a different media range length.");
                if (key === "readManifest") admitSource("manifest", (result as Uint8Array).byteLength);
                if (key === "readChunk") {
                    const chunk = result as { snapshot?: Uint8Array; opLog?: Uint8Array };
                    admitSource("chunk:" + String(args[0]), (chunk.snapshot?.byteLength ?? 0) + (chunk.opLog?.byteLength ?? 0));
                }
                if (key === "readStyles") {
                    const styles = result as { tokens: unknown; themeCss: string };
                    admitSource("styles", Buffer.byteLength(JSON.stringify(styles.tokens), "utf8") + Buffer.byteLength(styles.themeCss, "utf8"));
                }
                return result;
            };
        } }) as ChunkPackageStore;
    try {
        const manifestBytes = await controlled.readManifest();
        const manifest = decodeChunkManifest(manifestBytes);
        let hasWorkbookVisualRules = false;
        let presentation: BrowserPresentationV3Package | undefined;
        let word: BrowserWordV3Package | undefined, entries: readonly (readonly [
            string,
            string
        ])[] | undefined;
        if (manifest.kind === "document") {
            const styles = await controlled.readStyles();
            const chunks: BrowserWordV3Package["chunks"][number][] = [], assets: BrowserWordV3Package["assets"][number][] = [];
            for (const chunkId of Object.keys(manifest.chunkIndex)) {
                const chunk = await controlled.readChunk(chunkId);
                chunks.push({ chunkId, ...chunk.snapshot ? { snapshotBase64: b64(chunk.snapshot) } : {}, ...chunk.opLog ? { opLogBase64: b64(chunk.opLog) } : {} });
            }
            for (const [sha256, info] of Object.entries(manifest.assetIndex)) {
                if (info.byteLength > maxInput - sourceBytes)
                    throw new ConversionError("ResourceLimitExceeded", "Print media exceeds the remaining input budget.");
                const data = await controlled.readRange(sha256, 0, info.byteLength);
                assets.push({ sha256, bytesBase64: b64(data) });
            }
            word = { manifestBase64: b64(manifestBytes), ...styles, chunks, assets };
        }
        else if (manifest.kind === "workbook") {
            const assembled = await assembleWorkbookForRenderSession(controlled, { maxBytes: maxInput, signal: controller.signal });
            hasWorkbookVisualRules = assembled.hasVisualRules;
            if (hasWorkbookVisualRules)
                retainedWorkbookSession = assembled.session;
            else
                await assembled.session.dispose();
            entries = [...assembled.files].map(([path, data]) => [path, b64(data)] as const);
        }
        else {
            const styles = await controlled.readStyles(), shared = readPresentationStyles(styles.tokens, styles.themeCss).presentation;
            // Both untrusted declarations must fit before a range read or browser startup.
            const media = new Map<string, number>();
            const admit = (sha: string, size: number): void => {
                if (!Number.isSafeInteger(size) || size < 0) throw new DocumentError("InvalidDocument", "Invalid presentation asset byte length.");
                if (size > maxInput - sourceBytes) throw new ConversionError("ResourceLimitExceeded", "Print media exceeds the remaining input budget.");
                const previous = media.get(sha);
                if (previous !== undefined && previous !== size) throw new DocumentError("InvalidDocument", "Presentation asset declarations disagree.");
                media.set(sha, size);
            };
            for (const [sha, info] of Object.entries(manifest.assetIndex)) admit(sha, info.byteLength);
            for (const ref of Object.values(shared.assets)) {
                admit(ref.sha256, ref.byteLength);
                if (!manifest.assetIndex[ref.sha256]) throw new DocumentError("InvalidDocument", "Presentation media is absent from the manifest.");
            }
            if ([...media.values()].reduce((sum, size) => sum + size, 0) > maxInput - sourceBytes) throw new ConversionError("ResourceLimitExceeded", "Print media exceeds the remaining input budget.");
            const chunks: BrowserPresentationV3Package["chunks"][number][] = [], assets: BrowserPresentationV3Package["assets"][number][] = [];
            for (const chunkId of Object.keys(manifest.chunkIndex)) {
                const chunk = await controlled.readChunk(chunkId);
                chunks.push({ chunkId, ...chunk.snapshot ? { snapshotBase64: b64(chunk.snapshot) } : {}, ...chunk.opLog ? { opLogBase64: b64(chunk.opLog) } : {} });
            }
            if ([...media.values()].reduce((sum, size) => sum + size, 0) > maxInput - sourceBytes) throw new ConversionError("ResourceLimitExceeded", "Print media exceeds the remaining input budget.");
            for (const [sha256, byteLength] of media) assets.push({ sha256, bytesBase64: b64(await controlled.readRange(sha256, 0, byteLength)) });
            presentation = { manifestBase64: b64(manifestBytes), ...styles, chunks, assets };
        }
        checkAbort();
        const fonts = options.webFonts ?? [];
        if (fonts.length > 256 || fonts.some(font => !font.family || !font.path && !font.load))
            throw new ConversionError("InvalidRequest", "Invalid host web font capabilities.");
        const bridgeFonts: BridgeWebFont[] = fonts.map((font, index) => ({ family: font.family, aliases: font.aliases ?? [], url: "https://fonts.doffi.invalid/" + index, ...font.weight ? { weight: font.weight } : {}, ...font.style ? { style: font.style } : {}, ...font.equivalentAliases !== undefined ? { equivalentAliases: font.equivalentAliases } : {}, ...font.fallbackOnly !== undefined ? { fallbackOnly: font.fallbackOnly } : {} })), fontBytes = new Map<number, Promise<Buffer>>();
        browser = await chromium.launch({ headless: true, timeout, env: conversionEnvironment(), ...options.browserExecutable ? { executablePath: options.browserExecutable } : {}, ...options.browserChannel ? { channel: options.browserChannel } : {} });
        browserOpen = true;
        options.onLifecycle?.("browser-open");
        checkAbort();
        context = await browser.newContext({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: format === "png" ? scale : 1, locale: "zh-CN", colorScheme: "light", reducedMotion: "reduce", serviceWorkers: "block", acceptDownloads: false });
        contextOpen = true;
        options.onLifecycle?.("context-open");
        checkAbort();
        await context.route("**/*", async (route) => {
            const url = route.request().url();
            if (url === "http://render.doffi.invalid/")
                return route.fulfill({ contentType: "text/html", body: "<!doctype html><meta charset=utf-8>" });
            if (url.startsWith("blob:") || url === "about:blank")
                return route.continue();
            if (url.startsWith("https://fonts.doffi.invalid/")) {
                const index = Number(url.slice("https://fonts.doffi.invalid/".length)), font = fonts[index];
                if (!Number.isSafeInteger(index) || !font)
                    return route.abort("blockedbyclient");
                let pending = fontBytes.get(index);
                if (!pending) {
                    pending = (async () => { const raw = await awaitRead(Promise.resolve(font.load ? font.load() : readFile(font.path!))), data = raw instanceof Uint8Array ? Buffer.from(raw.buffer, raw.byteOffset, raw.byteLength) : Buffer.from(raw); admitSource("font:" + index, data.byteLength); return data; })();
                    fontBytes.set(index, pending);
                }
                try {
                    return await route.fulfill({ status: 200, contentType: font.path?.endsWith(".woff2") ? "font/woff2" : font.path?.endsWith(".woff") ? "font/woff" : font.path?.endsWith(".otf") ? "font/otf" : "font/ttf", headers: { "Access-Control-Allow-Origin": "*" }, body: await pending });
                }
                catch (error) {
                    fontFailure = error;
                    return route.abort("failed").catch(() => { });
                }
            }
            return route.abort("blockedbyclient");
        });
        const page = await context.newPage();
        page.setDefaultTimeout(timeout);
        await page.goto("http://render.doffi.invalid/");
        await page.emulateMedia({ media: "screen" });
        await page.addScriptTag({ content: await awaitRead(readFile(new URL(import.meta.resolve("@doffi/render/browser-script")), "utf8")) });
        const result = await page.evaluate<BrowserRenderResult, {
            word: unknown;
            presentation: unknown;
            entries: readonly (readonly [
                string,
                string
            ])[] | undefined;
            limits: RenderLimits;
            webFonts: BridgeWebFont[];
            workbook: unknown;
        }>(async ({ word, presentation, entries, limits, webFonts, workbook }) => {
            const bridge = (globalThis as unknown as {
                __doffiRender: BrowserRenderBridge;
            }).__doffiRender;
            return word ? bridge.mountWordV3(word as BrowserWordV3Package, { limits, webFonts }) : presentation ? bridge.mountPresentationV3(presentation as BrowserPresentationV3Package, { limits, webFonts }) : bridge.mount(entries!, { layout: "pages", limits, webFonts, ...workbook ? { workbook: workbook as WorkbookPrintSettings } : {} });
        }, { word, presentation, entries, limits, webFonts: bridgeFonts, workbook: options.workbook });
        if (fontFailure)
            throw fontFailure;
        let report = checked(result);
        if (report.pages.length > limits.maxPages)
            throw new ConversionError("ResourceLimitExceeded", "Rendered document exceeds its page budget.");
        if (format === "pdf")
            report = checked(await page.evaluate(() => (globalThis as unknown as {
                __doffiRender: BrowserRenderBridge;
            }).__doffiRender.preparePrint()));
        if (hasWorkbookVisualRules) {
            const printed = await page.evaluate<PrintedWorkbookCoordinates[], number>(maxNodes => {
                const grouped = new Map<string, Map<string, { row: number; column: number }>>();
                let count = 0;
                const roots: (Document | ShadowRoot)[] = [document];
                for (let at = 0; at < roots.length; at++) for (const element of roots[at]!.querySelectorAll('*')) if (element.shadowRoot) roots.push(element.shadowRoot);
                for (const root of roots) for (const window of root.querySelectorAll<HTMLElement>('[data-office-view="workbook-window"]')) {
                    const sheetId = window.dataset.sheetId;
                    if (!sheetId) throw new Error("Printed workbook window has no source sheet identity.");
                    let coordinates = grouped.get(sheetId);
                    if (!coordinates) { coordinates = new Map(); grouped.set(sheetId, coordinates); }
                    for (const cell of window.querySelectorAll<HTMLElement>('[data-office-view="workbook-cell"]')) {
                        if (++count > maxNodes) throw new Error("Printed workbook coordinates exceed the DOM budget.");
                        const row = Number(cell.dataset.row), column = Number(cell.dataset.column);
                        if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column)) throw new Error("Invalid printed workbook coordinate.");
                        coordinates.set(row + "." + column, { row, column });
                    }
                }
                return [...grouped].map(([sheetId, coordinates]) => ({ sheetId, coordinates: [...coordinates.values()] }));
            }, limits.maxPrintNodes);
            const outputPages = format === "pdf" || options.pageIndex === undefined ? report.pages : report.pages.filter((_, index) => index === options.pageIndex), outputScale = format === "png" ? scale : 1;
            const reservedPixels = outputPages.reduce((sum, page) => sum + Math.ceil(page.rect.width * 96 / 72 * outputScale) * Math.ceil(page.rect.height * 96 / 72 * outputScale), 0);
            if (reservedPixels >= maxPixels)
                throw new ConversionError("ResourceLimitExceeded", "Workbook output leaves no authorized pixel budget for native visual surfaces.");
            const payload = await awaitRead(prepareWorkbookPrintVisuals(controlled, printed, { maxPixels: maxPixels - reservedPixels, maxNodes: limits.maxPrintNodes, scale: outputScale, signal: controller.signal, ...(retainedWorkbookSession ? { session: retainedWorkbookSession } : {}) }));
            await retainedWorkbookSession?.dispose();
            retainedWorkbookSession = undefined;
            report = checked(await page.evaluate<BrowserRenderResult, NodeWorkbookPrintVisualPayload>(payload => {
                const bridge = (globalThis as unknown as { __doffiRender: { paintWorkbookV3Visuals?: (payload: NodeWorkbookPrintVisualPayload) => BrowserRenderResult } }).__doffiRender;
                if (!bridge.paintWorkbookV3Visuals) throw new Error("The renderer is missing paintWorkbookV3Visuals; native workbook visuals cannot be discarded.");
                return bridge.paintWorkbookV3Visuals(payload);
            }, payload));
        }
        checkAbort();
        if (format === "pdf") {
            const pixels = report.pages.reduce((sum, page) => sum + page.rect.width * page.rect.height * (96 / 72) ** 2, 0);
            if (pixels > maxPixels)
                throw new ConversionError("ResourceLimitExceeded", "PDF paper area exceeds its pixel budget.");
            const data = await page.pdf({ preferCSSPageSize: true, printBackground: true, tagged: true });
            if (data.length > maxOutput)
                throw new ConversionError("ResourceLimitExceeded", "PDF exceeds its output byte budget.");
            return { bytes: new Uint8Array(data), mimeType: "application/pdf", report, engine: { name: "chromium", version: browser.version() } };
        }
        const selected = options.pageIndex === undefined ? report.pages.map((_, index) => index) : [options.pageIndex], pages: {
            pageIndex: number;
            bytes: Uint8Array;
        }[] = [];
        let output = 0, pixels = 0;
        for (const index of selected) {
            checkAbort();
            if (index >= report.pages.length)
                throw new ConversionError("InvalidRequest", "Requested image page does not exist.");
            const clip = await page.evaluate(index => (globalThis as unknown as {
                __doffiRender: BrowserRenderBridge;
            }).__doffiRender.pageClip(index), index);
            pixels += Math.ceil(clip.width * scale) * Math.ceil(clip.height * scale);
            if (pixels > maxPixels)
                throw new ConversionError("ResourceLimitExceeded", "PNG output exceeds its pixel budget.");
            const data = await page.screenshot({ type: "png", clip, fullPage: true });
            output += data.length;
            if (output > maxOutput)
                throw new ConversionError("ResourceLimitExceeded", "PNG output exceeds its byte budget.");
            pages.push({ pageIndex: index, bytes: new Uint8Array(data) });
        }
        return { bytes: pages[0]?.bytes ?? new Uint8Array(), mimeType: "image/png", pages, report, engine: { name: "chromium", version: browser.version() } };
    }
    catch (error) {
        if (controller.signal.aborted)
            throw new ConversionError(timedOut ? "Timeout" : "Cancelled", timedOut ? "Document rendering timed out." : "Document rendering was cancelled.");
        if (error instanceof ConversionError || error instanceof DocumentError)
            throw error;
        if (error instanceof Error && error.name === "TimeoutError")
            throw new ConversionError("Timeout", "Chromium rendering timed out.");
        throw new ConversionError("ExportFailed", error instanceof Error ? error.message : "Chromium rendering failed.");
    }
    finally {
        clearTimeout(timer);
        options.signal?.removeEventListener("abort", abort);
        await retainedWorkbookSession?.dispose().catch(() => { });
        await closeAll();
    }
}
