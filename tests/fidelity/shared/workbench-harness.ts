import { createServer } from "node:http";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { resolve, extname } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "@playwright/test";
import type { Browser, Page } from "@playwright/test";
import { build } from "vite";
import type { Plugin } from "vite";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";

export const workbenchRepository: string = fileURLToPath(new URL("../../../", import.meta.url));
export interface WorkbenchBrowserOptions {
  /** Bundled module source. Imports can use absolute repository paths. */
  readonly entry: string;
  readonly viewport?: { readonly width: number; readonly height: number };
  readonly plugins?: readonly Plugin[];
  readonly hostname?: "127.0.0.1" | "doffi.lan";
  readonly reactMode?: "production" | "development";
}
export interface WorkbenchBrowser {
  readonly page: Page;
  readonly browser: Browser;
  readonly errors: string[];
  readonly url: string;
  close(): Promise<void>;
}
/** Shared real HTTP + ES2019 browser harness; all generated files stay in cache. */
export async function createWorkbenchBrowser(options: WorkbenchBrowserOptions): Promise<WorkbenchBrowser> {
  const cache = resolve(workbenchRepository, ".cache/stage2"); await mkdir(cache, { recursive: true });
  const directory = await mkdtemp(resolve(cache, "browser-")), entry = resolve(directory, "entry.ts"), server = createServer();
  let browser: Browser | undefined;
  const cleanup = async (): Promise<void> => { await browser?.close(); if (server.listening) await new Promise<void>(yes => server.close(() => yes())); await rm(directory, { recursive: true, force: true }); };
  try {
    await writeFile(entry, options.entry);
    // Keep import.meta.url for the actual native Worker URLs used by Playground.
    await build({ configFile: false, logLevel: "error", oxc: { jsx: { development: false } }, define: { "process.env.NODE_ENV": JSON.stringify(options.reactMode ?? "production") }, plugins: options.plugins ? Array.from(options.plugins) : [], resolve: { alias: [
      { find: /^react$/, replacement: resolve(workbenchRepository, "apps/playground/node_modules/react/index.js") },
      { find: /^react\/jsx-runtime$/, replacement: resolve(workbenchRepository, "apps/playground/node_modules/react/jsx-runtime.js") },
      { find: /^react\/jsx-dev-runtime$/, replacement: resolve(workbenchRepository, "apps/playground/node_modules/react/jsx-dev-runtime.js") },
      { find: /^react-dom\/client$/, replacement: resolve(workbenchRepository, "apps/playground/node_modules/react-dom/client.js") },
      { find: /^react-dom$/, replacement: resolve(workbenchRepository, "apps/playground/node_modules/react-dom/index.js") },
      { find: "@doffi/core/internal", replacement: resolve(workbenchRepository, "packages/core/src/internal.ts") },
      { find: "@doffi/core", replacement: resolve(workbenchRepository, "packages/core/src/index.ts") },
      { find: "@doffi/render", replacement: resolve(workbenchRepository, "packages/render/src/index.ts") },
    ] }, build: { target: "es2019", minify: false, outDir: resolve(directory, "dist"), lib: { entry, formats: ["es"], fileName: () => "runtime.js" } } });
    const script = await readFile(resolve(directory, "dist/runtime.js"));
    server.on("request", (request, response) => {
      void (async () => {
        const path = (request.url ?? "/").split("?")[0]!;
        if (path === "/runtime.js") { response.setHeader("Content-Type", "text/javascript"); response.end(script); return; }
        // Playground imports emit a separate, hashed codec Worker alongside the host module.
        if (/^\/(?:assets\/)?(?:docx|pptx)-codec-worker-[\w-]+\.js$/.test(path)) {
          response.setHeader("Content-Type", "text/javascript");
          response.end(await readFile(resolve(directory, "dist", path.slice(1))));
          return;
        }
        if (path === "/workbook-worker.js") { response.setHeader("Content-Type", "text/javascript"); response.end(await readFile(resolve(workbenchRepository, "packages/core/dist/workbook/columnar/workbook-worker.js"))); return; }
        if (/^\/fonts\/[\w.-]+\.(woff2?|ttf|otf)$/.test(path)) { response.setHeader("Content-Type", "font/" + extname(path).slice(1)); response.end(await readFile(resolve(workbenchRepository, "apps/playground/src/assets/word-fonts", path.slice(7)))); return; }
        response.setHeader("Content-Type", "text/html; charset=utf-8"); response.end('<!doctype html><meta charset="utf-8"><body style="margin:0"><div id="host" style="width:100%;height:100vh"></div><script type="module" src="/runtime.js"></script>');
      })().catch(error => { response.statusCode = 500; response.end(String(error)); });
    });
    const hostname = options.hostname === "doffi.lan" ? process.env.DOFFI_LAN_HOST?.trim() || "doffi.lan" : "127.0.0.1";
    await new Promise<void>((yes, no) => { server.once("error", no); server.listen(0, hostname === "doffi.lan" ? "127.0.0.1" : hostname, yes); });
    const address = server.address(); if (!address || typeof address === "string") throw new Error("Browser harness has no HTTP address.");
    const executablePath = resolveLocalBrowserExecutable(); browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}), args: ["--host-resolver-rules=MAP doffi.lan 127.0.0.1", "--no-proxy-server"] });
    const page = await browser.newPage({ viewport: options.viewport ?? { width: 1280, height: 900 } }), errors: string[] = [], url = "http://" + hostname + ":" + address.port;
    page.on("pageerror", error => errors.push(error.message)); await page.goto(url);
    return { page, browser, errors, url, close: cleanup };
  } catch (error) { await cleanup(); throw error; }
}

/** Inject this module source into a browser entry to adapt imperative SDK tests. */
export const reactWorkbenchTestHelpers: string = `
import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
function mountReactWorkbench(container, Component, initialProps) {
  const root = createRoot(container); let props = initialProps, handle;
  const render = () => flushSync(() => root.render(createElement(Component, { ...props, onWorkbenchChange: value => { handle = value; props.onWorkbenchChange?.(value); } })));
  render();
  return { get handle() { return handle; }, update(partialProps) { props = { ...props, ...partialProps }; render(); }, async dispose() { await handle?.dispose(); flushSync(() => root.unmount()); }, unmount() { flushSync(() => root.unmount()); } };
}
function setReactControlValue(element, value) {
  const view = element.ownerDocument.defaultView, prototype = element.tagName === "SELECT" ? view.HTMLSelectElement.prototype : element.tagName === "TEXTAREA" ? view.HTMLTextAreaElement.prototype : view.HTMLInputElement.prototype;
  Object.getOwnPropertyDescriptor(prototype, "value").set.call(element, value);
  element.dispatchEvent(new view.Event("input", { bubbles: true })); element.dispatchEvent(new view.Event("change", { bubbles: true }));
}
`;
