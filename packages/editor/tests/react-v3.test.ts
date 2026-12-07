import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { createServer } from "node:http";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "@playwright/test";
import { build } from "vite";
import { expect, it } from "vitest";

const repository = fileURLToPath(new URL("../../../", import.meta.url));
it("exports three v3 React wrappers that mount, use current callbacks and dispose on unmount", async () => {
  const cache = resolve(repository, ".cache"); await mkdir(cache, { recursive: true });
  const directory = await mkdtemp(resolve(cache, "react-v3-"));
  let browser: Awaited<ReturnType<typeof chromium.launch>> | undefined;
  const server = createServer();
  try {
    const entry = resolve(directory, "entry.ts"), wrapper = resolve(repository, "packages/editor/src/react.ts");
    await writeFile(entry, `import * as components from ${JSON.stringify(wrapper)};
import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { flushSync } from "react-dom";
window.reactV3 = { components, createElement, createRoot, flushSync };`);
    await build({ configFile: false, logLevel: "silent", define: { "process.env.NODE_ENV": JSON.stringify("production") }, resolve: { alias: [
      { find: /^react$/, replacement: resolve(repository, "apps/playground/node_modules/react/index.js") },
      { find: /^react-dom\/client$/, replacement: resolve(repository, "apps/playground/node_modules/react-dom/client.js") },
      { find: /^react-dom$/, replacement: resolve(repository, "apps/playground/node_modules/react-dom/index.js") },
    ] }, plugins: [{ name: "mounted-editor-lifecycle", enforce: "pre", resolveId(source, importer) {
      if (importer === wrapper && /^\.\/(word|workbook|presentation)-v3\/index\.js$/.test(source)) return "\0react-v3-editor:" + source;
      return null;
    }, load(id) {
      if (!id.startsWith("\0react-v3-editor:")) return null;
      const kind = /\/(word|workbook|presentation)-v3\//.exec(id)![1]!, name = kind[0]!.toUpperCase() + kind.slice(1);
      return `export function mount${name}V3Editor(container, sessionOrOptions, options) {
        const marker = document.createElement("span"); marker.textContent = ${JSON.stringify(kind)}; container.append(marker);
        const editor = { container, options: options ?? sessionOrOptions, ready: Promise.resolve(), disposed: 0,
          dispose() { this.disposed++; marker.remove(); return Promise.resolve(); } };
        (window.reactV3Mounted ??= []).push(editor); return editor;
      }`;
    } }], build: { target: "es2019", outDir: resolve(directory, "dist"), lib: { entry, formats: ["iife"], name: "ReactV3Test", fileName: () => "test.js" } } });
    const script = await readFile(resolve(directory, "dist/test.js"));
    server.on("request", (request, response) => {
      response.setHeader("Content-Type", request.url === "/test.js" ? "text/javascript" : "text/html");
      response.end(request.url === "/test.js" ? script : '<!doctype html><div id="host"></div><script src="/test.js"></script>');
    });
    await new Promise<void>((yes, no) => { server.once("error", no); server.listen(0, "127.0.0.1", yes); });
    const executablePath = resolveLocalBrowserExecutable();
    browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
    const page = await browser.newPage(); const errors: string[] = []; page.on("pageerror", error => errors.push(error.message));
    const address = server.address(); if (!address || typeof address === "string") throw new Error("Missing test address.");
    await page.goto("http://127.0.0.1:" + address.port);
    expect(errors).toEqual([]);
    const results = await page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { components, createElement, createRoot, flushSync } = w.reactV3;
      const results = [];
      for (const name of ["WordEditor", "WorkbookEditor", "PresentationEditor"]) {
        const host = document.getElementById("host")!, root = createRoot(host), first: unknown[] = [], latest: unknown[] = [], errors: unknown[] = [];
        const session = {}, Component = components[name];
        flushSync(() => root.render(createElement(Component, { session, className: name, onEditorChange: (value: unknown) => first.push(value) })));
        await new Promise<void>(resolve => setTimeout(resolve, 0));
        const editor = w.reactV3Mounted[w.reactV3Mounted.length - 1], mountCount = w.reactV3Mounted.length;
        const mounted = editor.container instanceof HTMLDivElement && editor.container.className === name && first[0] === editor && host.textContent !== "";
        flushSync(() => root.render(createElement(Component, { session, className: name, onEditorChange: (value: unknown) => latest.push(value), onError: (error: unknown) => errors.push(error) })));
        editor.options.onError("latest"); flushSync(() => root.unmount()); await Promise.resolve();
        results.push({ name, mounted, stable: w.reactV3Mounted.length === mountCount, disposed: editor.disposed, empty: !host.childNodes.length, initialCalls: first.length, latestCalls: latest.length, cleared: latest[0] === undefined, errors });
      }
      return results;
    });
    expect(results.map(result => result.name)).toEqual(["WordEditor", "WorkbookEditor", "PresentationEditor"]);
    for (const result of results) expect(result).toMatchObject({ mounted: true, stable: true, disposed: 1, empty: true, initialCalls: 1, latestCalls: 1, cleared: true, errors: ["latest"] });
    expect(errors).toEqual([]);
  } finally { await browser?.close(); if (server.listening) await new Promise<void>(resolve => server.close(() => resolve())); await rm(directory, { recursive: true, force: true }); }
}, 120_000);
