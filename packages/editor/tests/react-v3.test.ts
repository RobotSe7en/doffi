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
      response.setHeader("Content-Type", request.url === "/test.js" ? "text/javascript; charset=utf-8" : "text/html; charset=utf-8");
      response.end(request.url === "/test.js" ? script : '<!doctype html><meta charset="utf-8"><div id="host"></div><script src="/test.js"></script>');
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

it("renders all workbench wrappers on Node without DOM globals", async () => {
  const { createRequire } = await import("node:module"), require = createRequire(resolve(repository, "apps/playground/package.json"));
  const { createElement } = require("react"), { renderToString } = require("react-dom/server");
  const components = await import("../src/react-v3/workbenches.js");
  expect(typeof window).toBe("undefined"); expect(typeof document).toBe("undefined");
  for (const Component of [components.WordWorkbench, components.WorkbookWorkbench, components.PresentationWorkbench]) {
    const html = renderToString(createElement(Component, { session: {}, title: "SSR", className: "ssr-workbench" }));
    expect(html).toContain('<div class="ssr-workbench"');
  }
});

it("updates three real React workbenches without remounting and shares Plain JS commands and session ownership", async () => {
  const { createWorkbenchV3Browser } = await import("./workbench-v3-harness.js");
  const harness = await createWorkbenchV3Browser({ entry: `
import * as core from ${JSON.stringify(resolve(repository, "packages/core/src/index.ts"))};
import * as plain from ${JSON.stringify(resolve(repository, "packages/editor/src/workbench-v3/index.ts"))};
import * as components from ${JSON.stringify(resolve(repository, "packages/editor/src/react-v3/workbenches.ts"))};
import { initializeBlankWorkbook } from ${JSON.stringify(resolve(repository, "apps/playground/src/workbook/blank-xlsx.ts"))};
import { createElement } from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react/index.js"))};
import { createRoot } from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react-dom/client.js"))};
import { flushSync } from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react-dom/index.js"))};
window.workbenchReact = { core, plain, components, initializeBlankWorkbook, createElement, createRoot, flushSync };` });
  try {
    expect(harness.errors).toEqual([]);
    const result = await harness.page.evaluate(async () => {
      const { core, plain, components, initializeBlankWorkbook, createElement, createRoot, flushSync } = (window as unknown as Record<string, any>).workbenchReact, results = [];
      for (const [name, kind] of [["Word", "document"], ["Workbook", "workbook"], ["Presentation", "presentation"]]) {
        const documentId = "react-" + kind;
        let store: any, session: any;
        if (kind === "workbook") { store = new core.InMemoryWorkbookChunkStore({ formatVersion: 2, documentId, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await initializeBlankWorkbook(store, documentId); session = core.createWorkbookKernelSession({ store, actorId: "react", clientOptions: { inlineFallback: true } }); }
        else {
          const source = kind === "document" ? core.createWordDocument({ documentId }) : core.createPresentation({ documentId }), plan = core[kind === "document" ? "createWordChunkPlan" : "createPresentationChunkPlan"](core.openDocument(source, { kind }));
          store = new core.InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, core.encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map((op: any) => op.clock)));
          session = core[kind === "document" ? "createWordKernelSession" : "createPresentationKernelSession"]({ store, actorId: "react", clientOptions: { inlineFallback: true } });
        }
        await session.open();
        if (kind === "document") await session.insertText("paragraph-1", 0, "React seed");
        else if (kind === "workbook") await session.setCell(session.getStyles().workbook.sheets[0].sheetId, 0, 0, { value: "React seed" });
        else await session.insertTextBox(session.getSlides()[0].chunkId, "React seed", { x: 20, y: 20, width: 180, height: 60 });
        const host = document.getElementById("host")!, nativeHost = document.createElement("div"), reactHost = document.createElement("div"); host.replaceChildren(nativeHost, reactHost); nativeHost.style.cssText = reactHost.style.cssText = "width:100%;height:700px";
        const nativeOptions = { mode: "readonly", hostActions: { onExportNative() {} } }, native = kind === "document" ? plain.mountWordV3Workbench(nativeHost, { ...nativeOptions, session }) : plain["mount" + name + "V3Workbench"](nativeHost, session, nativeOptions);
        await native.ready;
        const initial: unknown[] = [], latest: unknown[] = [], failures: string[] = []; let mounted: any, oldExports = 0, newExports = 0, controlledModeNotifications = 0;
        const root = createRoot(reactHost), Component = components[name + "Workbench"];
        const extra = document.createElement("input"), props = { onModeChange() { controlledModeNotifications++; }, session, mode: "readonly", title: "Initial", onWorkbenchChange(value: any) { initial.push(value); if (value) mounted = value; }, hostActions: { headerExtras: extra, onExportNative() { oldExports++; } }, onError(error: unknown) { failures.push(String(error)); } };
        flushSync(() => root.render(createElement(Component, props))); await new Promise<void>(yes => setTimeout(yes, 0)); await mounted.ready;
        const editor = mounted.editor, surface = kind === "document" ? editor.canvas.element : kind === "workbook" ? editor.surface.element : editor.stage.element, paper = kind === "document" ? editor.canvas.stage.querySelector(".word-v3-page") : kind === "workbook" ? editor.surface.element.querySelector("canvas") : editor.stage.slide;
        const currentProps = { ...props, mode: "edit", title: "Updated", className: "updated", hostActions: { headerExtras: extra, onExportNative() { newExports++; } }, onWorkbenchChange(value: unknown) { latest.push(value); } };
        flushSync(() => root.render(createElement(Component, currentProps)));
        await new Promise<void>(yes => setTimeout(yes, 50)); await native.setMode("edit");
        const controlledSilent = controlledModeNotifications === 0;
        const identity = mounted.editor === editor && surface === (kind === "document" ? editor.canvas.element : kind === "workbook" ? editor.surface.element : editor.stage.element) && paper === (kind === "document" ? editor.canvas.stage.querySelector(".word-v3-page") : kind === "workbook" ? editor.surface.element.querySelector("canvas") : editor.stage.slide);
        let modeRace = true, composingUpdate = true, modeEchoes = 0;
        const originalUpdate = mounted.update.bind(mounted), updates: any[] = []; mounted.update = (update: any) => { updates.push(update); originalUpdate(update); };
        const hostFonts = [{ family: "Authorized Host Font", aliases: ["Host Alias"], load: async () => new ArrayBuffer(0) }], missingFonts = ["Unavailable Source Font"];
        flushSync(() => root.render(createElement(Component, { ...currentProps, fonts: hostFonts, missingFonts })));
        await new Promise<void>(yes => setTimeout(yes, 0));
        const fontUpdate = updates.some(update => update.fonts === hostFonts && update.missingFonts === missingFonts);
        const fontIdentity = mounted.editor === editor && surface === (kind === "document" ? editor.canvas.element : kind === "workbook" ? editor.surface.element : editor.stage.element);
        flushSync(() => root.render(createElement(Component, currentProps)));
        await new Promise<void>(yes => setTimeout(yes, 0));
        const fontsReset = updates.some(update => update.fonts?.length === 0 && update.missingFonts?.length === 0);
        const extras = mounted.element.querySelector(".wb-header-extras"), extraChanges: MutationRecord[] = [], observer = new MutationObserver(records => extraChanges.push(...records)); observer.observe(extras, { childList: true, subtree: true });
        if (kind !== "document") {
          const input = mounted.element.querySelector(kind === "workbook" ? '[aria-label="公式栏"]' : '[aria-label="演讲者备注"]'); input.focus(); input.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
          flushSync(() => root.render(createElement(Component, { ...currentProps, title: "Composing", busy: true, onModeChange() { modeEchoes++; } })));
          composingUpdate = failures.length === 0 && updates.every(update => !("mode" in update));
          input.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); input.blur(); await mounted.settled();
          flushSync(() => root.render(createElement(Component, currentProps)));
          let release: () => void = () => {}; const gate = new Promise<void>(yes => { release = yes; });
          const owner = kind === "workbook" ? editor : session, key = kind === "workbook" ? "settled" : "setNotes", original = owner[key].bind(owner);
          owner[key] = async (...args: any[]) => { await gate; return original(...args); };
          if (kind === "presentation") { input.value = "pending notes"; input.dispatchEvent(new Event("input", { bubbles: true })); }
          const pending = mounted.setMode("readonly");
          flushSync(() => root.render(createElement(Component, { ...currentProps, title: "Pending", busy: true })));
          release(); await pending; owner[key] = original;
          modeRace = editor.getState().mode === "readonly" && updates.every(update => !("mode" in update)) && failures.length === 0;
          flushSync(() => root.render(createElement(Component, currentProps))); await mounted.setMode("edit");
          let finish: () => void = () => {}, enter: () => void = () => {}; const waiting = new Promise<void>(yes => { finish = yes; }), entered = new Promise<void>(yes => { enter = yes; });
          const commandProps = { ...currentProps, hostActions: { ...currentProps.hostActions, onExportNative: () => { enter(); return waiting; } } };
          flushSync(() => root.render(createElement(Component, commandProps))); const command = mounted.executeCommand("export-native"); await entered;
          flushSync(() => root.render(createElement(Component, { ...commandProps, title: "Command", busy: true }))); finish(); await command;
          modeRace &&= updates.every(update => !("mode" in update)) && failures.length === 0;
          flushSync(() => root.render(createElement(Component, currentProps)));
        }
        await Promise.resolve(); observer.disconnect(); const stableExtras = extras.firstElementChild === extra && extraChanges.length === 0;
        const commandIds = mounted.commands().map((command: any) => command.id), sameCommands = JSON.stringify(commandIds) === JSON.stringify(native.commands().map((command: any) => command.id));
        await mounted.executeCommand("export-native"); await mounted.executeCommand("undo"); await (native.editor.idle?.() ?? native.editor.settled()); await native.executeCommand("redo");
        const title = mounted.element.querySelector("h1").textContent, mode = editor.getState().mode, classes = reactHost.firstElementChild!.classList.contains("updated") && !mounted.element.classList.contains("updated");
        flushSync(() => root.unmount()); await new Promise<void>(yes => setTimeout(yes, 20));
        const externalAlive = !!session.getStyles(); await native.dispose(); await session.dispose();
        results.push({ name, fontUpdate, fontIdentity, fontsReset, controlledSilent, modeRace, composingUpdate, modeEchoes, stableExtras, identity, sameCommands, title, mode, classes, oldExports, newExports, initial: initial.length, latest: latest.length, cleared: latest[0] === undefined, externalAlive, empty: !reactHost.childNodes.length, failures });
      }
      return results;
    });
    expect(result).toHaveLength(3);
    for (const item of result) expect(item).toMatchObject({ fontUpdate: true, fontIdentity: true, fontsReset: true, controlledSilent: true, modeRace: true, composingUpdate: true, modeEchoes: 0, stableExtras: true, identity: true, sameCommands: true, title: "Updated", mode: "edit", classes: true, oldExports: 0, newExports: 1, initial: 1, latest: 1, cleared: true, externalAlive: true, empty: true, failures: [] });
    expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
});

it("resets omitted busy props, ignores old readiness errors and disposes when host mount callbacks throw", async () => {
  const { createWorkbenchV3Browser } = await import("./workbench-v3-harness.js");
  const harness = await createWorkbenchV3Browser({ plugins: [{ name: "controlled-workbench-lifetimes", enforce: "pre",
    resolveId(source, importer) { if (importer?.endsWith("/react-v3/workbenches.ts") && /\/workbench-v3\/(word|workbook|presentation)-workbench\.js$/.test(source)) return "\0workbench-lifetime:" + source; return null; },
    load(id) {
      if (!id.startsWith("\0workbench-lifetime:")) return null;
      const kind = /\/(word|workbook|presentation)-workbench/.exec(id)![1]!, name = kind[0]!.toUpperCase() + kind.slice(1);
      return `export function mount${name}V3Workbench(container,sessionOrOptions,options){const marker=document.createElement('span');container.append(marker);let resolve,reject;const ready=new Promise((a,b)=>{resolve=a;reject=b});const instance={element:marker,editor:{},ready,resolve,reject,disposed:0,options:options??sessionOrOptions,updates:[],update(next){this.updates.push(next);Object.assign(this.options,next)},setAgentRuns(){},dispose(){this.disposed++;marker.remove();return Promise.resolve()}};(window.workbenchLifetimes??=[]).push(instance);return instance}`;
    },
  }], entry: `import * as components from ${JSON.stringify(resolve(repository, "packages/editor/src/react-v3/workbenches.ts"))};
import {createElement,Component} from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react/index.js"))};
import {createRoot} from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react-dom/client.js"))};
import {flushSync} from ${JSON.stringify(resolve(repository, "apps/playground/node_modules/react-dom/index.js"))};
window.workbenchLifecycle={components,createElement,Component,createRoot,flushSync};` });
  try {
    const results = await harness.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { components, createElement, Component, createRoot, flushSync } = w.workbenchLifecycle, results = [];
      for (const name of ["WordWorkbench", "WorkbookWorkbench", "PresentationWorkbench"]) {
        const host = document.createElement("div"); document.body.append(host); const root = createRoot(host), currentErrors: string[] = [], session = {};
        flushSync(() => root.render(createElement(components[name], { session: {}, busy: true, onError() {} }))); const old = w.workbenchLifetimes[w.workbenchLifetimes.length - 1];
        flushSync(() => root.render(createElement(components[name], { session, busy: true, onError(error: Error) { currentErrors.push(error.message); } }))); const active = w.workbenchLifetimes[w.workbenchLifetimes.length - 1];
        const noMountUpdate = active.updates.length === 0; old.reject(new Error("old ready")); active.resolve(); await new Promise<void>(yes => setTimeout(yes, 0));
        flushSync(() => root.render(createElement(components[name], { session, onError(error: Error) { currentErrors.push(error.message); } }))); const busyReset = active.options.busy === false; flushSync(() => root.unmount());
        const caught: string[] = []; class Boundary extends Component { state = { failed: false }; static getDerivedStateFromError(): { failed: boolean } { return { failed: true }; } componentDidCatch(error: Error): void { caught.push(error.message); } render(): unknown { return this.state.failed ? null : this.props.children; } }
        const broken = createRoot(host), before = w.workbenchLifetimes.length; flushSync(() => broken.render(createElement(Boundary, null, createElement(components[name], { session: {}, onWorkbenchChange() { throw new Error("host callback"); } })))); await new Promise<void>(yes => setTimeout(yes, 0));
        const released = w.workbenchLifetimes.slice(before).every((instance: any) => instance.disposed === 1); flushSync(() => broken.unmount()); host.remove();
        results.push({ name, noMountUpdate, busyReset, currentErrors, oldDisposed: old.disposed, activeDisposed: active.disposed, released, caught });
      }
      return results;
    });
    expect(results).toHaveLength(3); for (const result of results) expect(result).toMatchObject({ noMountUpdate: true, busyReset: true, currentErrors: [], oldDisposed: 1, activeDisposed: 1, released: true, caught: ["host callback"] }); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
});
