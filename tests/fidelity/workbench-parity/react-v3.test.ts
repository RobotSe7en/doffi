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
    await build({ configFile: false, logLevel: "silent", oxc: { jsx: { development: false } }, define: { "process.env.NODE_ENV": JSON.stringify("production") }, resolve: { alias: [
      { find: /^react$/, replacement: resolve(repository, "apps/playground/node_modules/react/index.js") },
      { find: /^react\/jsx-runtime$/, replacement: resolve(repository, "apps/playground/node_modules/react/jsx-runtime.js") },
      { find: /^react\/jsx-dev-runtime$/, replacement: resolve(repository, "apps/playground/node_modules/react/jsx-dev-runtime.js") },
      { find: "@doffi/core/internal", replacement: resolve(repository, "packages/core/src/internal.ts") },
      { find: "@doffi/core", replacement: resolve(repository, "packages/core/src/index.ts") },
      { find: "@doffi/render", replacement: resolve(repository, "packages/render/src/index.ts") },
      { find: /^react-dom\/client$/, replacement: resolve(repository, "apps/playground/node_modules/react-dom/client.js") },
      { find: /^react-dom$/, replacement: resolve(repository, "apps/playground/node_modules/react-dom/index.js") },
    ] }, plugins: [{ name: "mounted-editor-lifecycle", enforce: "pre", resolveId(source, importer) {
      if (importer === wrapper && /^\.\/editors\/(word|workbook|presentation)\/index\.js$/.test(source)) return "\0react-v3-editor:" + source;
      return null;
    }, load(id) {
      if (!id.startsWith("\0react-v3-editor:")) return null;
      const kind = /\/editors\/(word|workbook|presentation)\//.exec(id)![1]!, name = kind[0]!.toUpperCase() + kind.slice(1);
      return `export function mount${name}Editor(container, sessionOrOptions, options) {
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
  const components = await import("../../../packages/editor/src/react.js");
  expect(typeof window).toBe("undefined"); expect(typeof document).toBe("undefined");
  for (const Component of [components.WordWorkbench, components.WorkbookWorkbench, components.PresentationWorkbench]) {
    const html = renderToString(createElement(Component, { session: {}, title: "SSR", className: "ssr-workbench" }));
    expect(html).toMatch(/<section[^>]*class="doffi-wb-root ssr-workbench"/);
  }
});

const realWorkbenchEntry: string = `
import * as sdk from ${JSON.stringify(resolve(repository,"packages/core/src/index.ts"))}; import * as source from ${JSON.stringify(resolve(repository,"packages/core/src/internal.ts"))}; const core = { ...sdk, ...source };
import * as components from ${JSON.stringify(resolve(repository,"packages/editor/src/react.ts"))};
import {initializeBlankWorkbook} from ${JSON.stringify(resolve(repository,"apps/playground/src/workbook/blank-xlsx.ts"))};
import {createElement,Component,StrictMode} from "react";
import {createRoot} from "react-dom/client";
import {flushSync} from "react-dom";
async function createSession(kind,suffix="") {
 const documentId="react-"+kind+suffix;let store,session;
 if(kind==="workbook"){store=new core.InMemoryWorkbookChunkStore({formatVersion:2,documentId,kind,outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await initializeBlankWorkbook(store,documentId);session=core.createWorkbookKernelSession({store,actorId:"react",clientOptions:{inlineFallback:true}});}
 else {const source=kind==="document"?core.createWordDocumentSource({documentId}):core.createPresentationSource({documentId}),plan=core[kind==="document"?"createWordChunkPlan":"createPresentationChunkPlan"](core.openDocument(source,{kind}));store=new core.InMemoryChunkStore(plan.manifest);await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);for(const snapshot of plan.snapshots)await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),Math.max(0,...snapshot.operations.map(op=>op.clock)));session=core[kind==="document"?"createWordKernelSession":"createPresentationKernelSession"]({store,actorId:"react",clientOptions:{inlineFallback:true}});}
 await session.open();return session;
}
function setValue(element,value){const view=element.ownerDocument.defaultView,prototype=element.tagName==="TEXTAREA"?view.HTMLTextAreaElement.prototype:view.HTMLInputElement.prototype;Object.getOwnPropertyDescriptor(prototype,"value").set.call(element,value);element.dispatchEvent(new view.Event("input",{bubbles:true}));element.dispatchEvent(new view.Event("change",{bubbles:true}));}
window.workbenchReact={core,components,createSession,createElement,Component,StrictMode,createRoot,flushSync,setValue};`;

it("updates native React workbenches without rebuilding canvases and keeps props silent during IME and pending work", async () => {
  const { createWorkbenchV3Browser } = await import("../shared/workbench-v3-harness.js");
  const h = await createWorkbenchV3Browser({ entry: realWorkbenchEntry });
  try {
    const results = await h.page.evaluate(async () => {
      const { components, createSession, createElement, createRoot, flushSync, setValue } = (window as unknown as Record<string, any>).workbenchReact, results = [], tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30));
      for (const [name, kind] of [["Word", "document"], ["Workbook", "workbook"], ["Presentation", "presentation"]] as const) {
        const session = await createSession(kind), host = document.getElementById("host")!; host.style.height = "900px";
        if (kind === "document") await session.insertText("paragraph-1", 0, "React seed"); else if (kind === "workbook") await session.setCell(session.getStyles().workbook.sheets[0].sheetId, 0, 0, { value: "React seed" }); else await session.insertTextBox(session.getSlides()[0].chunkId, "React seed", { x: 20, y: 20, width: 180, height: 60 });
        const initial: unknown[] = [], latest: unknown[] = [], failures: string[] = []; let mounted: any, oldExports = 0, newExports = 0, notifications = 0;
        const root = createRoot(host), Component = components[name + "Workbench"], extra = createElement("input", { "data-host-extra": "preserved", "aria-label": "Host extra" });
        const props = { session, mode: "readonly", title: "Initial", onModeChange() { notifications++; }, onWorkbenchChange(value: any) { initial.push(value); if (value) mounted = value; }, hostActions: { headerExtras: extra, onExportNative() { oldExports++; } }, onError(error: unknown) { failures.push(String(error)); } };
        flushSync(() => root.render(createElement(Component, props))); await tick(); await mounted.ready; await tick();
        const editor = mounted.editor, surface = kind === "document" ? editor.canvas.element : kind === "workbook" ? editor.surface.element : editor.stage.element, paper = kind === "document" ? editor.canvas.stage.querySelector(".word-v3-page") : kind === "workbook" ? editor.surface.element.querySelector("canvas") : editor.stage.slide;
        const current = { ...props, mode: "edit", title: "Updated", className: "updated", hostActions: { headerExtras: extra, onExportNative() { newExports++; } }, onWorkbenchChange(value: unknown) { latest.push(value); } };
        flushSync(() => root.render(createElement(Component, current))); await tick(); await (editor.idle?.() ?? editor.settled()); const controlledSilent = notifications === 0;
        if (kind === "document") { const chunkId = session.loadedChunkIds.find((id: string) => session.getChunk(id)?.nodes.has("paragraph-1")); editor.selection.set({ chunkId, nodeId: "paragraph-1", offset: 0 }); editor.canvas.stage.focus(); editor.input.restore(); editor.changedSelection(); }
        else if (kind === "presentation") { const slide = session.getSlide(session.getSlides()[0].chunkId); editor.select(slide.objects.map((object: any) => object.nodeId)); }
        await tick();
        const identity = mounted.editor === editor && surface === (kind === "document" ? editor.canvas.element : kind === "workbook" ? editor.surface.element : editor.stage.element) && paper === (kind === "document" ? editor.canvas.stage.querySelector(".word-v3-page") : kind === "workbook" ? editor.surface.element.querySelector("canvas") : editor.stage.slide);
        const fontProps = { ...current, fonts: [{ family: "Authorized Host Font", aliases: ["Host Alias"], load: async () => new ArrayBuffer(0) }], missingFonts: ["Authorized Host Font"] };
        flushSync(() => root.render(createElement(Component, fontProps))); await tick();
        const readFont = async (): Promise<boolean> => { const input = mounted.element.querySelector('[role="combobox"][aria-label="字体"]'), toggle = input.parentElement.querySelector('button'); flushSync(() => toggle.click()); await tick(); const found = !!mounted.element.querySelector('[aria-label="Authorized Host Font（字体缺失）"]'); flushSync(() => input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }))); return found; };
        const fontUpdate = await readFont(), fontIdentity = mounted.editor === editor;
        flushSync(() => root.render(createElement(Component, current))); await tick(); const fontsReset = !(await readFont());
        flushSync(()=>mounted.element.querySelector('[aria-label="文件菜单"]').click());
        const extras = mounted.element.querySelector(".wb-header-extras"), extraNode = extras.firstElementChild, mutations: MutationRecord[] = [], observer = new MutationObserver(records => mutations.push(...records)); observer.observe(extras, { childList: true, subtree: true });
        let modeCalls = 0, composingUpdate = true, modeRace = true; const originalMode = editor.setMode.bind(editor); editor.setMode = (...args: any[]) => { modeCalls++; return originalMode(...args); };
        if (kind !== "document") {
          if(kind === "presentation")await mounted.executeCommand("notes");
          const input = mounted.element.querySelector(kind === "workbook" ? '[aria-label="公式栏"]' : '[aria-label="演讲者备注"]'); input.focus(); input.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
          flushSync(() => root.render(createElement(Component, { ...current, title: "Composing", busy: true }))); await tick(); composingUpdate = modeCalls === 0 && failures.length === 0;
          input.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true })); input.blur(); await mounted.settled(); flushSync(() => root.render(createElement(Component, current))); await tick();
          let release: () => void = () => {}; const gate = new Promise<void>(yes => { release = yes; }), owner = kind === "workbook" ? editor : session, key = kind === "workbook" ? "settled" : "setNotes", original = owner[key].bind(owner);
          owner[key] = async (...args: any[]) => { await gate; return original(...args); }; if (kind === "presentation") { setValue(input, "pending notes"); await tick(); }
          modeCalls = 0; const pending = mounted.setMode("readonly"); flushSync(() => root.render(createElement(Component, { ...current, title: "Pending", busy: true }))); release(); await pending; owner[key] = original; await tick();
          modeRace = editor.getState().mode === "readonly" && modeCalls === 1 && failures.length === 0; flushSync(() => root.render(createElement(Component, current))); await mounted.setMode("edit"); await tick(); modeCalls = 0;
          let finish: () => void = () => {}, enter: () => void = () => {}; const waiting = new Promise<void>(yes => { finish = yes; }), entered = new Promise<void>(yes => { enter = yes; }), commandProps = { ...current, hostActions: { ...current.hostActions, onExportNative: () => { enter(); return waiting; } } };
          flushSync(() => root.render(createElement(Component, commandProps))); const command = mounted.executeCommand("export-native"); await entered; flushSync(() => root.render(createElement(Component, { ...commandProps, title: "Command", busy: true }))); finish(); await command; await tick(); modeRace &&= modeCalls === 0 && failures.length === 0;
          flushSync(() => root.render(createElement(Component, current))); await tick();
        }
        observer.disconnect(); const stableExtras = extras.firstElementChild === extraNode && mutations.length === 0;
        const commandIds = mounted.commands().map((command: any) => command.id), commands = ["new", "open", "undo", "redo", "export-native", kind === "workbook" ? "format-cells" : "font-dialog"].every(id => commandIds.includes(id)) && new Set(commandIds).size === commandIds.length;
        await mounted.executeCommand("export-native"); await mounted.executeCommand("undo"); await mounted.executeCommand("redo");
        const title = mounted.element.querySelector("h1").textContent, mode = editor.getState().mode, classes = mounted.element.classList.contains("updated"); flushSync(() => root.unmount()); await tick(); const externalAlive = !!session.getStyles(); await session.dispose();
        results.push({ name, controlledSilent, identity, fontUpdate, fontsReset, fontIdentity, composingUpdate, modeRace, stableExtras, commands, title, mode, classes, oldExports, newExports, initial: initial.length, latest: latest.length, cleared: latest[0] === undefined, externalAlive, empty: !host.childNodes.length, failures });
      } return results;
    });
    expect(results).toHaveLength(3); for (const result of results) expect(result).toMatchObject({ controlledSilent: true, identity: true, fontUpdate: true, fontsReset: true, fontIdentity: true, composingUpdate: true, modeRace: true, stableExtras: true, commands: true, title: "Updated", mode: "edit", classes: true, oldExports: 0, newExports: 1, initial: 1, latest: 1, cleared: true, externalAlive: true, empty: true, failures: [] }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("resets omitted busy props, ignores retired-session ready failures, releases throwing callbacks and survives StrictMode double effects", async () => {
  const { createWorkbenchV3Browser } = await import("../shared/workbench-v3-harness.js");
  const h = await createWorkbenchV3Browser({ reactMode: "development", plugins: [{ name: "editor-lifetime-observer", enforce: "pre", resolveId(source, importer) {
    if (importer?.includes("/react-workbench/") && /\/editors\/(word|workbook|presentation)\/(editor|index)\.js$/.test(source)) return "\0workbench-editor-lifetime:" + /\/editors\/(word|workbook|presentation)\//.exec(source)![1]; return null;
  }, load(id) {
    if (!id.startsWith("\0workbench-editor-lifetime:")) return null;
    const kind = id.split(":").pop()!, name = kind[0]!.toUpperCase() + kind.slice(1), actual = JSON.stringify(resolve(repository, "packages/editor/src/editors/" + kind + "/editor.ts"));
    return `export * from ${actual};import {mount${name}Editor as nativeMount} from ${actual};export function mount${name}Editor(...args){const editor=nativeMount(...args),nativeReady=editor.ready,nativeDispose=editor.dispose.bind(editor);let resolve,reject;const ready=new Promise((a,b)=>{resolve=a;reject=b});const record={editor,nativeReady,resolve:()=>nativeReady.then(resolve,reject),reject,disposed:0};nativeReady.catch(()=>{});Object.defineProperty(editor,"ready",{configurable:true,value:ready});editor.dispose=(...values)=>{record.disposed++;return nativeDispose(...values)};(window.editorLifetimes??=[]).push(record);return editor;}`;
  } }], entry: realWorkbenchEntry });
  try {
    const results = await h.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, { components, createSession, createElement, Component, StrictMode, createRoot, flushSync } = w.workbenchReact, tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30)), results = [];
      for (const [name, kind] of [["WordWorkbench", "document"], ["WorkbookWorkbench", "workbook"], ["PresentationWorkbench", "presentation"]] as const) {
        const sessions = [await createSession(kind, "old"), await createSession(kind, "active")], host = document.getElementById("host")!, root = createRoot(host), failures: string[] = [];
        const error = (reason: Error): void => { failures.push(reason.message); };
        flushSync(() => root.render(createElement(components[name], { session: sessions[0], busy: true, onError: error }))); const old = w.editorLifetimes[w.editorLifetimes.length - 1];
        flushSync(() => root.render(createElement(components[name], { session: sessions[1], busy: true, onError: error }))); const active = w.editorLifetimes[w.editorLifetimes.length - 1], count = w.editorLifetimes.length;
        old.reject(new Error("old ready")); await active.resolve(); await tick(); flushSync(() => root.render(createElement(components[name], { session: sessions[1], onError: error }))); await tick();
        const busyReset = !(host.querySelector('header button[aria-label="文件菜单"]') as HTMLButtonElement).disabled, stable = w.editorLifetimes.length === count; flushSync(() => root.unmount()); await tick();
        const thrown: { callback: string; caught: string[]; released: boolean }[] = [];
        for (const callback of ["onWorkbenchChange", "onEditorChange"]) {
          const caught: string[] = []; class Boundary extends Component { state = { failed: false }; static getDerivedStateFromError(): { failed: boolean } { return { failed: true }; } componentDidCatch(reason: Error): void { caught.push(reason.message); } render(): unknown { return this.state.failed ? null : this.props.children; } }
          const broken = createRoot(host), before = w.editorLifetimes.length; flushSync(() => broken.render(createElement(Boundary, null, createElement(components[name], { session: sessions[1], [callback]() { throw new Error("host callback " + callback); } })))); await tick();
          const records = w.editorLifetimes.slice(before); for (const record of records) record.resolve(); const released = records.length > 0 && records.every((record: any) => record.disposed === 1); flushSync(() => broken.unmount()); thrown.push({ callback, caught, released });
        }
        let handle: any; const strict = createRoot(host), before = w.editorLifetimes.length; flushSync(() => strict.render(createElement(StrictMode, null, createElement(components[name], { session: sessions[1], onError: error, onWorkbenchChange(value: unknown) { if (value) handle = value; } }))));
        const records = w.editorLifetimes.slice(before); await Promise.all(records.map((record: any) => record.resolve())); await handle.ready; await tick(); const doubled = records.length === 2 && records[0].disposed === 1 && records[1].disposed === 0; flushSync(() => strict.unmount()); await tick();
        const strictReleased = records.every((record: any) => record.disposed === 1), alive = sessions.every(session => !!session.getStyles()); await Promise.all(sessions.map(session => session.dispose()));
        results.push({ name, busyReset, stable, oldDisposed: old.disposed, activeDisposed: active.disposed, failures, thrown, doubled, strictReleased, alive, empty: host.childNodes.length === 0 });
      } return results;
    });
    expect(results).toHaveLength(3); for (const result of results) { expect(result).toMatchObject({ busyReset: true, stable: true, oldDisposed: 1, activeDisposed: 1, failures: [], doubled: true, strictReleased: true, alive: true, empty: true }); expect(result.thrown).toEqual([{ callback: "onWorkbenchChange", caught: ["host callback onWorkbenchChange"], released: true }, { callback: "onEditorChange", caught: ["host callback onEditorChange"], released: true }]); } expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
