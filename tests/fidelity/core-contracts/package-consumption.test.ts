import { checkDeclarations } from "../../../scripts/check-boundaries.mjs";
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { chromium } from "@playwright/test";
import { preview } from "vite";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import ts from "typescript";
import { afterAll, beforeAll, expect, test } from "vitest";
import { packPackages } from "../../../scripts/pack.mjs";
import { checkJavaScriptCompatibility, checkCssCompatibility } from "../../../scripts/check-compat.mjs";

const repository = fileURLToPath(new URL("../../../", import.meta.url));
const modules = ["core", "render", "editor", "office", "node"];
const rootManifest = JSON.parse(readFileSync(join(repository, "package.json"), "utf8"));
const pnpm = process.env.npm_execpath;
let temporary: string, consumer: string, reactConsumer: string, store: string;
let dependencies: Record<string, string>;
const archives: string[] = [];

function run(executable: string, args: string[], cwd: string, timeout = 120_000): string {
  const result = spawnSync(executable, args, { cwd, encoding: "utf8", env: { ...process.env, CI: "true" }, timeout, maxBuffer: 16 * 1024 * 1024 });
  if (result.error) throw result.error;
  expect(result.status, result.stdout + result.stderr).toBe(0);
  return result.stdout;
}
function runPnpm(args: string[], cwd: string): string {
  return pnpm ? run(process.execPath, [pnpm, ...args], cwd) : run(process.platform === "win32" ? "pnpm.cmd" : "pnpm", args, cwd);
}
function install(directory: string, extra: Record<string, string> = {}): void {
  mkdirSync(directory, { recursive: true });
  writeFileSync(join(directory, "package.json"), JSON.stringify({ name: "external-consumer", private: true, type: "module", ...(rootManifest.packageManager ? { packageManager: rootManifest.packageManager } : {}), dependencies: { ...dependencies, vite: rootManifest.devDependencies.vite, typescript: rootManifest.devDependencies.typescript, ...extra }, pnpm: { overrides: dependencies } }));
  runPnpm(["install", "--prefer-offline", "--ignore-scripts", "--ignore-workspace", "--no-frozen-lockfile", "--store-dir", store], directory);
}
function files(directory: string): string[] {
  return readdirSync(directory, { withFileTypes: true }).flatMap(entry => entry.isDirectory() ? files(join(directory, entry.name)) : [join(directory, entry.name)]);
}
function checkBrowserOutput(directory: string): void {
  expect(existsSync(join(directory, "dist/index.html"))).toBe(true);
  for (const path of files(join(directory, "dist"))) {
    const source = readFileSync(path, "utf8");
    if (path.endsWith(".css")) expect(checkCssCompatibility(source, path)).toEqual([]);
    if (!path.endsWith(".js")) continue;
    expect(checkJavaScriptCompatibility(source, path)).toEqual([]);
    const ast = ts.createSourceFile(path, source, ts.ScriptTarget.ES2019, true, ts.ScriptKind.JS);
    const newer: string[] = [];
    function visit(node: ts.Node): void {
      if (ts.isPropertyAccessChain(node) || ts.isElementAccessChain(node) || ts.isCallChain(node) || ts.isPrivateIdentifier(node) || ts.isBinaryExpression(node) && node.operatorToken.kind === ts.SyntaxKind.QuestionQuestionToken) newer.push(ts.SyntaxKind[node.kind]);
      ts.forEachChild(node, visit);
    }
    visit(ast); expect(newer).toEqual([]);
  }
}
function buildHost(directory: string, source: string): void {
  writeFileSync(join(directory, "index.html"), '<!doctype html><div id="host"></div><script type="module" src="/entry.js"></script>');
  writeFileSync(join(directory, "entry.js"), source);
  // Resolve Vite inside the independent host, with its own real installation.
  writeFileSync(join(directory, "build.mjs"), 'import { build } from "vite"; await build({configFile:false,logLevel:"error",build:{target:"es2019",minify:false}});');
  run(process.execPath, ["build.mjs"], directory);
  checkBrowserOutput(directory);
}

beforeAll(() => {
  temporary = mkdtempSync(join(tmpdir(), "doffi-consumer-"));
  consumer = join(temporary, "plain host"); reactConsumer = join(temporary, "react host");
  archives.push(...packPackages(join(temporary, "archives")));
  expect(archives).toHaveLength(5);
  dependencies = {};
  for (const name of modules) {
    const manifest = JSON.parse(readFileSync(join(repository, "packages", name, "package.json"), "utf8"));
    const archive = archives.find(path => path.endsWith(`doffi-${name}-${manifest.version}.tgz`));
    expect(archive).toBeDefined(); dependencies[manifest.name] = "file:" + archive;
  }
  store = runPnpm(["store", "path"], repository).trim();
  install(consumer);
  for (const [source, target] of [["docx/08-comments-revisions.docx", "input.docx"], ["pptx/01-rich-text.pptx", "input.pptx"], ["xlsx/01-values-text.xlsx", "input.xlsx"]]) writeFileSync(join(consumer, target!), readFileSync(join(repository, "examples", source!)));
}, 180_000);

afterAll(() => { if (temporary) rmSync(temporary, { recursive: true, force: true }); });

test("all five tarballs carry canonical licenses and exclude retired files and private assets", () => {
  const retired: Record<string, string[]> = {
    core: [...["model", "source", "source-changes", "chunk-index", "chunk-text-cache", "cell-read-cache", "content",
      "metadata", "objects", "charts", "comments", "cell-styles", "rules", "tables", "ranges"].map(file => "dist/workbook/" + file + "."),
      "dist/workbook/columnar/formula-bridge.", "dist/session/", "dist/document-session.", "dist/contracts/interaction.", "dist/document/edit."],
    render: ["dist/internal.", ...["plain-cell-source", "preview-source", "preview-contracts", "read-ahead", "annotation-projection",
      "row-invalidation", "rule-response", "read-transport", "chart-source"].map(file => "dist/workbook/" + file + "."), "dist/preview.", "dist/preview-host.", "dist/pagination.", "dist/print.", "dist/workbook/preview.", "dist/presentation/preview."],
    editor: ["dist/workbench-v3/", "dist/react-v3/", "dist/workbench.", "dist/interaction.", "dist/workbook/", "dist/presentation/", "dist/rich-text/", "dist/react-office/"],
    office: ["dist/xlsx-import.", "dist/xlsx-export.js", "dist/xlsx/read."], node: ["dist/protocol.", "dist/chunked/assembly.", "dist/chunked/workbook-print-visuals."],
  };
  for (const name of modules) {
    const entries = run("tar", ["-tzf", archives.find(path => path.includes(`doffi-${name}-`))!], repository).split("\n").filter(Boolean).map(path => path.replace(/^package\//, ""));
    for (const notice of ["LICENSE", "NOTICE", "COMMERCIAL-LICENSE.md"]) {
      expect(entries).toContain(notice);
      expect(readFileSync(join(consumer, "node_modules/@doffi", name, notice), "utf8")).toBe(readFileSync(join(repository, notice), "utf8"));
    }
    expect(entries.some(path => /(?:^|\/)(?:\.cache|fonts\/local)(?:\/|$)/.test(path))).toBe(false);
    for (const prefix of [...retired[name]!, "dist/word-v3/", "dist/workbook-v3/", "dist/presentation-v3/", "dist/xlsx-v3/", "dist/pptx-v3/", "dist/v3/"]) expect(entries.filter(path => path.startsWith(prefix))).toEqual([]);
    for (const entry of entries) {
      const emitted = /^dist\/(.+)\.(?:js|d\.ts)(?:\.map)?$/.exec(entry);
      const generated = name === "core" ? ["worker/kernel-worker", "workbook/columnar/workbook-worker"] : name === "render" ? ["browser-script", "kernel-worker", "workbook-worker"] : [];
      if (!emitted || generated.includes(emitted[1]!)) continue;
      const base = join(repository, "packages", name, "src", emitted[1]!);
      expect(existsSync(base + ".ts") || existsSync(base + ".tsx"), "Retired output in tarball: " + name + "/" + entry).toBe(true);
    }
    const manifest = JSON.parse(readFileSync(join(consumer, "node_modules/@doffi", name, "package.json"), "utf8"));
    expect(manifest.license).toBe("AGPL-3.0-only");
    for (const version of Object.values(manifest.dependencies ?? {})) expect(version).not.toMatch(/^workspace:/);
  }
});

test("packed public declarations are closed over public contracts", () => {
  expect(checkDeclarations(modules.map(name => join(consumer, "node_modules/@doffi", name)))).toEqual([]);
}, 60_000);

test("packed Node consumer uses public codecs, sessions, schemas, workers and CLI", () => {
  writeFileSync(join(consumer, "node.mjs"), `
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import * as core from "@doffi/core";
import * as office from "@doffi/office";
import * as node from "@doffi/node";
const render = "@doffi/render";
await assert.rejects(import(render + "/internal"), {code:"ERR_PACKAGE_PATH_NOT_EXPORTED"});
assert.equal("renderWorkbookPrint" in await import(render), false);
const historical = {format:"doffi",formatVersion:1,kind:"workbook",documentId:"v1",revision:0,chunks:[],styles:[],assets:[],metadata:"metadata.json",annotations:"annotations.json"};
assert.throws(() => office.writeDocumentZip(new Map([["manifest.json", new TextEncoder().encode(JSON.stringify(historical))]])), {code:"UnsupportedFormat"});
for (const name of ${JSON.stringify(modules.map(name => "@doffi/" + name))}) {
  assert.equal(Object.prototype.toString.call(await import(name)), "[object Module]");
  await assert.rejects(import(name + "/dist/index.js"), {code:"ERR_PACKAGE_PATH_NOT_EXPORTED"});
}
for (const [kind, create] of [["document", core.createWordDocument], ["presentation", core.createPresentation]]) {
  const store = node.emptyChunkPackage(kind, "fresh");
  const manifest = await create(store, {documentId:"fresh"});
  assert.deepEqual(core.decodeChunkManifest(await store.readManifest()), manifest);
  assert.ok(Object.keys(manifest.chunkIndex).length);
  for (const id of Object.keys(manifest.chunkIndex)) assert.ok((await store.readChunk(id)).snapshot.length);
}
const editor = await import("@doffi/editor");
assert.deepEqual(Object.keys(editor).sort(), ["WordEditorController", "WorkbookEditorController", "PresentationEditorController", "mountWordEditor", "mountWorkbookEditor", "mountPresentationEditor"].sort());
for (const key of ["WordSelection","WordCommands","WordFields","WordReview","WordAnnotations","WordFind","FloatingWorkbookEditor"]) assert.equal(key in editor, false);
assert.equal("renderWorkbookPrint" in await import("@doffi/render"), false);
for (const key of ["openDocument","captureContentModel","createWordChunkPlan","createPresentationChunkPlan","createDocumentSession", "createWorkbook", "serializeOwnedManifest"]) assert.equal(key in core, false);
for (const key of ["importDocx", "importDocxWithReport", "exportDocx", "importPptx", "exportPptx", "importXlsx", "exportXlsx"]) assert.equal(key in office, false);
assert.equal("createDocumentConverter" in node, false);
assert.deepEqual([...core.CONTRACT_NAMES].sort(), ["asset-descriptor","document-manifest","document-metadata","anchor","annotation","annotations","document-error"].sort());
for (const name of core.CONTRACT_NAMES) {
  const schema = await import("@doffi/core/schemas/" + name + ".json", {with:{type:"json"}});
  assert.deepEqual(schema.default, core.getContractJsonSchema(name));
}
for (const entry of ["@doffi/core/worker", "@doffi/core/workbook-worker"]) {
  const source = await readFile(new URL(import.meta.resolve(entry)), "utf8");
  assert.ok(source.startsWith("/*! @license")); assert.ok(source.length > 1000);
}
for (const [kind, format, suffix] of [["document","docx","Docx"],["workbook","xlsx","Xlsx"],["presentation","pptx","Pptx"]]) {
  const target = node.emptyChunkPackage(kind, "packed-" + format);
  const bytes = new Uint8Array(await readFile("input." + format));
  await office["import" + suffix + "ToChunkedPackage"](bytes, target, {documentId:"packed-" + format});
  assert.equal(core.decodeChunkManifest(await target.readManifest()).kind, kind);
  const result = await office["exportChunkedPackageTo" + suffix](target);
  assert.ok(result.bytes.length > 0);
  const reopened = node.emptyChunkPackage(kind, "reopened-" + format);
  await node.importOfficeToChunkedPackage(result.bytes, reopened, {documentId:"reopened-" + format});
  assert.equal(core.decodeChunkManifest(await reopened.readManifest()).kind, kind);
  const envelope = await node.writeChunkedPackageEnvelope(reopened);
  assert.equal(core.decodeChunkManifest(await (await node.readChunkedPackageEnvelope(envelope)).readManifest()).kind, kind);
}
const word = node.emptyChunkPackage("document", "packed-edit");
await office.importDocxToChunkedPackage(new Uint8Array(await readFile("input.docx")), word, {documentId:"packed-edit"});
const session = core.createWordKernelSession({actorId:"consumer",store:word,clientOptions:{inlineFallback:true}});
await session.open();
const first = session.getChunk(session.loadedChunkIds[0]).blocks.find(block => block.tagName === "p");
assert.ok(first); const before = first.text;
await session.insertText(first.nodeId, 0, "PACKED");
assert.equal(session.getChunk(session.loadedChunkIds[0]).nodes.get(first.nodeId).text, "PACKED" + before);
await session.undo(); assert.equal(session.getChunk(session.loadedChunkIds[0]).nodes.get(first.nodeId).text, before);
await session.dispose();
`);
  run(process.execPath, ["node.mjs"], consumer);
  const bin = join(consumer, "node_modules/.bin/doffi");
  const help = run(bin, ["--help"], consumer);
  expect(help).toContain("outline|chunk|import|export|compact|render"); expect(help).not.toContain("V1");
  expect(run(bin, [], consumer)).toBe(help);
});

test("independent Vite 8 JavaScript host builds core/render/editor without React", () => {
  expect(existsSync(join(consumer, "node_modules/react"))).toBe(false);
  buildHost(consumer, `
import { createWordKernelSession, createWorkbookKernelSession, createPresentationKernelSession, InMemoryChunkStore } from "@doffi/core";
import { mountVirtualizedWordCanvas, CanvasWorkbookSurface, PresentationStage } from "@doffi/render";
import { mountWordEditor, mountWorkbookEditor, mountPresentationEditor } from "@doffi/editor";
window.consumerApi = { createWordKernelSession, createWorkbookKernelSession, createPresentationKernelSession, InMemoryChunkStore, mountVirtualizedWordCanvas, CanvasWorkbookSurface, PresentationStage, mountWordEditor, mountWorkbookEditor, mountPresentationEditor };
`);
  expect(existsSync(join(consumer, "node_modules/react"))).toBe(false);
});

test("packed Office codecs transfer data and release dedicated browser Workers on all exit paths", async () => {
  for (const suffix of ["Docx", "Pptx"]) {
    writeFileSync(join(consumer, suffix + ".js"),
      `import { start${suffix}CodecWorker } from "@doffi/office"; start${suffix}CodecWorker(self);`);
  }
  writeFileSync(join(consumer, "fault.js"), 'self.onmessage = () => { throw new Error("codec worker stopped"); };');
  buildHost(consumer, `
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxInWorker, exportDocxInWorker, importPptxInWorker, exportPptxInWorker } from "@doffi/office";
window.exercise = async function (kind) {
  const word = kind === "document";
  const decode = word ? importDocxInWorker : importPptxInWorker;
  const encode = word ? exportDocxInWorker : exportPptxInWorker;
  const source = new Uint8Array(await (await fetch(word ? "/input.docx" : "/input.pptx")).arrayBuffer());
  const store = () => new InMemoryChunkStore({
    formatVersion:2, documentId:"packed", kind, outline:[], chunkIndex:{}, assetIndex:{}, versionVector:{}
  });
  const tasks = [];
  const observer = new PerformanceObserver(list => tasks.push(...list.getEntries().map(e => e.duration)));
  observer.observe({type:"longtask"});
  let started = 0, terminated = 0;
  function spawn(fault = false) {
    const worker = fault ? new Worker(new URL("./fault.js", import.meta.url), {type:"module"}) :
      word ? new Worker(new URL("./Docx.js", import.meta.url), {type:"module"}) :
        new Worker(new URL("./Pptx.js", import.meta.url), {type:"module"});
    if (fault) worker.addEventListener("error", event => event.preventDefault());
    started++;
    const terminate = worker.terminate.bind(worker);
    worker.terminate = () => { terminated++; terminate(); };
    return worker;
  }
  const open = (target, bytes, signal, fault) => decode(spawn(fault), bytes, target, {documentId:"packed",signal});
  const failure = async pending => {
    try { await pending; } catch (error) { return { code:error.code, message:error.message }; }
    throw new Error("Expected codec failure");
  };
  // Start a replacement file while the first Worker is awaiting host storage.
  const obsolete = store(), current = store(), controller = new AbortController(), bytes = source.slice();
  let replacement;
  obsolete.writeStyles = async () => {
    controller.abort();
    replacement = open(current, bytes);
  };
  const cancelled = await failure(open(obsolete, source.slice(), controller.signal));
  const imported = await replacement;
  const detached = bytes.byteLength === 0;
  const saved = await encode(spawn(), current);
  const outputBytes = saved.bytes.length;
  const reopened = await open(store(), saved.bytes);
  const denied = store();
  denied.writeStyles = async () => { throw new Error("host write failed"); };
  const write = await failure(open(denied, source.slice()));
  const crash = await failure(open(store(), source.slice(), undefined, true));
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  observer.disconnect();
  return {kind, started, terminated, detached, outputBytes, cancelled, write, crash,
    original:imported.chunkIds.length, reopened:reopened.chunkIds.length, longestMs:Math.max(0, ...tasks)};
};
`);
  for (const ext of ["docx", "pptx"]) {
    writeFileSync(join(consumer, "dist/input." + ext), readFileSync(join(consumer, "input." + ext)));
  }
  const server = await preview({root:consumer, configFile:false, preview:{host:"127.0.0.1",port:0,open:false}});
  try {
    const executablePath = resolveLocalBrowserExecutable();
    const browser = await chromium.launch({headless:true, ...(executablePath ? {executablePath} : {})});
    try {
      const page = await browser.newPage();
      const errors: string[] = [];
      page.on("pageerror", error => errors.push(error.message));
      await page.goto(server.resolvedUrls!.local[0]!);
      for (const kind of ["document", "presentation"]) {
        const report = await page.evaluate(value => (window as any).exercise(value), kind);
        console.log("Packed Office Worker", JSON.stringify(report));
        expect(report).toMatchObject({kind, started:6, terminated:6, detached:true,
          cancelled:{code:"OperationCancelled"}, write:{message:"host write failed"}, crash:{code:"HostSubmissionFailed"}});
        expect(report.original).toBeGreaterThan(0);
        expect(report.reopened).toBe(report.original);
        expect(report.outputBytes).toBeGreaterThan(0);
        await expect.poll(() => page.workers().length).toBe(0);
      }
      expect(errors).toEqual([]);
    } finally { await browser.close(); }
  } finally { await server.close(); }
}, 120_000);

test("independent React 19 host builds all three thin wrappers and checks public declarations", () => {
  install(reactConsumer, { react: "19.3.1", "react-dom": "19.3.1", "@types/react": rootManifest.devDependencies["@types/react"], "@types/react-dom": rootManifest.devDependencies["@types/react-dom"] });
  buildHost(reactConsumer, `
import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { WordEditor, WorkbookEditor, PresentationEditor, WordWorkbench, WorkbookWorkbench, PresentationWorkbench, parseOfficeFontSize, OfficeIcon } from "@doffi/editor/react";
void [parseOfficeFontSize("document", "小五"), OfficeIcon];
window.mountEditors = sessions => {
 const root = createRoot(document.getElementById("host"));
 root.render(createElement("div", null, createElement(WordEditor, {session:sessions.word}), createElement(WorkbookEditor, {session:sessions.workbook}), createElement(PresentationEditor, {session:sessions.presentation}), createElement(WordWorkbench, {session:sessions.word}), createElement(WorkbookWorkbench, {session:sessions.workbook}), createElement(PresentationWorkbench, {session:sessions.presentation})));
 return () => root.unmount();
};
`);
  writeFileSync(join(reactConsumer, "contract.ts"), `
import { createElement } from "react";
import { WordEditor, WorkbookEditor, PresentationEditor, WordWorkbench, WorkbookWorkbench, PresentationWorkbench, parseOfficeFontSize, OfficeIcon } from "@doffi/editor/react";
import type { WordKernelSession, WorkbookKernelSession, PresentationKernelSession } from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx, importPptxToChunkedPackage, exportChunkedPackageToPptx, importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "@doffi/office";
declare const word: WordKernelSession, workbook: WorkbookKernelSession, presentation: PresentationKernelSession;
declare const fonts: readonly WordWebFont[];
createElement(WordEditor, {session:word, mode:"edit", onEditorChange(editor) { editor?.dispose(); }});
createElement(WorkbookEditor, {session:workbook, mode:"edit", onEditorChange(editor) { editor?.dispose(); }});
createElement(PresentationEditor, {session:presentation, mode:"edit", onEditorChange(editor) { editor?.dispose(); }});
createElement(WordWorkbench, {session:word, fonts, missingFonts:["Uninstalled source font"], mode:"edit", title:"Word", onWorkbenchChange(workbench) { workbench?.commands(); }});
createElement(WorkbookWorkbench, {session:workbook, fonts, missingFonts:["Uninstalled source font"], mode:"edit", title:"Workbook", onWorkbenchChange(workbench) { workbench?.setAgentRuns([]); }});
createElement(PresentationWorkbench, {session:presentation, fonts, missingFonts:["Uninstalled source font"], mode:"edit", title:"Slides", onWorkbenchChange(workbench) { void workbench?.flush(); }});
createElement(OfficeIcon, {name:"paste"});
parseOfficeFontSize("document", "小五");
// @ts-expect-error Plain JS workbenches were retired.
import { mountWordWorkbench } from "@doffi/editor";
// @ts-expect-error Plain JS workbenches were retired.
import { mountWorkbookWorkbench } from "@doffi/editor";
// @ts-expect-error Plain JS workbenches were retired.
import { mountPresentationWorkbench } from "@doffi/editor";
// @ts-expect-error DOM control factories were retired.
import { createWorkbenchComboBox } from "@doffi/editor";
void [importDocxToChunkedPackage,exportChunkedPackageToDocx,importPptxToChunkedPackage,exportChunkedPackageToPptx,importXlsxToChunkedPackage,exportChunkedPackageToXlsx];
import type { WorkbookCell, WorkbookSheetDescriptor, WorkbookSheetRange, WorkbookFilterState, WorkbookPackageStore } from "@doffi/core";
import type { BrowserRenderBridge, BrowserWorkbookPackage } from "@doffi/render";
declare const bridge: BrowserRenderBridge, printInput: BrowserWorkbookPackage;
void bridge.mountWorkbook(printInput);
// @ts-expect-error The HTML file bridge is retired.
bridge.mount([]);
// @ts-expect-error The workbook composer is package-private.
import { renderWorkbookPrint } from "@doffi/render";
// @ts-expect-error The HTML workbook model is retired.
import type { WorkbookModel } from "@doffi/core";
// @ts-expect-error HTML models are internal.
import type { ContentDocumentModel } from "@doffi/core";
// @ts-expect-error Equivalence switches are not part of the import contract.
const threshold: import("@doffi/office").DocxChunkImportOptions = {documentId:"test",streamThresholdBytes:1};
// @ts-expect-error Equivalence switches are not part of the export contract.
const assemble: import("@doffi/office").DocxChunkExportOptions = {forceAssemble:true};
// @ts-expect-error Retired monolithic import result is not public.
import type { DocxImportResult } from "@doffi/office";
// @ts-expect-error Retired V1 session is not public.
import { createDocumentSession } from "@doffi/core";
// @ts-expect-error Package internals cannot be consumed.
type HiddenEditor = typeof import("@doffi/editor/dist/index.js");
`);
  writeFileSync(join(reactConsumer, "tsconfig.json"), JSON.stringify({ compilerOptions: { target: "ES2019", module: "NodeNext", moduleResolution: "NodeNext", strict: true, exactOptionalPropertyTypes: true, noUncheckedIndexedAccess: true, verbatimModuleSyntax: true, noEmit: true, types: [], lib: ["ES2022", "DOM", "DOM.Iterable"] }, files: ["contract.ts"] }));
  run(process.execPath, [join(reactConsumer, "node_modules/typescript/bin/tsc"), "--project", "tsconfig.json"], reactConsumer);
}, 180_000);
