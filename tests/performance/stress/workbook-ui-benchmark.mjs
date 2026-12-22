import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
// Real Chromium + classic Worker. Defaults write only stdout and .cache; the
// tracked acceptance document is updated solely with DOFFI_UPDATE_ACCEPTANCE=1.
import { createServer } from "node:http";
import { readFile, writeFile, mkdir, rm } from "node:fs/promises";
import { resolve, join } from "node:path";
import { fileURLToPath } from "node:url";
import { createHash } from "node:crypto";
import { cpus } from "node:os";
import { build } from "vite";
import { chromium } from "@playwright/test";
import { createColumnarTile, encodeWorkbookTile, encodeChunkManifest, CellValueType } from "@doffi/core";
const root = fileURLToPath(new URL("../../../", import.meta.url));
const assert = (value, message) => { if (!value) throw new Error(message); };
export async function createWorkbookUIBrowser(options = {}) {
  const rows = options.rows ?? 500000, columns = options.columns ?? 20, count = Math.min(rows, options.formulas ?? 5000);
  assert(Number.isSafeInteger(rows) && rows >= 20 && rows <= 1048576 && Number.isSafeInteger(columns) && columns >= 8 && columns <= 32 && Number.isSafeInteger(count) && count >= 0, "Invalid actual-data fixture dimensions.");
  const directory = join(root, ".cache", "phase3-2-browser-" + process.pid + "-" + Math.random().toString(36).slice(2)); await mkdir(join(directory, "tiles"), { recursive: true });
  const fontManifest = JSON.parse(await readFile(join(root, "apps/playground/src/assets/word-fonts/sources.json"), "utf8")), face = fontManifest.fonts.find(font => font.family === "Doffi Sans SC");
  const fontBytes = await readFile(join(root, "apps/playground/src/assets/word-fonts", face.file));
  assert(createHash("sha256").update(fontBytes).digest("hex") === face.sha256, "Pinned test font hash mismatch.");
  const fontEvidence = { family: face.family, version: face.version, sha256: face.sha256, license: face.license, source: face.source, file: "apps/playground/src/assets/word-fonts/" + face.file };
  let browser, server;
  try {
    const ids = [], strings = [""], formulaIndex = [], before = performance.now();
    for (let tileRow = 0; tileRow < Math.ceil(rows / 256); tileRow++) {
      const tile = createColumnarTile(tileRow, 0);
      for (let column = 0; column < columns; column++) for (let local = 0; local < 256 && tileRow * 256 + local < rows; local++) {
        const row = tileRow * 256 + local, index = column * 256 + local; tile.types[index] = CellValueType.Number; tile.numbers[index] = row * columns + column;
        if (row === 1 && column === 7) { tile.types[index] = CellValueType.String; tile.stringIds[index] = strings.length; strings.push("粗体普通"); }
        if (row < 10 && column === 1) tile.styleIds[index] = 1;
        if (row < 10 && column === 2) tile.styleIds[index] = 2;
        if (row < count && column === columns - 1) { const expression = `=A${row + 1}+1`; tile.types[index] = CellValueType.Formula; tile.formulaAstIds ??= new Uint32Array(8192); tile.cachedValues ??= new Map(); tile.formulaAstIds[index] = strings.length; strings.push(expression); tile.cachedValues.set(index, row * columns + 1); formulaIndex.push({ sheetId: "s1", row, column, expression }); }
      }
      const id = `s1.t${tileRow}.0`; ids.push(id); await writeFile(join(directory, "tiles", id + ".bin"), encodeWorkbookTile(tile));
    }
    const metadata = { sheetId: "s1", name: "Sheet1", visibility: "visible", defaultRowHeightPt: 15, defaultColumnWidth: 8.43, defaultCssClass: "base", rowDimensions: [{ from: 5, to: 5, hidden: true }], columnDimensions: [{ from: 6, to: 6, hidden: true }], merges: [{ from: { row: 2, column: 1 }, to: { row: 3, column: 2 } }], frozen: { rows: options.freezeRows ?? 1, columns: options.freezeColumns ?? 1 }, showGridLines: true, rightToLeft: false, autoFilter: { range: { from: { row: 0, column: 0 }, to: { row: Math.min(rows - 1, 19), column: columns - 1 } }, columns: [] } };
    if (options.conditional) metadata.conditionalRules = [{ ruleId: "scale", kind: "colorScale", origin: { row: 0, column: 0 }, priority: 1, stopIfTrue: false, ranges: [{ from: { row: 1, column: 0 }, to: { row: Math.min(9, rows - 1), column: 0 } }], stops: [{ kind: "number", value: 0, cssClass: "scale-low" }, { kind: "number", value: 200, cssClass: "scale-high" }] }];
    const nativeBase = { sheetId: "s1", origin: { row: 1, column: 3 }, dialect: "legacy", showValue: true, stopIfTrue: false };
    const nativeDefaults = [
      { ...nativeBase, kind: "dataBar", ruleId: "bar", priority: 2, ranges: [{ from: { row: 1, column: 3 }, to: { row: 9, column: 3 } }], thresholds: [{ type: "num", value: 0, gte: true }, { type: "num", value: 200, gte: true }], minLength: 10, maxLength: 90, fillClass: "native-bar", gradient: false, border: false, direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true },
      { ...nativeBase, origin: { row: 1, column: 4 }, kind: "iconSet", ruleId: "icons", priority: 3, ranges: [{ from: { row: 1, column: 4 }, to: { row: 9, column: 4 } }], thresholds: [{ type: "num", value: 0, gte: true }, { type: "num", value: 60, gte: true }, { type: "num", value: 120, gte: true }], iconSet: "3Arrows", percent: false, reverse: false },
    ];
    const visualRules = Array.isArray(options.nativeVisualRules) ? options.nativeVisualRules : nativeDefaults;
    const data = { dateSystem: "1900", sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: options.logicalRows ?? 1048576, columnCount: 16384, defaultRowHeight: 20, defaultColumnWidth: 72, tileIds: ids, metadata }, { sheetId: "s2", name: "Sheet2", rowCount: 100, columnCount: 20, tileIds: [] }], strings, styles: [{ cssClass: "base" }, { cssClass: "diagonal", numberFormatId: "two" }, { cssClass: "rotated" }], numberFormats: [{ formatId: "two", code: "0.00" }], formulaIndex, visualRules, richTextCells: [{ sheetId: "s1", row: 1, column: 7, text: "粗体普通", runs: [{ text: "粗体", cssClass: "rich-bold" }, { text: "普通", cssClass: "rich-normal" }] }] };
    const tokens = { colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data } };
    const themeCss = '.base{font-family:"Doffi Sans SC",sans-serif;font-size:11pt;--office-font-ascii:"Doffi Sans SC";--office-font-east-asia:"Doffi Sans SC"}.diagonal{--office-cell-fill-kind:gradient;--office-cell-gradient-kind:linear;--office-cell-gradient-degree:45;--office-cell-gradient-stops:2;--office-cell-gradient-stop-0-position:0;--office-cell-gradient-stop-0-color:#fff;--office-cell-gradient-stop-1-position:1;--office-cell-gradient-stop-1-color:#e2eeff;--office-cell-border-diagonal-kind:thin;--office-cell-border-diagonal-up:true;--office-cell-border-bottom-kind:double;--office-cell-border-bottom-color:#255}.rotated{--office-cell-text-rotation:30;--office-cell-fill-kind:lightGrid;--office-cell-fill-color:#cce8dc;--office-cell-fill-background-color:#fff}.scale-low{--office-scale-color:#ffffff}.scale-high{--office-scale-color:#ff0000}.rich-bold{font-weight:700;color:#ff0000;font-size:16pt}.rich-normal{font-weight:400;color:#0000ff}.native-bar{--office-scale-color:#36a46a}' + (options.themeCss ?? '');
    const manifest = { formatVersion: 2, documentId: "canvas-workbook", kind: "workbook", outline: [], chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} };
    await writeFile(join(directory, "manifest.bin"), encodeChunkManifest(manifest)); await writeFile(join(directory, "styles.json"), JSON.stringify({ tokens, themeCss }));
    const preparationMs = performance.now() - before;
    const entry = join(directory, "entry.ts"), worker = join(directory, "worker-entry.ts");
    const officeSource = options.officeSource ?? process.env.DOFFI_WORKBOOK_UI_OFFICE_SOURCE ?? (options.importBytes ? join(root, "packages/office/src/index.ts") : undefined);
    await writeFile(entry, `${officeSource || options.importBytes ? "import * as office from '@doffi/office';Object.assign(window,{workbookOffice:office});" : ""}import * as core from '@doffi/core'; import * as render from ${JSON.stringify(resolve(root, "packages/render/src/workbook/canvas/index.ts"))}; import * as editor from ${JSON.stringify(resolve(root, "packages/editor/src/editors/workbook/index.ts"))}; Object.assign(window,{doffiWorkbook:{...core,...render,...editor}});`);
    await writeFile(worker, `import {createWorkbookSessionWorkerServer} from '@doffi/core';createWorkbookSessionWorkerServer({postMessage:(m,t)=>self.postMessage(m,t??[]),addEventListener:(n,f)=>self.addEventListener(n,f),removeEventListener:(n,f)=>self.removeEventListener(n,f)});self.addEventListener('message',e=>{if(e.data.probe==='digest'){if(e.data.reset)globalThis.__workbookUIDigestCalls=0;self.postMessage({probe:'digest',id:e.data.id,calls:globalThis.__workbookUIDigestCalls??0})}});`);
    let instrumented = 0;
    const plugins = [{ name: "doffi-workbook-test-public-bridge", enforce: "pre", resolveId(source) { if (source === "@doffi/render") return "\0workbook-public"; }, load(id) { if (id === "\0workbook-public") return `export * from ${JSON.stringify(resolve(root, "packages/render/src/index.ts"))};export * from ${JSON.stringify(resolve(root, "packages/render/src/workbook/canvas/index.ts"))};`; } }, { name: "doffi-workbook-real-digest-spy", transform(source, id) { if (id.replace(/\\/g, "/").endsWith("/document/assets.ts") && /export function assetDigest\(/.test(source)) { instrumented++; return source.replace(/(export function assetDigest\([^)]*\)[^{]*\{)/, "$1 globalThis.__workbookUIDigestCalls=(globalThis.__workbookUIDigestCalls??0)+1;"); } return null; } }];
    const alias = [
      { find: /^@doffi\/core\/internal$/, replacement: join(root, "packages/core/src/internal.ts") },
      { find: /^@doffi\/core$/, replacement: resolve(options.coreSource ?? process.env.DOFFI_WORKBOOK_UI_CORE_SOURCE ?? join(root, "packages/core/src/index.ts")) },
    ];
    if (officeSource) alias.push({ find: /^@doffi\/office$/, replacement: resolve(officeSource) });
    await build({ configFile: false, logLevel: "error", plugins, resolve: { alias }, build: { target: "es2019", minify: false, outDir: join(directory, "dist"), emptyOutDir: false, lib: { entry, formats: ["iife"], name: "WorkbookTest", fileName: () => "test.js" } } });
    await build({ configFile: false, logLevel: "error", plugins, resolve: { alias }, build: { target: "es2019", minify: false, outDir: join(directory, "dist"), emptyOutDir: false, lib: { entry: worker, formats: ["iife"], name: "WorkbookWorker", fileName: () => "worker.js" } } });
    assert(instrumented >= 2, "Both main/Worker real assetDigest spies must be instrumented.");
    const script = await readFile(join(directory, "dist/test.js")), workerScript = await readFile(join(directory, "dist/worker.js"));
    server = createServer((request, response) => {
      const url = request.url ?? "/";
      if (url === "/font") { response.setHeader("Content-Type", "font/woff2"); response.end(fontBytes); return; }
      if (url === "/test.js" || url === "/worker.js") { response.setHeader("Content-Type", "text/javascript"); response.end(url === "/test.js" ? script : workerScript); return; }
      if (url === "/manifest" || url === "/styles" || /^\/tile\/s1\.t\d+\.0$/.test(url)) { const file = url === "/manifest" ? "manifest.bin" : url === "/styles" ? "styles.json" : "tiles/" + url.slice(6) + ".bin"; void readFile(join(directory, file)).then(bytes => response.end(bytes), () => { response.statusCode = 404; response.end(); }); return; }
      response.setHeader("Content-Type", "text/html; charset=utf-8"); response.end('<!doctype html><meta charset="utf-8"><style>html,body{margin:0}#host{width:1100px;height:720px}</style><div id="host"></div><script src="/test.js"></script>');
    });
    await new Promise((resolveListen, reject) => { server.once("error", reject); server.listen(0, "127.0.0.1", resolveListen); });
    const executablePath = resolveLocalBrowserExecutable();
    browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
    const page = await browser.newPage({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: options.dpr ?? 1 });
    const errors = []; page.on("pageerror", error => errors.push(String(error))); await page.goto("http://127.0.0.1:" + server.address().port);
    if (options.importBytes) await page.evaluate(bytes => { window.__workbookImportBytes = new Uint8Array(bytes); }, [...options.importBytes]);
    await page.evaluate(() => {
      window.__workbookErrors = []; window.__workbookReads = 0; window.__workbookFrames = []; window.__workbookUIDigestCalls = 0;
      window.openWorkbook = async () => {
        const { createWorkbookKernelSession, WorkbookEditorController } = window.doffiWorkbook;
        window.createWorkbookMemoryStore = (fixture = false) => {
          const deltas = new Map(), snapshots = new Map(), assets = new Map(), overlays = new Map(); let manifest, styles;
          return { managesAssetIndex: true,
            async readManifest() { if (!manifest && fixture) manifest = new Uint8Array(await (await fetch("/manifest")).arrayBuffer()); if (!manifest) throw new Error("No manifest."); return manifest.slice(); }, async writeManifest(bytes) { manifest = bytes.slice(); },
            async readStyles() { if (!styles && fixture) styles = await (await fetch("/styles")).json(); if (!styles) throw new Error("No styles."); return styles; }, async writeStyles(tokens, themeCss) { styles = { tokens, themeCss }; },
            async readChunk(id) { window.__workbookReads++; let snapshot = snapshots.get(id); if (!snapshot && fixture) { const response = await fetch("/tile/" + id); if (response.ok) snapshot = new Uint8Array(await response.arrayBuffer()); } return { ...(snapshot ? { snapshot: snapshot.slice() } : {}), ...(deltas.has(id) ? { opLog: window.doffiWorkbook.encodeOpLogFrame(deltas.get(id)) } : {}) }; },
            async writeChunkDelta(id, bytes) { deltas.set(id, [...deltas.get(id) ?? [], ...window.doffiWorkbook.decodeOpLogFrame(bytes)]); }, async commitChunkSnapshot(id, bytes) { snapshots.set(id, bytes.slice()); deltas.delete(id); },
            async readRange(sha, offset, length) { const bytes = assets.get(sha); if (!bytes || offset < 0 || length < 0 || offset + length > bytes.length) throw new Error("Invalid asset range."); return bytes.slice(offset, offset + length); },
            async putAsset(bytes) { const sha256 = window.doffiWorkbook.assetDigest(bytes); assets.set(sha256, bytes.slice()); return { sha256, byteLength: bytes.length }; },
            async listOverlays() { return [...overlays.keys()]; }, async readOverlay(id) { return overlays.get(id); }, async writeOverlay(id, bytes) { overlays.set(id, bytes); }
          };
        };
        const store = window.createWorkbookMemoryStore(!window.__workbookImportBytes); window.workbookStore = store;
        if (window.__workbookImportBytes) await window.workbookOffice.importXlsxToChunkedPackage(window.__workbookImportBytes, store, { documentId: "native-visual-canvas" });
        const worker = new Worker("/worker.js"); window.workbookWorker = worker;
        let probeId = 0; window.workbookDigest = reset => new Promise(resolveProbe => { const id = ++probeId, listener = event => { if (event.data.probe === "digest" && event.data.id === id) { worker.removeEventListener("message", listener); resolveProbe(event.data.calls); } }; worker.addEventListener("message", listener); worker.postMessage({ probe: "digest", id, reset }); });
        const start = performance.now(); const face = new FontFace("Doffi Sans SC", "url(/font)"); document.fonts.add(face); await face.load(); await document.fonts.ready; const session = createWorkbookKernelSession({ actorId: "canvas-human", allowDirectCommit: true, store, clientOptions: { createWorker: () => worker } }); window.workbookSession = session; await session.open();
        const editor = new WorkbookEditorController(document.getElementById("host"), session, { onFrame: frame => window.__workbookFrames.push(frame), onDiagnostic: issue => (window.__workbookDiagnostics ??= []).push(issue), onError: error => window.__workbookErrors.push(String(error)) }); window.__workbookUIEditor = editor; await editor.ready; await editor.surface.settled(); window.__workbookColdMs = performance.now() - start; await window.workbookDigest(true); window.__workbookUIDigestCalls = 0; return { coldMs: window.__workbookColdMs, reads: window.__workbookReads };
      };
    });
    return { page, browser, errors, preparationMs, fontEvidence, rows, columns, formulas: count, directory, async close() { await browser.close(); await new Promise(done => server.close(done)); await rm(directory, { recursive: true, force: true }); } };
  } catch (error) { await browser?.close(); if (server) await new Promise(done => server.close(done)); await rm(directory, { recursive: true, force: true }); throw error; }
}

export async function runWorkbookUIAcceptance(options = {}) {
  const harness = await createWorkbookUIBrowser({ conditional: true, nativeVisualRules: true, ...options });
  try {
    const cold = await harness.page.evaluate(() => window.openWorkbook());
    await harness.page.mouse.move(600, 350);
    await harness.page.evaluate(() => {
      window.__workbookRafIntervals = []; window.__workbookPeakDom = 0; window.__workbookScrollFrameStart = window.__workbookFrames.length; let previous;
      const sample = now => { if (previous !== undefined) window.__workbookRafIntervals.push(now - previous); previous = now; window.__workbookPeakDom = Math.max(window.__workbookPeakDom, window.__workbookUIEditor.element.querySelectorAll("*").length); window.__workbookRaf = requestAnimationFrame(sample); };
      window.__workbookRaf = requestAnimationFrame(sample);
    });
    for (let i = 0; i < 120; i++) { await harness.page.mouse.wheel(4, 48); await harness.page.evaluate(() => new Promise(requestAnimationFrame)); }
    const measurements = await harness.page.evaluate(async () => {
      const editor = window.__workbookUIEditor, session = window.workbookSession, surface = editor.surface;
      cancelAnimationFrame(window.__workbookRaf);
      const frameIntervals = window.__workbookRafIntervals, peakDom = window.__workbookPeakDom;
      await surface.settled(); const scrollFrames = window.__workbookFrames.slice(window.__workbookScrollFrameStart), position = surface.scroller.position;
      await surface.scrollToCell(1048575, 16383, "start"); await surface.settled(); const bottom = surface.cellRect(1048575, 16383), hit = bottom && surface.hitTest(bottom.x + bottom.width / 2, bottom.y + bottom.height / 2);
      await surface.scrollToCell(0, 0, "start"); surface.scroller.scrollTo(0, 0); await surface.settled();
      const sample = (row, column, dx, dy) => { const box = surface.cellRect(row, column), dpr = surface.gridCanvas.width / surface.element.clientWidth; return box ? [...surface.gridCanvas.getContext("2d").getImageData(Math.round((box.x + dx) * dpr), Math.round((box.y + dy) * dpr), 1, 1).data] : []; };
      const scalePixel = sample(1, 0, 4, 4), barPixel = sample(1, 3, 4, 4), iconPixel = sample(1, 4, 10, 10);
      const firstCanvas = surface.gridCanvas, modeStart = performance.now(); editor.setMode("readonly"); editor.setMode("edit"); const modeMs = performance.now() - modeStart;
      await editor.beginEdit(0, 0); const textarea = editor.floatingEditor.element; textarea.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true, data: "中" })); textarea.value = "中文输入"; textarea.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertCompositionText", data: "中文输入", isComposing: true }));
      surface.scroller.scrollBy(0, 90); await surface.settled(); const sameIME = textarea === editor.floatingEditor.element && textarea.value === "中文输入"; textarea.dispatchEvent(new KeyboardEvent("keydown", { bubbles: true, key: "Enter", isComposing: true })); const heldIME = !!editor.floatingEditor;
      textarea.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true, data: "中文输入" })); await editor.floatingEditor.commit(); const imeValue = (await session.getCell("s1", 0, 0)).value;
      const editStart = performance.now(); await session.setCell("s1", 0, 0, { value: 99 }); surface.invalidate(); await surface.settled(); const editMs = performance.now() - editStart, formula = await session.getCell("s1", 0, 19);
      editor.select({ from: { row: 10, column: 0 }, to: { row: 10, column: 0 } }); await editor.paste("1\t2\n3\t4"); await session.undo(); const pasteUndo = (await session.getCell("s1", 10, 0)).value !== 1 && (await session.getCell("s1", 11, 1)).value !== 4; await session.redo();
      await editor.fill({ from: { row: 10, column: 0 }, to: { row: 11, column: 0 } }, { from: { row: 10, column: 0 }, to: { row: 13, column: 0 } }); const filled = (await session.getCell("s1", 13, 0)).value;
      await session.setAxisSize("s1", "column", 1, 95); surface.invalidate(); await surface.settled(); const resized = (await session.queryAxisPosition("s1", 0, 1)).width; await session.undo();
      await session.filterRows("s1", 0, { operator: "gt", value: 20 }); surface.invalidate(); await surface.settled(); const filtered = !(await session.resolveAxisWindow("s1", 0, 0, 600, 400)).rows.includes(1); await session.clearFilter("s1");
      await session.sortRange({ sheetId: "s1", from: { row: 10, column: 0 }, to: { row: 13, column: 1 } }, 0, true); const sorted = (await session.getCell("s1", 10, 0)).value === 7; await session.undo();
      const suggestion = { opId: { actor: "agent", seq: 1 }, clock: 100, chunkId: "s1.t0.0", branchId: "sug:canvas", actorKind: "agent", agentRunId: "canvas", payload: { kind: "map-set", nodeId: "15.0", key: "cell", value: { sheetId: "s1", row: 15, column: 0, cell: { value: 777 } } } }; await session.applyRemoteOps([suggestion]); const branchBefore = session.suggestions().length; await editor.reviewBranch("sug:canvas", true, "agent:1"); const accepted = (await session.getCell("s1", 15, 0)).value === 777;
      await session.applyRemoteOps([{ ...suggestion, opId: { actor: "agent", seq: 2 }, clock: 101, branchId: "main", agentRunId: "direct", payload: { ...suggestion.payload, nodeId: "16.0", value: { sheetId: "s1", row: 16, column: 0, cell: { value: 888 } } } }]); await editor.revertAgentRun("direct"); const reverted = (await session.getCell("s1", 16, 0)).value !== 888;
      surface.setPresence([{ actorId: "peer", actorKind: "human", anchor: { kind: "cell-coord", sheetId: "s1", row: 1, col: 1 }, status: "typing" }]);
      surface.scroller.scrollTo(0, 0); await surface.settled(); const merged = surface.cellRect(2, 1), mergedHit = merged && surface.hitTest(merged.x + merged.width - 2, merged.y + merged.height - 2), frozenBox = surface.cellRect(0, 0); surface.scroller.scrollBy(150, 200); await surface.settled(); const frozenAfter = surface.cellRect(0, 0);
      const dom = editor.element.querySelectorAll("*").length, canvases = [surface.gridCanvas, surface.interactionCanvas], sameCanvas = firstCanvas === surface.gridCanvas;
      await editor.setSheet("s2"); await editor.setSheet("s1"); const digest = await window.workbookDigest(false) + (window.__workbookUIDigestCalls ?? 0); await editor.dispose(); await session.dispose(); const disposed = document.getElementById("host").childElementCount === 0 && canvases.every(canvas => canvas.width === 0 && canvas.height === 0);
      frameIntervals.sort((a, b) => a - b); const quantile = q => frameIntervals[Math.min(frameIntervals.length - 1, Math.floor(frameIntervals.length * q))];
      return { scalePixel, barPixel, iconPixel, modeMs, sameCanvas, sameIME, heldIME, imeValue, editMs, formula: formula.value, bottomReachable: hit?.row === 1048575 && hit?.column === 16383, maxCSSHeight: Math.max(...canvases.map(canvas => Number.parseFloat(canvas.style.height) || 0)), peakDom: Math.max(peakDom, dom), scrollPosition: position, frameIntervals: { p50: quantile(.5), p95: quantile(.95), dropped: frameIntervals.filter(value => value > 25).length, count: frameIntervals.length }, viewportPaintMs: scrollFrames.map(frame => frame.durationMs), droppedRequests: scrollFrames[scrollFrames.length - 1]?.dropped ?? 0, pasteUndo, filled, resized, filtered, sorted, branchBefore, accepted, reverted, mergedHit: mergedHit?.row === 2 && mergedHit?.column === 1, frozen: frozenBox?.x === frozenAfter?.x && frozenBox?.y === frozenAfter?.y, disposed, digest, diagnostics: window.__workbookDiagnostics ?? [], errors: window.__workbookErrors };
    });
    const report = { date: new Date().toISOString(), node: process.version, cpu: cpus()[0]?.model, browser: await harness.browser.version(), execution: "actual Chromium + native Playwright wheel input; classic static Web Worker + transferable DWV2; synthetic DOM composition events", rows: harness.rows, columns: harness.columns, actualCells: harness.rows * harness.columns, formulas: harness.formulas, preparationMs: harness.preparationMs, fontEvidence: harness.fontEvidence, ...cold, ...measurements, pageErrors: harness.errors, thresholds: { coldMs: 2000, editMs: 50, modeMs: 50, viewportPaintMs: 16, dom: 100, hotAssetDigestCalls: 0, frameP95Ms: 25, maxDroppedFrames: 3 } };
    report.passed = report.scalePixel[0] === 255 && report.scalePixel[1] < 255 && report.barPixel[1] > report.barPixel[0] && report.iconPixel[0] > report.iconPixel[1] && report.coldMs < 2000 && report.editMs < 50 && report.modeMs < 50 && report.peakDom < 100 && report.viewportPaintMs.every(ms => ms < 16) && report.frameIntervals.p95 < 25 && report.frameIntervals.dropped <= 3 && report.sameCanvas && report.sameIME && report.heldIME && report.imeValue === "中文输入" && report.formula === 100 && report.bottomReachable && report.pasteUndo && report.filled === 7 && report.resized === 95 && report.filtered && report.sorted && report.branchBefore === 1 && report.accepted && report.reverted && report.mergedHit && report.frozen && report.disposed && report.digest === 0 && !report.errors.length && !report.pageErrors.length && !report.diagnostics.length;
    await mkdir(join(root, ".cache/phase3-2"), { recursive: true }); await writeFile(join(root, ".cache/phase3-2/metrics.json"), JSON.stringify(report, null, 2) + "\n");
    if (process.env.DOFFI_UPDATE_ACCEPTANCE === "1") { const path = join(root, "docs/archive/v3-phase3-2-acceptance.md"), text = await readFile(path, "utf8"), marker = "<!-- phase3-2-measurements -->"; await writeFile(path, text.split(marker)[0] + marker + "\n\n```json\n" + JSON.stringify(report, null, 2) + "\n```\n" + (text.includes("<!-- integrated-engineering -->") ? "\n<!-- integrated-engineering -->" + text.split("<!-- integrated-engineering -->").slice(1).join("<!-- integrated-engineering -->") : "")); }
    console.log(JSON.stringify(report, null, 2)); return report;
  } finally { await harness.close(); }
}
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) { const report = await runWorkbookUIAcceptance(); if (!report.passed) process.exitCode = 1; }
