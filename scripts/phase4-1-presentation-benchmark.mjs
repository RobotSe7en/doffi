// Run serially after pnpm build:packages. Preparation and bundle loading are
// outside the documented cold-open timer; no browser or network is required.
import { readFile, writeFile, mkdir, readdir } from "node:fs/promises";
import { resolve } from "node:path";
import { pathToFileURL } from "node:url";
import { cpus } from "node:os";
import { createRequire } from "node:module";
import { createHash } from "node:crypto";
import { build } from "vite";
const cache = resolve(".cache/phase4-1-presentation"), encoder = new TextEncoder(), decoder = new TextDecoder();
await mkdir(cache, { recursive: true });
const entry = resolve(cache, "entry.ts");
await writeFile(entry, 'export * from "../../packages/core/src/index.js";\nexport * from "../../packages/core/src/presentation-v3/index.js";\n');
let instrumented = false;
await build({ configFile: false, logLevel: "error", plugins: [{ name: "presentation-v3-real-digest-spy", enforce: "pre", transform(code, id) { if (!id.split("?")[0].endsWith("/document/assets.ts")) return; const needle = "export function assetDigest(bytes: Uint8Array): string {"; if (!code.includes(needle)) throw new Error("The real assetDigest implementation was not found."); instrumented = true; return code.replace(needle, needle + "\n(globalThis as unknown as { __presentationDigestCalls: number }).__presentationDigestCalls++;\n"); } }], build: { target: "es2019", minify: false, outDir: resolve(cache, "bundle"), emptyOutDir: true, lib: { entry, formats: ["es"], fileName: () => "runtime.mjs" } } });
if (!instrumented) throw new Error("The digest spy did not instrument the actual implementation.");
const core = await import(pathToFileURL(resolve(cache, "bundle/runtime.mjs")).href);
globalThis.__presentationDigestCalls = 0;
const require = createRequire(new URL("../packages/office/package.json", import.meta.url)), { zlibSync } = require("fflate");
function crc32(bytes) { let crc = 0xffffffff; for (const byte of bytes) { crc ^= byte; for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0); } return (crc ^ 0xffffffff) >>> 0; }
function chunk(type, bytes) { const result = new Uint8Array(bytes.length + 12), view = new DataView(result.buffer); view.setUint32(0, bytes.length); result.set(encoder.encode(type), 4); result.set(bytes, 8); view.setUint32(result.length - 4, crc32(result.subarray(4, result.length - 4))); return result; }
function highDefinitionPng() { const width = 4096, height = 2304, ihdr = new Uint8Array(13), v = new DataView(ihdr.buffer); v.setUint32(0, width); v.setUint32(4, height); ihdr.set([8, 6, 0, 0, 0], 8); const data = zlibSync(new Uint8Array((width * 4 + 1) * height)), parts = [new Uint8Array([137,80,78,71,13,10,26,10]), chunk("IHDR", ihdr), chunk("IDAT", data), chunk("IEND", new Uint8Array())], result = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0)); let at = 0; for (const part of parts) { result.set(part, at); at += part.length; } return result; }
const files = new Map(core.createPresentation({ documentId: "phase4-1-benchmark" })), metadata = JSON.parse(decoder.decode(files.get("metadata.json"))), nativeManifest = JSON.parse(decoder.decode(files.get("manifest.json"))), image = highDefinitionPng(), asset = core.createAssetDescriptor("assets/hd.png", "image/png", image);
metadata.presentation.slides = Array.from({ length: 200 }, (_, i) => ({ slideId: `s-${i}`, rootNodeId: `slide-root-${i}`, layoutId: "layout-blank" }));
metadata.presentation.objects.push(...Array.from({ length: 200 }, (_, i) => [{ kind: "text", nodeId: `text-${i}` }, { kind: "image", nodeId: `picture-${i}` }]).flat());
const slides = Array.from({ length: 200 }, (_, i) => `<section data-node-id="slide-root-${i}" data-office-kind="slide" data-office-story="slide"><div data-node-id="text-${i}" data-office-kind="text" data-office-x="24" data-office-y="24" data-office-width="600" data-office-height="100"><p data-node-id="p-${i}"><span data-node-id="run-${i}">第${i + 1}页 中文ABC𠀀</span></p></div><div data-node-id="picture-${i}" data-office-kind="image" data-office-x="24" data-office-y="150" data-office-width="640" data-office-height="360"><img data-node-id="image-${i}" src="assets/hd.png" alt="4096×2304 CAS image"></div></section>`).join("");
files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")).replace(/<section data-node-id="slide-root-1"[\s\S]*?<\/section>/, slides))); files.set("metadata.json", encoder.encode(JSON.stringify(metadata))); nativeManifest.assets.push(asset); files.set("manifest.json", encoder.encode(JSON.stringify(nativeManifest))); files.set(asset.path, image);
const model = core.openDocument(files, { kind: "presentation" }), empty = { formatVersion: 2, documentId: "phase4-1-benchmark", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }, store = new core.InMemoryChunkStore(empty), cas = await store.putAsset(image, "image/png"), plan = core.createPresentationChunkPlan(model, { assets: { [asset.path]: { ...cas, path: asset.path, mimeType: "image/png", naturalWidth: 4096, naturalHeight: 2304 } } });
await store.writeManifest(core.encodeChunkManifest(plan.manifest)); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, core.encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock)));
const reads = [], ranges = [], originalRead = store.readChunk.bind(store), originalRange = store.readRange.bind(store); store.readChunk = async id => { reads.push(id); return originalRead(id); }; store.readRange = async (...args) => { ranges.push(args); return originalRange(...args); };
const session = core.createPresentationKernelSession({ actorId: "benchmark", store, clientOptions: { inlineFallback: true } });
globalThis.__presentationDigestCalls = 0;
let start = performance.now(); await session.open(); const coldOpenMs = performance.now() - start, coldReads = [...reads], coldMediaReads = ranges.length;
start = performance.now(); await session.loadSlide(149); const coldSlide150Ms = performance.now() - start;
const target = { chunkId: "slide.149", nodeId: "text-149" }, move = [], edit = [], undo = [], redo = [];
for (let i = 0; i < 100; i++) { start = performance.now(); await session.moveObject(target, 24 + i, 24); move.push(performance.now() - start); }
for (let i = 0; i < 100; i++) { start = performance.now(); await session.insertText(target, 0, "测"); edit.push(performance.now() - start); }
for (let i = 0; i < 100; i++) { start = performance.now(); await session.undo(); undo.push(performance.now() - start); }
for (let i = 0; i < 100; i++) { start = performance.now(); await session.redo(); redo.push(performance.now() - start); }
const average = values => values.reduce((a, b) => a + b, 0) / values.length, digestCalls = globalThis.__presentationDigestCalls;
const sourceFiles = [...(await readdir("packages/core/src/presentation-v3")).filter(n => n.endsWith(".ts")).map(n => "packages/core/src/presentation-v3/" + n), "packages/office/src/pptx-chunk-codec.ts", ...["native-residual.ts", "media-codec.ts"].map(n => "packages/office/src/pptx-v3/" + n)].sort(), sourceHash = createHash("sha256"); for (const path of sourceFiles) { sourceHash.update(path + "\0"); sourceHash.update(await readFile(path)); }
const report = { measuredAt: new Date().toISOString(), runtime: process.version, platform: process.platform, architecture: process.arch, cpu: cpus()[0]?.model, execution: "KernelClient inlineFallback (RPC transfer is separately covered by unit integration tests)", workload: { slides: 200, highDefinitionPointers: 200, uniqueCasMedia: 1, naturalWidth: 4096, naturalHeight: 2304, mediaByteLength: image.length, mediaSha256: cas.sha256 }, coldOpenMs, coldReads, coldMediaReads, coldSlide150Ms, targetSlideIndex: 149, targetSlideOrdinal: 150, loadedChunks: session.loadedChunkIds, moveAverageMs: average(move), textEditAverageMs: average(edit), undoAverageMs: average(undo), redoAverageMs: average(redo), hotAssetDigestCalls: digestCalls, hotMediaReadCalls: ranges.length, rawSamples: { move, edit, undo, redo }, thresholds: { coldOpenMs: 150, coldSlide150Ms: 30, moveAverageMs: 2, textEditAverageMs: 2, undoAverageMs: 2, redoAverageMs: 2, hotAssetDigestCalls: 0, coldMediaReads: 0 }, source: { files: sourceFiles, sha256: sourceHash.digest("hex") } };
await session.dispose(); report.assetDigestCallsThroughDispose = globalThis.__presentationDigestCalls; report.disposed = { loadedChunks: session.loadedChunkIds.length, cachedMediaBytes: session.assetCache.residentBytes };
report.passed = coldOpenMs < 150 && coldSlide150Ms < 30 && [report.moveAverageMs, report.textEditAverageMs, report.undoAverageMs, report.redoAverageMs].every(n => n < 2) && coldReads.length === 1 && coldReads[0] === "slide.0" && coldMediaReads === 0 && digestCalls === 0 && report.assetDigestCallsThroughDispose === 0 && ranges.length === 0 && report.disposed.loadedChunks === 0 && report.disposed.cachedMediaBytes === 0;
const reportPath = process.env.DOFFI_PRESENTATION_V3_REPORT;
if (reportPath) await writeFile(reportPath, JSON.stringify(report, null, 2) + "\n");
console.log(JSON.stringify(report, null, 2)); if (!report.passed) process.exitCode = 1;
