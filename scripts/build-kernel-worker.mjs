import { fileURLToPath } from "node:url";
import { readFile, readdir, writeFile, stat } from "node:fs/promises";
import { build } from "vite";
import ts from "typescript";
import { createHash } from "node:crypto";
import { resolve } from "node:path";

const root = new URL("../", import.meta.url);
const loweringOptions = { target: ts.ScriptTarget.ES2019, module: ts.ModuleKind.ESNext, jsx: ts.JsxEmit.ReactJSX, verbatimModuleSyntax: true, isolatedModules: true, useDefineForClassFields: true, importHelpers: false, noEmitHelpers: false, sourceMap: true, inlineSources: true, newLine: ts.NewLineKind.LineFeed };
const transformConfig = JSON.stringify([ts.version, loweringOptions]);

// tsc retains strict development targets; emitted browser libraries are lowered
// once per changed source/output. Source maps carry the compiler/configuration
// and emitted-file signature; a fresh tsc map invalidates it automatically.
export async function lowerDirectory(directory, counts = { changed: 0, skipped: 0 }) {
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const file = new URL(entry.name + (entry.isDirectory() ? "/" : ""), directory);
    if (entry.isDirectory()) { await lowerDirectory(file, counts); continue; }
    if (!entry.name.endsWith(".js") || entry.name === "browser-script.js" || entry.name === "kernel-worker.js" || entry.name === "workbook-worker.js") continue;
    const mapFile = new URL(file.href + ".map");
    let previousMap;
    try { previousMap = JSON.parse(await readFile(mapFile, "utf8")); } catch { /* Generated IIFE files have no external map. */ }
    if (!previousMap?.sourcesContent?.[0] || previousMap.sources.length !== 1) throw new Error("Browser library output needs its original inline TS source map: " + fileURLToPath(file));
    const sourceHash = createHash("sha256").update(previousMap.sourcesContent[0]).digest("hex"), outputStat = await stat(file);
    const cached = previousMap.x_doffi_es2019;
    if (cached?.config === transformConfig && cached.sourceHash === sourceHash && cached.mtimeMs === outputStat.mtimeMs && cached.size === outputStat.size) { counts.skipped++; continue; }
    // Re-emit the checked original TS rather than repeatedly transpiling output.
    // TS inlines required helpers; Oxc's isolated transformer imports a runtime
    // helper package which is intentionally absent from these SDK packages.
    const sourceName = previousMap.sources[0], result = ts.transpileModule(previousMap.sourcesContent[0], {
      fileName: sourceName, compilerOptions: loweringOptions,
    });
    const map = JSON.parse(result.sourceMapText); map.file = entry.name; map.sources = previousMap.sources; map.sourcesContent = previousMap.sourcesContent;
    await writeFile(file, result.outputText.replace(/\n?\/\/# sourceMappingURL=.*$/m, "") + "\n//# sourceMappingURL=" + entry.name + ".map\n");
    const emitted = await stat(file); map.x_doffi_es2019 = { config: transformConfig, sourceHash, mtimeMs: emitted.mtimeMs, size: emitted.size };
    await writeFile(mapFile, JSON.stringify(map)); counts.changed++;
  }
  return counts;
}
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const notice = await readFile(new URL("NOTICE", root), "utf8"), counts = { changed: 0, skipped: 0 };
  for (const name of process.argv.includes("--core-only") ? ["core"] : ["core", "render", "editor", "office"]) await lowerDirectory(new URL(`packages/${name}/dist/`, root), counts);
  console.log(`ES2019 libraries: ${counts.changed} changed, ${counts.skipped} unchanged.`);
  await build({ configFile: false, logLevel: "error", build: {
    emptyOutDir: false, target: "es2019",
    outDir: fileURLToPath(new URL("packages/core/dist/worker/", root)),
    rolldownOptions: { output: { banner: "/*! @license\n" + notice + "\n*/", comments: { legal: true } } },
    lib: { entry: fileURLToPath(new URL("packages/core/src/worker/kernel-worker-entry.ts", root)), formats: ["iife"], name: "DoffiKernelWorker", fileName: () => "kernel-worker.js" },
  } });

  await build({ configFile: false, logLevel: "error", build: {
    emptyOutDir: false, target: "es2019",
    outDir: fileURLToPath(new URL("packages/core/dist/workbook/columnar/", root)),
    rolldownOptions: { output: { banner: "/*! @license\n" + notice + "\n*/", comments: { legal: true } } },
    lib: { entry: fileURLToPath(new URL("packages/core/src/workbook/columnar/worker-entry.ts", root)), formats: ["iife"], name: "DoffiWorkbookWorker", fileName: () => "workbook-worker.js" },
  } });
}
