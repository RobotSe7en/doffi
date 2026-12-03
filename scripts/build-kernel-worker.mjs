import { fileURLToPath } from "node:url";
import { readFile, readdir, writeFile } from "node:fs/promises";
import { build } from "vite";
import ts from "typescript";

const root = new URL("../", import.meta.url);
const notice = await readFile(new URL("NOTICE", root), "utf8");
// tsc retains strict development targets; emitted browser libraries are lowered
// after every build, including incremental builds that did not emit a file.
async function lowerDirectory(directory) {
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const file = new URL(entry.name + (entry.isDirectory() ? "/" : ""), directory);
    if (entry.isDirectory()) { await lowerDirectory(file); continue; }
    if (!entry.name.endsWith(".js") || entry.name === "browser-script.js" || entry.name === "kernel-worker.js") continue;
    const mapFile = new URL(file.href + ".map");
    let previousMap;
    try { previousMap = JSON.parse(await readFile(mapFile, "utf8")); } catch { /* Generated IIFE files have no external map. */ }
    if (!previousMap?.sourcesContent?.[0] || previousMap.sources.length !== 1) throw new Error("Browser library output needs its original inline TS source map: " + fileURLToPath(file));
    // Re-emit the checked original TS rather than repeatedly transpiling output.
    // TS inlines required helpers; Oxc's isolated transformer imports a runtime
    // helper package which is intentionally absent from these SDK packages.
    const sourceName = previousMap.sources[0], result = ts.transpileModule(previousMap.sourcesContent[0], {
      fileName: sourceName, compilerOptions: { target: ts.ScriptTarget.ES2019, module: ts.ModuleKind.ESNext, jsx: ts.JsxEmit.ReactJSX, verbatimModuleSyntax: true, isolatedModules: true, useDefineForClassFields: true, importHelpers: false, noEmitHelpers: false, sourceMap: true, inlineSources: true, newLine: ts.NewLineKind.LineFeed },
    });
    const map = JSON.parse(result.sourceMapText); map.file = entry.name; map.sources = previousMap.sources; map.sourcesContent = previousMap.sourcesContent;
    await writeFile(file, result.outputText.replace(/\n?\/\/# sourceMappingURL=.*$/m, "") + "\n//# sourceMappingURL=" + entry.name + ".map\n");
    await writeFile(mapFile, JSON.stringify(map));
  }
}
for (const name of process.argv.includes("--core-only") ? ["core"] : ["core", "render", "editor", "office"]) await lowerDirectory(new URL(`packages/${name}/dist/`, root));
await build({ configFile: false, logLevel: "error", build: {
  emptyOutDir: false, target: "es2019",
  outDir: fileURLToPath(new URL("packages/core/dist/worker/", root)),
  rolldownOptions: { output: { banner: "/*! @license\n" + notice + "\n*/", comments: { legal: true } } },
  lib: { entry: fileURLToPath(new URL("packages/core/src/worker/kernel-worker-entry.ts", root)), formats: ["iife"], name: "DoffiKernelWorker", fileName: () => "kernel-worker.js" },
} });
