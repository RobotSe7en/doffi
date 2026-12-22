import { resolve } from "node:path";
import { build } from "vite";
import { createWordV3Browser } from "../shared/word-browser-harness.mjs";
/** The native-font harness supplies real browser/font loading; both editors
 * and renderers resolve to the current source rather than stale built packages. */
export async function createMacosWordBrowser() {
  const harness = await createWordV3Browser();
  try {
    const result = await build({ configFile: false, logLevel: "error", resolve: { alias: [
      { find: "@doffi/core/internal", replacement: resolve("packages/core/src/internal.ts") },
      { find: "@doffi/core", replacement: resolve("packages/core/src/index.ts") },
      { find: "@doffi/render", replacement: resolve("packages/render/src/index.ts") },
    ] }, build: { write: false, target: "es2019", minify: false, lib: { entry: resolve("packages/editor/src/editors/word/index.ts"), formats: ["iife"], name: "WordEditorController" } } });
    const output = Array.isArray(result) ? result[0] : result;
    if (!output || !("output" in output)) throw new Error("No current v3 editor bundle.");
    const chunk = output.output.find(item => item.type === "chunk");
    if (!chunk || chunk.type !== "chunk") throw new Error("No current v3 editor code.");
    await harness.page.addScriptTag({ content: chunk.code }); return harness;
  } catch (error) { await harness.close(); throw error; }
}
