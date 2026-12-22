import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { expect, it } from "vitest";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { mkdtemp, readFile, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { writeChunkedPackageEnvelope } from "../../../packages/node/src/chunked/package-io.js";
import { nativeStore } from "../shared/v3-fixtures.js";
it("renders one PNG through the one-shot CLI and exits after closing Chromium", async () => { const dir = await mkdtemp(join(tmpdir(), "doffi-node-v3-cli-render-")); try {
    const input = join(dir, "package.json"), output = join(dir, "page.png"), store = await nativeStore("docx");
    await writeFile(input, JSON.stringify(await writeChunkedPackageEnvelope(store)));
    const env = { ...process.env }; delete env.DOFFI_CHROMIUM_EXECUTABLE;
    const browser = resolveLocalBrowserExecutable(), result = await promisify(execFile)(process.execPath, [fileURLToPath(new URL("../../../packages/node/dist/cli.js", import.meta.url)), "render", "--input", input, "--output", output, "--format", "png", "--page", "0"], { env: { ...env, ...browser ? { DOFFI_BROWSER_EXECUTABLE: browser } : {} }, timeout: 30000 });
    expect(result.stdout).toBe("");
    expect(result.stderr).toBe("");
    expect([...new Uint8Array(await readFile(output)).subarray(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
}
finally {
    await rm(dir, { recursive: true, force: true });
} });
