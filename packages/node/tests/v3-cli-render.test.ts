import { expect, it } from "vitest";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { mkdtemp, readFile, writeFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { existsSync } from "node:fs";
import { writeChunkedPackageEnvelope } from "../src/v3/package-io.js";
import { nativeStore } from "./v3-fixtures.js";
it("renders one PNG through the one-shot CLI and exits after closing Chromium", async () => { const dir = await mkdtemp(join(tmpdir(), "doffi-node-v3-cli-render-")); try {
    const input = join(dir, "package.json"), output = join(dir, "page.png"), store = await nativeStore("docx");
    await writeFile(input, JSON.stringify(await writeChunkedPackageEnvelope(store)));
    const browser = process.env.DOFFI_BROWSER_EXECUTABLE ?? process.env.DOFFI_CHROMIUM_EXECUTABLE ?? (existsSync("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome") ? "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome" : undefined), result = await promisify(execFile)(process.execPath, [fileURLToPath(new URL("../dist/cli.js", import.meta.url)), "render", "--input", input, "--output", output, "--format", "png", "--page", "0"], { env: { ...process.env, ...browser ? { DOFFI_CHROMIUM_EXECUTABLE: browser } : {} }, timeout: 30000 });
    expect(result.stdout).toBe("");
    expect(result.stderr).toBe("");
    expect([...new Uint8Array(await readFile(output)).subarray(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
}
finally {
    await rm(dir, { recursive: true, force: true });
} });
