import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { describe, expect, it } from "vitest";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { detectOfficeKind } from "../../../packages/node/src/chunked/codec.js";
const cli = fileURLToPath(new URL("../../../packages/node/dist/cli.js", import.meta.url)), native = fileURLToPath(new URL("../../../examples/docx/08-comments-revisions.docx", import.meta.url));
const run = (args: string[], input?: Uint8Array): Buffer => execFileSync(process.execPath, [cli, ...args], { ...(input ? { input } : {}), maxBuffer: 64 * 1024 * 1024 });
describe("Node v3 bounded one-shot CLI", () => {
    it("prints the six v3 commands for help and no arguments", () => {
        const help = run(["--help"]).toString();
        for (const name of ["outline", "chunk", "import", "export", "compact", "render"])
            expect(help).toContain(name);
        expect(help).not.toContain("V1");
        expect(run([]).toString()).toBe(help);
    });
    it("runs import/outline/chunk/export/compact through explicit paths", async () => {
        const dir = await mkdtemp(join(tmpdir(), "doffi-node-v3-"));
        try {
            const pkg = join(dir, "package.json"), docx = join(dir, "output.docx"), compacted = join(dir, "compacted.json");
            run(["import", "--input", native, "--output", pkg, "--document-id", "cli"]);
            const outline = JSON.parse(run(["outline", "--input", pkg]).toString());
            expect(outline.documentId).toBe("cli");
            const chunk = JSON.parse(run(["chunk", "--input", pkg, "--selector", JSON.stringify({ chunkIds: [outline.chunks[0].chunkId] })]).toString());
            expect(chunk.chunks).toHaveLength(1);
            run(["export", "--input", pkg, "--output", docx]);
            expect(detectOfficeKind(new Uint8Array(await readFile(docx)))).toBe("docx");
            run(["compact", "--input", pkg, "--vector", JSON.stringify(outline.versionVector), "--output", compacted]);
            expect(JSON.parse((await readFile(compacted)).toString()).format).toBe("doffi-chunked-envelope");
        }
        finally {
            await rm(dir, { recursive: true, force: true });
        }
    });
    it("accepts raw native stdin and returns only bounded envelope JSON on stdout", async () => { const raw = await readFile(native), out = run(["import", "--document-id", "stdio"], raw); expect(JSON.parse(out.toString()).format).toBe("doffi-chunked-envelope"); expect(() => run(["import", "--max-bytes", "1"], raw)).toThrow(); });
});

it("reports malformed package, selector, vector and render configuration JSON as typed CLI errors", () => {
  const envelope = run(["import", "--input", native]);
  for (const [args, input, code, config] of [
    [["outline"], Buffer.from("{broken"), "InvalidDocument", undefined],
    [["chunk", "--selector", "{broken"], envelope, "InvalidOperation", undefined],
    [["compact", "--vector", "{broken"], envelope, "InvalidOperation", undefined],
    [["render"], envelope, "InvalidOperation", "{broken"],
  ] as const) {
    const result = spawnSync(process.execPath, [cli, ...args], { input, encoding: "utf8", env: { ...process.env, ...(config ? { DOFFI_CONVERSION_CONFIG: config } : {}) } });
    expect(result.status).toBe(1); expect(result.stdout).toBe("");
    expect(JSON.parse(result.stderr)).toMatchObject({ code });
  }
});

it("enforces the render host output budget inside the child even with a larger CLI and input budget", () => {
  const browserExecutable = resolveLocalBrowserExecutable();
  const config = { converter: { ...(browserExecutable ? { browserExecutable } : {}), maxInputBytes: 4 * 1024 * 1024, maxOutputBytes: 1 } };
  const result = spawnSync(process.execPath, [cli, "render", "--input", native, "--max-bytes", String(8 * 1024 * 1024)], { encoding: "utf8", env: { ...process.env, DOFFI_CONVERSION_CONFIG: JSON.stringify(config) }, timeout: 30000 });
  expect(result.error).toBeUndefined(); expect(result.status).toBe(1); expect(result.stdout).toBe("");
  expect(JSON.parse(result.stderr)).toMatchObject({ code: "ResourceLimitExceeded", message: expect.stringMatching(/output/i) });
});
