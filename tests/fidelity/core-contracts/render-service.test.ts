import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { nativeStore } from "../shared/v3-fixtures.js";

it("resolves the managed rendering bundle independently of the caller working directory", async () => {
  const original = process.cwd(), directory = await mkdtemp(join(tmpdir(), "doffi-render-cwd-"));
  const browserExecutable = resolveLocalBrowserExecutable();
  try {
    process.chdir(directory);
    for (const kind of ["docx", "xlsx", "pptx"] as const) {
      const store = await nativeStore(kind), lifecycle: string[] = [];
      const output = await renderToPdfPng(store, { ...(browserExecutable ? { browserExecutable } : {}), timeoutMs: 30000, maxPixels: 256 * 1024 * 1024, onLifecycle: event => lifecycle.push(event) });
      expect(Buffer.from(output.bytes).subarray(0, 5).toString()).toBe("%PDF-");
      expect(output.report.pages.length).toBeGreaterThan(0);
      expect(lifecycle).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
    }
  } finally { process.chdir(original); await rm(directory, { recursive: true, force: true }); }
}, 120000);
