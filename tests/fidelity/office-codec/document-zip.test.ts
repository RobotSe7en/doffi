import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession } from "@doffi/core";
import { readDocumentZip, writeDocumentZip, writeDocumentZipAsync } from "../../../packages/office/src/document-zip.js";
import { importXlsxToChunkedPackage } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";

it("writes explicitly requested native OPC containers through the public bounded writer", async () => {
  const original = new Uint8Array(await readFile(new URL("../../../examples/xlsx/02-styles-dates.xlsx", import.meta.url))), parts = readDocumentZip(original);
  expect(() => writeDocumentZip(parts)).toThrow();
  for (const bytes of [writeDocumentZip(parts, { container: "opc" }), await writeDocumentZipAsync(parts, { container: "opc" })]) {
    const store = new InMemoryWorkbookChunkStore(); await importXlsxToChunkedPackage(bytes, store, { documentId: "workbook" });
    const session = createWorkbookKernelSession({ store, actorId: "zip-reopen", clientOptions: { inlineFallback: true } }); await session.open();
    expect(session.getStyles().workbook.styles.length).toBeGreaterThan(1); expect(session.getStyles().workbook.sheets.length).toBeGreaterThan(0); await session.dispose();
  }
  expect(() => writeDocumentZip(parts, { container: "opc", maxZipBytes: 16 })).toThrow();
  expect(() => writeDocumentZip(new Map([["../unsafe.xml", new Uint8Array()]]), { container: "opc" })).toThrow();
  expect(() => writeDocumentZip(parts, { container: "unknown" as never })).toThrow();
});

it("rejects historical workbook ZIP writes without changing native OPC support", async () => {
  const manifest = { format: "doffi", formatVersion: 1, kind: "workbook", documentId: "v1", revision: 0,
    chunks: [], styles: [], metadata: "metadata.json", annotations: "annotations.json", assets: [] };
  const files = new Map([["manifest.json", new TextEncoder().encode(JSON.stringify(manifest))]]);
  expect(() => writeDocumentZip(files)).toThrowError(expect.objectContaining({ code: "UnsupportedFormat" }));
  await expect(writeDocumentZipAsync(files)).rejects.toMatchObject({ code: "UnsupportedFormat" });
});
