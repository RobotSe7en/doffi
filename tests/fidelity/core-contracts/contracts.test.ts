import { expect, it } from "vitest";
import { CONTRACT_NAMES, DocumentError, getContractJsonSchema, parseContract } from "../../../packages/core/src/index.js";
import { createWordDocumentSource, openDocument } from "../../../packages/core/src/internal.js";
import type { ContractName } from "../../../packages/core/src/index.js";
it("exports only the seven live format and error schemas", () => {
  expect(CONTRACT_NAMES).toEqual(["asset-descriptor", "document-manifest", "document-metadata", "anchor", "annotation", "annotations", "document-error"]);
  for (const name of CONTRACT_NAMES) {
    const schema = getContractJsonSchema(name); expect(schema.$schema).toBe("https://json-schema.org/draft/2020-12/schema"); expect(schema.$id).toMatch(/^urn:doffi:contract:/);
  }
  expect(() => getContractJsonSchema("document-transaction" as ContractName)).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
});
it("validates external format metadata and rejects malformed or unsupported envelopes", () => {
  const { manifest, metadata } = openDocument(createWordDocumentSource({ documentId: "schema-regression" }), { kind: "document" }).snapshot();
  expect(parseContract("document-manifest", manifest).documentId).toBe("schema-regression");
  expect(parseContract("document-metadata", metadata)).toEqual(metadata);
  expect(() => parseContract("document-manifest", { ...manifest, formatVersion: 99 })).toThrowError(expect.objectContaining({ code: "UnsupportedVersion" }));
  expect(() => parseContract("document-manifest", { ...manifest, format: "other" })).toThrowError(expect.objectContaining({ code: "UnsupportedFormat" }));
  expect(() => parseContract("asset-descriptor", { path: "../private", mimeType: "image/png", sha256: "a".repeat(64) })).toThrowError(DocumentError);
  expect(parseContract("document-error", { code: "InvalidDocument", message: "Invalid source", details: [] })).toEqual({ code: "InvalidDocument", message: "Invalid source", details: [] });
});
