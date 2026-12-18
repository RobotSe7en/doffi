import { readFileSync } from "node:fs";
import { join } from "node:path";
import { Ajv2020 } from "ajv/dist/2020.js";
import { expect, test } from "vitest";
import { CONTRACT_NAMES, DocumentError, getContractJsonSchema, parseContract } from "@doffi/core";
import { invalidCases, manifest, repository, validCases } from "../shared/read-only-fixtures.js";

const ajv = new Ajv2020({ strict: true, allErrors: true });
const validators = new Map(CONTRACT_NAMES.map((name) => [name, ajv.compile(getContractJsonSchema(name))]));

test("unlocated workbook comments are allowed only as explicit recovery annotations in both contracts", () => {
  const anchor = { kind: "cells", sheetId: "sheet-1", ranges: [] };
  expect(validators.get("anchor")!(anchor)).toBe(false);
  expect(() => parseContract("anchor", anchor)).toThrow(DocumentError);
  for (const body of [{ instruction: "定位待确认" }, { bodyNodeId: "comment-body" }]) for (const status of ["open", "resolved", "closed", "needs_reanchor"]) {
    const annotations = [{ annotationId: "comment", documentId: "book", baseRevision: 0, anchor, status, ...body }];
    expect(validators.get("annotations")!(annotations)).toBe(status === "needs_reanchor");
    if (status === "needs_reanchor") expect(parseContract("annotations", annotations)).toEqual(annotations);
    else expect(() => parseContract("annotations", annotations)).toThrow(DocumentError);
  }
});

test.each(validCases)("independently validates %s with JSON Schema", (name, input) => {
  const validate = validators.get(name)!;
  expect(validate(input), JSON.stringify(validate.errors)).toBe(true);
});

test.each(invalidCases.map(([name, input], index) => [index, name, input] as const))(
  "JSON Schema rejects invalid case %i (%s)", (_index, name, input) => {
    expect(validators.get(name)!(input)).toBe(false);
  },
);

test.each(["\u2028", "\u2029"])("both validators reject dot segments after %j", (separator) => {
  const validate = validators.get("document-manifest")!;
  for (const suffix of ["../../outside.html", "./outside.html", ".", ".."]) {
    const input = { ...manifest, entrypoint: "a" + separator + "/" + suffix };
    expect(validate(input)).toBe(false);
    expect(() => parseContract("document-manifest", input)).toThrow(DocumentError);
  }
  const canonical = { ...manifest, entrypoint: "a" + separator + "/inside.html" };
  expect(validate(canonical)).toBe(true);
  expect(parseContract("document-manifest", canonical)).toEqual(canonical);
});

test.each(CONTRACT_NAMES)("build artifact %s matches the current source contract", (name) => {
  const path = join(repository, "packages/core/dist/schemas", name + ".json");
  expect(JSON.parse(readFileSync(path, "utf8"))).toEqual(getContractJsonSchema(name));
});

test("schemas have unique versioned identifiers and generation does not share mutable output", () => {
  const ids = CONTRACT_NAMES.map((name) => getContractJsonSchema(name).$id);
  expect(new Set(ids).size).toBe(CONTRACT_NAMES.length);
  const schema = getContractJsonSchema("document-manifest");
  const branches = schema.anyOf as { properties: Record<string, Record<string, unknown>> }[];
  const properties = branches[0]!.properties;
  properties.format!.const = "changed";
  delete (schema as Record<string, unknown>).anyOf;
  expect(getContractJsonSchema("document-manifest")).toHaveProperty("anyOf.0.properties.format.const", "doffi");
});
