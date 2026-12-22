import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, expect, test } from "vitest";
import { checkBoundaries, checkDeclarations } from "../../../scripts/check-boundaries.mjs";

const temporary: string[] = [];
const layout = ["packages/core", "packages/render", "packages/editor", "packages/office", "packages/node", "apps/playground"];

function fixture(project: string, source: string, dependencies: Record<string, string> = {}) {
  const root = mkdtempSync(join(tmpdir(), "doffi-boundaries-"));
  temporary.push(root);
  for (const path of layout) {
    const directory = join(root, path);
    mkdirSync(join(directory, "src"), { recursive: true });
    writeFileSync(join(directory, "src/index.ts"), path === project ? source : "export {};\n");
    writeFileSync(join(directory, "package.json"), JSON.stringify({
      name: "@doffi/" + path.split("/").at(-1),
      exports: { ".": { import: "./dist/index.js", types: "./dist/index.d.ts" } },
      dependencies: path === project ? dependencies : {},
    }));
  }
  return root;
}

afterEach(() => {
  for (const path of temporary.splice(0)) rmSync(path, { recursive: true, force: true });
});

test("accepts a public import along the allowed dependency direction", () => {
  const root = fixture("packages/editor", 'export { DocumentError } from "@doffi/core";', {
    "@doffi/core": "workspace:*",
  });
  expect(checkBoundaries(root)).toEqual([]);
});

test("rejects a reverse dependency even when no source imports it yet", () => {
  const root = fixture("packages/core", "export {};", { "@doffi/editor": "workspace:*" });
  expect(checkBoundaries(root)).toEqual(expect.arrayContaining([expect.stringContaining("Forbidden dependency")]));
});

test.each([
  ['export type { Hidden } from "@doffi/core/dist/index.js";', { "@doffi/core": "workspace:*" }, "public export"],
  ['import "../../core/src/index.js";', {}, "Relative import leaves"],
  ['import "@doffi/core";', {}, "Undeclared runtime dependency"],
  ['import "node:fs";', {}, "Node builtin"],
  ['void import("fs/promises");', {}, "Node builtin"],
  ['void import("./" + "hidden.js");', {}, "string literals"],
] as const)("rejects an unsafe browser-module import: %s", (source, dependencies, message) => {
  const root = fixture("packages/editor", source, dependencies);
  expect(checkBoundaries(root).some((value) => value.includes(message))).toBe(true);
});

test("rejects a UI dependency in the portable document core", () => {
  const root = fixture("packages/core", 'import "react";', { react: "19.3.1" });
  expect(checkBoundaries(root).some((value) => value.includes("Host or UI dependency"))).toBe(true);
});

test.each(["docx", "pptxgenjs", "exceljs", "@tiptap/core", "prosemirror-view", "@lexical/react", "slate", "quill", "echarts", "chart.js"])("rejects third-party conversion/editing dependency %s before it is imported", (name) => {
  const root = fixture("packages/editor", "export {};", { [name]: "1.0.0" });
  expect(checkBoundaries(root).some((value) => value.includes("Third-party Office converter or editor is forbidden"))).toBe(true);
});

test.each(["fflate", "saxes", "parse5", "css-tree", "@noble/hashes", "zod"])("allows a declared general-purpose primitive %s", (name) => {
  const root = fixture("packages/office", "export {};", { [name]: "1.0.0" });
  expect(checkBoundaries(root)).toEqual([]);
});

test.each(["@doffi/core/internal", "@doffi/render/internal"])("excludes %s from Playground", specifier => {
  const root = fixture("apps/playground", 'void import("' + specifier + '");');
  expect(checkBoundaries(root)).toContainEqual(expect.stringContaining("Unauthorized internal"));
});

test.each(['export * from "./other.js";', 'export type { Model } from "./internal.js";'])("rejects unsafe root exports %s", source => {
  expect(checkBoundaries(fixture("packages/core", source))).not.toEqual([]);
});

test("follows relative declaration paths and indirect exported signatures", () => {
  const root = fixture("packages/core", ""), directory = join(root, "packages/core");
  mkdirSync(join(directory, "dist"));
  writeFileSync(join(directory, "package.json"), JSON.stringify({ type: "module", exports: {
    ".": { types: "./dist/index.d.ts" }, "./internal": { types: "./dist/internal.d.ts" },
  } }));
  writeFileSync(join(directory, "dist/internal.d.ts"), 'export { Details } from "./model.js";');
  writeFileSync(join(directory, "dist/model.d.ts"), "export interface Details { id: string }");
  writeFileSync(join(directory, "dist/index.d.ts"), 'export type { Result } from "./contract.js";');
  const contract = join(directory, "dist/contract.d.ts");
  writeFileSync(contract, 'import type { Details as Alias } from "./model.js"; export interface Result { read(): Promise<Alias> }');
  expect(checkDeclarations([directory])).toContainEqual(expect.stringContaining("Internal signature"));
  writeFileSync(contract, 'import type { Details } from "./nested/../internal.js"; export type Result = string;');
  expect(checkDeclarations([directory])).toContainEqual(expect.stringContaining("references"));
  writeFileSync(join(directory, "dist/barrel.d.ts"), 'export * as api from "./internal.js";');
  writeFileSync(join(directory, "dist/index.d.ts"), 'export { api } from "./barrel.js";');
  expect(checkDeclarations([directory])).toContainEqual(expect.stringContaining("references"));
});
