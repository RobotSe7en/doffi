import { describe, expect, it } from "vitest";
import { mkdtemp, readFile, rm, writeFile, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { lowerDirectory } from "../../../scripts/build-kernel-worker.mjs";
import { readFileSync } from "node:fs";
import ts from "typescript";
import { checkJavaScriptCompatibility, checkCssCompatibility, checkCompatibility } from "../../../scripts/check-compat.mjs";

describe("ES2019 / FF115 ESR / Chrome109 / LAN HTTP gate", () => {
  const forbidden = ["1n","crypto.subtle.digest('SHA-256', bytes)", "new SharedArrayBuffer(8)", "Atomics.load(view,0)", "navigator.gpu.requestAdapter()", "new VideoDecoder({})", "new VideoEncoder({})", "new ImageDecoder({})", "Object.groupBy(items,key)", "Map.groupBy(items,key)", "Promise.withResolvers()", ...["toSorted", "toSpliced", "toReversed"].map(method => `Array.prototype.${method}.call(values)`), ...["union", "intersection", "difference", "symmetricDifference"].map(method => `Set.prototype.${method}.call(set, other)`)];
  it.each(forbidden)("rejects %s", source => {
    expect(checkJavaScriptCompatibility(source).length).toBeGreaterThan(0);
    expect(checkJavaScriptCompatibility(`// ${source}\nconst text = ${JSON.stringify(source)};`)).toEqual([]);
  });
  it.each(["globalThis.crypto['subtle'].digest(bytes)", "document.defaultView!.crypto.subtle.digest(bytes)", "self['navigator']['gpu']", "const c = crypto; c.subtle.digest(bytes)", "const {subtle: hash} = crypto; hash.digest(bytes)", "const s = new Set(); s.union(other)", "new Set().difference(other)", "[3,1,2].toSorted()", "values.toSpliced(1,1)", "new Array(4).toReversed()", "const {toSorted: sortCopy} = Array.prototype; sortCopy.call(values)"])("rejects alternate access %s", source => expect(checkJavaScriptCompatibility(source).length).toBeGreaterThan(0));
  it("permits supported APIs and unrelated properties", () => {
    expect(checkJavaScriptCompatibility("const x = {subtle: 1, union() {}}; x.union(); crypto.getRandomValues(bytes); new ArrayBuffer(8); Promise.resolve(); Object.keys(x); new Set().has(x); [3,1].slice().sort(); [1,2].slice().reverse(); const own = {toSorted() {return 1}}; own.toSorted();")).toEqual([]);
    expect(checkJavaScriptCompatibility("interface Example { VideoDecoder: string }; type Example2 = { SharedArrayBuffer: boolean };")).toEqual([]);
  });
  it.each([".a{content-visibility:auto}", ".a{content-visibility:visible}", ".a:has(.b){color:red}", ".a { &:hover {color:red} }", ".a { color: red; .b {color:blue} }", ".a { @media screen {color:red} }"])("rejects CSS %s", source => expect(checkCssCompatibility(source).length).toBeGreaterThan(0));
  it.each(["@media screen and (min-width:1px){.a:hover{color:red}}", ".a:hover,.b::before{content:'{ :has( }';color:red}", "/* .a:has(.b){content-visibility:auto} */ .a{display:block}", "@supports(display:grid){@media screen{.a:focus{display:grid}}}", "@keyframes move{from{opacity:0}to{opacity:1}}"])("permits CSS %s", source => expect(checkCssCompatibility(source)).toEqual([]));
  it("scans embedded CSS without mistaking strings or comments for JS APIs", () => {
    expect(checkJavaScriptCompatibility("const sheet = `.a:has(.b){color:red}`;").length).toBeGreaterThan(0);
    expect(checkJavaScriptCompatibility("const sheet = `@media print {.a:hover{color:red}}`;")).toEqual([]);
  });
  it("continues checking CSS after a packed worker's incomplete regex template", () => {
    const fragment = "[0-9]{2})$";
    checkCssCompatibility(".".repeat(fragment.length) + "(");
    expect(checkCssCompatibility(fragment)).toEqual([]);
    expect(checkJavaScriptCompatibility('const suffix = "' + fragment + '"; const css = ".a:has(.b){}"'))
      .toEqual(["inline.ts: CSS :has() is forbidden"]);
  });
  it("passes current sources and generated browser artifacts", () => expect(checkCompatibility()).toEqual([]));
  it("ships self-contained classic ES2019 artifacts", () => {
    for (const file of ["packages/core/dist/worker/kernel-worker.js", "packages/render/dist/browser-script.js"]) {
      const source = readFileSync(file, "utf8"), ast = ts.createSourceFile(file, source, ts.ScriptTarget.ES2019, true, ts.ScriptKind.JS);
      expect(source.startsWith("/*! @license")).toBe(true);
      expect(source).not.toMatch(/\b(?:import|export)\s+(?:\{|\*|default|[a-z_$]+\s+from)/i);
      const newer: ts.Node[] = [];
      function visit(node: ts.Node): void {
        if (ts.isPropertyAccessChain(node) || ts.isElementAccessChain(node) || ts.isCallChain(node) || ts.isBinaryExpression(node) && node.operatorToken.kind === ts.SyntaxKind.QuestionQuestionToken || ts.isPrivateIdentifier(node)) newer.push(node);
        ts.forEachChild(node, visit);
      }
      visit(ast); expect(newer).toEqual([]);
    }
  });
  it("lowers clean and changed files while leaving unchanged emitted files untouched", async () => {
    const directory = await mkdtemp(join(tmpdir(), "doffi-es2019-incremental-"));
    const emit = async (name: string, value: string): Promise<void> => {
      const emitted = ts.transpileModule(`export const value = input?.name ?? "${value}";`, { fileName: name + ".ts", compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.ESNext, sourceMap: true, inlineSources: true } });
      await writeFile(join(directory, name + ".js"), emitted.outputText); await writeFile(join(directory, name + ".js.map"), emitted.sourceMapText!);
    };
    try {
      await emit("first", "one"); await emit("second", "two");
      const root = pathToFileURL(directory + "/");
      expect(await lowerDirectory(root)).toEqual({ changed: 2, skipped: 0 });
      const original = await readFile(join(directory, "first.js"), "utf8"), before = await stat(join(directory, "first.js"));
      expect(original).not.toMatch(/\?\.|\?\?/);
      expect(await lowerDirectory(root)).toEqual({ changed: 0, skipped: 2 });
      expect((await stat(join(directory, "first.js"))).mtimeMs).toBe(before.mtimeMs);
      await emit("first", "changed"); expect(await lowerDirectory(root)).toEqual({ changed: 1, skipped: 1 });
      expect(await readFile(join(directory, "first.js"), "utf8")).toContain("changed");
      expect(await readFile(join(directory, "first.js"), "utf8")).not.toMatch(/\?\.|\?\?/);
    } finally { await rm(directory, { recursive: true, force: true }); }
  });

});
