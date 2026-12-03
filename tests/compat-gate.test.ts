import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import ts from "typescript";
import { checkJavaScriptCompatibility, checkCssCompatibility, checkCompatibility } from "../scripts/check-compat.mjs";

describe("ES2019 / FF115 ESR / Chrome109 / LAN HTTP gate", () => {
  const forbidden = ["crypto.subtle.digest('SHA-256', bytes)", "new SharedArrayBuffer(8)", "Atomics.load(view,0)", "navigator.gpu.requestAdapter()", "new VideoDecoder({})", "new VideoEncoder({})", "new ImageDecoder({})", "Object.groupBy(items,key)", "Map.groupBy(items,key)", "Promise.withResolvers()", ...["union", "intersection", "difference", "symmetricDifference"].map(method => `Set.prototype.${method}.call(set, other)`)];
  it.each(forbidden)("rejects %s", source => {
    expect(checkJavaScriptCompatibility(source).length).toBeGreaterThan(0);
    expect(checkJavaScriptCompatibility(`// ${source}\nconst text = ${JSON.stringify(source)};`)).toEqual([]);
  });
  it.each(["globalThis.crypto['subtle'].digest(bytes)", "document.defaultView!.crypto.subtle.digest(bytes)", "self['navigator']['gpu']", "const c = crypto; c.subtle.digest(bytes)", "const {subtle: hash} = crypto; hash.digest(bytes)", "const s = new Set(); s.union(other)", "new Set().difference(other)"])("rejects alternate access %s", source => expect(checkJavaScriptCompatibility(source).length).toBeGreaterThan(0));
  it("permits supported APIs and unrelated properties", () => {
    expect(checkJavaScriptCompatibility("const x = {subtle: 1, union() {}}; x.union(); crypto.getRandomValues(bytes); new ArrayBuffer(8); Promise.resolve(); Object.keys(x); new Set().has(x);")).toEqual([]);
    expect(checkJavaScriptCompatibility("interface Example { VideoDecoder: string }; type Example2 = { SharedArrayBuffer: boolean };")).toEqual([]);
  });
  it.each([".a{content-visibility:auto}", ".a{content-visibility:visible}", ".a:has(.b){color:red}", ".a { &:hover {color:red} }", ".a { color: red; .b {color:blue} }", ".a { @media screen {color:red} }"])("rejects CSS %s", source => expect(checkCssCompatibility(source).length).toBeGreaterThan(0));
  it.each(["@media screen and (min-width:1px){.a:hover{color:red}}", ".a:hover,.b::before{content:'{ :has( }';color:red}", "/* .a:has(.b){content-visibility:auto} */ .a{display:block}", "@supports(display:grid){@media screen{.a:focus{display:grid}}}", "@keyframes move{from{opacity:0}to{opacity:1}}"])("permits CSS %s", source => expect(checkCssCompatibility(source)).toEqual([]));
  it("scans embedded CSS without mistaking strings or comments for JS APIs", () => {
    expect(checkJavaScriptCompatibility("const sheet = `.a:has(.b){color:red}`;").length).toBeGreaterThan(0);
    expect(checkJavaScriptCompatibility("const sheet = `@media print {.a:hover{color:red}}`;")).toEqual([]);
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
});
