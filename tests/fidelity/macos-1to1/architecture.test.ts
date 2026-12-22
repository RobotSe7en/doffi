import { readFileSync, readdirSync } from "node:fs";
import { resolve } from "node:path";
import ts from "typescript";
import { expect, it } from "vitest";

const root = resolve(import.meta.dirname, "../../..");
function sources(directory: string): string[] {
  return readdirSync(resolve(root, directory), { withFileTypes: true }).flatMap(entry => entry.isDirectory() ? sources(directory + "/" + entry.name) : /\.[cm]?[jt]sx?$/.test(entry.name) ? [directory + "/" + entry.name] : []);
}

it("keeps the macOS parity implementation and fixtures on current v3 entrypoints without resurrecting a V1 editing runtime", () => {
  const directories = ["packages/core/src/word", "packages/core/src/kernel", "packages/core/src/presentation", "packages/editor/src/editors/word", "packages/editor/src/react-workbench/word", "packages/render/src/word", "packages/editor/src/editors/presentation", "packages/render/src/presentation/stage", "tests/fidelity/macos-1to1"];
  const files = ["tests/fidelity/core-contracts/kernel-item-point-anchors.test.ts", "tests/fidelity/shared/word-v3-parity-fixture.ts", "tests/fidelity/workbench-parity/word-v3-default-template.test.ts", "tests/fidelity/workbench-parity/word-v3-auto-text.test.ts", "tests/fidelity/workbench-parity/word-v3-auto-text-browser.test.ts", "tests/fidelity/workbench-parity/word-v3-compare-document.test.ts", "apps/playground/src/WordV3Playground.tsx", "apps/playground/src/word-v3-comparison.ts", ...directories.flatMap(sources)];
  const retired = new Set(["createDocumentSession", "DocumentSession", "DocumentTextEditor", "mountDocumentTextEditor", "createDocumentPreview", "mountWordWorkbench", "mountWorkbookWorkbench", "mountPresentationWorkbench"]);
  const violations: string[] = [];
  for (const file of files) {
    const syntax = ts.createSourceFile(file, readFileSync(resolve(root, file), "utf8"), ts.ScriptTarget.Latest, true);
    const visit = (node: ts.Node): void => {
      if (ts.isImportDeclaration(node) && ts.isStringLiteral(node.moduleSpecifier)) {
        const from = node.moduleSpecifier.text;
        if (/(?:\/session(?:\/|$)|\/rich-text(?:\.js|$)|\/react-office(?:\/|$)|\.cache\/.*(?:v1|a0573aac))/i.test(from)) violations.push(file + ": " + from);
        if (node.importClause?.namedBindings && ts.isNamedImports(node.importClause.namedBindings)) for (const binding of node.importClause.namedBindings.elements) if (retired.has((binding.propertyName ?? binding.name).text)) violations.push(file + ": " + (binding.propertyName ?? binding.name).text);
      }
      if (ts.isCallExpression(node) && ts.isIdentifier(node.expression) && retired.has(node.expression.text)) violations.push(file + ": " + node.expression.text);
      ts.forEachChild(node, visit);
    };
    visit(syntax);
  }
  expect(violations).toEqual([]);
});
