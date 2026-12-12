import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import ts from "typescript";
import { expect, it } from "vitest";
import { macosParityBaseline, macosParityCases } from "./manifest.js";

function registeredTests(path: string): { title: string; disabled: boolean }[] {
  const source = ts.createSourceFile(path, readFileSync(resolve(import.meta.dirname, "../..", path), "utf8"), ts.ScriptTarget.Latest, true), tests: { title: string; disabled: boolean }[] = [];
  const visit = (node: ts.Node): void => {
    if (ts.isCallExpression(node) && node.arguments[0] && ts.isStringLiteralLike(node.arguments[0])) {
      let target: ts.Expression = node.expression;
      while (ts.isCallExpression(target)) target = target.expression;
      const methods: string[] = [];
      while (ts.isPropertyAccessExpression(target)) { methods.push(target.name.text); target = target.expression; }
      if (ts.isIdentifier(target) && ["it", "test"].includes(target.text)) tests.push({ title: node.arguments[0].text, disabled: methods.some(method => ["skip", "todo", "fails", "only"].includes(method)) });
    }
    ts.forEachChild(node, visit);
  };
  visit(source); return tests;
}

it("retains executable v3 destinations for every mapped macOS 1:1 regression family", () => {
  expect(macosParityBaseline).toBe("a0573aacf72074ed021a24d457335e855fabadb9");
  expect(new Set(macosParityCases.map(item => item.id)).size).toBe(macosParityCases.length);
  const files = new Map<string, ReturnType<typeof registeredTests>>();
  for (const item of macosParityCases) {
    expect(item.oldPath.length).toBeGreaterThan(0); expect(item.oldCase.length).toBeGreaterThan(0); expect(item.variants).toBeGreaterThan(0);
    if (!files.has(item.newPath)) files.set(item.newPath, registeredTests(item.newPath));
    const registered = files.get(item.newPath)!.filter(test => test.title.includes(item.newCase));
    expect(registered.length, item.id + " has no active test entrypoint").toBeGreaterThan(0);
    expect(registered.every(test => !test.disabled), item.id + " must not be skipped or expected to fail").toBe(true);
  }
});
