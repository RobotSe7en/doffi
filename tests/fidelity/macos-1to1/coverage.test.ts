import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import ts from "typescript";
import { expect, it } from "vitest";
import { macosParityBaseline, macosParityCases } from "./manifest.js";

type RegisteredTest = { title: string; disabled: boolean; checksResult: boolean };

function checksResult(node: ts.Node): boolean {
  if (ts.isCallExpression(node)) {
    const call = node.expression;
    if (ts.isIdentifier(call) && call.text === "checkMacOfficeChrome") return true;
    if (ts.isPropertyAccessExpression(call) && /^to[A-Z]/.test(call.name.text)) {
      let root: ts.Expression = call.expression;
      while (ts.isPropertyAccessExpression(root) || ts.isCallExpression(root)) root = root.expression;
      if (ts.isIdentifier(root) && root.text === "expect") return true;
    }
  }
  return ts.forEachChild(node, checksResult) === true;
}

function registeredTests(path: string): RegisteredTest[] {
  const source = ts.createSourceFile(path, readFileSync(resolve(import.meta.dirname, "../../..", path), "utf8"), ts.ScriptTarget.Latest, true);
  const tests: RegisteredTest[] = [];
  const visit = (node: ts.Node): void => {
    if (ts.isCallExpression(node) && node.arguments[0] && ts.isStringLiteralLike(node.arguments[0])) {
      let target: ts.Expression = node.expression;
      while (ts.isCallExpression(target)) target = target.expression;
      const methods: string[] = [];
      while (ts.isPropertyAccessExpression(target)) { methods.push(target.name.text); target = target.expression; }
      if (ts.isIdentifier(target) && ["it", "test"].includes(target.text)) {
        const callback = node.arguments.find(arg => ts.isArrowFunction(arg) || ts.isFunctionExpression(arg));
        tests.push({
          title: node.arguments[0].text,
          disabled: methods.some(method => ["skip", "todo", "fails", "only"].includes(method)),
          checksResult: !!callback && checksResult(callback),
        });
      }
    }
    ts.forEachChild(node, visit);
  };
  visit(source); return tests;
}

it("retains executable destinations for every mapped macOS 1:1 regression family", () => {
  expect(macosParityBaseline).toBe("a0573aacf72074ed021a24d457335e855fabadb9");
  expect(new Set(macosParityCases.map(item => item.id)).size).toBe(macosParityCases.length);
  const files = new Map<string, ReturnType<typeof registeredTests>>();
  for (const item of macosParityCases) {
    expect(item.oldPath.length).toBeGreaterThan(0); expect(item.oldCase.length).toBeGreaterThan(0); expect(item.variants).toBeGreaterThan(0);
    if (!files.has(item.newPath)) files.set(item.newPath, registeredTests(item.newPath));
    const destinations = [item.newCase, ...("additionalCases" in item ? item.additionalCases : [])];
    for (const title of destinations) {
      const registered = files.get(item.newPath)!.filter(test => test.title.includes(title));
      expect(registered.length, item.id + " has no active test entrypoint for " + title).toBeGreaterThan(0);
      for (const test of registered) {
        expect(test.disabled, item.id + " must not be skipped or expected to fail").toBe(false);
        expect(test.checksResult, item.id + " has no result assertion in " + test.title).toBe(true);
      }
    }
  }
});

it("keeps each desktop Office checklist link paired with its actual test file", () => {
  const root = resolve(import.meta.dirname, "../../..");
  const checklist = readFileSync(resolve(root, "docs/archive/v3-office-parity-checklist.md"), "utf8");
  const lines = readFileSync(resolve(root, "tests/fidelity/macos-1to1/manifest.ts"), "utf8").split("\n");
  const rows = [...checklist.matchAll(/^\| \[(MAC-[\w-]+)\]\(\.\.\/\.\.\/tests\/fidelity\/macos-1to1\/manifest\.ts#L(\d+)\) .*?\]\(\.\.\/\.\.\/(tests\/fidelity\/[^)]+\.test\.ts)\)(.*)$/gm)];
  expect(rows.map(row => row[1])).toEqual(macosParityCases.map(entry => entry.id));
  for (const [index, row] of rows.entries()) {
    const entry = macosParityCases[index]!;
    expect(lines[Number(row[2]) - 1], entry.id).toContain('"' + entry.id + '"');
    expect(row[3], entry.id).toBe(entry.newPath);
    const links = [...row[4]!.matchAll(/\[L(\d+)\]\(https:\/\/github\.com\/RobotSe7en\/doffi\/blob\/([a-f0-9]+)\/([^#]+)#L(\d+)\)/g)];
    expect([...new Set(links.map(link => link[3]))], entry.id).toEqual(entry.oldPath.split(" + "));
    for (const link of links) {
      expect(link[2], entry.id).toBe(macosParityBaseline);
      expect(link[4], entry.id).toBe(link[1]);
    }
    expect(row[4], entry.id).toMatch(/\| (直接|分项|扩展) · .+ \|$/);
  }
});
