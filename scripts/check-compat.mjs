import { readFileSync, readdirSync, existsSync } from "node:fs";
import { createRequire } from "node:module";
import { relative, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import ts from "typescript";
const require = createRequire(new URL("../packages/core/package.json", import.meta.url));
const css = require("css-tree");
const repositoryRoot = fileURLToPath(new URL("../", import.meta.url));
const bannedGlobals = new Set(["SharedArrayBuffer", "Atomics", "VideoDecoder", "VideoEncoder", "ImageDecoder"]);
const bannedStatic = new Set(["crypto.subtle", "navigator.gpu", "Object.groupBy", "Map.groupBy", "Promise.withResolvers"]);
const arrayMethods = new Set(["toSorted", "toSpliced", "toReversed"]);
const setMethods = new Set(["union", "intersection", "difference", "symmetricDifference"]);
/** @param {string} source @param {string} [file] @returns {string[]} */
export function checkCssCompatibility(source, file = "inline.css") {
  const violations = [], report = rule => violations.push(`${file}: ${rule}`);
  const clean = source.replace(/"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|\/\*[\s\S]*?\*\//g, token => token.startsWith("/*") ? "" : token);
  const tokens = clean.replace(/"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'/g, '""');
  if (/(?:^|[;{\s])content-visibility\s*:/i.test(tokens)) report("CSS content-visibility is forbidden");
  if (/:has\s*\(/i.test(tokens)) report("CSS :has() is forbidden");
  // css-tree deliberately preserves some unsupported nested declarations as Raw.
  // Track rule blocks too, excluding quoted content and function arguments.
  const blocks = []; let start = 0, parens = 0;
  for (let index = 0; index < tokens.length; index++) {
    const char = tokens[index];
    if (char === "(") parens++;
    else if (char === ")") parens--;
    else if (!parens && char === "{") {
      const prelude = tokens.slice(start, index).trim();
      if (blocks.includes("rule") && /^(?:[.#&:[*a-zA-Z]|@)/.test(prelude)) report("Native CSS nesting is forbidden");
      blocks.push(prelude.startsWith("@") ? "at" : /^(?:[.#&:[*a-zA-Z])/.test(prelude) ? "rule" : "other"); start = index + 1;
    } else if (!parens && char === "}") { blocks.pop(); start = index + 1; }
    else if (!parens && char === ";") start = index + 1;
  }
  // A JS template fragment can end in an unmatched delimiter. css-tree 3.2
  // sometimes reuses a stale balance entry from the previous parse and
  // recovers forever at the same empty token. Retry all of the input with
  // a fresh parser in that case, keeping the same AST checks below.
  const stalled = Symbol();
  const parse = parser => {
    let emptyAt = -1;
    return parser.parse(clean, { positions: true, onParseError(_, raw) {
      const { start, end } = raw.loc;
      if (start.offset === end.offset && start.offset === emptyAt) throw stalled;
      emptyAt = start.offset === end.offset ? start.offset : -1;
    } });
  };
  let tree;
  try { tree = parse(css); } catch (error) {
    if (error !== stalled) return violations;
    tree = parse(css.fork({}));
  }
  let ruleDepth = 0;
  css.walk(tree, { enter(node) { if (node.type === "Rule") { if (ruleDepth > 0) report("Native CSS nesting is forbidden"); ruleDepth++; } }, leave(node) { if (node.type === "Rule") ruleDepth--; } });
  return [...new Set(violations)];
}
function propertyName(node) { return ts.isIdentifier(node) || ts.isStringLiteralLike(node) ? node.text : undefined; }
function chain(node) {
  if (ts.isNonNullExpression(node) || ts.isParenthesizedExpression(node) || ts.isAsExpression(node) || ts.isTypeAssertionExpression(node)) return chain(node.expression);
  if (ts.isIdentifier(node)) return node.text;
  if (ts.isPropertyAccessExpression(node)) { const parent = chain(node.expression); return parent ? parent + "." + node.name.text : undefined; }
  if (ts.isElementAccessExpression(node) && node.argumentExpression) { const parent = chain(node.expression), key = propertyName(node.argumentExpression); return parent && key ? parent + "." + key : undefined; }
  return undefined;
}
/** AST checks ignore comments and string mentions, and include bracket access. */
export function checkJavaScriptCompatibility(source, file = "inline.ts") {
  const tree = ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true, file.endsWith("x") ? ts.ScriptKind.TSX : ts.ScriptKind.TS);
  const violations = [], aliases = new Map(), sets = new Set(), ownObjects = new Set();
  const report = (node, rule) => { const at = tree.getLineAndCharacterOfPosition(node.getStart(tree)); violations.push(`${file}:${at.line + 1}:${at.character + 1}: ${rule}`); };
  function resolved(node) { const name = chain(node); if (!name) return undefined; const [base, ...rest] = name.split("."); return [aliases.get(base) ?? base, ...rest].join(".").replace(/^(?:globalThis|window|self)\./, ""); }
  function collect(node) {
    if (ts.isVariableDeclaration(node) && node.initializer) {
      if (ts.isIdentifier(node.name) && ts.isObjectLiteralExpression(node.initializer)) ownObjects.add(node.name.text);
      if (ts.isIdentifier(node.name)) { const alias = resolved(node.initializer); if (alias) aliases.set(node.name.text, alias); if (ts.isNewExpression(node.initializer) && resolved(node.initializer.expression) === "Set") sets.add(node.name.text); }
      if (ts.isObjectBindingPattern(node.name)) {
        const base = resolved(node.initializer);
        for (const binding of node.name.elements) if (base && ts.isIdentifier(binding.name)) { const key = propertyName(binding.propertyName ?? binding.name); if (key) aliases.set(binding.name.text, base + "." + key); }
      }
    }
    ts.forEachChild(node, collect);
  }
  collect(tree);
  function visit(node) {
    if (ts.isTypeNode(node) || ts.isInterfaceDeclaration(node) || ts.isTypeAliasDeclaration(node)) return;
    if (ts.isBigIntLiteral(node)) report(node, "BigInt literal syntax exceeds ES2019; use the supported BigInt constructor");
    if (ts.isIdentifier(node) && bannedGlobals.has(resolved(node)) && !(ts.isPropertyAccessExpression(node.parent) && node.parent.name === node) && !(ts.isPropertyAssignment(node.parent) && node.parent.name === node)) report(node, `${resolved(node)} is forbidden`);
    if (ts.isPropertyAccessExpression(node) || ts.isElementAccessExpression(node) || ts.isIdentifier(node) && aliases.has(node.text)) {
      const name = resolved(node);
      if (bannedStatic.has(name) || name && /(?:^|\.)(?:crypto\.subtle|navigator\.gpu)$/.test(name)) report(node, `${name} is forbidden`);
      if (name && bannedGlobals.has(name)) report(node, `${name} is forbidden`);
      const key = ts.isPropertyAccessExpression(node) ? node.name.text : ts.isElementAccessExpression(node) && node.argumentExpression ? propertyName(node.argumentExpression) : undefined;
      if (name && /^Array\.prototype\.(?:toSorted|toSpliced|toReversed)$/.test(name)) report(node, `${name} is forbidden`);
      if (key && arrayMethods.has(key)) {
        const receiver = node.expression;
        if (!ts.isObjectLiteralExpression(receiver) && !(ts.isIdentifier(receiver) && ownObjects.has(receiver.text))) report(node, `Array.prototype.${key} is forbidden`);
      }
      if (key && setMethods.has(key)) {
        const receiver = node.expression;
        if (resolved(receiver) === "Set.prototype" || ts.isIdentifier(receiver) && sets.has(receiver.text) || ts.isNewExpression(receiver) && resolved(receiver.expression) === "Set") report(node, `Set.prototype.${key} is forbidden`);
      }
    }
    if (ts.isStringLiteralLike(node) || ts.isTemplateHead(node) || ts.isTemplateMiddle(node) || ts.isTemplateTail(node)) {
      const text = node.text;
      if (/content-visibility\s*:|:has\s*\(|[{][^{}]*[}]/i.test(text)) {
        const styles = [...text.matchAll(/<style\b[^>]*>([\s\S]*?)<\/style\s*>/gi)];
        for (const violation of checkCssCompatibility(styles.length ? styles.map(match => match[1]).join("\n") : text, file)) violations.push(violation);
      }
    }
    ts.forEachChild(node, visit);
  }
  visit(tree); return [...new Set(violations)];
}
function sourceFiles(directory) { return readdirSync(directory, { withFileTypes: true }).flatMap(entry => { const path = resolve(directory, entry.name); return entry.isDirectory() ? sourceFiles(path) : /\.(?:[cm]?[jt]sx?|css)$/.test(entry.name) ? [path] : []; }); }
export function checkCompatibility(root = repositoryRoot) {
  const files = ["core", "render", "editor", "office"].flatMap(name => sourceFiles(resolve(root, "packages", name, "src")));
  const violations = [];
  for (const artifact of ["packages/render/dist/browser-script.js", "packages/core/dist/worker/kernel-worker.js", "packages/core/dist/workbook/columnar/workbook-worker.js"]) {
    const full = resolve(root, artifact);
    if (!existsSync(full)) violations.push(artifact + ": missing built browser/worker artifact");
    else files.push(full);
  }
  return violations.concat(files.flatMap(file => { const source = readFileSync(file, "utf8"), name = relative(root, file); return file.endsWith(".css") ? checkCssCompatibility(source, name) : checkJavaScriptCompatibility(source, name); }));
}
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const violations = checkCompatibility();
  if (violations.length) { console.error(violations.join("\n")); process.exitCode = 1; }
  else console.log("ES2019 / Firefox 115 ESR / Chrome 109 / LAN HTTP compatibility rules passed.");
}
