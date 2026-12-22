import { readFileSync, realpathSync } from "node:fs";
import { resolve, relative } from "node:path";
import ts from "typescript";

/** Inspect the installed files, including all subpaths with a declaration entry. */
export function checkDeclarations(packages) {
  const roots = [], internal = new Set(), errors = new Set();
  for (const directory of packages) {
    const manifest = JSON.parse(readFileSync(resolve(directory, "package.json"), "utf8"));
    for (const [key, entry] of Object.entries(manifest.exports)) {
      if (!entry.types) continue;
      const path = realpathSync(resolve(directory, entry.types));
      if (key === "./internal") internal.add(path);
      else roots.push(path);
    }
  }
  const options = { module: ts.ModuleKind.NodeNext, target: ts.ScriptTarget.ES2022, types: [] };
  const program = ts.createProgram([...roots, ...internal], options);
  const checker = program.getTypeChecker();
  const canonical = symbol => symbol.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(symbol) : symbol;
  function exportsOf(path) {
    const file = program.getSourceFile(path);
    const symbol = file && checker.getSymbolAtLocation(file);
    if (!symbol) throw new Error("Missing declaration module " + path);
    return checker.getExportsOfModule(symbol).map(canonical);
  }

  // Follow even unused imports and import types. A relative spelling must not
  // bypass the package subpath restriction.
  const visited = new Set();
  const cache = ts.createModuleResolutionCache(process.cwd(), s => s, options);
  function inspectFile(path) {
    if (visited.has(path)) return;
    visited.add(path);
    const file = program.getSourceFile(path);
    if (!file) throw new Error("Missing declaration " + path);
    for (const { fileName } of ts.preProcessFile(file.text, true, true).importedFiles) {
      if (!fileName.startsWith(".") && !fileName.startsWith("@doffi/")) continue;
      const resolved = ts.resolveModuleName(fileName, path, options, ts.sys, cache, undefined, ts.ModuleKind.ESNext).resolvedModule;
      const target = resolved && realpathSync(resolved.resolvedFileName);
      if (!target || internal.has(target) || /^@doffi\/[^/]+\/internal(?:\/|$)/.test(fileName)) {
        errors.add(relative(process.cwd(), path) + " references " + fileName);
      } else inspectFile(target);
    }
  }
  roots.forEach(inspectFile);

  // Follow symbol identity through aliases, generics, overloads, indexed
  // accesses and members. Walking just the text of the root misses these.
  const forbidden = new Set([...internal].flatMap(exportsOf));
  const checked = new Set();
  function signature(symbol, chain) {
    const target = canonical(symbol);
    if (checked.has(target)) return;
    checked.add(target);
    const name = target.getName();
    if (forbidden.has(target) || /^(?:LegacyWorkbook(?:Model|Cell|Snapshot|Window)|WorkbookModel|ContentDocumentModel)$/.test(name)) {
      errors.add("Internal signature " + [...chain, name].join(" -> "));
      return;
    }
    for (const declaration of target.declarations ?? []) {
      if (!visited.has(declaration.getSourceFile().fileName)) continue;
      function visit(node) {
        if (ts.getCombinedModifierFlags(node) & ts.ModifierFlags.Private || ts.isPrivateIdentifier(node.name ?? node)) return;
        if (ts.isIdentifier(node)) {
          const referenced = checker.getSymbolAtLocation(node);
          if (referenced) signature(referenced, [...chain, name]);
        }
        ts.forEachChild(node, visit);
      }
      visit(declaration);
    }
  }
  for (const root of roots) for (const symbol of exportsOf(root)) signature(symbol, []);
  return [...errors];
}
