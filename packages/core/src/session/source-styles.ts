import { clone, generate, ident, List, parse, walk } from "css-tree";
import type { CssNode, Declaration, ListItem, Rule } from "css-tree";
import type { DocumentReadLimits } from "../runtime.js";
import { normalizeCss, setInlineStyle, setInlineStyles } from "../document/css.js";
import { encode, readText } from "../document/package.js";
import { freeze, invalid } from "../document/validation.js";
import { setDrawingInlineStyle } from "../document/drawing-css.js";
import { SourceStyleResolver, expandSourceCssProperty } from "../document/source-css.js";
import type { SourceStyleResolverOptions } from "../document/source-css.js";
import { defaultTreeAdapter as adapter, html as namespaces } from "parse5";
import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import { styleSourceText } from "../document/text-style.js";
import type { SourceTextRange } from "../document/text-style.js";
/** Candidate-local CSS writes use the package's existing, bounded stylesheets. */
export class SourceStyleEdit {
  private readonly normalizedCache = new Map<string, { readonly bytes: Uint8Array; readonly css: string }>();
  private cachedSnapshot: readonly { readonly path: string; readonly css: string }[] | undefined;
  private cachedResolver?: {
    readonly bytes: readonly (Uint8Array | undefined)[];
    readonly resolver: SourceStyleResolver;
  };
  constructor(
    private readonly files: Map<string, Uint8Array>,
    private readonly paths: readonly string[],
    private readonly limits: DocumentReadLimits,
    initialStyles?: readonly { readonly path: string; readonly css: string }[],
  ) {
    if (initialStyles) {
      for (let i = 0; i < initialStyles.length; i++) {
        const entry = initialStyles[i]!;
        const bytes = this.files.get(entry.path);
        if (bytes) this.normalizedCache.set(entry.path, { bytes, css: entry.css });
      }
    }
  }
  private writeNormalized(path: string, css: string): void {
    const normalized = normalizeCss(css, "stylesheet", this.limits, { nodes: 0 });
    const bytes = encode(normalized);
    this.files.set(path, bytes);
    this.normalizedCache.set(path, { bytes, css: normalized });
    this.cachedSnapshot = undefined;
  }
  validateProperty(name: string, value: string): void {
    setInlineStyle("", name, value, this.limits);
  }
  resolver(options?: SourceStyleResolverOptions): SourceStyleResolver {
    if (!options) {
      const cached = this.cachedResolver;
      if (
        cached &&
        cached.bytes.length === this.paths.length &&
        this.paths.every((path, idx) => this.files.get(path) === cached.bytes[idx])
      ) {
        return cached.resolver.fork();
      }
      const bytes = this.paths.map((path) => this.files.get(path));
      const built = new SourceStyleResolver(
        this.snapshot().map((sheet) => sheet.css),
        this.limits,
        new Set(),
      );
      this.cachedResolver = { bytes, resolver: built };
      return built.fork();
    }
    return new SourceStyleResolver(
      this.snapshot().map((sheet) => sheet.css),
      this.limits,
      new Set(),
      options,
    );
  }
  /** Grid runs share stories' bounded neutral font spans, represented only
   * by source classes, without inline styles or story node identities. */
  formatClassText(
    target: Tree.Element,
    range: SourceTextRange,
    properties: Readonly<Record<string, string>>,
    allocate: () => string,
  ): void {
    const sheets = this.snapshot().map((sheet) => sheet.css),
      classes = new Map<string, string>();
    for (const css of sheets) {
      const ast = parse(css, { context: "stylesheet" });
      if (ast.type !== "StyleSheet") invalid("Invalid source styles.");
      for (const rule of ast.children)
        if (rule.type === "Rule" && rule.prelude.type === "SelectorList")
          for (const selector of rule.prelude.children) {
            if (selector.type !== "Selector") continue;
            const parts = selector.children.toArray(),
              names = parts
                .filter((node) => node.type === "ClassSelector")
                .map((node) => ident.decode(node.name));
            if (
              !names.length ||
              names.some((name) => name !== names[0]) ||
              parts.some(
                (node) =>
                  node.type !== "ClassSelector" &&
                  !(node.type === "TypeSelector" && node.name === "span"),
              )
            )
              continue;
            classes.set(
              names[0]!,
              (classes.get(names[0]!) ?? "") + generate(rule.block).slice(1, -1) + ";",
            );
          }
    }
    const declarations = (css: string): Map<string, Declaration> => {
      const ast = parse(css, { context: "declarationList", parseCustomProperty: true });
      if (ast.type !== "DeclarationList") invalid("Invalid font run appearance.");
      return new Map(
        ast.children
          .toArray()
          .filter((node): node is Declaration => node.type === "Declaration")
          .map((node) => [ident.decode(node.property), node]),
      );
    };
    const generated = new Map<string, string>();
    const register = (name: string, css: string): string => {
      const existing = generated.get(css);
      if (existing) return existing;
      const patch = Object.fromEntries(
        [...declarations(css)].map(([name, node]) => [
          name,
          generate(node.value) + (node.important ? "!important" : ""),
        ]),
      );
      this.overrideLocalClass(name, patch, {}, "span");
      classes.set(name, css);
      generated.set(css, name);
      return name;
    };
    styleSourceText(target, range, properties, this.limits, allocate, sheets, {
      create: (name, css) =>
        adapter.createElement("span", namespaces.NS.HTML, [
          { name: "class", value: register(name, css) },
        ]),
      read: (element) => {
        const names = element.attrs
          .find((attribute) => attribute.name === "class")
          ?.value.trim()
          .split(/\s+/);
        return names?.length && names.every((name) => classes.has(name))
          ? names.map((name) => classes.get(name)!).join(";")
          : undefined;
      },
      write: (element, css) => {
        const base = element.attrs
            .find((attribute) => attribute.name === "class")!
            .value.trim()
            .split(/\s+/)[0]!,
          previous = declarations(classes.get(base)!),
          next = declarations(css);
        // Retain one neutral base and one complete direct override.
        // New classes isolate copied/shared runs; obsolete overrides
        // are not carried into an ever-growing class list or rule.
        const patch = [...next]
          .filter(
            ([name, node]) =>
              properties[name] !== undefined ||
              !previous.has(name) ||
              generate(previous.get(name)!) !== generate(node),
          )
          .map(([, node]) => generate(node))
          .join(";");
        const name = register(allocate(), patch);
        element.attrs = [
          ...element.attrs.filter((attribute) => attribute.name !== "class"),
          { name: "class", value: base + " " + name },
        ];
      },
    }, undefined, undefined, false, false, this.resolver());
  }
  drawingProperties(
    properties: Readonly<Record<string, string>>,
  ): Readonly<Record<string, string>> {
    let css = "";
    for (const [name, value] of Object.entries(properties))
      css = setDrawingInlineStyle(css, name, value, this.limits);
    const ast = parse(css, { context: "declarationList", parseCustomProperty: true });
    if (ast.type !== "DeclarationList") invalid("Invalid drawing appearance declarations.");
    return Object.fromEntries(
      ast.children
        .toArray()
        .filter((node): node is Declaration => node.type === "Declaration")
        .flatMap((node) => {
          const decoded = ident.decode(node.property),
            name = decoded.startsWith("--") ? decoded : decoded.toLowerCase();
          const value = generate(node.value);
          return name.startsWith("--") || /\bvar\(/i.test(value)
            ? [[name, value]]
            : expandSourceCssProperty(name, value);
        }),
    );
  }
  snapshot(): readonly {
    readonly path: string;
    readonly css: string;
  }[] {
    if (this.cachedSnapshot) {
      let valid = true;
      for (let i = 0; i < this.paths.length; i++) {
        const path = this.paths[i]!;
        const cached = this.normalizedCache.get(path);
        if (!cached || this.files.get(path) !== cached.bytes) {
          valid = false;
          break;
        }
      }
      if (valid) return this.cachedSnapshot;
    }
    const result = this.paths.map((path) => {
      const bytes = this.files.get(path);
      const cached = this.normalizedCache.get(path);
      if (cached && bytes !== undefined && cached.bytes === bytes) {
        return { path, css: cached.css };
      }
      const css = normalizeCss(readText(this.files, path), "stylesheet", this.limits, { nodes: 0 });
      if (bytes !== undefined) this.normalizedCache.set(path, { bytes, css });
      return { path, css };
    });
    const frozen = freeze(result);
    this.cachedSnapshot = frozen;
    return frozen;
  }
  private append(css: string): void {
    const path = this.paths.at(-1);
    if (!path) invalid("Source style changes require a declared stylesheet.");
    const cached = this.normalizedCache.get(path);
    const base =
      cached && this.files.get(path) === cached.bytes ? cached.css : readText(this.files, path);
    this.writeNormalized(path, base + css);
  }
  addClass(name: string, properties: Readonly<Record<string, string>>): void {
    this.append("." + ident.encode(name) + "{}");
    this.setClass(name, properties);
  }
  /** Cloned rich sources receive fresh identities. Add the complete mapped
   * selector alongside its original, keeping cascade order and specificity. */
  aliasNodeIds(identities: ReadonlyMap<string, string>): void {
    if (!identities.size) return;
    for (const sheet of this.snapshot()) {
      const ast = parse(sheet.css, { context: "stylesheet" });
      let dirty = false;
      if (ast.type !== "StyleSheet") invalid("Invalid source stylesheet.");
      for (const rule of ast.children) {
        if (rule.type !== "Rule" || rule.prelude.type !== "SelectorList") continue;
        const aliases: CssNode[] = [];
        for (const original of rule.prelude.children) {
          const alias = clone(original);
          let changed = false;
          walk(alias, (node) => {
            if (
              node.type !== "AttributeSelector" ||
              ident.decode(node.name.name) !== "data-node-id" ||
              node.matcher !== "=" ||
              !node.value
            )
              return;
            const value =
                node.value.type === "String" ? node.value.value : ident.decode(node.value.name),
              mapped = identities.get(value);
            if (mapped === undefined) return;
            if (node.value.type === "String") node.value.value = mapped;
            else node.value.name = ident.encode(mapped);
            changed = true;
          });
          if (changed) aliases.push(alias);
        }
        for (const alias of aliases) {
          rule.prelude.children.appendData(alias);
          dirty = true;
        }
      }
      if (dirty) this.writeNormalized(sheet.path, generate(ast));
    }
  }
  /** An alias stays in each original rule, retaining its cascade order and
   * specificity. It does not flatten inheritance or change other users. */
  aliasClass(source: string, target: string, overwritten: ReadonlySet<string> = new Set()): void {
    for (const sheet of this.snapshot()) {
      const ast = parse(sheet.css, { context: "stylesheet" });
      let dirty = false;
      if (ast.type !== "StyleSheet") invalid("Invalid source stylesheet.");
      const output = new List<CssNode>();
      for (const rule of ast.children) {
        output.appendData(rule);
        if (rule.type !== "Rule" || rule.prelude.type !== "SelectorList") continue;
        const aliases: CssNode[] = [],
          trimmed: CssNode[] = [];
        for (const selector of rule.prelude.children) {
          if (selector.type !== "Selector") invalid("Invalid source class selector.");
          let compound = 0;
          const matches = new Set<number>();
          for (const node of selector.children) {
            if (node.type === "Combinator") compound++;
            else if (node.type === "ClassSelector" && ident.decode(node.name) === source)
              matches.add(compound);
          }
          // One selected compound names the changed element. Rules
          // for its descendants keep all original declarations.
          for (const selected of matches) {
            const alias = clone(selector);
            let index = 0;
            if (alias.type !== "Selector") invalid("Invalid cloned source class selector.");
            for (const node of alias.children) {
              if (node.type === "Combinator") index++;
              else if (
                index === selected &&
                node.type === "ClassSelector" &&
                ident.decode(node.name) === source
              )
                node.name = ident.encode(target);
            }
            (overwritten.size && selected === compound ? trimmed : aliases).push(alias);
          }
        }
        for (const alias of aliases) {
          rule.prelude.children.appendData(alias);
          dirty = true;
        }
        if (trimmed.length) {
          // The caller writes a later local important override of
          // these exact properties. Omit their superseded copies
          // only for the new target, preserving source consumers and
          // every unmodified declaration at its original order.
          const separate = clone(rule);
          if (separate.type !== "Rule" || separate.prelude.type !== "SelectorList")
            invalid("Invalid source alias rule.");
          separate.prelude.children = new List<CssNode>().fromArray(trimmed);
          separate.block.children.forEach((node, item, list) => {
            if (node.type !== "Declaration") return;
            const decoded = ident.decode(node.property),
              property = decoded.startsWith("--") ? decoded : decoded.toLowerCase();
            if (overwritten.has(property)) list.remove(item);
          });
          if (separate.block.children.size) {
            output.appendData(separate);
            dirty = true;
          }
        }
      }
      if (dirty) {
        ast.children = output;
        this.writeNormalized(sheet.path, generate(ast));
      }
    }
  }
  /** A local edit wins authored selectors, including important declarations.
   * Metadata differentials omit the type component for class-only lookup;
   * repeated edits retain specificity instead of growing it. */
  overrideLocalClass(
    name: string,
    properties: Readonly<Record<string, string>>,
    fontProperties: Readonly<Record<string, string>>,
    tag: "td" | "span" | "",
  ): void {
    let maximum = 0,
      tagsAtMaximum = 0;
    for (const sheet of this.snapshot())
      walk(parse(sheet.css, { context: "stylesheet" }), (node) => {
        if (node.type !== "Selector") return;
        let classes = 0,
          tags = 0;
        for (const item of node.children) {
          if (["ClassSelector", "AttributeSelector", "PseudoClassSelector"].includes(item.type))
            classes++;
          if (item.type === "TypeSelector") tags++;
        }
        if (classes > maximum) {
          maximum = classes;
          tagsAtMaximum = tags;
        } else if (classes === maximum) tagsAtMaximum = Math.max(tagsAtMaximum, tags);
      });
    const selector = ("." + ident.encode(name)).repeat(
      Math.max(1, maximum + Number(tagsAtMaximum > (tag ? 1 : 0))),
    );
    const declarations = (input: Readonly<Record<string, string>>): string => {
      const css = setInlineStyles("", Object.entries(input), this.limits);
      const ast = parse(css, { context: "declarationList" });
      if (ast.type !== "DeclarationList") invalid("Invalid cell appearance declarations.");
      for (const node of ast.children) if (node.type === "Declaration") node.important = true;
      return generate(ast);
    };
    this.append(
      tag +
        selector +
        "{" +
        declarations(properties) +
        "}" +
        (Object.keys(fontProperties).length
          ? selector + " span{" + declarations(fontProperties) + "}"
          : ""),
    );
  }
  setClass(name: string, properties: Readonly<Record<string, string>>): void {
    const sheets = this.snapshot().map(({ path, css }) => {
      const ast = parse(css, { context: "stylesheet", parseCustomProperty: true });
      if (ast.type !== "StyleSheet") invalid("Invalid source stylesheet.");
      return { path, ast, dirty: false };
    });
    type Entry = {
      sheet: (typeof sheets)[number];
      rule: Rule;
      item: ListItem<CssNode>;
    };
    const matches = (node: CssNode): boolean =>
      node.type === "Selector" &&
      node.children.size > 0 &&
      node.children
        .toArray()
        .every((part) => part.type === "ClassSelector" && ident.decode(part.name) === name);
    const detach = (entry: Entry): Rule => {
      const rule = entry.rule;
      if (rule.prelude.type !== "SelectorList") invalid("Invalid source class rule.");
      if (rule.prelude.children.toArray().every(matches)) return rule;
      const target = clone(rule);
      if (target.type !== "Rule" || target.prelude.type !== "SelectorList")
        invalid("Invalid source class rule.");
      rule.prelude.children.forEach((selector, item, list) => {
        if (matches(selector)) list.remove(item);
      });
      target.prelude.children.forEach((selector, item, list) => {
        if (!matches(selector)) list.remove(item);
      });
      if (entry.item.next) entry.sheet.ast.children.insertData(target, entry.item.next);
      else entry.sheet.ast.children.appendData(target);
      return target;
    };
    for (const [property, value] of Object.entries(properties)) {
      const parsed = parse(setInlineStyle("", property, value, this.limits), {
        context: "declarationList",
        parseCustomProperty: true,
      });
      if (parsed.type !== "DeclarationList" || parsed.children.first?.type !== "Declaration")
        invalid("Invalid class property.");
      const incoming = parsed.children.first;
      let destination: Entry | undefined,
        winner:
          | (Entry & {
              declaration: Declaration;
              index: number;
              specificity: number;
            })
          | undefined;
      for (const sheet of sheets)
        sheet.ast.children.forEach((rule, item) => {
          if (
            rule.type !== "Rule" ||
            rule.prelude.type !== "SelectorList" ||
            !rule.prelude.children.toArray().some(matches)
          )
            return;
          const entry = { sheet, rule, item };
          const specificity = Math.max(
            ...rule.prelude.children
              .toArray()
              .filter(matches)
              .map((selector) => (selector.type === "Selector" ? selector.children.size : 0)),
          );
          destination = entry;
          rule.block.children.toArray().forEach((node, index) => {
            if (node.type !== "Declaration" || ident.decode(node.property) !== property) return;
            if (
              !winner ||
              (node.important && !winner.declaration.important) ||
              (node.important === winner.declaration.important && specificity >= winner.specificity)
            )
              winner = { ...entry, declaration: node, index, specificity };
          });
        });
      if (
        winner &&
        generate(winner.declaration.value) === generate(incoming.value) &&
        (!incoming.important || winner.declaration.important)
      )
        continue;
      let target: Rule;
      if (winner || destination) {
        const entry = winner ?? destination!;
        target = detach(entry);
        entry.sheet.dirty = true;
      } else {
        const sheet = sheets.at(-1);
        if (!sheet) invalid("Source style changes require a declared stylesheet.");
        const ast = parse("." + ident.encode(name) + "{}", { context: "stylesheet" });
        if (ast.type !== "StyleSheet" || ast.children.first?.type !== "Rule")
          invalid("Invalid source class.");
        target = ast.children.first;
        sheet.ast.children.appendData(target);
        sheet.dirty = true;
      }
      if (winner) {
        const declaration = target.block.children.toArray()[winner.index];
        if (declaration?.type !== "Declaration") invalid("Invalid class property mapping.");
        const value = clone(incoming.value);
        if (value.type !== "Raw" && value.type !== "Value") invalid("Invalid class value mapping.");
        declaration.value = value;
        declaration.important = declaration.important || incoming.important;
      } else target.block.children.appendData(clone(incoming));
    }
    for (const sheet of sheets)
      if (sheet.dirty) this.writeNormalized(sheet.path, generate(sheet.ast));
  }
  /** Replace standalone class rules without changing unrelated selector branches. */
  replaceClasses(
    entries: readonly {
      name: string;
      properties: Readonly<Record<string, string>>;
      weight?: number;
    }[],
  ): void {
    const names = new Set(entries.map((entry) => entry.name));
    const matches = (node: CssNode): boolean => {
      if (node.type !== "Selector" || !node.children.size) return false;
      const parts = node.children.toArray(),
        first = parts[0];
      return (
        first?.type === "ClassSelector" &&
        names.has(ident.decode(first.name)) &&
        parts.every((part) => part.type === "ClassSelector" && part.name === first.name)
      );
    };
    let rules = "";
    for (const entry of entries) {
      const declarations = setInlineStyles("", Object.entries(entry.properties), this.limits);
      rules +=
        ("." + ident.encode(entry.name)).repeat(entry.weight ?? 1) + "{" + declarations + "}";
    }
    for (const sheet of this.snapshot()) {
      const ast = parse(sheet.css, { context: "stylesheet", parseCustomProperty: true });
      if (ast.type !== "StyleSheet") invalid("Invalid source stylesheet.");
      let dirty = false;
      ast.children.forEach((rule, item, list) => {
        if (rule.type !== "Rule" || rule.prelude.type !== "SelectorList") return;
        rule.prelude.children.forEach((selector, item, list) => {
          if (matches(selector)) {
            list.remove(item);
            dirty = true;
          }
        });
        if (!rule.prelude.children.size) list.remove(item);
      });
      if (dirty) this.writeNormalized(sheet.path, generate(ast));
    }
    this.append(rules);
  }
  cloneClass(source: string, target: string): void {
    let css = "";
    for (const sheet of this.snapshot()) {
      const ast = parse(sheet.css, { context: "stylesheet" });
      if (ast.type !== "StyleSheet") invalid("Invalid source stylesheet.");
      ast.children.forEach((rule) => {
        if (rule.type !== "Rule") return;
        let found = false;
        walk(rule.prelude, (node) => {
          if (node.type === "ClassSelector" && ident.decode(node.name) === source) found = true;
        });
        if (!found) return;
        const next = clone(rule);
        if (next.type !== "Rule" || next.prelude.type !== "SelectorList") return;
        next.prelude.children.forEach((selector, item, list) => {
          let contains = false,
            ambiguous = false;
          walk(selector, (node) => {
            if (node.type === "ClassSelector" && ident.decode(node.name) === source)
              contains = true;
            if (node.type === "PseudoClassSelector") ambiguous = true;
          });
          if (!contains) list.remove(item);
          else if (ambiguous)
            invalid(
              "Cloning a style class in pseudo-class selectors requires an explicit source mapping.",
            );
        });
        walk(next.prelude, (node) => {
          if (node.type === "ClassSelector" && ident.decode(node.name) === source)
            node.name = ident.encode(target);
        });
        css += generate(next);
      });
    }
    this.append(css || "." + ident.encode(target) + "{}");
  }
}
