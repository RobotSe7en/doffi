import { generate, ident, List, parse, walk } from "css-tree";
import type { CssNode, Declaration, Selector } from "css-tree";
import { DocumentError } from "../errors.js";
import type { DocumentReadLimits } from "../runtime.js";
import { isValidCssPropertyValue, normalizeCss } from "./css.js";
import type { CssBudget } from "./css.js";
import { color, length } from "./css-values.js";
import { checkLimit, readLimits } from "./validation.js";
import { encode } from "./package.js";
import { resetParentDecorations, TEXT_DECORATION_RESET } from "./text-decoration.js";

/** A source snapshot projection. Keep nodes and their ancestry immutable for
 * the lifetime of one resolver; editor DOM and layout substitutions are excluded. */
export interface SourceStyleNode {
  readonly tag: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly parent: SourceStyleNode | undefined;
}
export interface SourceStyleResolverOptions {
  readonly initial?: Readonly<Record<string, string>>;
  /** Native run export needs effective ancestor paints. Source formatting uses
   * false to inspect each element's own paint before normalizing selected text. */
  readonly combineDecorations?: boolean;
}

export type SourceStyleMap = Readonly<Record<string, string>>;
type Css = SourceStyleMap;
interface Compound {
  tag?: string;
  classes: string[];
  attrs: { name: string; value?: string }[];
  root: boolean;
}
type Specificity = readonly [number, number, number];
interface CompiledDeclaration {
  readonly property: string;
  readonly value: string;
  readonly important: boolean;
  readonly isCustom: boolean;
  readonly hasVar: boolean;
}
interface Rule {
  compounds: Compound[];
  declarations: readonly CompiledDeclaration[];
  specificity: Specificity;
  order: number;
  key: string;
  revisionDisplay: boolean;
}
interface Entry {
  value: string;
  important: boolean;
  specificity: Specificity;
  order: number;
}
interface DeclarationEntry extends Entry {
  fallback: boolean;
  property: string;
  sourceValue: string;
  rule: CascadeRule;
}
type CascadeRule = Pick<Rule, "declarations" | "specificity" | "order"> & { fallback?: boolean };
const varSyntax = /var\s*\(/i;
function containsVarReference(value: string): boolean {
  return value.includes("\\") || varSyntax.test(value);
}
function compileDeclarations(nodes: readonly Declaration[]): CompiledDeclaration[] {
  return nodes.map((declaration) => {
    const decoded = ident.decode(declaration.property);
    const property = decoded.startsWith("--") ? decoded : decoded.toLowerCase();
    const value = generate(declaration.value);
    return {
      property,
      value,
      important: Boolean(declaration.important),
      isCustom: property.startsWith("--"),
      hasVar: containsVarReference(value),
    };
  });
}
const fallbackRuleCache = new Map<string, readonly CompiledDeclaration[]>();
function compileFallbackDeclarations(
  map: Css,
  validateInvalid = false,
): readonly CompiledDeclaration[] {
  const keys = Object.keys(map);
  if (!keys.length) return [];
  const source = keys.map((name) => name + ":" + map[name]).join(";");
  const cached = fallbackRuleCache.get(source);
  if (cached) return cached;
  const ast = parse(source, { context: "declarationList", parseCustomProperty: true });
  if (ast.type !== "DeclarationList") {
    if (validateInvalid)
      throw new DocumentError("ExportFailed", "Native style defaults are invalid.");
    return [];
  }
  const compiled = compileDeclarations(
    ast.children.toArray().filter((item): item is Declaration => item.type === "Declaration"),
  );
  if (fallbackRuleCache.size >= 2048) fallbackRuleCache.clear();
  fallbackRuleCache.set(source, compiled);
  return compiled;
}
const inherited = new Set([
  "color",
  "font-family",
  "font-size",
  "font-weight",
  "font-style",
  "font-variant",
  "text-transform",
  "text-align",
  "text-indent",
  "line-height",
  "letter-spacing",
  "word-spacing",
  "white-space",
  "widows",
  "orphans",
  "tab-size",
  "overflow-wrap",
  "list-style-type",
  "list-style-position",
]);
const inline = new Set([
  "span",
  "a",
  "strong",
  "b",
  "em",
  "i",
  "u",
  "s",
  "sub",
  "sup",
  "ins",
  "del",
  "code",
]);
const initial: Css = {
  "margin-top": "0pt",
  "margin-right": "0pt",
  "margin-bottom": "0pt",
  "margin-left": "0pt",
  color: "#000000",
  "font-family": '"Noto Sans CJK SC",serif',
  "font-size": "12pt",
  "font-weight": "normal",
  "font-style": "normal",
  "font-variant": "normal",
  "text-transform": "none",
  "text-align": "left",
  "text-indent": "0pt",
  "line-height": "normal",
  "letter-spacing": "normal",
  "word-spacing": "normal",
  "white-space": "normal",
  "vertical-align": "baseline",
  "background-color": "transparent",
  "text-decoration-line": "none",
  "text-decoration-style": "solid",
  "text-decoration-color": "currentColor",
  widows: "2",
  orphans: "2",
  "break-before": "auto",
  "break-after": "auto",
  "break-inside": "auto",
};
function valueString(nodes: CssNode[]): string {
  return generate({ type: "Value", children: new List<CssNode>().fromArray(nodes) });
}
const SIMPLE_VAR_NAME = /^--[A-Za-z0-9_-]+$/;
const VAR_PREFIX_BOUNDARY = /[A-Za-z0-9_-]/;
function tryResolveSimpleCssVariables(
  value: string,
  get: (name: string) => string | undefined,
  depth: number,
  maximum: number,
): { ok: true; value: string | undefined } | { ok: false } {
  if (
    value.includes("\\") ||
    value.includes("/*") ||
    value.includes('"') ||
    value.includes("'") ||
    /var\s+\(/i.test(value)
  )
    return { ok: false };
  const lower = value.toLowerCase();
  let cursor = 0,
    size = value.length,
    output = "",
    matched = false;
  while (cursor < value.length) {
    const start = lower.indexOf("var(", cursor);
    if (start < 0) break;
    if (
      start > 0 &&
      (VAR_PREFIX_BOUNDARY.test(value[start - 1]!) || value.charCodeAt(start - 1) > 127)
    )
      return { ok: false };
    let paren = 1,
      comma = -1,
      i = start + 4;
    for (; i < value.length && paren > 0; i++) {
      const ch = value[i]!;
      if (ch === "(") paren++;
      else if (ch === ")") paren--;
      else if (ch === "," && paren === 1 && comma < 0) comma = i;
    }
    if (paren !== 0) return { ok: false };
    const end = i - 1;
    const rawName = value.slice(start + 4, comma >= 0 ? comma : end);
    if (!SIMPLE_VAR_NAME.test(rawName)) return { ok: false };
    let replacement = get(rawName);
    if (replacement === undefined) {
      if (comma < 0) return { ok: true, value: undefined };
      const fallback = value.slice(comma + 1, end).trim();
      if (!fallback) return { ok: false };
      replacement = resolveSourceCssVariables(fallback, get, depth + 1, maximum);
      if (replacement === undefined) return { ok: true, value: undefined };
    }
    if (replacement === "" && (start > 0 || end + 1 < value.length)) return { ok: false };
    size += replacement.length;
    if (size > maximum)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Expanded CSS exceeds the Office value budget.",
      );
    output += value.slice(cursor, start) + replacement;
    cursor = end + 1;
    matched = true;
  }
  if (!matched) return { ok: false };
  return { ok: true, value: output + value.slice(cursor) };
}
/** Resolve CSS variables as values, never by executing CSS or JavaScript. */
export function resolveSourceCssVariables(
  value: string,
  get: (name: string) => string | undefined,
  depth = 0,
  maximum: number = 8 * 1024 * 1024,
): string | undefined {
  if (depth > 128)
    throw new DocumentError(
      "ResourceLimitExceeded",
      "CSS variable nesting exceeds the Office budget.",
    );
  let size = value.length;
  if (size > maximum)
    throw new DocumentError(
      "ResourceLimitExceeded",
      "Expanded CSS exceeds the Office value budget.",
    );
  if (!containsVarReference(value)) return value;
  const fast = tryResolveSimpleCssVariables(value, get, depth, maximum);
  if (fast.ok) return fast.value;
  const ast = parse(value, { context: "value", parseCustomProperty: true });
  let valid = true;
  walk(ast, function (node, item, list) {
    if (node.type !== "Function" || ident.decode(node.name).toLowerCase() !== "var") return;
    const nodes = node.children.toArray(),
      name = nodes[0];
    if (name?.type !== "Identifier") {
      valid = false;
      return this.skip;
    }
    let replacement = get(ident.decode(name.name));
    if (replacement === undefined) {
      const comma = nodes.findIndex((child) => child.type === "Operator" && child.value === ",");
      if (comma >= 0)
        replacement = resolveSourceCssVariables(
          valueString(nodes.slice(comma + 1)),
          get,
          depth + 1,
          maximum,
        );
    }
    if (replacement === undefined) valid = false;
    else {
      size += replacement.length;
      if (size > maximum)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Expanded CSS exceeds the Office value budget.",
        );
      const parsed = parse(replacement, { context: "value", parseCustomProperty: true });
      if (parsed.type !== "Value" || !item || !list) valid = false;
      else list.replace(item, parsed.children);
    }
    return this.skip;
  });
  return valid ? generate(ast) : undefined;
}
function selector(source: Selector): {
  compounds: Compound[];
  specificity: Specificity;
  key: string;
} {
  const compounds: Compound[] = [{ classes: [], attrs: [], root: false }];
  const specificity: [number, number, number] = [0, 0, 0];
  for (const part of source.children) {
    let compound = compounds.at(-1)!;
    if (part.type === "Combinator") {
      compounds.push({ classes: [], attrs: [], root: false });
      continue;
    }
    if (part.type === "TypeSelector") {
      compound.tag = ident.decode(part.name).toLowerCase();
      specificity[2]++;
    } else if (part.type === "ClassSelector") {
      compound.classes.push(ident.decode(part.name));
      specificity[1]++;
    } else if (part.type === "AttributeSelector") {
      compound.attrs.push({
        name: ident.decode(part.name.name),
        ...(part.value
          ? {
              value:
                part.value.type === "String" ? part.value.value : ident.decode(part.value.name),
            }
          : {}),
      });
      specificity[1]++;
    } else if (part.type === "PseudoClassSelector") {
      compound.root = true;
      specificity[1]++;
    } else
      throw new DocumentError(
        "UnsupportedFeature",
        "Office export encountered an unsupported selector.",
      );
  }
  const last = compounds.at(-1)!,
    key = last.classes[0]
      ? "." + last.classes[0]
      : last.attrs[0]
        ? "[" + last.attrs[0].name
        : (last.tag ?? (last.root ? ":root" : "*"));
  return { compounds, specificity, key };
}
function tokens(value: string): string[] {
  const ast = parse(value, { context: "value", parseCustomProperty: true });
  return ast.type === "Value" ? ast.children.toArray().map((node) => generate(node)) : [];
}
const expandedShorthands = new Set([
  "margin",
  "padding",
  "border",
  "border-top",
  "border-right",
  "border-bottom",
  "border-left",
  "border-width",
  "border-style",
  "border-color",
  "text-decoration",
]);
const expandedCache = new Map<string, readonly (readonly [string, string])[]>();
function expandSourceCssPropertyUncached(property: string, value: string): [string, string][] {
  if (
    ["inherit", "initial", "unset", "revert"].includes(value) &&
    (/^(margin|padding|border(?:-(?:width|style|color|top|right|bottom|left))?)$/.test(property) ||
      property === "text-decoration")
  )
    return expandSourceCssProperty(
      property,
      property === "margin" ||
        property === "padding" ||
        /^border-(width|style|color)$/.test(property)
        ? "0"
        : "none",
    ).map(([name]) => [name, value]);
  const parts = tokens(value),
    box = /^(margin|padding|border-(?:width|style|color))$/.exec(property);
  if (box && parts.length >= 1 && parts.length <= 4) {
    const [a, b = a, c = a, d = b] = parts;
    return ["top", "right", "bottom", "left"].map(
      (side, index) =>
        [
          property.startsWith("border-")
            ? "border-" + side + property.slice(6)
            : property + "-" + side,
          [a, b, c, d][index]!,
        ] as [string, string],
    );
  }
  if (property === "border" || /^border-(top|right|bottom|left)$/.test(property)) {
    let width = "medium",
      style = "none",
      color = "currentColor";
    for (const part of parts) {
      if (/^(none|hidden|solid|double|dotted|dashed|groove|ridge|inset|outset)$/.test(part))
        style = part;
      else if (/^(thin|medium|thick|[-+.\d])/.test(part)) width = part;
      else color = part;
    }
    const sides = property === "border" ? ["top", "right", "bottom", "left"] : [property.slice(7)];
    return sides.flatMap(
      (side) =>
        [
          ["border-" + side + "-width", width],
          ["border-" + side + "-style", style],
          ["border-" + side + "-color", color],
        ] as [string, string][],
    );
  }
  if (property === "text-decoration") {
    const lines: string[] = [];
    let style = "solid",
      color = "currentColor";
    for (const part of parts) {
      if (["none", "underline", "overline", "line-through"].includes(part)) lines.push(part);
      else if (["solid", "double", "dotted", "dashed", "wavy"].includes(part)) style = part;
      else color = part;
    }
    return [
      ["text-decoration-line", lines.join(" ") || "none"],
      ["text-decoration-style", style],
      ["text-decoration-color", color],
    ];
  }
  return [[property, value]];
}
export function expandSourceCssProperty(property: string, value: string): [string, string][] {
  if (!expandedShorthands.has(property)) return [[property, value]];
  const key = property + "\0" + value;
  const cached = expandedCache.get(key);
  if (cached) return cached.map(([name, item]) => [name, item]);
  const expanded = expandSourceCssPropertyUncached(property, value);
  if (expandedCache.size >= 4096) expandedCache.clear();
  expandedCache.set(
    key,
    expanded.map(([name, item]) => [name, item] as const),
  );
  return expanded;
}
function higher(next: Entry, previous: Entry | undefined): boolean {
  if (!previous) return true;
  if (next.important !== previous.important) return next.important;
  for (const index of [0, 1, 2] as const)
    if (next.specificity[index] !== previous.specificity[index])
      return next.specificity[index] > previous.specificity[index];
  return next.order >= previous.order;
}
/** Portable cascade for the validated document CSS subset. This resolves
 * authored values; it does not measure layout or substitute fonts. */
export class SourceStyleResolver {
  private indexed = new Map<string, Rule[]>();
  private shared = false;
  private nextOrder = 0;
  private readonly cache = new WeakMap<SourceStyleNode, Css>();
  private readonly resolvedStyles = new WeakMap<Css, Map<string, {
    readonly entries: readonly CascadeRule[];
    readonly inlineParent: boolean;
    readonly rootFont: number;
    readonly result: Css;
  }[]>>();
  private readonly specifiedCache = new WeakMap<SourceStyleNode, Css>();
  private readonly declarationCache = new WeakMap<
    SourceStyleNode,
    ReadonlyMap<string, DeclarationEntry>
  >();
  private readonly entriesCache = new WeakMap<SourceStyleNode, readonly CascadeRule[]>();
  private readonly classCache = new WeakMap<SourceStyleNode, ReadonlySet<string>>();
  private readonly specifiedQueryCache = new WeakMap<Css, readonly [string, string, boolean][]>();
  private readonly inlineRules = new Map<string, { rule: CascadeRule; bytes: number }>();
  private work = 0;
  private rootFont = 12;
  private readonly initial: Css;
  private readonly resolvingNodes = new Set<SourceStyleNode>();
  private readonly limits: DocumentReadLimits;
  private readonly revisionIds: Set<string>;
  private readonly combineDecorations: boolean;
  private readonly cssBudget: CssBudget = { nodes: 0 };
  private sourceBytes = 0;
  private stylesheetBytes = 0;
  private stylesheetNodes = 0;
  constructor(
    styles: readonly string[],
    limits: DocumentReadLimits,
    revisionIds: ReadonlySet<string> = new Set(),
    options: SourceStyleResolverOptions = {},
  ) {
    this.limits = readLimits(limits);
    this.revisionIds = new Set(revisionIds);
    this.combineDecorations = options.combineDecorations !== false;
    this.initial = Object.freeze({ ...initial, ...options.initial });
    checkLimit(styles.length, this.limits.maxFiles);
    for (const [index, source] of [
      'p,h1,h2,h3,h4,h5,h6{margin:0;font-weight:inherit;line-height:normal}td,th{padding:0;font-weight:inherit;text-align:inherit;vertical-align:top}[data-word-script="eastAsia"]{font-family:var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="hAnsi"]{font-family:var(--word-font-hAnsi,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="cs"]{font-family:var(--word-font-cs,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))}[data-word-script="ascii"]{font-family:var(--word-font-ascii,var(--word-font-hAnsi,inherit))}',
      ...styles,
    ].entries()) {
      this.compile(index === 0 ? source : this.validated(source, "stylesheet"));
    }
    this.stylesheetBytes = this.sourceBytes;
    this.stylesheetNodes = this.cssBudget.nodes;
  }

  addRevisionId(nodeId: string): void {
    this.revisionIds.add(nodeId);
  }

  /** Append disjoint, newly allocated table classes only after block commit. */
  appendRules(cssText: string, limits: DocumentReadLimits, cssBudget: CssBudget): void {
    if (this.shared) throw new DocumentError("InvalidOperation", "Cannot append to a shared cascade.");
    if (!cssText) return;
    const css = normalizeCss(cssText, "stylesheet", limits, cssBudget);
    const bytes = encode(css).length;
    checkLimit(this.stylesheetBytes += bytes, this.limits.maxFileBytes);
    checkLimit(this.sourceBytes += bytes, this.limits.maxPackageBytes);
    this.compile(css, true);
  }

  private compile(source: string, dynamic = false): void {
    const ast = parse(source, {
      context: "stylesheet",
      parseCustomProperty: true,
    });
    if (ast.type !== "StyleSheet") return;
    for (const item of ast.children) {
      if (item.type !== "Rule" || item.prelude?.type !== "SelectorList")
        throw new DocumentError(
          "UnsupportedFeature",
          "Only validated source styles can be compiled to Office.",
        );
      const rawDeclarations = item.block.children
        .toArray()
        .filter((node): node is Declaration => node.type === "Declaration");
      const compiledDeclarations = compileDeclarations(rawDeclarations);
      for (const choice of item.prelude.children) {
        if (choice.type !== "Selector") continue;
        const compiled = selector(choice),
          description = generate(choice);
        if (dynamic && !/^(?:\.wt-c\d+|\.word-(?:row-exception|continuation-cell|empty-continuation)-[a-zA-Z0-9-]+)+$/.test(description))
          throw new DocumentError("InvalidOperation", "Only new table classes may be appended.");
        const revisionDisplay =
          [".word-main ins", ".word-main del"].includes(description) &&
          compiledDeclarations.every((decl) => {
            const value = decl.value.toLowerCase();
            return (
              (decl.property === "color" && ["#006400", "#a00000"].includes(value)) ||
              (decl.property === "text-decoration" &&
                ["underline", "line-through"].includes(value))
            );
          });
        const rule = {
          ...compiled,
          declarations: compiledDeclarations,
          order: this.nextOrder++,
          revisionDisplay,
        };
        const list = this.indexed.get(rule.key) ?? [];
        list.push(rule);
        this.indexed.set(rule.key, list);
      }
    }
  }
  /** Share compiled rules with a new cascade, with independent nodes and work budgets. */
  fork(revisionIds: ReadonlySet<string> = new Set()): SourceStyleResolver {
    const resolver = new SourceStyleResolver([], this.limits, revisionIds, {
      initial: this.initial,
      combineDecorations: this.combineDecorations,
    });
    this.shared = resolver.shared = true;
    resolver.indexed = this.indexed;
    resolver.sourceBytes = resolver.stylesheetBytes = this.stylesheetBytes;
    resolver.cssBudget.nodes = resolver.stylesheetNodes = this.stylesheetNodes;
    return resolver;
  }
  private validated(source: string, context: "stylesheet" | "declarationList"): string {
    checkLimit(source.length, this.limits.maxFileBytes);
    const bytes = encode(source).byteLength;
    checkLimit(bytes, this.limits.maxFileBytes);
    this.sourceBytes += bytes;
    checkLimit(this.sourceBytes, this.limits.maxPackageBytes);
    return normalizeCss(source, context, this.limits, this.cssBudget);
  }
  private step(): void {
    if (++this.work > this.limits.maxCssNodes + this.limits.maxNodes * 128)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Office style resolution exceeds its work budget.",
      );
  }
  private classSet(node: SourceStyleNode): ReadonlySet<string> {
    let cached = this.classCache.get(node);
    if (cached) return cached;
    const raw = node.attrs.class;
    cached = new Set(raw ? raw.split(/\s+/).filter(Boolean) : []);
    this.classCache.set(node, cached);
    return cached;
  }
  private matches(node: SourceStyleNode, rule: Rule): boolean {
    const compound = (target: SourceStyleNode, part: Compound): boolean => {
      this.step();
      if (part.tag && part.tag !== target.tag) return false;
      if (part.root && target.tag !== "html") return false;
      if (part.classes.length) {
        const classes = this.classSet(target);
        for (let i = 0; i < part.classes.length; i++) {
          if (!classes.has(part.classes[i]!)) return false;
        }
      }
      for (let i = 0; i < part.attrs.length; i++) {
        const attr = part.attrs[i]!;
        const value = target.attrs[attr.name];
        if (value === undefined || (attr.value !== undefined && value !== attr.value)) return false;
      }
      return true;
    };
    let current: SourceStyleNode | undefined = node;
    for (let index = rule.compounds.length - 1; index >= 0; index--) {
      if (index === rule.compounds.length - 1) {
        if (!compound(current!, rule.compounds[index]!)) return false;
      } else {
        let depth = 0;
        while (current && !compound(current, rule.compounds[index]!)) {
          if (++depth > this.limits.maxDepth)
            throw new DocumentError(
              "ResourceLimitExceeded",
              "Source selector ancestry exceeds its depth budget.",
            );
          current = current.parent;
        }
        if (!current) return false;
      }
      current = current?.parent;
    }
    return true;
  }
  private entries(node: SourceStyleNode): CascadeRule[] {
    const known = this.entriesCache.get(node);
    if (known) return [...known];
    const selected = new Set<Rule>();
    const keys: string[] = ["*", node.tag];
    if (node.tag === "html") keys.push(":root");
    if (node.attrs.class) {
      for (const name of this.classSet(node)) keys.push("." + name);
    }
    for (const name of Object.keys(node.attrs)) keys.push("[" + name);
    for (let i = 0; i < keys.length; i++) {
      const rules = this.indexed.get(keys[i]!);
      if (!rules) continue;
      for (let j = 0; j < rules.length; j++) {
        const rule = rules[j]!;
        if (
          this.matches(node, rule) &&
          !(rule.revisionDisplay && this.revisionIds.has(node.attrs["data-node-id"] ?? ""))
        )
          selected.add(rule);
      }
    }
    const entries: CascadeRule[] = [...selected];
    const inline = node.attrs.style;
    if (inline) {
      const cached = this.inlineRules.get(inline);
      if (cached) {
        // As in package admission, each occurrence still costs input bytes
        // and one CSS node, while exact declaration lists share compilation.
        this.sourceBytes += cached.bytes;
        checkLimit(this.sourceBytes, this.limits.maxPackageBytes);
        checkLimit(++this.cssBudget.nodes, this.limits.maxCssNodes, "maxCssNodes", "inline CSS");
        entries.push(cached.rule);
      } else {
        const before = this.sourceBytes;
        const ast = parse(this.validated(inline, "declarationList"), {
          context: "declarationList",
          parseCustomProperty: true,
        });
        if (ast.type === "DeclarationList") {
          const rule: CascadeRule = {
            declarations: compileDeclarations(
              ast.children
                .toArray()
                .filter((item): item is Declaration => item.type === "Declaration"),
            ),
            specificity: [1, 0, 0],
            order: Number.MAX_SAFE_INTEGER,
          };
          this.inlineRules.set(inline, { rule, bytes: this.sourceBytes - before });
          entries.push(rule);
        }
      }
    }
    this.entriesCache.set(node, entries);
    return [...entries];
  }
  get(node: SourceStyleNode): Css {
    const known = this.cache.get(node);
    if (known) return known;
    this.step();
    if (this.resolvingNodes.has(node))
      throw new DocumentError("InvalidOperation", "Source style ancestry contains a cycle.");
    if (this.resolvingNodes.size >= this.limits.maxDepth)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Source style ancestry exceeds its depth budget.",
      );
    this.resolvingNodes.add(node);
    try {
      const parent = node.parent ? this.get(node.parent) : this.initial,
        entries = this.entries(node);
      // Entry matching still runs for each node: descendant selectors can
      // differ even when two ancestors have the same computed declarations.
      const memoizable = node.tag !== "html" && node.tag !== "ol" &&
        node.attrs["data-word-run-overlay"] !== "true" &&
        !this.revisionIds.has(node.attrs["data-node-id"] ?? "") &&
        !entries.some(rule => "compounds" in rule && (rule as Rule).compounds.at(-1)!.attrs
          .some(attr => attr.name !== "data-word-script"));
      const key = memoizable
        ? JSON.stringify([node.tag, node.attrs.class, node.attrs.style, node.attrs["data-word-script"]])
        : "";
      const inlineParent = !!node.parent && inline.has(node.parent.tag);
      let styles = memoizable ? this.resolvedStyles.get(parent) : undefined;
      const matches = styles?.get(key);
      const shared = matches?.find(entry => entry.inlineParent === inlineParent && entry.rootFont === this.rootFont &&
        entry.entries.length === entries.length && entry.entries.every((rule, index) => rule === entries[index]));
      const result = shared?.result ?? this.compute(parent, entries, node);
      if (memoizable && !shared) {
        if (!styles) this.resolvedStyles.set(parent, styles = new Map());
        const values = matches ?? [];
        values.push({ entries, inlineParent, rootFont: this.rootFont, result });
        styles.set(key, values);
      }
      this.cache.set(node, result);
      return result;
    } finally {
      this.resolvingNodes.delete(node);
    }
  }
  /** Match the preview's native inheritance fallback: a late type selector;
   * authored classes, attribute selectors, inline styles and priority still win. */
  withFallback(
    node: SourceStyleNode,
    defaults: Css,
    initialDefaults: Css = {},
    nativeDefaults: Css = {},
    options: Pick<SourceStyleResolverOptions, "combineDecorations"> = {},
  ): Css {
    const parent = node.parent ? this.get(node.parent) : this.initial;
    const defaultDeclarations = compileFallbackDeclarations(defaults, true);
    const entries = this.entries(node);
    const initialDeclarations = compileFallbackDeclarations(initialDefaults);
    if (initialDeclarations.length)
      entries.unshift({
        declarations: initialDeclarations,
        specificity: [0, 0, 0],
        order: -1,
        fallback: true,
      });
    const nativeDeclarations = compileFallbackDeclarations(nativeDefaults);
    if (nativeDeclarations.length)
      entries.unshift({
        declarations: nativeDeclarations,
        specificity: [0, 0, 1],
        order: -2,
        fallback: true,
      });
    if (defaultDeclarations.length)
      entries.push({
        declarations: defaultDeclarations,
        specificity: [0, 0, 1],
        order: Number.MAX_SAFE_INTEGER - 1,
        fallback: true,
      });
    const declared = this.declarations(entries);
    this.declarationCache.set(node, declared);
    this.specifiedCache.set(
      node,
      Object.freeze(
        Object.fromEntries(
          [...declared]
            .filter(([, entry]) => !entry.fallback)
            .map(([name, entry]) => [name, entry.value]),
        ),
      ),
    );
    const result = this.compute(parent, entries, node, options.combineDecorations);
    this.cache.set(node, result);
    return result;
  }
  private classRules(name: string): Rule[] {
    return (this.indexed.get("." + name) ?? []).filter(
      (rule) =>
        rule.compounds.length === 1 &&
        rule.compounds[0]!.classes.length > 0 &&
        rule.compounds[0]!.classes.every((value) => value === name) &&
        !rule.compounds[0]!.tag &&
        !rule.compounds[0]!.root &&
        rule.compounds[0]!.attrs.length === 0,
    );
  }
  private declarations(rules: readonly CascadeRule[]): ReadonlyMap<string, DeclarationEntry> {
    const winners = new Map<string, DeclarationEntry>();
    let serial = 0;
    for (const rule of [...rules].sort((a, b) => a.order - b.order))
      for (const declaration of rule.declarations) {
        this.step();
        const { property, value: raw } = declaration;
        // A variable shorthand has not been substituted yet. Keep its origin for
        // editing/no-op checks instead of pretending that var() is only a color.
        const keys = declaration.isCustom
          ? [[property, raw]]
          : declaration.hasVar &&
              expandSourceCssProperty(property, "initial").some(([key]) => key !== property)
            ? expandSourceCssProperty(property, "initial").map(([key]) => [key, raw])
            : expandSourceCssProperty(property, raw);
        for (const [name, value] of keys) {
          const entry = {
            value: value!,
            property,
            sourceValue: raw,
            important: declaration.important,
            specificity: rule.specificity,
            order: serial++,
            fallback: Boolean(rule.fallback),
            rule,
          };
          if (higher(entry, winners.get(name!))) winners.set(name!, entry);
        }
      }
    return winners;
  }
  private rawDeclarations(rules: readonly CascadeRule[]): Css {
    return Object.freeze(
      Object.fromEntries(
        [...this.declarations(rules)]
          .filter(([, entry]) => !entry.fallback)
          .map(([name, entry]) => [name, entry.value]),
      ),
    );
  }
  /** Winning authored declarations, retaining native role references before var(). */
  specified(node: SourceStyleNode): Css {
    let result = this.specifiedCache.get(node);
    if (!result) {
      const entries = this.declarations(this.entries(node));
      this.declarationCache.set(node, entries);
      result = Object.freeze(
        Object.fromEntries(
          [...entries]
            .filter(([, entry]) => !entry.fallback)
            .map(([name, entry]) => [name, entry.value]),
        ),
      );
      this.specifiedCache.set(node, result);
    }
    return result;
  }
  /** Keep only winning declarations not owned by the supplied style classes.
   * Removing a class first would expose lower-priority resets and turn them
   * into direct overrides when serializing a copied source fragment. */
  specifiedOutsideClasses(node: SourceStyleNode, classes: ReadonlySet<string>): Css {
    const entries = this.declarations(this.entries(node));
    return Object.freeze(
      Object.fromEntries(
        [...entries]
          .filter(
            ([, entry]) =>
              !entry.fallback &&
              !(
                "compounds" in entry.rule &&
                (entry.rule as Rule).compounds.some((compound) =>
                  compound.classes.some((name) => classes.has(name)),
                )
              ),
          )
          .map(([name, entry]) => [name, entry.value]),
      ),
    );
  }
  /** Compare source declarations without resolving away variable provenance.
   * A later longhand prevents an opaque shorthand from being treated as equal. */
  hasSpecified(node: SourceStyleNode, properties: Css): boolean {
    this.specified(node);
    return this.specifiedMatches(this.declarationCache.get(node)!, properties);
  }
  /** Compare the class baseline, conservatively checking each possible target
   * context. Mutually exclusive contexts must not hide one another's paints. */
  hasSpecifiedClass(name: string, properties: Css, tag?: string): boolean {
    const baseline = this.classRules(name);
    if (!this.specifiedMatches(this.declarations(baseline), properties)) return false;
    const plain = new Set(baseline);
    for (const rule of [...this.indexed.values()].flat()) {
      this.step();
      const tail = rule.compounds.at(-1)!;
      if (
        plain.has(rule) ||
        !tail.classes.every((value) => value === name) ||
        (tag !== undefined &&
          ((tail.tag !== undefined && tail.tag !== tag) || (tail.root && tag !== "html")))
      )
        continue;
      if (!this.specifiedMatches(this.declarations([...baseline, rule]), properties)) return false;
    }
    return true;
  }
  private specifiedMatches(
    entries: ReadonlyMap<string, DeclarationEntry>,
    properties: Css,
  ): boolean {
    let expectedProperties = this.specifiedQueryCache.get(properties);
    if (!expectedProperties) {
      let bytes = 0;
      const budget: CssBudget = { nodes: 0 };
      const parsedProps: [string, string, boolean][] = [];
      for (const [name, value] of Object.entries(properties)) {
        const source = ident.encode(name) + ":" + value;
        checkLimit(source.length, this.limits.maxFileBytes);
        bytes += encode(source).byteLength;
        checkLimit(bytes, this.limits.maxFileBytes);
        const ast = parse(normalizeCss(source, "declarationList", this.limits, budget), {
          context: "declarationList",
          parseCustomProperty: true,
        });
        if (
          ast.type !== "DeclarationList" ||
          ast.children.size !== 1 ||
          ast.children.first?.type !== "Declaration"
        )
          throw new DocumentError(
            "InvalidOperation",
            "A source declaration query requires one value per property.",
          );
        const declaration = ast.children.first,
          decoded = ident.decode(declaration.property),
          property = decoded.startsWith("--") ? decoded : decoded.toLowerCase();
        parsedProps.push([
          property,
          generate(declaration.value),
          Boolean(declaration.important),
        ]);
      }
      expectedProperties = parsedProps;
      if (Object.isFrozen(properties)) this.specifiedQueryCache.set(properties, expectedProperties);
    }
    return expectedProperties.every(([property, value, important]) => {
      const opaque =
        /\bvar\(/i.test(value) &&
        expandSourceCssProperty(property, "initial").some(([key]) => key !== property);
      return (
        opaque
          ? expandSourceCssProperty(property, "initial")
          : expandSourceCssProperty(property, value)
      ).every(([name, expected]) => {
        const entry = entries.get(name);
        return (
          !!entry &&
          !entry.fallback &&
          (!important || entry.important) &&
          (opaque
            ? entry.property === property && entry.sourceValue === value
            : entry.value === expected)
        );
      });
    });
  }
  specifiedClass(name: string): Css {
    return this.rawDeclarations(this.classRules(name));
  }
  classStyle(name: string, parent: Css = this.initial): Css {
    return this.compute(parent, this.classRules(name));
  }
  emptyStyle(): Css {
    return this.compute(this.initial, []);
  }
  classKeys(name: string): readonly string[] {
    const keys = new Set<string>();
    for (const rule of this.indexed.get("." + name) ?? [])
      if (
        rule.compounds.length === 1 &&
        rule.compounds[0]!.classes.every((value) => value === name)
      )
        for (const declaration of rule.declarations)
          for (const [key] of expandSourceCssProperty(declaration.property, declaration.value))
            keys.add(key);
    return [...keys];
  }
  private compute(
    parent: Css,
    rules: readonly CascadeRule[],
    node?: SourceStyleNode,
    combineDecorations = this.combineDecorations,
  ): Css {
    const result: Record<string, string> = { ...this.initial },
      custom = new Map<string, Entry>(),
      winners = new Map<string, Entry>();
    for (const [name, value] of Object.entries(parent))
      if (name.startsWith("--") || inherited.has(name)) result[name] = value;
    if (node?.parent && inline.has(node.parent.tag))
      result["background-color"] =
        parent["background-color"]?.toLowerCase() === "currentcolor"
          ? parent.color!
          : (parent["background-color"] ?? this.initial["background-color"]!);
    // A Word edit overlays an existing native run, rather than creating an
    // additional CSS inline box. Keep unspecified run properties inherited,
    // including when rejecting the edit removes the overlay's declarations.
    const runOverlay =
      node?.attrs["data-word-run-overlay"] === "true" ||
      (!!node &&
        ["ins", "del"].includes(node.tag) &&
        this.revisionIds.has(node.attrs["data-node-id"] ?? ""));
    if (runOverlay) {
      if (node?.parent && inline.has(node.parent.tag))
        result["vertical-align"] = parent["vertical-align"]!;
      for (const key of ["text-decoration-line", "text-decoration-style", "text-decoration-color"])
        result[key] = parent[key] ?? this.initial[key]!;
    }
    if (node) {
      if (node.tag === "table")
        for (const key of Object.keys(result))
          if (
            key === "--word-table-floating" ||
            key === "--word-table-overlap" ||
            key.startsWith("--word-table-position-") ||
            key === "--word-table-bidi" ||
            key === "--word-table-width-type" ||
            key.startsWith("--word-table-cell-spacing") ||
            key.startsWith("--word-table-cell-padding-") ||
            key.startsWith("--word-row-cell-spacing") ||
            key.startsWith("--word-row-exception-")
          )
            delete result[key];
      if (node.tag === "ul") result["list-style-type"] = "disc";
      if (node.tag === "ol")
        result["list-style-type"] =
          (
            {
              "1": "decimal",
              a: "lower-alpha",
              A: "upper-alpha",
              i: "lower-roman",
              I: "upper-roman",
            } as Record<string, string>
          )[node.attrs.type ?? "1"] ?? "decimal";
      if (["b", "strong"].includes(node.tag)) result["font-weight"] = "bold";
      if (["em", "i"].includes(node.tag)) result["font-style"] = "italic";
      if (node.tag === "u" || (node.tag === "ins" && !runOverlay))
        result["text-decoration-line"] = "underline";
      if (node.tag === "s" || (node.tag === "del" && !runOverlay))
        result["text-decoration-line"] = "line-through";
      if (/^h[1-6]$/.test(node.tag))
        result["font-size"] = [2, 1.5, 1.17, 1, 0.83, 0.67][Number(node.tag[1]) - 1] + "em";
      if (["sub", "sup"].includes(node.tag))
        result["vertical-align"] = node.tag === "sup" ? "super" : "sub";
      if (["td", "th"].includes(node.tag)) result["vertical-align"] = "top";
    }
    let serial = 0;
    const orderedRules = rules.length > 1 ? [...rules].sort((a, b) => a.order - b.order) : rules;
    for (const rule of orderedRules)
      for (const declaration of rule.declarations) {
        this.step();
        if (declaration.isCustom) {
          const entry = {
            value: declaration.value,
            important: declaration.important,
            specificity: rule.specificity,
            order: serial++,
          };
          if (higher(entry, custom.get(declaration.property))) custom.set(declaration.property, entry);
        }
      }
    if (custom.size > 0) {
      const cycles = new Set<string>(),
        visited = new Set<string>(),
        path: string[] = [];
      const dependencies = (name: string): void => {
        const start = path.indexOf(name);
        if (start >= 0) {
          for (const member of path.slice(start)) cycles.add(member);
          return;
        }
        if (visited.has(name) || !custom.has(name)) return;
        if (path.length >= this.limits.maxDepth)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "CSS variable graph exceeds its depth budget.",
          );
        path.push(name);
        const rawCustom = custom.get(name)!.value;
        this.step();
        if (containsVarReference(rawCustom)) {
          walk(parse(rawCustom, { context: "value", parseCustomProperty: true }), (item) => {
            this.step();
            if (
              item.type === "Function" &&
              ident.decode(item.name).toLowerCase() === "var" &&
              item.children.first?.type === "Identifier"
            )
              dependencies(ident.decode(item.children.first.name));
          });
        }
        path.pop();
        visited.add(name);
      };
      for (const name of custom.keys()) dependencies(name);
      const memo = new Map<string, string | undefined>(),
        resolving = new Set<string>();
      const variable = (name: string): string | undefined => {
        if (memo.has(name)) return memo.get(name);
        if (cycles.has(name)) return undefined;
        if (resolving.has(name)) return undefined;
        if (resolving.size >= this.limits.maxDepth)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "CSS variable resolution exceeds its depth budget.",
          );
        const local = custom.get(name);
        if (!local) return parent[name];
        resolving.add(name);
        const value = ["inherit", "unset"].includes(local.value)
          ? parent[name]
          : local.value === "initial"
            ? undefined
            : resolveSourceCssVariables(local.value, variable, 0, this.limits.maxFileBytes);
        resolving.delete(name);
        memo.set(name, value);
        return value;
      };
      for (const name of custom.keys()) {
        const value = variable(name);
        if (value === undefined) delete result[name];
        else result[name] = value;
      }
    }
    for (const rule of orderedRules)
      for (const declaration of rule.declarations) {
        const { property } = declaration;
        if (declaration.isCustom) continue;
        const resolved = declaration.hasVar
          ? resolveSourceCssVariables(
              declaration.value,
              (name) => result[name],
              0,
              this.limits.maxFileBytes,
            )
          : declaration.value;
        const value =
          resolved !== undefined && isValidCssPropertyValue(property, resolved)
            ? resolved
            : undefined;
        // Invalid-at-computed-value declarations still win cascade and compute to unset.
        for (const [name, expanded] of expandSourceCssProperty(property, value ?? "unset")) {
          const entry = {
            value: expanded,
            important: declaration.important,
            specificity: rule.specificity,
            order: serial++,
          };
          if (higher(entry, winners.get(name))) winners.set(name, entry);
        }
      }
    for (const [name, entry] of winners) {
      const value = entry.value;
      if (value === "inherit" || (value === "unset" && inherited.has(name)))
        result[name] = parent[name] ?? this.initial[name] ?? "initial";
      else if (value === "initial" || value === "unset" || value === "revert")
        result[name] = this.initial[name] ?? "initial";
      else
        result[name] = !isValidCssPropertyValue(name, value)
          ? inherited.has(name)
            ? (parent[name] ?? this.initial[name] ?? "initial")
            : (this.initial[name] ?? "initial")
          : value;
    }
    const base = parseFloat(parent["font-size"] ?? "12pt"),
      size = result["font-size"] ?? "12pt";
    const sizes: Record<string, number> = {
      "xx-small": 7.2,
      "x-small": 9,
      small: 10,
      medium: 12,
      large: 13.5,
      "x-large": 18,
      "xx-large": 24,
      "xxx-large": 36,
      smaller: base / 1.2,
      larger: base * 1.2,
    };
    result["font-size"] =
      String(
        sizes[size] ??
          length(size, {
            font: base,
            rootFont: node?.tag === "html" ? 12 : this.rootFont,
            percent: base,
          }),
      ) + "pt";
    const font = parseFloat(result["font-size"]);
    if (node?.tag === "html") this.rootFont = font;
    // Relative lengths compute on the element that declares them, before they
    // are inherited. Percentages stay relative to layout except for line-height.
    for (const [name, raw] of Object.entries(result)) {
      if (
        name.startsWith("--") ||
        name === "font-family" ||
        name === "font-size" ||
        !/[\d.]r?em\b/i.test(raw)
      )
        continue;
      const ast = parse(raw, { context: "value" });
      walk(ast, (item) => {
        if (item.type === "Dimension" && ["em", "rem"].includes(item.unit.toLowerCase())) {
          item.value = String(
            Number(item.value) * (item.unit.toLowerCase() === "em" ? font : this.rootFont),
          );
          item.unit = "pt";
        }
      });
      result[name] = generate(ast);
    }
    if (result["line-height"] !== "normal" && !/^[\d.]+$/.test(result["line-height"]!))
      result["line-height"] =
        length(result["line-height"]!, { font, rootFont: this.rootFont, percent: font }) + "pt";
    for (const key of ["letter-spacing", "word-spacing"])
      if (result[key] !== "normal")
        result[key] = length(result[key]!, { font, rootFont: this.rootFont, percent: font }) + "pt";
    if (result.color?.toLowerCase() === "currentcolor")
      result.color = parent.color ?? this.initial.color!;
    // Decorations propagate through descendant inline boxes, including from a
    // block ancestor. `none` on a descendant does not erase an ancestor's paint.
    const ownLines = result["text-decoration-line"]!;
    let parentLines =
      node?.parent && !runOverlay ? (parent["text-decoration-line"] ?? "none") : "none";
    // The override applies only where declared. Its custom-property value may
    // be inherited as data, but must not erase marks added by later children.
    if (custom.has(TEXT_DECORATION_RESET) && result[TEXT_DECORATION_RESET] !== undefined)
      parentLines = resetParentDecorations(parentLines, result[TEXT_DECORATION_RESET]!);
    const lines = [
      ...new Set(
        [...parentLines.split(/\s+/), ...ownLines.split(/\s+/)].filter((line) => line !== "none"),
      ),
    ];
    if (lines.length && combineDecorations) {
      if (parentLines !== "none" && ownLines !== "none") {
        const parentColor =
          parent["text-decoration-color"]?.toLowerCase() === "currentcolor"
            ? parent.color
            : parent["text-decoration-color"];
        const ownColor =
          result["text-decoration-color"]?.toLowerCase() === "currentcolor"
            ? result.color
            : result["text-decoration-color"];
        if (
          color(parentColor ?? "#000000", parent.color) !==
            color(ownColor ?? "#000000", result.color) ||
          parent["text-decoration-style"] !== result["text-decoration-style"]
        )
          throw new DocumentError(
            "UnsupportedFeature",
            "Multiple decoration paints cannot share one native Word run property.",
          );
      }
      if (parentLines !== "none" && ownLines === "none") {
        result["text-decoration-style"] = parent["text-decoration-style"]!;
        result["text-decoration-color"] =
          parent["text-decoration-color"]?.toLowerCase() === "currentcolor"
            ? parent.color!
            : parent["text-decoration-color"]!;
      }
      result["text-decoration-line"] = lines.join(" ");
    }
    if (["bolder", "lighter"].includes(result["font-weight"] ?? "")) {
      const weight = parent["font-weight"] === "bold" ? 700 : Number(parent["font-weight"]) || 400;
      result["font-weight"] = String(
        result["font-weight"] === "bolder"
          ? weight < 350
            ? 400
            : weight < 550
              ? 700
              : 900
          : weight < 550
            ? 100
            : weight < 750
              ? 400
              : 700,
      );
    }
    return Object.freeze(result);
  }
}
