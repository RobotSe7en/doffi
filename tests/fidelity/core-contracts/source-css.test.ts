import { expect, test } from "vitest";
import { DEFAULT_DOCUMENT_READ_LIMITS as limits, SourceStyleResolver, resolveSourceCssVariables } from "../../../packages/core/src/index.js";
import type { SourceStyleNode } from "../../../packages/core/src/index.js";

const node = (tag: string, attrs: Record<string, string> = {}, parent?: SourceStyleNode): SourceStyleNode => ({ tag, attrs, parent });

test("explicit Office decoration resets remove selected parent marks without changing ordinary CSS or later descendants", () => {
  const root = node("p", { style: "color:red;text-decoration:underline line-through double currentColor" });
  const ordinary = node("span", { style: "text-decoration:none" }, root), cleared = node("span", { style: "text-decoration:none;--office-font-decoration-reset:underline" }, root);
  const styles = new SourceStyleResolver([], limits);
  expect(styles.get(ordinary)["text-decoration-line"]).toBe("underline line-through");
  expect(styles.get(cleared)).toMatchObject({ "text-decoration-line": "line-through", "text-decoration-style": "double", "text-decoration-color": "red" });
  expect(styles.get(node("span", { style: "text-decoration:underline double red" }, cleared))["text-decoration-line"]).toBe("line-through underline");
  const all = node("span", { style: "text-decoration:none;--office-font-decoration-reset:all;color:blue" }, root);
  expect(styles.get(all)["text-decoration-line"]).toBe("none");
  expect(styles.get(node("span", { style: "text-decoration:underline" }, all))["text-decoration-line"]).toBe("underline");
  for (const value of ["", "invalid", "all underline", "underline underline", "none line-through"]) expect(() => styles.get(node("span", { style: "--office-font-decoration-reset:" + (value || '""') }, root))).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
});

test("portable source cascade resolves selectors, priorities, shorthand and inherited computed font roles", () => {
  const root = node("html"), body = node("body", {}, root), outer = node("div", { class: "outer", style: '--face:"宋体";font-size:10pt;--accent:#123456' }, body);
  const paragraph = node("p", { class: "selected", "data-role": "value", style: "margin-left:4pt!important;color:purple" }, outer);
  const child = node("strong", {}, paragraph);
  const styles = new SourceStyleResolver(['.outer p[data-role=value]{color:var(--accent)!important;margin:1pt 2pt;font-size:1.5em;font-family:var(--face)}.selected{color:red;margin-left:9pt!important}'], limits);
  expect(styles.get(paragraph)).toMatchObject({ color: "#123456", "margin-top": "1pt", "margin-left": "4pt", "font-size": "15pt", "font-family": '"宋体"' });
  expect(styles.get(child)).toMatchObject({ color: "#123456", "font-size": "15pt", "font-weight": "bold" });
  expect(styles.specified(paragraph)).toMatchObject({ color: "var(--accent)", "font-size": "1.5em", "font-family": "var(--face)" });
  expect(Object.isFrozen(styles.get(child))).toBe(true); expect(Object.isFrozen(styles.specified(paragraph))).toBe(true);
});

test("own decoration queries distinguish ancestor paint from local none without changing native combined export", () => {
  const paragraph = node("p", { style: "color:red;text-decoration:underline double currentColor" });
  const child = node("span", { style: "color:blue;text-decoration:none" }, paragraph);
  const combined = new SourceStyleResolver([], limits), own = new SourceStyleResolver([], limits, new Set(), { combineDecorations: false });
  expect(combined.get(child)).toMatchObject({ "text-decoration-line": "underline", "text-decoration-style": "double", "text-decoration-color": "red" });
  expect(own.get(paragraph)).toMatchObject({ "text-decoration-line": "underline", "text-decoration-style": "double" });
  expect(own.get(child)).toMatchObject({ "text-decoration-line": "none", "text-decoration-style": "solid", color: "blue" });
  const secondPaint = node("s", { style: "text-decoration-color:blue" }, paragraph);
  expect(() => combined.get(secondPaint)).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
  expect(own.get(secondPaint)).toMatchObject({ "text-decoration-line": "line-through", "text-decoration-color": "blue" });
});

test("source resolver captures options and revision IDs while retaining source snapshot defaults", () => {
  const options = { initial: { color: "red", "font-size": "11pt" }, combineDecorations: false }, revisions = new Set(["revision"]);
  const styles = new SourceStyleResolver([], limits, revisions, options);
  options.initial.color = "blue"; options.combineDecorations = true; revisions.clear();
  expect(styles.get(node("span", { style: "color:currentColor" }))).toMatchObject({ color: "red", "font-size": "11pt" });
  expect(styles.get(node("ins", { "data-node-id": "revision" }))["text-decoration-line"]).toBe("none");
  expect(styles.get(node("span", {}, node("u")))["text-decoration-line"]).toBe("none");
});

test("source resolver bounds aggregate CSS, inline source, ancestry and cyclic variable expansion", () => {
  expect(() => new SourceStyleResolver([".a{color:red}".repeat(50), ".b{color:blue}".repeat(50)], { ...limits, maxCssNodes: 800 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => new SourceStyleResolver([".a{color:red}".repeat(20)], { ...limits, maxFileBytes: 200 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => new SourceStyleResolver([], limits).get(node("p", { style: "color:url(https://invalid.example/)" }))).toThrowError(expect.objectContaining({ code: "InvalidDocument" }));
  const cyclic = { tag: "span", attrs: {}, parent: undefined as SourceStyleNode | undefined }; cyclic.parent = cyclic;
  expect(() => new SourceStyleResolver([], limits).get(cyclic)).toThrowError(expect.objectContaining({ code: "InvalidOperation" }));
  let deep = node("p"); for (let i = 0; i < 8; i++) deep = node("span", {}, deep);
  // The smaller depth remains sufficient to parse the built-in base rules.
  expect(() => new SourceStyleResolver([], { ...limits, maxDepth: 8 }).get(deep)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  const variables = node("p", { style: "--a:var(--b,var(--a));--b:red;color:var(--a,purple)" });
  expect(new SourceStyleResolver([], limits).get(variables).color).toBe("purple");
  expect(() => resolveSourceCssVariables("var(--a) var(--a)", () => "x".repeat(20), 0, 35)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

test("identical inline declarations reuse compilation with per-node cascade and bounded input", () => {
  const styles = new SourceStyleResolver([], { ...limits, maxCssNodes: 64 });
  const parents = [node("div", { style: "font-size:10pt" }), node("div", { style: "font-size:20pt" })];
  const inline = { style: "font-size:1.5em;color:blue" };
  for (let index = 0; index < 24; index++) {
    const size = index % 2 ? "30pt" : "15pt";
    expect(styles.get(node("span", inline, parents[index % 2]))).toMatchObject({ color: "blue", "font-size": size });
  }
  expect(() => {
    for (let index = 0; index < 64; index++) styles.get(node("span", inline, parents[0]));
  }).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

test("fallbacks preserve authored declarations and independent class queries stay frozen", () => {
  const parent = node("div", { style: "color:red" }), p = node("p", { class: "local" }, parent);
  const styles = new SourceStyleResolver(["p{color:green}.local{font-weight:bold}"], limits);
  expect(styles.withFallback(p, { color: "blue" })).toMatchObject({ color: "blue", "font-weight": "bold" });
  expect(styles.specified(p)).toEqual({ "font-weight": "bold", "margin-top": "0", "margin-right": "0", "margin-bottom": "0", "margin-left": "0", "line-height": "normal" });
  expect(styles.classStyle("local")["font-weight"]).toBe("bold");
  expect(Object.isFrozen(styles.specifiedClass("local"))).toBe(true);
});


test("authored declaration queries do not require native length conversion or computed variable values", () => {
  const styles = new SourceStyleResolver([".s{font-size:1vw;text-decoration:underline double var(--ink)}"], limits);
  const target = node("span", { class: "s" });
  expect(styles.specified(target)).toMatchObject({ "font-size": "1vw", "text-decoration-line": "underline double var(--ink)", "text-decoration-style": "underline double var(--ink)", "text-decoration-color": "underline double var(--ink)" });
  expect(() => styles.get(target)).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
});

test("native font-role fallback inherits decoration fields while explicit none overrides without changing HTML ancestor paint semantics", () => {
  const styles = new SourceStyleResolver([".all{text-decoration:underline double}.point{text-decoration-line:none}"], limits);
  const parent = node("span", { class: "all" }), child = node("span", { class: "point" }, parent), fallback = { "text-decoration-line": "inherit", "text-decoration-style": "inherit", "text-decoration-color": "inherit" };
  styles.withFallback(parent, {}, fallback, {}, { combineDecorations: false });
  expect(styles.withFallback(child, {}, fallback, {}, { combineDecorations: false })["text-decoration-line"]).toBe("none");
  expect(styles.get(node("span", {}, parent))["text-decoration-line"]).toBe("underline");
});


test("opaque variable shorthands retain provenance and later longhands prevent false source no-ops", () => {
  const styles = new SourceStyleResolver(['.same{text-decoration:var(--decor)}.partial{text-decoration:var(--decor);text-decoration-line:none}'], limits);
  expect(styles.hasSpecified(node("span", { class: "same" }), { "text-decoration": "var(--decor)" })).toBe(true);
  expect(styles.hasSpecified(node("span", { class: "partial" }), { "text-decoration": "var(--decor)" })).toBe(false);
  const invalid = node("p", { style: "--box:1pt 2pt 3pt 4pt 5pt;margin-left:9pt;margin:var(--box)" });
  expect(styles.get(invalid)["margin-left"]).toBe("0pt");
});


test("source declaration matching bounds patch bytes and nesting before reparsing a value", () => {
  const styles = new SourceStyleResolver([".s{color:red}"], { ...limits, maxFileBytes: 200, maxDepth: 16 }), target = node("span", { class: "s" });
  expect(styles.hasSpecified(target, { color: "red" })).toBe(true);
  expect(() => styles.hasSpecified(target, { color: "r".repeat(201) })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => styles.hasSpecified(target, { width: "calc(".repeat(25) + "1pt" + ")".repeat(25) })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => styles.hasSpecified(target, { color: "red;color:blue" })).toThrowError(expect.objectContaining({ code: "InvalidOperation" }));
});

test("cached property expansion, variable fast path (including CSS escapes), and repeated fallbacks remain exact and unaliased", () => {
  // Shorthand caching must return independent arrays (no shared mutation across queries).
  const styles = new SourceStyleResolver(
    [".box{margin:1pt 2pt;border:1pt solid #112233;--v:#445566;color:var(--v)}"],
    limits,
  );
  const first = styles.classStyle("box");
  const second = styles.classStyle("box");
  expect(first).toEqual(second);
  expect(first).toMatchObject({
    "margin-top": "1pt",
    "margin-right": "2pt",
    "border-top-width": "1pt",
    "border-top-style": "solid",
    "border-top-color": "#112233",
    color: "#445566",
  });

  // Escaped \76ar(...) must still expand through CSS parser instead of hitting fast path.
  const lookup = (name: string) => (name === "--a" ? "12pt" : undefined);
  expect(resolveSourceCssVariables("10pt", lookup)).toBe("10pt");
  expect(resolveSourceCssVariables("\\76 ar(--a)", lookup)).toBe("12pt");

  // Repeated withFallback calls with empty and non-empty defaults keep specificity and caching intact.
  const span = node("span", { class: "box" });
  const plain = node("span");
  expect(styles.withFallback(span, {}, {}, { "font-weight": "bold" })["font-weight"]).toBe("bold");
  expect(styles.withFallback(span, { color: "#778899" }).color).toBe("#445566");
  expect(styles.withFallback(plain, { color: "#778899" }).color).toBe("#778899");
  expect(styles.withFallback(plain, { color: "#778899" }).color).toBe("#778899");
});

test("resolveSourceCssVariables fast-path matches nested fallbacks, multi-var expressions, prefixes, and size budgets", () => {
  const fontChain = "var(--word-font-eastAsia,var(--word-font-ascii,var(--word-font-hAnsi,inherit)))";
  expect(
    resolveSourceCssVariables(fontChain, (name) =>
      name === "--word-font-eastAsia" ? "宋体" : undefined,
    ),
  ).toBe("宋体");
  expect(
    resolveSourceCssVariables(fontChain, (name) =>
      name === "--word-font-ascii" ? "Calibri" : undefined,
    ),
  ).toBe("Calibri");
  expect(
    resolveSourceCssVariables(fontChain, (name) =>
      name === "--word-font-hAnsi" ? '"Noto Sans CJK SC",serif' : undefined,
    ),
  ).toBe('"Noto Sans CJK SC",serif');
  expect(resolveSourceCssVariables(fontChain, () => undefined)).toBe("inherit");
  expect(resolveSourceCssVariables("var(--missing)", () => undefined)).toBeUndefined();
  expect(
    resolveSourceCssVariables("1px solid var(--c, #000)", () => undefined),
  ).toBe("1px solid #000");
  expect(
    resolveSourceCssVariables("var(--a) var(--b)", (name) =>
      name === "--a" ? "1pt" : name === "--b" ? "2pt" : undefined,
    ),
  ).toBe("1pt 2pt");
  expect(
    resolveSourceCssVariables("my-var(--a)", (name) => (name === "--a" ? "9pt" : undefined)),
  ).toBe("my-var(--a)");
  expect(() =>
    resolveSourceCssVariables("var(--big)", () => "x".repeat(50), 0, 32),
  ).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});
