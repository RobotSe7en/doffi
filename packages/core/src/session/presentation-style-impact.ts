import { generate, ident, parse, walk } from "css-tree";
import type { ContextStyle } from "../contracts/interaction.js";
import { isDeeplyFrozen } from "../document/validation.js";
import type { DeepReadonly } from "../runtime.js";

interface SelectorUse {
  readonly classes: readonly string[];
  readonly ids: readonly string[];
  readonly uncertain: boolean;
}

interface ParsedRule {
  readonly css: string;
  readonly selectors: readonly SelectorUse[];
  readonly always: boolean;
}

interface CompiledImpact {
  readonly rules: readonly ParsedRule[];
  readonly alwaysIndices: readonly number[];
  readonly byClass: ReadonlyMap<string, readonly number[]>;
  readonly byId: ReadonlyMap<string, readonly number[]>;
}

const sheetRuleCache = new Map<string, readonly ParsedRule[]>();
const arrayImpactCache = new WeakMap<
  readonly DeepReadonly<ContextStyle>[],
  (classes: ReadonlySet<string>, ids: ReadonlySet<string>) => string
>();

function parseSheetRules(css: string): readonly ParsedRule[] {
  const cached = sheetRuleCache.get(css);
  if (cached) return cached;
  const parsed: ParsedRule[] = [];
  const ast = parse(css, { context: "stylesheet" });
  if (ast.type === "StyleSheet") {
    ast.children.forEach((rule) => {
      if (rule.type !== "Rule") return;
      const selectors: SelectorUse[] = [];
      let always = false;
      if (rule.prelude.type === "SelectorList") {
        rule.prelude.children.forEach((selector) => {
          const classes: string[] = [];
          const ids: string[] = [];
          let uncertain = false;
          walk(selector, (node) => {
            if (node.type === "ClassSelector") classes.push(ident.decode(node.name));
            else if (node.type === "IdSelector") ids.push(ident.decode(node.name));
            else if (node.type === "PseudoClassSelector" || node.type === "AttributeSelector")
              uncertain = true;
          });
          if (uncertain || (!classes.length && !ids.length)) always = true;
          selectors.push({ classes, ids, uncertain });
        });
      }
      if (!selectors.length) always = true;
      parsed.push({ css: generate(rule), selectors, always });
    });
  }
  if (sheetRuleCache.size >= 256) sheetRuleCache.clear();
  sheetRuleCache.set(css, parsed);
  return parsed;
}

function compileImpact(styles: readonly DeepReadonly<ContextStyle>[]): CompiledImpact {
  const rules: ParsedRule[] = [];
  const alwaysIndices: number[] = [];
  const byClass = new Map<string, number[]>();
  const byId = new Map<string, number[]>();

  for (const sheet of styles) {
    const parsed = parseSheetRules(sheet.css);
    for (let i = 0; i < parsed.length; i++) {
      const rule = parsed[i]!;
      const index = rules.length;
      rules.push(rule);
      if (rule.always) {
        alwaysIndices.push(index);
        continue;
      }
      const addedClasses = new Set<string>();
      const addedIds = new Set<string>();
      for (const use of rule.selectors) {
        if (use.classes.length > 0) {
          const anchor = use.classes[0]!;
          if (!addedClasses.has(anchor)) {
            addedClasses.add(anchor);
            let list = byClass.get(anchor);
            if (!list) {
              list = [];
              byClass.set(anchor, list);
            }
            list.push(index);
          }
        } else if (use.ids.length > 0) {
          const anchor = use.ids[0]!;
          if (!addedIds.has(anchor)) {
            addedIds.add(anchor);
            let list = byId.get(anchor);
            if (!list) {
              list = [];
              byId.set(anchor, list);
            }
            list.push(index);
          }
        }
      }
    }
  }
  return { rules, alwaysIndices, byClass, byId };
}

function matchesRule(
  rule: ParsedRule,
  classes: ReadonlySet<string>,
  ids: ReadonlySet<string>,
): boolean {
  if (rule.always) return true;
  for (let i = 0; i < rule.selectors.length; i++) {
    const use = rule.selectors[i]!;
    if (use.uncertain) return true;
    let ok = true;
    for (let c = 0; c < use.classes.length; c++) {
      if (!classes.has(use.classes[c]!)) {
        ok = false;
        break;
      }
    }
    if (!ok) continue;
    for (let j = 0; j < use.ids.length; j++) {
      if (!ids.has(use.ids[j]!)) {
        ok = false;
        break;
      }
    }
    if (ok) return true;
  }
  return false;
}

/** Conservative selector dependencies; ambiguous selectors remain global. */
export function presentationStyleImpact(
  styles: readonly DeepReadonly<ContextStyle>[],
): (classes: ReadonlySet<string>, ids: ReadonlySet<string>) => string {
  const freezeChecked = isDeeplyFrozen(styles);
  if (freezeChecked) {
    const cached = arrayImpactCache.get(styles);
    if (cached) return cached;
  }
  const compiled = compileImpact(styles);
  const { rules, alwaysIndices, byClass, byId } = compiled;
  const fn = (classes: ReadonlySet<string>, ids: ReadonlySet<string>): string => {
    if (!rules.length) return "";
    const matched = new Set<number>(alwaysIndices);
    for (const name of classes) {
      const candidates = byClass.get(name);
      if (!candidates) continue;
      for (let i = 0; i < candidates.length; i++) {
        const idx = candidates[i]!;
        if (!matched.has(idx) && matchesRule(rules[idx]!, classes, ids)) matched.add(idx);
      }
    }
    for (const id of ids) {
      const candidates = byId.get(id);
      if (!candidates) continue;
      for (let i = 0; i < candidates.length; i++) {
        const idx = candidates[i]!;
        if (!matched.has(idx) && matchesRule(rules[idx]!, classes, ids)) matched.add(idx);
      }
    }
    if (!matched.size) return "";
    const ordered = [...matched].sort((a, b) => a - b);
    let out = "";
    for (let i = 0; i < ordered.length; i++) out += rules[ordered[i]!]!.css;
    return out;
  };
  if (freezeChecked) arrayImpactCache.set(styles, fn);
  return fn;
}
