import { DocumentError } from "@doffi/core";
import { extractCssSelectors } from "../css-selectors.js";
import { detectUnitlessLineHeight } from "../typography-shared.js";
import { markViewNode, ownViewAttribute } from "../view-nodes.js";

const ordinary = ["font-family", "font-size", "font-weight", "font-style", "color", "line-height", "letter-spacing", "text-align", "text-indent", "margin-left", "margin-right", "margin-top", "margin-bottom", "padding-top", "padding-right", "padding-bottom", "padding-left", "tab-size", "text-transform", "font-variant"];
export function inheritedLeading(node: HTMLElement, computed: CSSStyleDeclaration): string {
  const unitless = detectUnitlessLineHeight(node, node.ownerDocument.defaultView!, computed);
  return unitless !== undefined ? String(unitless) : computed.lineHeight;
}

const PROBE_STYLE_KEY = "__probe__";

/** The browser resolves source CSS and variables in the instance's theme. Only
 * low-specificity fallback declarations are added; local source rules win. */
export class PresentationInheritance {
  private readonly sheet: HTMLStyleElement;
  private readonly scratchStyle: CSSStyleDeclaration;
  private serial = 0;
  private work = 0;
  private bytes = 0;
  private readonly names: readonly string[];
  private readonly canMemoize: boolean;
  private readonly referencedAttrs: readonly string[];
  private readonly referencedNodeIds: ReadonlySet<string>;
  private readonly emittedRules = new Map<string, { readonly key: string; readonly serial: number }>();
  private readonly resolvedCache = new Map<string, ReadonlyMap<string, string>>();
  constructor(private readonly document: Document, sourceCss: string, private readonly budget: number) {
    this.names = [...new Set([...ordinary, ...sourceCss.matchAll(/(--office-[a-zA-Z0-9-]+)\s*:/g)].map(item => typeof item === "string" ? item : item[1]!))];
    const selectorsNoStrings = extractCssSelectors(sourceCss, false);
    const selectorsWithStrings = extractCssSelectors(sourceCss, true);
    this.canMemoize = !/:(?:first|last|only|nth)-|:empty|:has\(|[+~](?!=)/i.test(selectorsNoStrings);
    const attrs = new Set<string>(["data-office-kind"]);
    for (const match of selectorsNoStrings.matchAll(/\[\s*([a-zA-Z_:][a-zA-Z0-9_.:-]*)/g)) {
      const attr = match[1]!.toLowerCase();
      if (attr !== "id" && attr !== "class" && attr !== "style" && attr !== "data-sdk-style-key" && attr !== "data-node-id") {
        attrs.add(attr);
      }
    }
    for (const match of selectorsNoStrings.matchAll(/\[\s*data-node-id([^\]]*)\]/gi)) {
      const rest = match[1]!.trim();
      if (!/^=\s*(?:""|''|[^\s\]"']+)$/.test(rest)) attrs.add("data-node-id");
    }
    this.referencedAttrs = [...attrs];
    const nodeIds = new Set<string>();
    for (const match of selectorsWithStrings.matchAll(/\[\s*data-node-id\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s\]"']+))\s*\]/gi)) {
      const id = match[1] ?? match[2] ?? match[3];
      if (id) nodeIds.add(id);
    }
    this.referencedNodeIds = nodeIds;
    this.scratchStyle = document.createElement("div").style;
    this.sheet = markViewNode(document.createElement("style")); document.head.append(this.sheet);
  }
  private buildCssText(values: ReadonlyMap<string, string>): string {
    this.scratchStyle.cssText = "";
    for (const [key, value] of values) if (value) this.scratchStyle.setProperty(key, value);
    return this.scratchStyle.cssText;
  }
  private ancestorContextKey(parent: HTMLElement): string {
    const parts: string[] = [];
    for (let current: HTMLElement | null = parent; current && current.tagName !== "HTML"; current = current.parentElement) {
      let segment =
        current.tagName +
        "\x1e" +
        current.id +
        "\x1e" +
        current.className +
        "\x1e" +
        (current.getAttribute("style") ?? "") +
        "\x1e" +
        (current.getAttribute("data-sdk-style-key") ?? "");
      for (const attr of this.referencedAttrs) {
        const val = current.getAttribute(attr);
        if (val !== null) segment += "\x1e" + attr + "=" + val;
      }
      const nodeId = current.getAttribute("data-node-id");
      if (nodeId && this.referencedNodeIds.has(nodeId)) segment += "\x1eid=" + nodeId;
      parts.push(segment);
    }
    return parts.join("\x1f");
  }
  private rule(node: HTMLElement, values: ReadonlyMap<string, string>): void {
    const cssText = this.buildCssText(values);
    if (!cssText) return;
    const tag = node.tagName.toLowerCase();
    const dedupeKey = tag + "\0" + cssText;
    const existingKeys = node.dataset.sdkStyleKey?.split(/\s+/).filter(Boolean) ?? [];
    let maxNodeSerial = 0;
    for (const token of existingKeys) {
      const parsed = Number(token);
      if (parsed > maxNodeSerial) maxNodeSerial = parsed;
    }
    const cached = this.emittedRules.get(dedupeKey);
    let key: string;
    if (cached && cached.serial > maxNodeSerial) {
      key = cached.key;
    } else {
      if (++this.serial > this.budget * 8) throw new DocumentError("ResourceLimitExceeded", "Presentation inheritance exceeds its node budget.");
      key = String(this.serial);
      const rule = `${tag}:where([data-sdk-style-key~="${key}"]){${cssText}}`;
      this.bytes += rule.length * 2;
      if (this.bytes > this.budget * 1024) throw new DocumentError("ResourceLimitExceeded", "Presentation inheritance exceeds its style budget.");
      const cssSheet = this.sheet.sheet!;
      cssSheet.insertRule(rule, cssSheet.cssRules.length);
      this.emittedRules.set(dedupeKey, { key, serial: this.serial });
    }
    ownViewAttribute(node, "data-sdk-style-key");
    node.dataset.sdkStyleKey = existingKeys.length ? existingKeys.join(" ") + " " + key : key;
  }
  apply(node: HTMLElement, prototypes: readonly HTMLElement[], initial: ReadonlyMap<string, string> = new Map()): void {
    if (!prototypes.length) {
      if (initial.size) this.rule(node, initial);
      return;
    }
    const parent = node.parentElement!;
    let cacheKey: string | undefined;
    if (this.canMemoize) {
      const protoSig = prototypes.map(prototype => {
        const hasKind = prototype.hasAttribute("data-office-kind");
        return (
          prototype.className +
          "\x1e" +
          (prototype.getAttribute("style") ?? "") +
          "\x1e" +
          (hasKind ? "1:" + (prototype.getAttribute("data-office-kind") ?? "") : "0")
        );
      }).join("\x1d");
      const initSig = initial.size ? [...initial.entries()].map(([k, v]) => k + "=" + v).join("\x1e") : "";
      cacheKey = node.tagName + "\0" + this.ancestorContextKey(parent) + "\0" + protoSig + "\0" + initSig;
      const hit = this.resolvedCache.get(cacheKey);
      if (hit) {
        if (hit.size) this.rule(node, hit);
        return;
      }
    }
    const values = new Map(initial);
    const cssSheet = this.sheet.sheet!;
    const tag = node.tagName.toLowerCase();
    for (const prototype of prototypes) {
      const probe = markViewNode(this.document.createElement(node.tagName));
      probe.className = prototype.className; probe.setAttribute("style", prototype.getAttribute("style") ?? "");
      if (prototype.hasAttribute("data-office-kind")) probe.setAttribute("data-office-kind", prototype.getAttribute("data-office-kind")!);
      probe.setAttribute("data-sdk-probe", "");
      let probeRuleIndex = -1;
      parent.append(probe);
      try {
        if (values.size) {
          const cssText = this.buildCssText(values);
          if (cssText) {
            probe.dataset.sdkStyleKey = PROBE_STYLE_KEY;
            probeRuleIndex = cssSheet.insertRule(
              `${tag}:where([data-sdk-style-key~="${PROBE_STYLE_KEY}"]){${cssText}}`,
              cssSheet.cssRules.length,
            );
          }
        }
        const extraNames: string[] = [];
        for (const name of probe.style) if (name.startsWith("--office-")) extraNames.push(name);
        const names = extraNames.length || values.size
          ? new Set([...this.names, ...values.keys(), ...extraNames])
          : this.names;
        const size = Array.isArray(names) ? names.length : (names as Set<string>).size;
        this.work += size;
        if (this.work > this.budget * 256) throw new DocumentError("ResourceLimitExceeded", "Presentation inheritance exceeds its work budget.");
        const computed = this.document.defaultView!.getComputedStyle(probe);
        const leading = inheritedLeading(probe, computed);
        for (const key of names) {
          const value = key === "line-height" ? leading : computed.getPropertyValue(key).trim(); if (value) values.set(key, value);
        }
      } finally {
        probe.remove();
        if (probeRuleIndex >= 0) cssSheet.deleteRule(probeRuleIndex);
      }
    }
    if (cacheKey !== undefined) this.resolvedCache.set(cacheKey, values);
    if (values.size) this.rule(node, values);
  }
}
