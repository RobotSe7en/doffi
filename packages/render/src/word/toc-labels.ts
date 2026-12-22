import type { WordDomData } from "./chunk-dom.js";
import type { WordMeasuredChunk } from "./measure-pool.js";

// These are derived, document-local witnesses, never persisted source or DOM.
interface LabelStyle { readonly values: readonly (readonly [string, string])[]; readonly lang: string }
interface LabelWitness {
  readonly target: string; readonly text: string; readonly width: number; readonly height: number;
  readonly slack: number; readonly styles: readonly LabelStyle[]; readonly start: number; readonly end: number;
}
export interface WordTocLabelProof {
  readonly fieldId: string; readonly sourceId: string; readonly from: number; readonly to: number;
  readonly textLength: number; readonly rows: readonly LabelWitness[];
}
const fontProperties = ["font-family", "font-size", "font-size-adjust", "font-style", "font-weight", "font-stretch", "font-variant", "font-variant-ligatures", "font-variant-numeric", "font-variant-caps", "font-variant-east-asian", "font-variant-position", "font-feature-settings", "font-kerning", "font-optical-sizing", "font-variation-settings", "font-language-override", "text-size-adjust", "letter-spacing", "word-spacing", "text-transform", "text-rendering", "line-height", "white-space", "vertical-align", "direction", "writing-mode", "text-orientation"];
const close = (a: number, b: number): boolean => Math.abs(a - b) < 1 / 64;
const classes = (node: WordDomData, name: string): boolean => (node.attrs.class ?? "").split(/\s+/).includes(name);
const dataText = (node: WordDomData | string): string => typeof node === "string" ? node : node.children.map(dataText).join("");
function ordinary(css: CSSStyleDeclaration): boolean {
  return css.writingMode === "horizontal-tb" && css.direction === "ltr" && css.transform === "none"
    && css.position === "static" && unzoomed(css);
}
function unzoomed(css: CSSStyleDeclaration): boolean { const value = css.getPropertyValue("zoom"); return !value || value === "normal" || Number(value) === 1; }
function unzoomedAncestors(element: HTMLElement): boolean {
  const view = element.ownerDocument.defaultView!;
  for (let node: HTMLElement | null = element; node;) {
    const css = view.getComputedStyle(node); if (!unzoomed(css) || css.transform !== "none") return false;
    const root = node.getRootNode(); node = node.parentElement ?? (root.nodeType === 11 && "host" in root ? (root as ShadowRoot).host as HTMLElement : null);
  }
  return true;
}
function emptyPseudo(element: Element, view: Window): boolean {
  return ["::before", "::after"].every(p => ["none", "normal", '""'].includes(view.getComputedStyle(element, p).content));
}
function style(element: HTMLElement, css: CSSStyleDeclaration): LabelStyle {
  return { values: fontProperties.map(name => [name, css.getPropertyValue(name)] as const), lang: element.closest<HTMLElement>("[lang]")?.lang ?? "" };
}
/** Called only for a changed TOC measurement unit, after its final pagination.
 * Conservative proof: a flexible leader must absorb the entire label delta,
 * and no descendant can introduce independent source coordinates or layout. */
export function captureWordTocLabels(flow: HTMLElement, fieldId: string): WordTocLabelProof | undefined {
  const document = flow.ownerDocument, view = document.defaultView!;
  const fields = [...flow.querySelectorAll<HTMLElement>(".sdk-field-lines[data-node-id]")].filter(e => e.dataset.nodeId === fieldId);
  if (fields.length !== 1 || document.fonts.status !== "loaded" || !unzoomedAncestors(flow)) return undefined;
  if ([...(flow.getRootNode() as Document | ShadowRoot | HTMLElement).querySelectorAll("style")].some(sheet => /data-word-(?:from|to)/.test(sheet.textContent ?? ""))) return undefined;
  const field = fields[0]!, source = field.closest<HTMLElement>("[data-word-source-node]");
  if (!source || source.querySelectorAll(".sdk-field-lines").length !== 1) return undefined;
  // A pure field wrapper has one atomic embed range. Clipped fragments may
  // instead have DOM UTF-16 offsets, which are rebased below without altering
  // that original atomic range.
  const from = Number(source.dataset.wordFrom), to = Number(source.dataset.wordTo);
  if (!source.dataset.wordSourceNode || !Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to <= from) return undefined;
  for (let ancestor: HTMLElement | null = field; ancestor && ancestor !== flow.parentElement; ancestor = ancestor.parentElement) {
    const css = view.getComputedStyle(ancestor);
    if (css.writingMode !== "horizontal-tb" || css.direction !== "ltr" || css.transform !== "none" || Number(css.columnCount) > 1
      || [...css].some(name => /^--word-(?:character|run-width|rotate|grid)/.test(name) && !["", "0", "none", "normal"].includes(css.getPropertyValue(name).trim()))) return undefined;
  }
  const textStarts = new WeakMap<Node, number>(), walker = document.createTreeWalker(source, 4); let length = 0;
  for (let node = walker.nextNode(); node; node = walker.nextNode()) { textStarts.set(node, length); length += node.nodeValue?.length ?? 0; }
  const rows: LabelWitness[] = [], targets = new Set<string>();
  for (const row of [...field.children] as HTMLElement[]) {
    if (row.classList.contains("sdk-page-gap")) continue;
    const css = view.getComputedStyle(row), [title, leader, label] = [...row.children] as HTMLElement[];
    if (!row.classList.contains("sdk-field-line") || !row.dataset.wordTocTarget || targets.has(row.dataset.wordTocTarget)
      || row.children.length !== 3 || !title?.classList.contains("sdk-field-line-label") || !leader?.classList.contains("sdk-field-line-leader") || !label?.classList.contains("sdk-field-line-page")
      || !ordinary(css) || css.display !== "flex" || css.flexDirection !== "row" || css.flexWrap !== "nowrap" || css.alignItems !== "baseline"
      || !emptyPseudo(row, view)) return undefined;
    const leaderCss = view.getComputedStyle(leader), titleCss = view.getComputedStyle(title), labelCss = view.getComputedStyle(label);
    if (Number(leaderCss.flexGrow) <= 0 || !["0px", "0%"].includes(leaderCss.flexBasis)
      || !/^\d+(?:\.\d+)?px$/.test(leaderCss.minWidth)
      || ["padding-left", "padding-right", "border-left-width", "border-right-width"].some(name => parseFloat(leaderCss.getPropertyValue(name)) !== 0)
      || titleCss.flexGrow !== "0" || titleCss.flexBasis !== "auto" || titleCss.flexShrink !== "1"
      || labelCss.flexGrow !== "0" || labelCss.flexBasis !== "auto" || labelCss.flexShrink !== "1" || !ordinary(labelCss) || !["nowrap", "pre"].includes(labelCss.whiteSpace)
      || ["margin", "padding", "border"].some(prefix => ["Top", "Right", "Bottom", "Left"].some(side => parseFloat(labelCss.getPropertyValue(prefix + "-" + side.toLowerCase() + (prefix === "border" ? "-width" : ""))) !== 0))) return undefined;
    const chain: LabelStyle[] = []; let current = label; let leaf: Text | undefined;
    while (chain.length < 8) {
      const itemCss = view.getComputedStyle(current);
      if (!ordinary(itemCss) || !emptyPseudo(current, view) || current.hasAttribute("data-word-source-node") || current.hasAttribute("data-word-from") || current.hasAttribute("data-word-to")
        || current !== label && (current.localName !== "span" || itemCss.display !== "inline" || itemCss.verticalAlign !== "baseline")) return undefined;
      chain.push(style(current, itemCss));
      if (current.childNodes.length !== 1) return undefined;
      const child = current.firstChild!;
      if (child.nodeType === 3) { leaf = child as Text; break; }
      if (child.nodeType !== 1) return undefined;
      current = child as HTMLElement;
    }
    if (!leaf || !/^\d{1,8}$/.test(leaf.data)) return undefined;
    const rect = label.getBoundingClientRect(), min = parseFloat(leaderCss.minWidth), slack = leader.getBoundingClientRect().width - min;
    if (!Number.isFinite(min) || rect.width <= 0 || rect.height <= 0 || slack < 0) return undefined;
    const start = textStarts.get(leaf); if (start === undefined) return undefined;
    rows.push({ target: row.dataset.wordTocTarget, text: leaf.data, width: rect.width, height: rect.height, slack, styles: chain, start, end: start + leaf.length });
    targets.add(row.dataset.wordTocTarget);
  }
  if (!rows.length) return undefined;
  return { fieldId, sourceId: source.dataset.wordSourceNode, from, to, textLength: length, rows };
}
interface TextBox { readonly width: number; readonly height: number; readonly above: number; readonly below: number }
/** Tiny standard DOM probes retain the browser's actual shaping and baseline
 * behavior. No canvas glyph approximation, mono-digit assumption or font load.
 * The old probe must reproduce the measured live box before reuse is allowed. */
export function patchWordTocLabels(result: WordMeasuredChunk, proof: WordTocLabelProof, labels: ReadonlyMap<string, string>, probeHost: HTMLElement): WordMeasuredChunk | undefined {
  const document = probeHost.ownerDocument;
  if (document.fonts.status !== "loaded" || !unzoomedAncestors(probeHost) || proof.rows.some(row => !/^\d{1,8}$/.test(labels.get(row.target) ?? ""))) return undefined;
  const probe = document.createElement("div");
  probe.style.cssText = "all:initial!important;position:absolute!important;left:0!important;top:0!important;visibility:hidden!important;contain:layout style!important;display:inline-flex!important;align-items:baseline!important;white-space:nowrap!important;width:max-content!important";
  const measurements = new Map<string, TextBox>(), replacements = new Map<string, { old: string; next: string }>(), deltas: { start: number; end: number; delta: number }[] = [];
  const auditedGlyphs = new Map<string, Set<string>>();
  for (const row of proof.rows) {
    const key = JSON.stringify(row.styles), glyphs = auditedGlyphs.get(key) ?? new Set<string>();
    for (const char of row.text) glyphs.add(char); auditedGlyphs.set(key, glyphs);
  }
  const measure = (styles: readonly LabelStyle[], text: string): TextBox => {
    const key = JSON.stringify([styles, text]), known = measurements.get(key); if (known) return known;
    let parent: HTMLElement = probe, label: HTMLElement | undefined;
    for (const [index, item] of styles.entries()) {
      const span = document.createElement("span"); span.style.setProperty("all", "initial", "important");
      for (const [name, value] of item.values) if (value) span.style.setProperty(name, value, "important");
      span.style.setProperty("display", index ? "inline" : "block", "important");
      span.style.setProperty("flex", "none", "important"); if (item.lang) span.lang = item.lang;
      parent.append(span); parent = span; label ??= span;
    }
    parent.textContent = text;
    const marker = document.createElement("span"); marker.style.cssText = "all:initial!important;display:block!important;flex:none!important;width:0!important;height:0!important;margin:0!important;padding:0!important;border:0!important";
    probe.append(marker);
    const rect = label!.getBoundingClientRect(), baseline = marker.getBoundingClientRect().top;
    const value = { width: rect.width, height: rect.height, above: baseline - rect.top, below: rect.bottom - baseline };
    measurements.set(key, value); probe.replaceChildren(); return value;
  };
  probeHost.append(probe);
  try {
    for (const row of proof.rows) {
      const next = labels.get(row.target)!; if (next === row.text) continue;
      // New glyphs would need a fresh font-resolution/missing-glyph audit.
      if ([...next].some(char => !auditedGlyphs.get(JSON.stringify(row.styles))!.has(char))) return undefined;
      const oldBox = measure(row.styles, row.text), nextBox = measure(row.styles, next);
      const difference = nextBox.width - oldBox.width;
      if (!close(oldBox.width, row.width) || !close(oldBox.height, row.height) || !close(nextBox.height, oldBox.height)
        || !close(nextBox.above, oldBox.above) || !close(nextBox.below, oldBox.below)
        || !close(difference, 0) && (row.slack < 1 / 64 || difference > row.slack - 1 / 64)) return undefined;
      replacements.set(row.target, { old: row.text, next }); deltas.push({ start: row.start, end: row.end, delta: next.length - row.text.length });
    }
  } finally { probe.remove(); }
  if (!replacements.size) return result;
  const seen = new Set<string>(); let invalid = false;
  const containsField = (node: WordDomData): boolean => node.attrs["data-node-id"] === proof.fieldId || node.children.some(child => typeof child !== "string" && containsField(child));
  const rebase = (offset: number): number => {
    let shift = 0;
    for (const delta of deltas) { if (offset > delta.start && offset < delta.end) { invalid = true; return offset; } if (offset >= delta.end) shift += delta.delta; }
    return offset + shift;
  };
  const patch = (node: WordDomData, target?: string, insideField = false): WordDomData => {
    const inField = insideField || node.attrs["data-node-id"] === proof.fieldId;
    const rowTarget = node.attrs["data-word-toc-target"] ?? target;
    let children: readonly (WordDomData | string)[] = node.children;
    if (inField && classes(node, "sdk-field-line-page") && rowTarget && replacements.has(rowTarget)) {
      const replacement = replacements.get(rowTarget)!;
      if (dataText(node) !== replacement.old) { invalid = true; return node; }
      const replaceLeaf = (item: WordDomData): WordDomData => {
        if (item.children.length !== 1) { invalid = true; return item; }
        const child = item.children[0]!;
        return { ...item, children: [typeof child === "string" ? replacement.next : replaceLeaf(child)] };
      };
      children = replaceLeaf(node).children; seen.add(rowTarget);
    } else children = node.children.map(child => typeof child === "string" ? child : patch(child, rowTarget, inField));
    let attrs = node.attrs;
    if (attrs["data-word-source-node"] === proof.sourceId && attrs["data-word-from"] !== undefined && containsField(node)) {
      const from = Number(attrs["data-word-from"]), to = Number(attrs["data-word-to"]);
      if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to)) invalid = true;
      else if (from !== proof.from || to !== proof.to) attrs = { ...attrs, "data-word-from": String(proof.from + rebase(from - proof.from)), "data-word-to": String(proof.from + rebase(to - proof.from)) };
    }
    return children.every((child, index) => child === node.children[index]) && attrs === node.attrs ? node : { ...node, attrs, children };
  };
  const fragments = result.fragments.map(fragment => ({ ...fragment, data: patch(fragment.data) }));
  return invalid || [...replacements.keys()].some(target => !seen.has(target)) ? undefined : { ...result, fragments };
}
