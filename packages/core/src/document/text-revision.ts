import { defaultTreeAdapter, html, parseFragment } from "parse5";
import type { DocumentNode, TextOffsetMapping } from "../runtime.js";
import type { DocumentContentOperation } from "../contracts/operations.js";
import { normalizeCss, setInlineStyle } from "./css.js";
import { annotationNodes } from "../internal/anchors.js";
import { wordScriptRole } from "../word-script.js";
import type { WordScriptRole } from "../word-script.js";
import { bodyTags } from "./html.js";
import type { ParsedHtml } from "./html.js";
import { parseHtmlFragment, serializeHtmlOuter, serializeHtmlTree } from "./html-parser.js";
import { encode } from "./package.js";
import { snapshotWithText } from "./state.js";
import type { DocumentState } from "./state.js";
import { isTextBoundary, textPositions } from "./text.js";
import { checkLimit, freeze } from "./validation.js";

type Replacement = Extract<DocumentContentOperation, { op: "replaceText" }>;
interface OffsetShift {
  readonly originalEnd: number;
  readonly delta: number;
}
interface Run {
  readonly node: DocumentNode;
  readonly patchHtml: string;
  readonly originalPatchHtml: string;
  readonly styleOnly: boolean;
  readonly original: DocumentNode;
  readonly directText: string;
  readonly htmlStart: number;
  readonly bytes: Uint8Array;
  readonly lineage: readonly string[];
  readonly start: number;
  readonly delta: number;
  readonly slotDeltas: ReadonlyMap<number, OffsetShift>;
  readonly shifts: readonly OffsetShift[];
}
const inlineLeafTags = new Set(["span", "p", "strong", "em", "u", "s", "sub", "sup"]);
const inlineChildTags = new Set(["span", "strong", "em", "u", "s", "sub", "sup"]);
const forbiddenWordAttr = /^data-word-(?:native|drawing|control|field|link|bookmark|comment|tab|break|paragraph-mark|reset|note|equation)/;
interface TextRevision {
  readonly structure: ParsedHtml;
  readonly runs: ReadonlyMap<string, Run>;
  readonly ancestors: ReadonlySet<string>;
}
const revisions = new WeakMap<ParsedHtml, TextRevision>();

export function baseHtmlStructure(html: ParsedHtml): ParsedHtml {
  return revisions.get(html)?.structure ?? html;
}

/** These revisions keep the entire validated structure, with only named text
 * leaves changed. Unrelated nodes and their signatures are shared. */
export function changedTextRuns(before: ParsedHtml, after: ParsedHtml): readonly string[] | undefined {
  const left = revisions.get(before), right = revisions.get(after);
  if (!(left || right) || (left?.structure ?? before) !== (right?.structure ?? after)) return;
  const ids = [...new Set([...(left?.runs.keys() ?? []), ...(right?.runs.keys() ?? [])])];
  if (ids.some(id => before.peekNode(id)?.attributes !== after.peekNode(id)?.attributes)) return;
  return ids.filter(id => before.directText(id) !== after.directText(id));
}

/** A style patch is already a definite source change; do not join the HTML
 * projection merely to compare a candidate against its base. */
export function hasStyleChanges(before: ParsedHtml, after: ParsedHtml): boolean {
  const left = revisions.get(before), right = revisions.get(after);
  if ((left?.structure ?? before) !== (right?.structure ?? after)) return false;
  for (const id of new Set([...(left?.runs.keys() ?? []), ...(right?.runs.keys() ?? [])]))
    if (before.peekNode(id)!.attributes.style !== after.peekNode(id)!.attributes.style) return true;
  return false;
}

export function replaceTextLeaf(
  state: DocumentState,
  operation: Replacement,
): { state: DocumentState; textEdits: readonly TextOffsetMapping[] } | undefined {
  const { metadata, manifest, annotations } = state.snapshot, word = metadata.word;
  if ((!word && !metadata.presentation) ||
    word && (word.trackChanges || (word.protection?.enforcement && word.protection.edit !== "none"))) return;
  const { nodeId, from, to, expectedText, text } = operation;
  if (expectedText === text || /[\u0000-\u001f\u007f-\u009f\ud800-\udfff\ufdd0-\ufdef]/u.test(text) ||
    [...text].some(character => (character.codePointAt(0)! & 0xffff) >= 0xfffe)) return;
  const previous = revisions.get(state.html), structure = previous?.structure ?? state.html;
  const original = structure.getNode(nodeId), active = previous?.runs.get(nodeId)?.node ?? original;
  if (!original || !active || !inlineLeafTags.has(active.tagName) ||
    !active.text ||
    !isTextBoundary(active.text, from) || !isTextBoundary(active.text, to) ||
    to < from || active.text.slice(from, to) !== expectedText) return;
  const hasChildren = active.childNodeIds.length > 0;
  if (!hasChildren && structure.directText(nodeId) !== original.text) return;
  // Keep patched runs pairwise-disjoint so baseHtml splicing never overlaps.
  if (previous?.ancestors.has(nodeId)) return;

  const ancestors = new Set(previous?.ancestors), lineage: string[] = [];
  let main = false, slide = false, block = false, scripted = false;
  let script: WordScriptRole | undefined;
  for (let id: string | null = nodeId; id !== null;) {
    if (id !== nodeId && previous?.runs.has(id) && !previous.runs.get(id)!.styleOnly) return;
    const node: Omit<DocumentNode, "text" | "html"> = structure.peekNode(id)!;
    const attrs = node.attributes;
    if (["ins", "del"].includes(node.tagName) ||
      Object.keys(attrs).some(name => forbiddenWordAttr.test(name))) return;
    if (attrs["data-office-field"] !== undefined || attrs["data-office-link"] !== undefined) return;
    if (attrs["data-office-kind"] === "slide") slide = true;
    if (attrs["data-office-story"] !== undefined) {
      if (attrs["data-office-story"] !== "main") return;
      main = true;
    }
    if (/^(?:p|h[1-6])$/.test(node.tagName)) block = true;
    const role = attrs["data-word-script"];
    if (!script && (role === "ascii" || role === "hAnsi" || role === "eastAsia" || role === "cs")) script = role;
    scripted ||= role !== undefined || attrs["data-word-run"] !== undefined;
    lineage.push(id);
    if (id !== nodeId) ancestors.add(id);
    id = node.parentNodeId;
  }
  const role = script ?? "ascii";
  if (!(main || slide) || !block || scripted && [...text].some(character => wordScriptRole(character, role) !== role)) return;
  const checkedIds = new Set(lineage);
  if (hasChildren) {
    const queue = [...active.childNodeIds];
    let visited = 0;
    while (queue.length) {
      if (++visited > 64) return;
      const descId = queue.pop()!;
      const desc = structure.peekNode(descId);
      if (!desc || !inlineChildTags.has(desc.tagName)) return;
      const descAttrs = desc.attributes;
      if (Object.keys(descAttrs).some(name => forbiddenWordAttr.test(name)) ||
        descAttrs["data-office-field"] !== undefined || descAttrs["data-office-link"] !== undefined ||
        descAttrs["data-office-kind"] !== undefined) return;
      checkedIds.add(descId);
      for (const childId of desc.childNodeIds) queue.push(childId);
    }
  }
  if (annotations.length) {
    for (const annotation of annotations) {
      if (annotation.anchor.kind !== "text" && annotation.anchor.kind !== "text-set" &&
        annotationNodes(annotation).some(id => checkedIds.has(id))) return;
    }
  }
  if (word) {
    if (word.fields.some((field) =>
      checkedIds.has(field.nodeId) ||
      (field.endNodeId !== undefined && checkedIds.has(field.endNodeId)) ||
      (field.resultNodeIds?.some((id) => checkedIds.has(id)) ?? false),
    )) return;
    if (word.revisions.some((rev) => checkedIds.has(rev.nodeId))) return;
    if (word.bookmarks.some((bm) => checkedIds.has(bm.startNodeId) || checkedIds.has(bm.endNodeId))) return;
    if (word.controls?.some((ctrl) => checkedIds.has(ctrl.nodeId))) return;
  }
  if (metadata.presentation && (active.attributes["data-office-kind"] !== undefined ||
    metadata.presentation.hyperlinks.some(link => checkedIds.has(link.nodeId)) ||
    metadata.presentation.objects.some(object => object.kind === "connector" &&
      (checkedIds.has(object.startNodeId ?? "") || checkedIds.has(object.endNodeId ?? ""))))) return;
  const replacement = active.text.slice(0, from) + text + active.text.slice(to);
  if (!replacement) return;

  const previousRun = previous?.runs.get(nodeId);
  const startOffset = structure.textOffset(nodeId)!;
  let nodeHtml: string;
  let nextDirectText: string;
  let slotDeltas: Map<number, OffsetShift>;
  if (!hasChildren) {
    const oldText = serializeHtmlOuter(defaultTreeAdapter.createTextNode(active.text));
    const closing = "</" + active.tagName + ">";
    if (!active.html.endsWith(oldText + closing)) return;
    const escaped = serializeHtmlOuter(defaultTreeAdapter.createTextNode(replacement));
    nodeHtml = active.html.slice(0, -(oldText.length + closing.length)) + escaped + closing;
    nextDirectText = replacement;
    slotDeltas = new Map([[0, { originalEnd: startOffset + original.text.length, delta: replacement.length - original.text.length }]]);
  } else {
    const fragment = parseFragment(active.html);
    if (fragment.childNodes.length !== 1) return;
    const rootEl = fragment.childNodes[0]!;
    if (!("tagName" in rootEl) || rootEl.tagName !== active.tagName) return;
    const positions = textPositions(rootEl);
    if (positions.get(rootEl)?.to !== active.text.length) return;
    let slotIndex = -1;
    let slotNode: { nodeName: "#text"; value: string } | undefined;
    let slotFrom = 0;
    for (let i = 0; i < rootEl.childNodes.length; i++) {
      const child = rootEl.childNodes[i]!;
      if (child.nodeName !== "#text" || !("value" in child)) continue;
      const pos = positions.get(child)!;
      if (pos.from <= from && to <= pos.to) {
        slotIndex = i;
        slotNode = child as { nodeName: "#text"; value: string };
        slotFrom = pos.from;
        break;
      }
    }
    if (slotIndex < 0 || !slotNode || !slotNode.value.length) return;
    const localFrom = from - slotFrom, localTo = to - slotFrom;
    const oldSlotText = slotNode.value;
    const nextSlotText = oldSlotText.slice(0, localFrom) + text + oldSlotText.slice(localTo);
    if (!nextSlotText) return;
    slotDeltas = new Map(previousRun?.slotDeltas);
    let priorDelta = 0;
    for (const [idx, shift] of slotDeltas) if (idx < slotIndex) priorDelta += shift.delta;
    const prevSlotDelta = slotDeltas.get(slotIndex)?.delta ?? 0;
    const origSlotLen = oldSlotText.length - prevSlotDelta;
    if (origSlotLen <= 0) return;
    const origEnd = startOffset + (slotFrom - priorDelta) + origSlotLen;
    slotNode.value = nextSlotText;
    nodeHtml = serializeHtmlOuter(rootEl);
    nextDirectText = rootEl.childNodes
      .filter((c): c is typeof c & { value: string } => c.nodeName === "#text" && "value" in c)
      .map((c) => c.value)
      .join("");
    slotDeltas.set(slotIndex, { originalEnd: origEnd, delta: prevSlotDelta + (text.length - (to - from)) });
  }
  const baseHtml = structure.html, htmlStart = previousRun?.htmlStart ?? baseHtml.indexOf(original.html);
  // An authored HTML comment can quote the complete markup of this leaf.
  // Ambiguous serialized positions require the ordinary structural editor.
  if (htmlStart < 0 || !previousRun && baseHtml.indexOf(original.html, htmlStart + original.html.length) >= 0) return;
  const files = state.files, bytes = encode(nodeHtml), sharedBytes = files.get(manifest.entrypoint)!.byteLength;
  const byteLength = (state.textEntry?.byteLength ?? state.htmlDelta?.byteLength ?? sharedBytes) + bytes.length -
    (previousRun?.styleOnly ? encode(active.html).byteLength : previousRun?.bytes.byteLength ?? encode(original.html).byteLength);
  checkLimit(byteLength, state.limits.maxFileBytes, "maxFileBytes", "edited HTML");
  let size = 0;
  for (const file of files.values()) size += file.length;
  checkLimit(size - sharedBytes + byteLength, state.limits.maxPackageBytes, "maxPackageBytes", "the edited package");

  const runs = new Map(previous?.runs);
  const offsetAt = (offset: number, values: ReadonlyMap<string, Run>): number => {
    let result = offset;
    for (const run of values.values()) {
      for (const shift of run.shifts) {
        if (shift.originalEnd <= offset) result += shift.delta;
      }
    }
    return result;
  };
  const documentOffset = offsetAt(startOffset, runs);
  const textEdits = lineage.map(id => {
    const baseOffset = offsetAt(structure.textOffset(id)!, runs);
    return { nodeId: id, from: documentOffset - baseOffset + from, to: documentOffset - baseOffset + to, insertedLength: text.length };
  });
  const node = freeze({ ...active, text: replacement, html: nodeHtml });
  const shifts = [...slotDeltas.values()];
  runs.set(nodeId, { node, original, patchHtml: nodeHtml, originalPatchHtml: original.html, styleOnly: false, directText: nextDirectText, htmlStart, bytes, lineage, start: startOffset, delta: replacement.length - original.text.length, slotDeltas, shifts });
  return { state: overlayState(state, structure, runs, ancestors, byteLength), textEdits };
}

/** Change only a validated element's opening tag, retaining its descendants. */
export function setStyleLeaf(
  state: DocumentState,
  operation: Extract<DocumentContentOperation, { op: "setStyle" }>,
): DocumentState | undefined {
  const { word, presentation } = state.snapshot.metadata;
  if (presentation || word?.trackChanges ||
    word?.protection?.enforcement && word.protection.edit !== "none") return;
  const { nodeId, property, value } = operation;
  const previous = revisions.get(state.html), structure = previous?.structure ?? state.html;
  const original = structure.getNode(nodeId), active = state.html.getNode(nodeId);
  if (!original || !active) return;
  if (active.attributes["data-word-drawing"] &&
    /^(?:width|height|position|left|right|top|bottom|transform)$/.test(property)) return;
  const lineage: string[] = [], ancestors = new Set(previous?.ancestors);
  for (let id: string | null = nodeId; id !== null; id = structure.peekNode(id)!.parentNodeId) {
    if (id !== nodeId && previous?.runs.has(id) && !previous.runs.get(id)!.styleOnly) return;
    if (word?.controls?.some(control => control.nodeId === id && control.lock !== undefined && control.lock !== "unlocked")) return;
    lineage.push(id);
    if (id !== nodeId) ancestors.add(id);
  }
  const style = setInlineStyle(active.attributes.style ?? "", property, value, state.limits);
  if (style === active.attributes.style) return state;
  const budget = { nodes: 0 };
  normalizeCss(style, "declarationList", state.limits, budget);
  const inlineCssStyles = new Map(state.inlineCssStyles);
  let inlineCssNodes = state.inlineCssNodes;
  const oldStyle = active.attributes.style;
  if (oldStyle !== undefined) {
    const old = inlineCssStyles.get(oldStyle)!;
    inlineCssNodes -= old.uses === 1 ? old.nodes : 1;
    if (old.uses === 1) inlineCssStyles.delete(oldStyle);
    else inlineCssStyles.set(oldStyle, { ...old, uses: old.uses - 1 });
  }
  const incoming = inlineCssStyles.get(style);
  inlineCssNodes += incoming ? 1 : budget.nodes;
  inlineCssStyles.set(style, { nodes: budget.nodes, uses: (incoming?.uses ?? 0) + 1 });
  let stylesheetNodes = 0;
  for (const nodes of state.stylesheetNodes.values()) stylesheetNodes += nodes;
  checkLimit(stylesheetNodes + inlineCssNodes, state.limits.maxCssNodes, "maxCssNodes", "inline CSS");
  const opening = (attributes: Readonly<Record<string, string>>) => {
    const element = defaultTreeAdapter.createElement(active.tagName, html.NS.HTML,
      Object.entries(attributes).map(([name, value]) => ({ name, value })));
    return serializeHtmlOuter(element).replace(new RegExp("</" + active.tagName + ">$"), "");
  };
  const attributes = freeze({ ...active.attributes, style });
  const originalPatchHtml = opening(original.attributes), patchHtml = opening(attributes);
  const parent = defaultTreeAdapter.createElement(
    active.parentNodeId === null ? "body" : structure.peekNode(active.parentNodeId)!.tagName,
    html.NS.HTML, [],
  );
  const emptyElement = serializeHtmlOuter(defaultTreeAdapter.createElement(active.tagName, html.NS.HTML,
    Object.entries(attributes).map(([name, value]) => ({ name, value }))));
  // The CSS value is external input. Check just its serialized tag for HTML
  // tokenizer constraints (including forbidden literal control characters).
  if (serializeHtmlTree(parseHtmlFragment(emptyElement, parent, state.limits, bodyTags)) !== emptyElement) return;
  const prior = previous?.runs.get(nodeId), baseHtml = structure.html;
  const htmlStart = prior?.htmlStart ?? baseHtml.indexOf(original.html);
  if (htmlStart < 0 || !prior && baseHtml.indexOf(original.html, htmlStart + original.html.length) >= 0) return;
  const bytes = encode(patchHtml), sharedBytes = state.files.get(state.snapshot.manifest.entrypoint)!.byteLength;
  const byteLength = (state.textEntry?.byteLength ?? state.htmlDelta?.byteLength ?? sharedBytes) + bytes.byteLength -
    encode(opening(active.attributes)).byteLength;
  checkLimit(byteLength, state.limits.maxFileBytes, "maxFileBytes", "edited HTML");
  let packageBytes = 0;
  for (const file of state.files.values()) packageBytes += file.byteLength;
  checkLimit(packageBytes - sharedBytes + byteLength, state.limits.maxPackageBytes, "maxPackageBytes", "the edited package");
  const node: DocumentNode = Object.freeze({
    ...structure.peekNode(nodeId)!, attributes,
    get text() { return active.text; },
    get html() { return patchHtml + active.html.slice(opening(active.attributes).length); },
  });
  const runs = new Map(previous?.runs);
  if (prior && !prior.styleOnly)
    runs.set(nodeId, { ...prior, node, patchHtml: node.html, bytes: encode(node.html) });
  else runs.set(nodeId, { node, original, patchHtml, originalPatchHtml, styleOnly: true,
    directText: structure.directText(nodeId)!, htmlStart, bytes, lineage,
    start: structure.textOffset(nodeId)!, delta: 0, slotDeltas: new Map(), shifts: [] });
  return overlayState({ ...state, inlineCssNodes, inlineCssStyles }, structure, runs, ancestors, byteLength);
}

function overlayState(
  state: DocumentState,
  structure: ParsedHtml,
  runs: ReadonlyMap<string, Run>,
  ancestors: ReadonlySet<string>,
  byteLength: number,
): DocumentState {
  const baseHtml = structure.html;
  const offsetAt = (offset: number): number => {
    let result = offset;
    for (const run of runs.values())
      for (const shift of run.shifts) if (shift.originalEnd <= offset) result += shift.delta;
    return result;
  };
  const ordered = [...runs.values()].sort((a, b) => a.htmlStart - b.htmlStart);
  let cachedSource: string | undefined;
  const source = (): string => {
    if (cachedSource !== undefined) return cachedSource;
    const parts: string[] = [];
    let position = 0;
    for (const run of ordered) {
      parts.push(baseHtml.slice(position, run.htmlStart), run.patchHtml);
      position = run.htmlStart + run.originalPatchHtml.length;
    }
    parts.push(baseHtml.slice(position));
    return (cachedSource = parts.join(""));
  };
  const ancestorViews = new Map<string, DocumentNode>();
  function getNode(id: string): DocumentNode | undefined {
    const patched = runs.get(id);
    if (patched && !patched.styleOnly) return patched.node;
    const entry = structure.getNode(id);
    if (!entry || !ancestors.has(id)) return patched?.node ?? entry;
    const cached = ancestorViews.get(id);
    if (cached) return cached;
    let nodeHtml: string | undefined;
    let nodeText: string | undefined;
    const view: DocumentNode = Object.freeze({
      nodeId: entry.nodeId,
      tagName: entry.tagName,
      attributes: patched?.node.attributes ?? entry.attributes,
      parentNodeId: entry.parentNodeId,
      childNodeIds: entry.childNodeIds,
      get text() {
        if (nodeText === undefined) {
          const start = structure.textOffset(id)!;
          let value = entry.text;
          for (let index = ordered.length - 1; index >= 0; index--) {
            const run = ordered[index]!;
            if (run.styleOnly || !run.lineage.includes(id)) continue;
            const relativeText = run.start - start;
            value =
              value.slice(0, relativeText) +
              run.node.text +
              value.slice(relativeText + run.original.text.length);
          }
          nodeText = value;
        }
        return nodeText;
      },
      get html() {
        if (nodeHtml === undefined) {
          const base = entry.html;
          let value = base;
          for (let index = ordered.length - 1; index >= 0; index--) {
            const run = ordered[index]!;
            if (!run.lineage.includes(id)) continue;
            const relativeHtml = base.indexOf(run.original.html);
            value =
              value.slice(0, relativeHtml) +
              run.patchHtml +
              value.slice(relativeHtml + run.originalPatchHtml.length);
          }
          nodeHtml = value;
        }
        return nodeHtml;
      },
    });
    ancestorViews.set(id, view);
    return view;
  }
  const next: ParsedHtml = {
    ...structure,
    stats: structure.stats,
    inlineCssStyles: state.inlineCssStyles,
    cloneTree: undefined,
    releaseTree: undefined,
    get html() { return source(); },
    getNode,
    peekNode: id => runs.has(id) ? getNode(id) : structure.peekNode(id),
    directText: id => runs.get(id)?.directText ?? structure.directText(id),
    signature: id => {
      if (!runs.has(id)) return structure.signature(id);
      const entry = getNode(id)!;
      if (runs.get(id)!.styleOnly) {
        const signature = JSON.parse(structure.signature(id)!) as [string | null, [string, unknown, unknown]];
        signature[1][1] = Object.entries(entry.attributes).map(([name, value]) => ({ name, value }));
        return JSON.stringify(signature);
      }
      const element = parseFragment(entry.html).childNodes[0]!;
      const tokens = (node: typeof element): unknown => {
        if ("tagName" in node) {
          const childId = node.attrs.find(attr => attr.name === "data-node-id")?.value;
          if (node !== element && childId !== undefined) return { id: childId };
          return [node.tagName, node.attrs, node.childNodes.map(tokens)];
        }
        return node.nodeName === "#text" && "value" in node ? node.value :
          node.nodeName === "#comment" && "data" in node ? { comment: node.data } : null;
      };
      return JSON.stringify([entry.parentNodeId, tokens(element)]);
    },
    textLength(id) {
      const length = structure.textLength(id);
      return length === undefined ? undefined : length + ordered.reduce((delta, run) =>
        delta + (run.lineage.includes(id) ? run.delta : 0), 0);
    },
    textOffset(id) {
      const originalOffset = structure.textOffset(id);
      return originalOffset === undefined ? undefined : offsetAt(originalOffset);
    },
    textScope: (id, begin, end) => {
      const baseOffset = structure.textOffset(id);
      if (baseOffset === undefined) return;
      const shifts = ordered.flatMap(run => run.shifts).sort((a, b) => a.originalEnd - b.originalEnd);
      const originalOffset = (offset: number): number => {
        let delta = 0;
        for (const shift of shifts) {
          const currentEnd = shift.originalEnd + delta + shift.delta;
          if (offset < currentEnd) return Math.min(offset - delta, shift.originalEnd);
          delta += shift.delta;
        }
        return offset - delta;
      };
      const currentOffset = offsetAt(baseOffset);
      return structure.textScope(id, originalOffset(currentOffset + begin) - baseOffset,
        originalOffset(currentOffset + end) - baseOffset);
    },
  };
  revisions.set(next, { structure, runs, ancestors });
  return {
    ...state,
    textEntry: { byteLength, patches: ordered.map(run => run.bytes) },
    html: next,
    snapshot: snapshotWithText(state.snapshot, next),
  };
}
