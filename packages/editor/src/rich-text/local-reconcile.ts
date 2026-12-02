import type { ContentDocumentModel, ContentDocumentSnapshot, DocumentNode } from "@doffi/core";
import type { SourceProjection } from "@doffi/render";
import { caretAt, restoreBookmark } from "./dom.js";
import type { SelectionBookmark } from "./dom.js";

const paragraphSelector = "p,h1,h2,h3,h4,h5,h6";
const protectedAncestorSelector =
  "del,ins,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-content-control],[data-word-native-object]";
const localPatchExcludeSelector =
  ".sdk-word-run-decoration,ins,del,table,section,img,svg,canvas,[data-word-drawing],[data-word-field],[data-word-field-end],[data-word-equation],[data-word-note-reference],[data-word-tab],[data-word-ruby],[data-word-content-control],[data-word-native-object],[data-word-bookmark],[data-word-move-range],[data-doffi-asset],[data-asset-path]";
const runDecorationHtmlPattern =
  /--word-(?:dstrike\s*:\s*1(?:\s*[;"]|$)|run-border|underline-style|text-|ea-|fit-text|opentype-|run-native-|drop-cap)/;
const patchableAttributes = new Set([
  "style", "class", "data-word-style", "data-word-outline-level", "dir", "lang",
]);

export interface LocalReconcileContext {
  readonly root: HTMLElement;
  readonly frame: Document;
  readonly model: ContentDocumentModel;
  readonly previous: ContentDocumentSnapshot;
  readonly next: ContentDocumentSnapshot;
  readonly projection: Pick<SourceProjection, "shell" | "capture" | "ignored">;
  readonly selection: SelectionBookmark | undefined;
  composeParagraph(block: HTMLElement, parsed: HTMLElement): void;
  composeTable?(table: HTMLTableElement, parsed: HTMLElement): void;
  beforeHeight(block: HTMLElement): number;
  scheduleReflow(block: HTMLElement, beforeHeight: number): void;
}

interface ParagraphPatch {
  readonly block: HTMLElement;
  readonly parsed: HTMLElement;
  readonly beforeHeight: number;
  readonly changedAttributes: readonly string[];
  readonly marker: HTMLElement | null;
}

function sameValue(before: unknown, after: unknown): boolean {
  return before === after || JSON.stringify(before) === JSON.stringify(after);
}

function compatibleSnapshots(context: LocalReconcileContext): boolean {
  // History may restore equivalent metadata with different object identities.
  return sameValue(context.previous.styles, context.next.styles) &&
    sameValue(context.previous.metadata, context.next.metadata);
}

function findElement(root: HTMLElement, id: string): HTMLElement | null {
  return root.dataset.nodeId === id ? root :
    root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]');
}

function parseParagraph(node: DocumentNode): HTMLElement {
  return new DOMParser().parseFromString(node.html, "text/html").body.firstElementChild as HTMLElement;
}

function safeParagraph(block: HTMLElement, ignored: (node: Node) => boolean): boolean {
  if (!block.matches(paragraphSelector) || block.matches(localPatchExcludeSelector) ||
    block.closest(protectedAncestorSelector)) return false;
  // Number labels are retained separately. A picture bullet is part of its label.
  if ([...block.querySelectorAll(".sdk-number-marker")].some(marker => !ignored(marker))) return false;
  return [...block.querySelectorAll(localPatchExcludeSelector)].every(element => {
    const marker = element.closest(".sdk-number-marker");
    return marker !== null && ignored(marker);
  });
}

function numbering(context: LocalReconcileContext, paragraph: Element): readonly [string, string] | undefined {
  if (paragraph.getAttribute("data-word-numbering-off") === "true") return;
  const explicit = paragraph.getAttribute("data-word-numbering");
  if (explicit) return [explicit, paragraph.getAttribute("data-word-level") ?? "0"];
  const style = paragraph.getAttribute("data-word-style");
  if (!style) return;
  for (const definition of context.next.metadata.word?.numbering ?? []) {
    const level = definition.levels.find(item => item.pStyle === style);
    if (level) return [definition.numberingId, String(level.level)];
  }
  return undefined;
}

function preparePatch(context: LocalReconcileContext, block: HTMLElement, parsed: HTMLElement): ParagraphPatch | undefined {
  if (!block.isConnected || !safeParagraph(block, context.projection.ignored) || !safeParagraph(parsed, () => false) ||
    block.localName !== parsed.localName || runDecorationHtmlPattern.test(parsed.outerHTML)) return;
  const authored = context.projection.shell(block);
  if (!authored || authored.localName !== parsed.localName) return;
  if (!sameValue(numbering(context, authored), numbering(context, parsed))) return;
  const changedAttributes: string[] = [];
  for (const name of new Set([...authored.attributes, ...parsed.attributes].map(attr => attr.name))) {
    if (authored.getAttribute(name) === parsed.getAttribute(name)) continue;
    if (!patchableAttributes.has(name)) return;
    changedAttributes.push(name);
  }
  return {
    block, parsed, changedAttributes,
    marker: block.querySelector<HTMLElement>(".sdk-number-marker"),
    beforeHeight: block.querySelector(".sdk-page-gap") ? -1 : context.beforeHeight(block),
  };
}

function applyPatch(context: LocalReconcileContext, patch: ParagraphPatch): void {
  const { block, parsed, marker } = patch;
  const markerPosition = marker ? ["position", "text-indent"].map(name =>
    [name, block.style.getPropertyValue(name), block.style.getPropertyPriority(name)] as const) : [];
  for (const name of patch.changedAttributes) {
    const value = parsed.getAttribute(name);
    if (value === null) block.removeAttribute(name);
    else block.setAttribute(name, value);
  }
  const imported = context.frame.importNode(parsed, true);
  block.replaceChildren(...imported.childNodes);
  if (marker) {
    block.prepend(marker);
    for (const [name, value, priority] of markerPosition) {
      if (value) block.style.setProperty(name, value, priority);
    }
  }
  context.composeParagraph(block, parsed);
  context.projection.capture(block, parsed);
}

function annotationsPatchable(context: LocalReconcileContext, before: readonly HTMLElement[], after: readonly HTMLElement[]): boolean {
  if (context.previous.annotations.length !== context.next.annotations.length) return false;
  const idsIn = (blocks: readonly HTMLElement[]): Set<string> => new Set(blocks.flatMap(block =>
    [block, ...block.querySelectorAll<HTMLElement>("[data-node-id]")].map(node => node.dataset.nodeId!)));
  const beforeIds = idsIn(before), afterIds = idsIn(after);
  const ancestors = new Set<string>();
  for (const block of before) {
    for (let el = block.parentElement; el && context.root.contains(el); el = el.parentElement) {
      if (el.dataset.nodeId) ancestors.add(el.dataset.nodeId);
    }
  }
  const previous = new Map(context.previous.annotations.map(annotation => [annotation.annotationId, annotation]));
  for (const annotation of context.next.annotations) {
    const prior = previous.get(annotation.annotationId);
    if (!prior || prior.status !== annotation.status) return false;
    for (const [item, ids] of [[prior, beforeIds], [annotation, afterIds]] as const) {
      const anchor = item.anchor;
      const targets = "nodeId" in anchor ? [anchor.nodeId] :
        "nodeIds" in anchor ? anchor.nodeIds : anchor.kind === "text-set" ? anchor.ranges.map(range => range.nodeId) : [];
      if (!targets.some(id => ids.has(id) || ancestors.has(id))) continue;
      if (item.status === "needs_reanchor" || (anchor.kind !== "text" && anchor.kind !== "text-set") ||
        !targets.every(id => ids.has(id))) return false;
    }
  }
  return true;
}

export function tryPatchSingleParagraph(context: LocalReconcileContext, block: HTMLElement): boolean {
  if (!compatibleSnapshots(context)) return false;
  const nextNode = context.model.getNode(block.dataset.nodeId!);
  if (!nextNode) return false;
  const parsed = parseParagraph(nextNode), patch = preparePatch(context, block, parsed);
  if (!patch || !annotationsPatchable(context, [block], [parsed])) return false;
  applyPatch(context, patch);
  restoreBookmark(context.root, context.selection, context.projection.ignored);
  context.scheduleReflow(block, patch.changedAttributes.length ? -1 : patch.beforeHeight);
  return true;
}

function sourceChildIds(context: LocalReconcileContext, element: HTMLElement): string[] {
  const ids: string[] = [];
  const visit = (parent: Element): void => {
    for (const child of parent.children) {
      if (context.projection.ignored(child)) continue;
      const id = child.getAttribute("data-node-id");
      if (id) ids.push(id);
      else visit(child);
    }
  };
  visit(element);
  return ids;
}

function sameShell(context: LocalReconcileContext, element: HTMLElement, node: DocumentNode): boolean {
  const shell = context.projection.shell(element);
  return Boolean(shell && shell.localName === node.tagName &&
    shell.attributes.length === Object.keys(node.attributes).length &&
    [...shell.attributes].every(attr => node.attributes[attr.name] === attr.value));
}

function compatibleTableStyles(previous: ContentDocumentSnapshot["styles"], next: ContentDocumentSnapshot["styles"]): boolean {
  return previous.length === next.length && previous.every((a, index) => {
    const b = next[index]!;
    if (a.path !== b.path) return false;
    if (a.css === b.css) return true;
    const [short, long] = a.css.length < b.css.length ? [a.css, b.css] : [b.css, a.css];
    return long.startsWith(short) && /^(?:\s*\.wt-edit-\d+(?:\.wt-edit-\d+)*\{[^}]*\})+\s*$/.test(long.slice(short.length));
  });
}

function compatibleTableSnapshots(context: LocalReconcileContext, tableId: string): boolean {
  const withoutTable = (snapshot: ContentDocumentSnapshot) => ({
    ...snapshot.metadata,
    ...(snapshot.metadata.word ? { word: { ...snapshot.metadata.word,
      tables: snapshot.metadata.word.tables.filter(table => table.nodeId !== tableId),
    } } : {}),
  });
  return compatibleTableStyles(context.previous.styles, context.next.styles) &&
    sameValue(withoutTable(context.previous), withoutTable(context.next));
}

function safeTable(
  table: HTMLElement,
  ignored: (node: Node) => boolean,
  info?: NonNullable<ContentDocumentSnapshot["metadata"]["word"]>["tables"][number],
): boolean {
  return table.localName === "table" && !ignored(table) && !info?.continuationFormats?.length &&
    table.style.getPropertyValue("--word-table-floating").trim() !== "1" &&
    !table.closest(".sdk-word-floating-table,.word-table-floating," + protectedAncestorSelector) &&
    !table.querySelector("[rowspan],[data-word-v-merge],.sdk-number-marker,[data-word-grid-gap]," + localPatchExcludeSelector) &&
    !runDecorationHtmlPattern.test(table.outerHTML);
}

export function tryLocalTableUpdate(context: LocalReconcileContext, affectedNodeIds: readonly string[]): boolean {
  if (!context.composeTable || !affectedNodeIds.length) return false;
  const tableIds = new Set<string>(), ancestorIds = new Set<string>();
  const outsideAncestors = new Set<string>();
  for (let node = context.model.getNode(context.root.dataset.nodeId!); node?.parentNodeId;) {
    outsideAncestors.add(node.parentNodeId);
    node = context.model.getNode(node.parentNodeId);
  }
  for (const id of affectedNodeIds) {
    if (outsideAncestors.has(id)) continue;
    const existing = findElement(context.root, id), oldTable = existing?.closest<HTMLElement>("table");
    if (oldTable) tableIds.add(oldTable.dataset.nodeId!);
    let node = context.model.getNode(id);
    while (node && node.tagName !== "table") node = node.parentNodeId ? context.model.getNode(node.parentNodeId) : undefined;
    if (node) tableIds.add(node.nodeId);
    if (!oldTable && !node) ancestorIds.add(id);
  }
  if (tableIds.size !== 1) return false;
  const tableId = [...tableIds][0]!, existingTable = findElement(context.root, tableId);
  const nextTableNode = context.model.getNode(tableId);
  const section = existingTable?.parentElement ??
    (nextTableNode?.parentNodeId ? findElement(context.root, nextTableNode.parentNodeId) : null);
  if (!section?.isConnected || section.localName !== "section" ||
    (existingTable && !existingTable.isConnected) ||
    (nextTableNode && (nextTableNode.tagName !== "table" || nextTableNode.parentNodeId !== section.dataset.nodeId))) return false;
  const sectionNode = context.model.getNode(section.dataset.nodeId!);
  if (!sectionNode || !compatibleTableSnapshots(context, tableId)) return false;
  const oldIds = sourceChildIds(context, section), nextIds = sectionNode.childNodeIds;
  if (!sameValue(oldIds.filter(id => id !== tableId), nextIds.filter(id => id !== tableId)) ||
    (existingTable && nextTableNode && !sameValue(oldIds, nextIds))) return false;
  for (let ancestor: HTMLElement | null = section; ancestor && context.root.contains(ancestor); ancestor = ancestor.parentElement) {
    ancestorIds.delete(ancestor.dataset.nodeId!);
    const node = context.model.getNode(ancestor.dataset.nodeId!);
    if (!node || !sameShell(context, ancestor, node) ||
      (ancestor !== section && !sameValue(sourceChildIds(context, ancestor), node.childNodeIds))) return false;
  }
  if (ancestorIds.size) return false;
  const parsedTable = nextTableNode ? parseParagraph(nextTableNode) : undefined;
  if ((existingTable && !safeTable(existingTable, context.projection.ignored,
    context.previous.metadata.word?.tables.find(table => table.nodeId === tableId))) ||
    (parsedTable && !safeTable(parsedTable, () => false,
      context.next.metadata.word?.tables.find(table => table.nodeId === tableId))) ||
    !annotationsPatchable(context, existingTable ? [existingTable] : [], parsedTable ? [parsedTable] : [])) return false;

  if (parsedTable) {
    const beforeHeight = existingTable
      ? existingTable.querySelector(".sdk-page-gap") ? -1 : context.beforeHeight(existingTable)
      : -1;
    const imported = context.frame.importNode(parsedTable, true) as HTMLTableElement;
    if (existingTable) existingTable.replaceWith(imported);
    else {
      const index = nextIds.indexOf(tableId);
      const followingId = nextIds[index + 1];
      const following = followingId ? findElement(section, followingId) : null;
      section.insertBefore(imported, following);
    }
    context.composeTable(imported, parsedTable);
    context.projection.capture(imported, parsedTable);
    restoreBookmark(context.root, context.selection, context.projection.ignored);
    if (!existingTable && !context.selection) {
      const paragraph = imported.querySelector<HTMLElement>(paragraphSelector);
      if (paragraph) {
        const point = caretAt(paragraph, 0, context.projection.ignored);
        context.frame.getSelection()!.setBaseAndExtent(...point, ...point);
      }
    }
    context.scheduleReflow(imported, beforeHeight);
  } else {
    existingTable!.remove();
    restoreBookmark(context.root, context.selection, context.projection.ignored);
    context.scheduleReflow(existingTable!, -1);
  }
  return true;
}

/** Preflight the entire affected set before mutating any live node. */
export function tryLocalSubscriptionUpdate(context: LocalReconcileContext, affectedNodeIds: readonly string[]): boolean {
  return tryLocalParagraphUpdate(context, affectedNodeIds) || tryLocalTableUpdate(context, affectedNodeIds);
}

function tryLocalParagraphUpdate(context: LocalReconcileContext, affectedNodeIds: readonly string[]): boolean {
  if (!affectedNodeIds.length || !compatibleSnapshots(context)) return false;
  const blocks = new Map<string, HTMLElement | null>();
  const ancestors = new Set<HTMLElement>();
  const outsideAncestors = new Set<string>();
  for (let node = context.model.getNode(context.root.dataset.nodeId!); node?.parentNodeId;) {
    outsideAncestors.add(node.parentNodeId);
    node = context.model.getNode(node.parentNodeId);
  }
  for (const id of affectedNodeIds) {
    const existing = findElement(context.root, id);
    const oldBlock = existing?.closest<HTMLElement>(paragraphSelector);
    if (oldBlock && context.root.contains(oldBlock)) blocks.set(oldBlock.dataset.nodeId!, oldBlock);
    let next = context.model.getNode(id);
    while (next && !/^(?:p|h[1-6])$/.test(next.tagName)) {
      next = next.parentNodeId ? context.model.getNode(next.parentNodeId) : undefined;
    }
    if (next) blocks.set(next.nodeId, findElement(context.root, next.nodeId));
    if (!oldBlock && !next) {
      if (outsideAncestors.has(id)) continue;
      if (!existing) return false;
      ancestors.add(existing);
    }
  }
  if (!blocks.size || blocks.size > 32) return false;
  const patches: ParagraphPatch[] = [], removed: HTMLElement[] = [], added: ParagraphPatch[] = [];
  const parents = new Map<HTMLElement, DocumentNode>();
  for (const [id, block] of blocks) {
    const next = context.model.getNode(id);
    const parent = block?.parentElement ?? (next?.parentNodeId ? findElement(context.root, next.parentNodeId) : null);
    if (!parent || !parent.matches("section,td,th") || parent.closest(protectedAncestorSelector)) return false;
    const parentNode = context.model.getNode(parent.dataset.nodeId!);
    if (!parentNode || (next && next.parentNodeId !== parentNode.nodeId)) return false;
    parents.set(parent, parentNode);
    for (let el: HTMLElement | null = parent; el && context.root.contains(el); el = el.parentElement) {
      if (el.dataset.nodeId) ancestors.add(el);
    }
    if (!next) {
      if (!block || !safeParagraph(block, context.projection.ignored) || block.querySelector(".sdk-number-marker") || numbering(context, block) ||
        runDecorationHtmlPattern.test(block.outerHTML)) return false;
      removed.push(block);
      continue;
    }
    const parsed = parseParagraph(next);
    if (block) {
      const patch = preparePatch(context, block, parsed);
      if (!patch) return false;
      patches.push(patch);
    } else {
      // Numbering labels depend on preceding siblings and cannot be composed here.
      if (!safeParagraph(parsed, () => false) || numbering(context, parsed) ||
        runDecorationHtmlPattern.test(next.html)) return false;
      added.push({ block: context.frame.importNode(parsed, true), parsed,
        beforeHeight: 0, changedAttributes: [], marker: null });
    }
  }
  const structuralParents = new Set<HTMLElement>();
  for (const ancestor of ancestors) {
    const node = context.model.getNode(ancestor.dataset.nodeId!);
    if (!node || !sameShell(context, ancestor, node)) return false;
    const oldIds = sourceChildIds(context, ancestor), nextIds = node.childNodeIds;
    if (sameValue(oldIds, nextIds)) continue;
    if (!parents.has(ancestor)) return false;
    structuralParents.add(ancestor);
    // Unaffected direct objects (such as a table between paragraphs) keep their positions.
    if (!sameValue(oldIds.filter(id => !blocks.has(id)), nextIds.filter(id => !blocks.has(id)))) return false;
    for (const id of blocks.keys()) {
      if (oldIds.indexOf(id) === nextIds.indexOf(id)) continue;
      const block = blocks.get(id), next = context.model.getNode(id);
      if (block?.querySelector(".sdk-number-marker") || next?.attributes["data-word-numbering"]) return false;
    }
  }
  if (structuralParents.size && parents.size !== 1) return false;
  if (!annotationsPatchable(context, [...blocks.values()].filter((block): block is HTMLElement => block !== null),
    [...patches, ...added].map(patch => patch.parsed))) return false;
  for (const block of removed) block.remove();
  for (const patch of patches) applyPatch(context, patch);
  for (const [parent, node] of parents) {
    if (!structuralParents.has(parent)) continue;
    const children = new Map([...parent.children].map(child => [(child as HTMLElement).dataset.nodeId, child as HTMLElement]));
    for (const patch of added) children.set(patch.parsed.dataset.nodeId, patch.block);
    let following: HTMLElement | null = null;
    for (const id of [...node.childNodeIds].reverse()) {
      const block = children.get(id)!;
      if (blocks.has(id)) {
        let next = block.nextElementSibling;
        while (next && context.projection.ignored(next)) next = next.nextElementSibling;
        if (next !== following || block.parentElement !== parent) parent.insertBefore(block, following);
      }
      following = block;
    }
  }
  for (const patch of added) {
    context.composeParagraph(patch.block, patch.parsed);
    context.projection.capture(patch.block, patch.parsed);
  }
  restoreBookmark(context.root, context.selection, context.projection.ignored);
  for (const patch of [...patches, ...added]) {
    context.scheduleReflow(patch.block, structuralParents.size || patch.changedAttributes.length ? -1 : patch.beforeHeight);
  }
  // Removing the last affected paragraph still invalidates pagination.
  for (const block of removed) context.scheduleReflow(block, -1);
  return true;
}
