import type { WordRevision } from "../contracts/word-revision.js";
import type { WordChunkView, WordNodeView, WordInlineRun, WordSourceElement } from "./types.js";
import type { KernelValue } from "../kernel/types.js";
import { wordCssProperties } from "./chunk-model.js";
import { wordCssMarks } from "./mark-css.js";
import { reviewWordTableStructures } from "./table-review.js";

export type WordRevisionDisplay = "all" | "simple" | "none" | "original";
const inserted = new Set([
  "insert",
  "moveTo",
  "nativeInsert",
  "rowInsert",
  "cellInsert",
  "paragraphInsert",
  "paragraphMoveTo",
]);
const deleted = new Set(["delete", "moveFrom", "rowDelete", "cellDelete", "paragraphDelete", "paragraphMoveFrom"]);

function priorAttributes(attributes: Readonly<Record<string, string>>, before: NonNullable<WordRevision["before"]>) {
  const out = { ...attributes };
  for (const [key, value] of Object.entries(before.attributes ?? {}))
    if (value === null) delete out[key];
    else out[key] = value;
  if (before.properties)
    out.style = [out.style, ...Object.entries(before.properties).map(([name, value]) => name + ":" + value)]
      .filter(Boolean)
      .join(";");
  return out;
}

function cssMarks(css: Readonly<Record<string, string>>): Record<string, KernelValue> {
  const marks = { ...wordCssMarks(css) };
  if (css["font-weight"] !== undefined) marks.bold = /bold|^[6-9]00$/.test(css["font-weight"]);
  if (css["font-style"] !== undefined) marks.italic = css["font-style"] === "italic";
  for (const role of ["ascii", "hAnsi", "eastAsia", "cs"]) {
    const font = css["--word-font-" + role];
    if (font !== undefined) marks[role] = font;
  }
  const line = css["text-decoration-line"];
  if (line !== undefined) {
    // Native underline and strike share a CSS line. Only restore the
    // families recorded by this change, or both for a plain CSS line.
    const underline = marks.underlineStyle !== undefined, strike = marks.dstrike !== undefined;
    if (underline || !strike) marks.underline = line.includes("underline");
    if (strike || !underline) marks.strike = !marks.dstrike && line.includes("line-through");
  }
  return marks;
}

/** A native style attribute replaces its old declarations, while a property
 * patch changes only named keys. Projection and reject use the same scope. */
export function priorRunMarks(before: NonNullable<WordRevision["before"]>, current: WordSourceElement) {
  const attrs = before.attributes;
  const marks = cssMarks({ ...wordCssProperties(attrs?.style ?? ""), ...before.properties });
  if (attrs?.style !== undefined) {
    const now = cssMarks(wordCssProperties(current.attributes.style ?? ""));
    for (const key of Object.keys(now)) {
      if (marks[key] === undefined) marks[key] = null;
      else if (marks[key] === now[key]) delete marks[key];
    }
  }
  if (attrs?.lang !== undefined && attrs.lang !== (current.attributes.lang ?? null)) marks.langVal = attrs.lang;
  return marks;
}

const cached = new WeakMap<WordChunkView, {mode: WordRevisionDisplay; value: WordChunkView}>();

/** Read-only projection of a single source chunk. Keep the original UTF-16
 * offsets on visible runs; hidden text never steals a source caret. Native
 * table inversion is shared with reject, including grid and span contexts. */
export function projectWordRevisionView(view: WordChunkView, mode: WordRevisionDisplay): WordChunkView {
  if (mode === "all") return view;
  const prior = cached.get(view);
  if (prior?.mode === mode) return prior.value;
  const revisions = view.records.flatMap((record) =>
    record.field === "revisions" ? [record.value as unknown as WordRevision] : [],
  );
  if (!revisions.length) return view;
  const original = mode === "original",
    omit = original ? inserted : deleted;
  const hidden = new Set(revisions.filter((r) => omit.has(r.kind)).map((r) => r.nodeId));
  const join = new Set(revisions.filter(r => omit.has(r.kind) && r.kind.startsWith("paragraph")).map(r=>r.nodeId));
  const markup = new Set(revisions.map((r) => r.nodeId));
  const formats = new Map(
    revisions.flatMap((r) => (original && r.kind === "format" && r.before ? [[r.nodeId, r.before] as const] : [])),
  );
  const nodes = new Map(view.nodes);
  let serial = 0;
  const tables = reviewWordTableStructures(
    view,
    revisions,
    revisions,
    original ? "reject" : "accept",
    () => "display-gap-" + view.chunkId + "-" + ++serial,
  );
  const removed = new Set(tables.flatMap((t) => t.removed));
  const replacements = new Map<string, WordNodeView>();
  for (const table of tables) {
    const children = new Map<string, WordNodeView[]>();
    for (let i = table.nodes.length - 1; i >= 0; i--) {
      const item = table.nodes[i]!,
        prior = view.nodes.get(item.nodeId);
      const attributes = { ...item.attributes, "data-node-id": item.nodeId };
      const next: WordNodeView = {
        nodeId: item.nodeId,
        tagName: item.tagName,
        attributes,
        kind: prior?.kind ?? "cell",
        properties:
          item.nodeId === table.tableId ? { ...prior?.properties, grid: table.table.grid } : (prior?.properties ?? {}),
        children:
          children.get(item.nodeId) ?? (item.tagName === "td" || item.tagName === "th" ? (prior?.children ?? []) : []),
      };
      if (item.parentId) {
        const list = children.get(item.parentId) ?? [];
        list.unshift(next);
        children.set(item.parentId, list);
      } else replacements.set(item.nodeId, next);
    }
  }
  for (const id of removed) nodes.delete(id);
  const projectSiblings = (siblings: readonly WordNodeView[]): WordNodeView[] => {
    const visible = siblings.flatMap(project);
    if (!join.size) return visible;
    const result: WordNodeView[] = [];
    for(let i=0;i<visible.length;i++){
      const first = visible[i]!;
      if (!join.has(first.nodeId) || !first.textRange) { result.push(first); continue; }
      const parts = [first];
      while(join.has(visible[i]!.nodeId) && visible[i+1]?.textRange)parts.push(visible[++i]!);
      let offset=0;
      const bounds = parts.map(part=>{
        const from=offset;offset+=view.nodes.get(part.nodeId)?.text?.length??0;
        return {nodeId:part.nodeId,from,to:offset};
      });
      const runs=parts.flatMap((part,index)=>(part.runs??[]).map(run=>({
        ...run,from:run.from+bounds[index]!.from,to:run.to+bounds[index]!.from
      })));
      result.push({...first,runs,text:parts.map(part=>part.text).join(""),properties:{...first.properties,"doffi:continuations":bounds}});
    }
    return result;
  };
  const project = (node: WordNodeView): WordNodeView[] => {
    if (removed.has(node.nodeId) || (hidden.has(node.nodeId) && node.properties.opaque)) {
      nodes.delete(node.nodeId);
      return [];
    }
    node = replacements.get(node.nodeId) ?? node;
    const previous = formats.get(node.nodeId);
    let changed = markup.has(node.nodeId),
      hasHidden = false;
    const run = (item: WordInlineRun): WordInlineRun[] => {
      let restored: Record<string, KernelValue> | undefined;
      const path: WordSourceElement[] = [];
      for (const element of item.path) {
        const id = element.attributes["data-node-id"];
        if (!id || !markup.has(id)) {
          path.push(element);
          continue;
        }
        changed = true;
        if (hidden.has(id)) {
          hasHidden = true;
          return [];
        }
        const before = formats.get(id);
        if (before) {
          restored ??= { ...item.marks };
          for (const [key, value] of Object.entries(priorRunMarks(before, element))) {
            if (value === null) delete restored[key];
            else restored[key] = value;
          }
          path.push({
            ...element,
            tagName: before.tagName ?? element.tagName,
            attributes: priorAttributes(element.attributes, before),
          });
        } else if (element.tagName !== "ins" && element.tagName !== "del") path.push(element);
      }
      const embedId = item.embed?.source.attributes["data-node-id"];
      if (embedId && hidden.has(embedId)) {
        hasHidden = changed = true;
        return [];
      }
      if (path.length === item.path.length && !restored) return [item];
      return [{ ...item, path, marks: restored ?? item.marks }];
    };
    const projected = node.runs?.flatMap(run);
    const children = projectSiblings(node.children);
    const childChanged =
      children.length !== node.children.length || children.some((child, index) => child !== node.children[index]);
    const attrs = previous ? priorAttributes(node.attributes, previous) : { ...node.attributes };
    if (mode === "simple" && (changed || childChanged)) attrs["data-word-simple-revision"] = "true";
    if (hasHidden) attrs["data-word-hidden-revisions"] = "true";
    const next =
      changed || childChanged
        ? {
            ...node,
            tagName: previous?.tagName ?? node.tagName,
            attributes: attrs,
            children,
            ...(projected ? { runs: projected, ...(!projected.length ? { text: "" } : {}) } : {}),
          }
        : node;
    nodes.set(node.nodeId, next);
    return [next];
  };
  const blocks = projectSiblings(view.blocks);
  const value = { ...view, blocks, nodes, records:view.records.filter(record=>record.field!=="revisions") };
  cached.set(view,{value,mode});
  return value;
}
