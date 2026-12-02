import { afterEach, expect, test, vi } from "vitest";
import { Parser } from "parse5";
import {
  createDocumentSession, createWordDocument, DEFAULT_DOCUMENT_READ_LIMITS, openDocument,
  SourceStyleResolver,
} from "@doffi/core";
import type { Annotation, DocumentOperation, DocumentSession, SourceStyleNode } from "@doffi/core";
import { buildDocumentState, materializeDocumentFiles } from "../src/document/state.js";
import { replaceTextLeaf, setStyleLeaf } from "../src/document/text-revision.js";
import { DocumentEdit } from "../src/document/edit.js";

const encode = (value: string) => new TextEncoder().encode(value);
const decode = (value: Uint8Array) => new TextDecoder().decode(value);
const limits = DEFAULT_DOCUMENT_READ_LIMITS;
function fixture(content = '<p data-node-id="p">Alpha Beta</p><p data-node-id="q">Other</p>', annotations: Annotation[] = []) {
  const files = new Map(createWordDocument({ documentId: "incremental" }));
  files.set("content.html", encode(decode(files.get("content.html")!).replace(
    /<p data-node-id="paragraph-1"[^>]*><\/p>/, content,
  )));
  files.set("annotations.json", encode(JSON.stringify(annotations)));
  return files;
}
function prepare(session: DocumentSession, ...operations: DocumentOperation[]) {
  return session.prepare({ protocolVersion: 1, documentId: "incremental",
    baseRevision: session.snapshot().manifest.revision, operations });
}
const textAnnotation = (anchor: Annotation["anchor"]): Annotation => ({
  annotationId: "note", documentId: "incremental", baseRevision: 0,
  status: "open", instruction: "Review", anchor,
});
afterEach(() => vi.restoreAllMocks());

test("commented paragraph typing maps UTF-16 anchors on the overlay and restores undo/redo", () => {
  const files = fixture(undefined, [textAnnotation({ kind: "text", nodeId: "p", from: 6, to: 10, quote: "Beta" })]);
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const before = session.snapshot(), untouched = session.getNode("q");
  const parse = vi.spyOn(Parser, "parse");
  const candidate = prepare(session, { op: "replaceText", nodeId: "p", from: 0, to: 0, expectedText: "", text: "😀 " });
  expect(parse).not.toHaveBeenCalled();
  expect(candidate.mapping.textEdits).toContainEqual({ nodeId: "p", from: 0, to: 0, insertedLength: 3 });
  session.commit(candidate);
  expect(parse).not.toHaveBeenCalled();
  expect(session.getNode("q")).toBe(untouched);
  expect(session.snapshot().metadata).toBe(before.metadata);
  expect(session.getAnnotations()[0]).toMatchObject({ status: "open", anchor: { from: 9, to: 13, quote: "Beta" } });
  const changed = session.snapshot().html;
  session.undo(); expect(session.snapshot().html).toBe(before.html);
  expect(session.getAnnotations()[0]!.anchor).toEqual(before.annotations[0]!.anchor);
  session.redo(); expect(session.snapshot().html).toBe(changed);
  expect(session.getAnnotations()[0]!.anchor).toMatchObject({ from: 9, to: 13 });
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
});

test("unchanged text-set ranges stay incremental, while moved ranges and lost anchors use structural editing", () => {
  const files = fixture(undefined, [textAnnotation({ kind: "text-set", ranges: [
    { nodeId: "p", from: 0, to: 5, quote: "Alpha" }, { nodeId: "q", from: 0, to: 5, quote: "Other" },
  ] })]);
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const untouched = session.getNode("q");
  session.commit(prepare(session, { op: "replaceText", nodeId: "p", from: 10, to: 10, expectedText: "", text: "!" }));
  expect(session.getNode("q")).toBe(untouched);
  session.commit(prepare(session, { op: "replaceText", nodeId: "p", from: 0, to: 0, expectedText: "", text: "X" }));
  expect(session.getAnnotations()[0]!.anchor).toMatchObject({ kind: "text-set", ranges: [
    { nodeId: "p", from: 1, to: 6, quote: "Alpha" }, { nodeId: "q", from: 0, to: 5, quote: "Other" },
  ] });
  session.commit(prepare(session, { op: "replaceText", nodeId: "p", from: 1, to: 6, expectedText: "Alpha", text: "Gone" }));
  expect(session.getAnnotations()[0]!.status).toBe("needs_reanchor");
});

test("setStyle patches opening tags, shares descendants and buffers, and restores history", () => {
  const files = fixture('<p data-node-id="p" title="a &gt; b"><span data-node-id="s">Alpha</span></p><p data-node-id="q">Other</p>');
  const state = buildDocumentState(files, limits), child = state.html.getNode("s");
  const next = setStyleLeaf(state, { op: "setStyle", nodeId: "p", property: "color", value: "red" })!;
  expect(next.files).toBe(state.files);
  expect(next.files.get("content.html")).toBe(state.files.get("content.html"));
  expect(next.textEntry!.patches.map(decode)).toEqual(['<p data-node-id="p" title="a > b" style="color:red">']);
  expect(next.html.getNode("s")).toBe(child);
  expect(next.html.peekNode("p")!.attributes.style).toBe("color:red");
  expect(decode(materializeDocumentFiles(next).get("content.html")!)).toBe(next.snapshot.html);
  expect(next.html.getNode("document-root")!.html).toContain(next.html.getNode("p")!.html);
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const before = session.snapshot(), untouched = session.getNode("q");
  const parse = vi.spyOn(Parser, "parse");
  const candidate = prepare(session, { op: "setStyle", nodeId: "p", property: "color", value: "red" });
  expect(candidate.changes).toContainEqual({ nodeId: "p", kind: "modified" });
  session.commit(candidate); expect(parse).not.toHaveBeenCalled();
  expect(session.getNode("q")).toBe(untouched);
  expect(session.snapshot().metadata).toBe(before.metadata);
  const after = session.snapshot().html;
  session.undo(); expect(session.snapshot().html).toBe(before.html);
  session.redo(); expect(session.snapshot().html).toBe(after);
  expect(session.commit(prepare(session, { op: "setStyle", nodeId: "p", property: "color", value: "red" })).changed).toBe(false);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
});

test("text and style overlays compose on the same leaf and its ancestors without re-parsing", () => {
  const session = createDocumentSession(openDocument(fixture('<p data-node-id="p"><span data-node-id="s">Alpha</span></p><p data-node-id="q">Other</p>'), { kind: "document" }));
  const untouched = session.getNode("q"), parse = vi.spyOn(Parser, "parse");
  for (const operation of [
    { op: "setStyle", nodeId: "p", property: "color", value: "red" },
    { op: "setStyle", nodeId: "s", property: "font-weight", value: "bold" },
    { op: "replaceText", nodeId: "s", from: 5, to: 5, expectedText: "", text: "!" },
    { op: "setStyle", nodeId: "s", property: "color", value: "blue" },
    { op: "setStyle", nodeId: "p", property: "color", value: "green" },
  ] satisfies DocumentOperation[]) session.commit(prepare(session, operation));
  expect(parse).not.toHaveBeenCalled();
  expect(session.getNode("q")).toBe(untouched);
  expect(session.getNode("p")!.text).toBe("Alpha!");
  expect(session.getNode("s")!.attributes.style).toBe("font-weight:bold;color:blue");
  const saved = session.serialize();
  expect(decode(saved.get("content.html")!)).toBe(session.snapshot().html);
  expect(openDocument(saved, { kind: "document" }).snapshot()).toEqual(session.snapshot());
  for (let index = 0; index < 5; index++) session.undo();
  expect(session.getNode("s")!.text).toBe("Alpha");
  for (let index = 0; index < 5; index++) session.redo();
  expect(session.getNode("p")!.text).toBe("Alpha!");
});

test("style overlays enforce the complete CSS budget, including duplicate declaration lists", () => {
  const state = buildDocumentState(fixture('<p data-node-id="p" style="color:red">A</p><p data-node-id="q" style="color:red">B</p>'), limits);
  const cssNodes = state.inlineCssNodes + [...state.stylesheetNodes.values()].reduce((a, b) => a + b, 0);
  const bounded = { ...state, limits: { ...limits, maxCssNodes: cssNodes } };
  expect(() => setStyleLeaf(bounded, { op: "setStyle", nodeId: "q", property: "font-size", value: "14pt" }))
    .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  const recolored = setStyleLeaf(state, { op: "setStyle", nodeId: "q", property: "color", value: "blue" })!;
  const reparsed = buildDocumentState(materializeDocumentFiles(recolored), limits);
  expect(recolored.inlineCssNodes).toBe(reparsed.inlineCssNodes);
  const restored = setStyleLeaf(recolored, { op: "setStyle", nodeId: "q", property: "color", value: "red" })!;
  expect(restored.inlineCssNodes).toBe(state.inlineCssNodes);
  expect(restored.snapshot.html).toBe(state.snapshot.html);
  for (const [property, value] of [["color", "red;background-color:blue"], ["onclick", "bad"], ["color", "url(https://example.com)"]])
    expect(() => setStyleLeaf(state, { op: "setStyle", nodeId: "p", property: property!, value: value! })).toThrow();
});

test("text overlays preserve structural sharing and reject non-text annotations touching the edit", () => {
  const state = buildDocumentState(fixture(), limits);
  const next = replaceTextLeaf(state, { op: "replaceText", nodeId: "p", from: 6, to: 10, expectedText: "Beta", text: "B" })!;
  expect(next.state.html.getNode("q")).toBe(state.html.getNode("q"));
  expect(next.state.html.textLength("document-root")).toBe(state.html.textLength("document-root")! - 3);
  expect(next.state.html.textOffset("q")).toBe(state.html.textOffset("q")! - 3);
  const objectState = buildDocumentState(fixture(undefined, [textAnnotation({ kind: "node", nodeId: "p" })]), limits);
  expect(replaceTextLeaf(objectState, { op: "replaceText", nodeId: "p", from: 0, to: 1, expectedText: "A", text: "a" })).toBeUndefined();
});

test("structural insert/reconcile round trips without full-document parsing and preserves AST checkpoints", () => {
  const state = buildDocumentState(fixture(), limits);
  let serial = 0;
  const edit = new DocumentEdit(state, limits, () => `new-${++serial}`);
  const parse = vi.spyOn(Parser, "parse");
  edit.apply({ op: "insertFragment", nodeId: "p", position: "after", html: '<p style="color:red">Inserted 😀</p>' });
  const first = edit.verifiedHtml(edit.html())!.parsed;
  const firstHtml = first.html;
  edit.apply({ op: "reconcileFragment", nodeId: "p", html: '<strong>Updated</strong>', textEdits: [] });
  expect(parse).not.toHaveBeenCalled();
  expect(first.getNode("p")!.text).toBe("Alpha Beta");
  expect(first.html).toBe(firstHtml);
  const final = edit.verifiedHtml(edit.html())!;
  const files = new Map(state.files).set("content.html", encode(final.parsed.html));
  expect(buildDocumentState(files, limits).snapshot.html).toBe(final.parsed.html);
  const session = createDocumentSession(openDocument(fixture(), { kind: "document" }));
  const original = session.snapshot().html;
  session.commit(prepare(session,
    { op: "insertFragment", nodeId: "p", position: "after", html: '<p>Inserted</p>' },
    { op: "reconcileFragment", nodeId: "p", html: '<strong>Updated</strong>', textEdits: [] }));
  const changed = session.snapshot().html;
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.undo(); expect(session.snapshot().html).toBe(original);
  session.redo(); expect(session.snapshot().html).toBe(changed);
});

test("AST CSS caches invalidate changed elements and keep duplicate-style budgets after removal", () => {
  const state = buildDocumentState(fixture('<p data-node-id="p" style="color:red">A</p><p data-node-id="q" style="color:red">B</p>'), limits);
  const edit = new DocumentEdit(state, limits, () => "new");
  edit.apply({ op: "setStyle", nodeId: "p", property: "color", value: "red" });
  edit.apply({ op: "removeNode", nodeId: "p" });
  edit.apply({ op: "setStyle", nodeId: "q", property: "font-size", value: "14pt" });
  const verified = edit.verifiedHtml(edit.html())!;
  const fresh = buildDocumentState(new Map(state.files).set("content.html", encode(verified.parsed.html)), limits);
  expect(verified.cssNodes).toBe(fresh.inlineCssNodes);
  expect(verified.parsed.getNode("q")!.attributes.style).toBe("color:red;font-size:14pt");
});

test("unchanged metadata and annotations retain references through the general preparation path", () => {
  const session = createDocumentSession(openDocument(fixture(), { kind: "document" }));
  const before = session.snapshot();
  const candidate = prepare(session,
    { op: "setStyle", nodeId: "p", property: "color", value: "red" },
    { op: "setStyle", nodeId: "q", property: "color", value: "blue" });
  expect(candidate.preview.metadata).toBe(before.metadata);
  expect(candidate.preview.annotations).toBe(before.annotations);
  session.commit(candidate);
  expect(session.snapshot().metadata).toBe(before.metadata);
  expect(session.snapshot().annotations).toEqual(before.annotations);
  session.commit(prepare(session, { op: "setWordParagraph", nodeId: "p", styleId: "Heading1" }));
  expect(session.getNode("p")!.tagName).toBe("h1");
  session.commit(prepare(session, { op: "addAnnotation", annotation: { ...textAnnotation({ kind: "text", nodeId: "q", from: 0, to: 5, quote: "Other" }), baseRevision: session.snapshot().manifest.revision } }));
  expect(session.getAnnotations()).toHaveLength(1);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
});

test("structural validation rejects unstable, executable, malformed, and over-budget fragments atomically", () => {
  const session = createDocumentSession(openDocument(fixture(), { kind: "document" }));
  const before = session.snapshot();
  for (const html of ['<p>nested paragraph</p>', '<span onclick="bad()">bad</span>', '<script>bad()</script>',
    '<span style="color:url(https://example.com)">bad</span>', '<span>&unknown;</span>', '<img src="missing.png">']) {
    for (const operation of [
      { op: "insertFragment" as const, nodeId: "p", position: "end" as const, html },
      { op: "reconcileFragment" as const, nodeId: "p", html, textEdits: [] },
    ]) expect(() => prepare(session, operation)).toThrow();
  }
  expect(session.snapshot()).toBe(before);
  const state = buildDocumentState(fixture(), limits);
  const edit = new DocumentEdit(state, { ...limits, maxFileBytes: encode(state.snapshot.html).byteLength + 5 }, () => "new");
  expect(() => edit.apply({ op: "insertFragment", nodeId: "p", position: "after", html: '<p>😀😀😀</p>' }))
    .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

const node = (tag: string, attrs: Record<string, string> = {}, parent?: SourceStyleNode): SourceStyleNode => ({ tag, attrs, parent });
test("source styles share exact resolution contexts while preserving selector and native-role distinctions", () => {
  const styles = new SourceStyleResolver(['.run{color:blue;font-size:1.2em}[data-left] .run{font-weight:bold}[data-special]{color:red}'], limits);
  const root = node("div", { style: 'font-size:10pt;--word-font-eastAsia:serif;--word-font-ascii:sans-serif' });
  const left = node("div", { "data-left": "yes" }, root), right = node("div", {}, root);
  expect(styles.get(left)).toBe(styles.get(right));
  const a = node("span", { class: "run", style: "line-height:1.5" }, left);
  const b = node("span", { class: "run", style: "line-height:1.5", "data-unused": "different" }, left);
  expect(styles.get(a)).toBe(styles.get(b));
  expect(styles.get(a)).toEqual(new SourceStyleResolver(['.run{color:blue;font-size:1.2em}[data-left] .run{font-weight:bold}[data-special]{color:red}'], limits).get(b));
  expect(styles.get(node("span", { class: "run", style: "line-height:1.5" }, right))["font-weight"]).toBe("normal");
  expect(styles.get(node("span", { class: "run", "data-special": "yes" }, left)).color).toBe("red");
  expect(styles.get(node("span", { "data-word-script": "eastAsia" }, root))["font-family"]).toBe("serif");
  expect(styles.get(node("span", { "data-word-script": "ascii" }, root))["font-family"]).toBe("sans-serif");
  expect(styles.get(node("ol", { type: "a" }, root))["list-style-type"]).toBe("lower-alpha");
  expect(styles.get(node("ol", { type: "I" }, root))["list-style-type"]).toBe("upper-roman");
  expect(styles.fork().get(b)).toEqual(styles.get(b));
});
