import { afterEach, expect, test, vi } from "vitest";
import { generate, parse, walk } from "css-tree";
import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import {
  createDocumentSession, createWordDocument, DEFAULT_DOCUMENT_READ_LIMITS, DocumentError,
  openDocument,
} from "../src/index.js";
import type { DocumentOperation, DocumentSession } from "../src/index.js";
import { DocumentEdit } from "../src/document/edit.js";
import * as htmlParser from "../src/document/html-parser.js";
import * as htmlValidation from "../src/document/html.js";
import { buildDocumentState } from "../src/document/state.js";
import { contentSource } from "../src/document/model-source.js";
import { SourceStyleEdit } from "../src/session/source-styles.js";
import * as tableStyles from "../src/session/word-table-styles.js";
import type { WordMetadata } from "../src/contracts/word.js";

const limits = DEFAULT_DOCUMENT_READ_LIMITS;
const files = () => createWordDocument({ documentId: "word-prepare" });
function prepare(session: DocumentSession, operation: DocumentOperation) {
  return session.prepare({
    protocolVersion: 1, documentId: "word-prepare",
    baseRevision: session.snapshot().manifest.revision, operations: [operation],
  });
}
const insertTable = {
  op: "insertWordTable", nodeId: "paragraph-1", position: "after", rows: 2, columns: 3,
} satisfies DocumentOperation;
function create(withTable: boolean) {
  const session = createDocumentSession(openDocument(files(), { kind: "document" }));
  if (withTable) session.commit(prepare(session, insertTable));
  return session;
}
afterEach(() => vi.restoreAllMocks());

test.each([
  { name: "insertWordTable", operation: () => insertTable, withTable: false },
  { name: "editWordTable column resize", withTable: true, operation: (session: DocumentSession): DocumentOperation => ({
    op: "editWordTable", nodeId: session.snapshot().metadata.word!.tables[0]!.nodeId,
    change: { kind: "resize", grid: [80, 100, 160] },
  }) },
  { name: "editWordTable row height resize", withTable: true, operation: (session: DocumentSession): DocumentOperation => ({
    op: "editWordTable", nodeId: session.snapshot().metadata.word!.tables[0]!.nodeId,
    change: { kind: "resize", rowIndex: 0, rowHeight: 36 },
  }) },
  { name: "setWordParagraph", withTable: false, operation: (): DocumentOperation => ({
    op: "setWordParagraph", nodeId: "paragraph-1", styleId: "Heading1",
    properties: { "text-align": "justify", "margin-left": "24pt" },
  }) },
  { name: "insertFragment", withTable: false, operation: (): DocumentOperation => ({
    op: "insertFragment", nodeId: "paragraph-1", position: "after", html: "<p>Inserted 😀</p>",
  }) },
  { name: "removeNode", withTable: true, operation: (): DocumentOperation => ({
    op: "removeNode", nodeId: "paragraph-1",
  }) },
])("$name prepares without full HTML parsing and matches the parser path through history", ({ operation, withTable }) => {
  const session = create(withTable), reference = create(withTable);
  const before = session.snapshot();
  const parse = vi.spyOn(htmlParser, "parseHtmlTree");
  const build = vi.spyOn(htmlValidation, "buildParsedHtmlFromTree");
  const candidate = prepare(session, operation(session));
  expect(session.snapshot()).toBe(before);
  session.commit(candidate);
  expect(parse).not.toHaveBeenCalled();
  expect(build).toHaveBeenCalled();
  parse.mockRestore();
  build.mockRestore();

  // Use full-document parsing as the reference for the new tree checkpoint.
  const manifest = reference.snapshot().manifest;
  const checkpoint = vi.spyOn(DocumentEdit.prototype, "parseCurrent").mockImplementation(function (this: DocumentEdit, files) {
    const budget = { nodes: 0 };
    const parsed = htmlValidation.parseHtml(this.html(), manifest, files, limits, budget);
    return { parsed, cssNodes: budget.nodes };
  });
  const expected = prepare(reference, operation(reference));
  reference.commit(expected);
  checkpoint.mockRestore();
  expect(candidate.preview).toEqual(expected.preview);
  expect(candidate.changes).toEqual(expected.changes);
  expect(candidate.affectedNodeIds).toEqual(expected.affectedNodeIds);
  expect(candidate.changedAnnotationIds).toEqual(expected.changedAnnotationIds);
  expect([...candidate.mapping.nodes]).toEqual([...expected.mapping.nodes]);
  expect(candidate.mapping.textEdits).toEqual(expected.mapping.textEdits);
  expect(session.serialize()).toEqual(reference.serialize());
  const changed = session.snapshot();
  expect(changed.html).not.toBe(before.html);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(changed);

  session.undo(); reference.undo();
  expect(session.snapshot()).toEqual(reference.snapshot());
  expect(session.snapshot().html).toBe(before.html);
  expect(session.snapshot().metadata).toEqual(before.metadata);
  session.redo(); reference.redo();
  expect(session.snapshot()).toEqual(reference.snapshot());
  expect(session.snapshot().html).toBe(changed.html);
  expect(session.snapshot().metadata).toEqual(changed.metadata);
  expect(session.serialize()).toEqual(reference.serialize());
  session.dispose(); reference.dispose();
});

test("tree checkpoints keep CSS accounting, cached snapshots and parser output identical", () => {
  const state = buildDocumentState(files(), limits);
  let serial = 0;
  const edit = new DocumentEdit(state, limits, () => `new-${++serial}`);
  edit.insertSource("section-root-1", '<p style="color:red">First</p><p style="color:red">Second</p>');
  const parse = vi.spyOn(htmlParser, "parseHtmlTree");
  const first = edit.parseCurrent(state.files);
  expect(edit.parseCurrent(state.files)).toBe(first);
  edit.attributes("paragraph-1", { style: "font-size:14pt" });
  const current = edit.parseCurrent(new Map(state.files));
  expect(parse).not.toHaveBeenCalled();
  expect(first.parsed.getNode("paragraph-1")!.attributes.style).toBeUndefined();
  expect(current.parsed.getNode("paragraph-1")!.attributes.style).toBe("font-size:14pt");
  parse.mockRestore();
  const budget = { nodes: 0 };
  const expected = htmlValidation.parseHtml(edit.html(), state.snapshot.manifest, state.files, limits, budget);
  expect(current.parsed.html).toBe(expected.html);
  expect(current.cssNodes).toBe(budget.nodes);
  for (const id of expected.nodeIds()) expect(current.parsed.getNode(id)).toEqual(expected.getNode(id));
});

test.each(["ascii", "utf8"])("tree checkpoints enforce maxFileBytes for %s source", (kind) => {
  const state = buildDocumentState(files(), limits);
  const source = state.snapshot.html.replace("</p>", (kind === "ascii" ? "x" : "字").repeat(1_000) + "</p>");
  const maxFileBytes = kind === "ascii" ? source.length - 1 : source.length;
  const edit = new DocumentEdit(state, { ...limits, maxFileBytes }, () => "new");
  edit.insertSource("paragraph-1", kind === "ascii" ? "x".repeat(1_000) : "字".repeat(1_000));
  expect(() => edit.parseCurrent(state.files))
    .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

test("tree checkpoints reject invalid inline CSS and executable attributes", () => {
  const state = buildDocumentState(files(), limits);
  for (const attributes of [{ style: "color:url(https://example.com)" }, { onclick: "bad()" }]) {
    const edit = new DocumentEdit(state, limits, () => "new");
    edit.attributes("paragraph-1", attributes);
    expect(() => edit.parseCurrent(state.files)).toThrowError(DocumentError);
  }
});

test("format insertions reject HTML5 correction at the actual insertion parent", () => {
  const state = buildDocumentState(files(), limits);
  let serial = 0;
  const edit = new DocumentEdit(state, limits, () => `new-${++serial}`);
  expect(() => edit.insertSource("paragraph-1", "<p>Nested</p>"))
    .toThrowError("The operation produces an unstable HTML structure.");
  expect(edit.html()).toBe(state.snapshot.html);
  edit.insertSource("section-root-1", "<p>Text</p>");
  const before = edit.html();
  expect(() => edit.insertSourceAt("section-root-1", 0, "<p>Nested</p>"))
    .toThrowError("The operation produces an unstable HTML structure.");
  expect(edit.html()).toBe(before);
});

test("failed Word preparation leaves content and history unchanged", () => {
  const session = createDocumentSession(openDocument(files(), { kind: "document" }), {
    limits: { maxFileBytes: 2_500 },
  });
  const before = session.snapshot(), history = session.history();
  expect(() => prepare(session, { ...insertTable, rows: 100 }))
    .toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => prepare(session, {
    op: "setWordParagraph", nodeId: "paragraph-1", properties: { "text-align": "url(bad)" },
  })).toThrowError(DocumentError);
  expect(session.snapshot()).toBe(before);
  expect(session.history()).toEqual(history);
  session.dispose();
});

function tableRules(session: DocumentSession) {
  return session.snapshot().styles.flatMap(({ css }) => {
    const rules: { name: string; declarations: string }[] = [];
    walk(parse(css), (node) => {
      if (node.type !== "Rule" || node.prelude.type !== "SelectorList") return;
      const names = new Set<string>();
      walk(node.prelude, (part) => {
        if (part.type === "ClassSelector" && part.name.startsWith("wt-")) names.add(part.name);
      });
      for (const name of names) rules.push({ name, declarations: generate(node.block) });
    });
    return rules;
  });
}

test("insertWordTable shares table-local style slots across rows, cells, paragraphs and runs", () => {
  const session = create(false);
  session.commit(prepare(session, { ...insertTable, rows: 10, columns: 5 }));
  session.commit(prepare(session, { ...insertTable, rows: 10, columns: 5 }));
  for (const table of session.snapshot().metadata.word!.tables)
    for (const paragraph of table.styleContexts!.filter(({ kind }) => kind === "paragraph").slice(0, 2))
      session.commit(prepare(session, {
        op: "insertFragment", position: "end", nodeId: paragraph.nodeId,
        html: '<span data-word-run="true">Run</span>',
      }));
  const tables = session.snapshot().metadata.word!.tables;
  const rules = tableRules(session);
  expect(limits.maxCssNodes).toBe(100_000);
  for (const table of tables) {
    const contexts = table.styleContexts!;
    const classes = new Set(contexts.map(({ cssClass }) => cssClass));
    expect(contexts.length).toBeGreaterThan(100);
    expect(classes.size).toBeLessThanOrEqual(8);
    expect([...classes]).toEqual([...classes].map((_, slot) => `wt-${table.nodeId}-${slot}`));
    for (const context of contexts)
      expect(session.getNode(context.nodeId)!.attributes.class!.split(/\s+/)).toContain(context.cssClass);
    const ownRules = rules.filter(({ name }) => classes.has(name));
    expect(new Set(ownRules.map(({ name }) => name)).size).toBe(ownRules.length);
    expect(new Set(ownRules.map(({ declarations }) => declarations)).size).toBe(ownRules.length);
    expect(ownRules.length).toBeLessThanOrEqual(classes.size);
    expect(new Set(contexts.filter(({ kind }) => kind === "run").map(({ cssClass }) => cssClass)).size).toBe(1);
  }
  const firstClasses = new Set(tables[0]!.styleContexts!.map(({ cssClass }) => cssClass));
  expect(tables[1]!.styleContexts!.some(({ cssClass }) => firstClasses.has(cssClass))).toBe(false);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.dispose();
});

test.each(["accept", "reject"] as const)("reviewWordRevisions %s refreshes only ancestors of reviewed revisions", (decision) => {
  const session = create(true);
  session.commit(prepare(session, insertTable));
  session.commit(prepare(session, insertTable));
  const [reviewed, pending, untouched] = session.snapshot().metadata.word!.tables;
  session.commit(prepare(session, {
    op: "setWordReview", nodeId: "document-root", trackChanges: true, author: "reviewed",
  }));
  session.commit(prepare(session, {
    op: "editWordTable", nodeId: reviewed!.nodeId, change: { kind: "insertRows", at: 0, count: 2 },
  }));
  session.commit(prepare(session, {
    op: "trackWordText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "outside",
  }));
  session.commit(prepare(session, {
    op: "setWordReview", nodeId: "document-root", trackChanges: true, author: "pending",
  }));
  session.commit(prepare(session, {
    op: "editWordTable", nodeId: pending!.nodeId, change: { kind: "insertRows", at: 0, count: 1 },
  }));
  const before = session.snapshot();
  const unaffected = [pending!, untouched!].map(({ nodeId }) => session.getNode(nodeId)!.html);
  const rulesBefore = tableRules(session);
  const refresh = vi.spyOn(tableStyles, "refreshWordTableStyles");
  session.commit(prepare(session, {
    op: "reviewWordRevisions", nodeId: "document-root", decision, author: "reviewed",
  }));
  expect(refresh).toHaveBeenCalledTimes(1);
  expect([...refresh.mock.calls[0]![4]]).toEqual([reviewed!.nodeId]);
  expect(session.snapshot().metadata.word!.revisions.every(({ author }) => author === "pending")).toBe(true);
  expect(session.snapshot().metadata.word!.revisions.length).toBeGreaterThan(0);
  expect([pending!, untouched!].map(({ nodeId }) => session.getNode(nodeId)!.html)).toEqual(unaffected);
  expect(tableRules(session).length).toBeLessThanOrEqual(rulesBefore.length + 1);
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.undo();
  expect(session.snapshot().html).toBe(before.html);
  expect(session.snapshot().metadata).toEqual(before.metadata);
  session.redo();
  expect(session.snapshot().metadata.word!.revisions.every(({ author }) => author === "pending")).toBe(true);
  session.dispose();
});

test("revision targeting includes modified entries and previous ancestors of detached nodes", () => {
  const session = create(true);
  session.commit(prepare(session, insertTable));
  const before = contentSource(session)!;
  const [changed, untouched] = before.snapshot.metadata.word!.tables;
  const row = changed!.styleContexts!.find(({ kind }) => kind === "row")!.nodeId;
  const oldWord = structuredClone(before.snapshot.metadata.word!) as WordMetadata;
  oldWord.revisions = [
    { nodeId: row, kind: "rowDelete", sourceId: "row" },
    { nodeId: changed!.nodeId, kind: "format", property: "tableGrid", sourceId: "grid", author: "old" },
    { nodeId: untouched!.nodeId, kind: "format", property: "tableGrid", sourceId: "untouched" },
  ];
  const word = structuredClone(oldWord);
  word.revisions = word.revisions.slice(1);
  word.revisions[0]!.author = "new";
  const edit = new DocumentEdit(before, limits, () => "unused");
  edit.removeSource(row);
  const source = edit.parseCurrent(before.files).parsed;
  for (const operation of [
    { op: "reviewWordRevisions", nodeId: "document-root", decision: "accept" },
    { op: "reviewWordRevision", nodeId: row, revisionId: row, decision: "accept" },
  ] satisfies DocumentOperation[])
    expect([...tableStyles.wordTableStyleTargets(word, source, before.html, [operation], oldWord)])
      .toEqual([changed!.nodeId]);
  session.dispose();
});

test("adding a non-default style leaves existing table projections alone", () => {
  const session = create(true);
  const before = session.snapshot().metadata.word!.tables;
  const refresh = vi.spyOn(tableStyles, "refreshWordTableStyles");
  session.commit(prepare(session, {
    op: "setWordStyle", nodeId: "document-root",
    style: { styleId: "NewStyle", cssClass: "new-style", kind: "paragraph" },
    runProperties: { color: "#123456" },
  }));
  expect(refresh).not.toHaveBeenCalled();
  expect(session.snapshot().metadata.word!.tables).toEqual(before);
  session.commit(prepare(session, {
    op: "setWordStyle", nodeId: "document-root",
    style: { styleId: "NewStyle", cssClass: "new-style", kind: "paragraph", default: true },
  }));
  expect(refresh).toHaveBeenCalledTimes(1);
  session.dispose();
});

test("restyling clears unused slot declarations and stale classes on surviving runs", () => {
  const session = create(true);
  const table = session.snapshot().metadata.word!.tables[0]!;
  const paragraph = table.styleContexts!.find(({ kind }) => kind === "paragraph")!.nodeId;
  session.commit(prepare(session, {
    op: "setWordStyle", nodeId: "document-root",
    style: { styleId: "Character", cssClass: "character", kind: "character" },
    runProperties: { color: "#123456" },
  }));
  session.commit(prepare(session, {
    op: "insertFragment", nodeId: paragraph, position: "end",
    html: '<span data-word-style="Character" class="character">Styled</span>',
  }));
  const styled = session.snapshot().metadata.word!.tables[0]!;
  const binding = styled.styleContexts!.find(({ kind }) => kind === "run")!;
  const previousClasses = new Set(styled.styleContexts!.map(({ cssClass }) => cssClass));
  // Remove the character-style marker as a generic source edit, leaving the span alive.
  const state = contentSource(session)!;
  const word = structuredClone(state.snapshot.metadata.word!) as WordMetadata;
  const edit = new DocumentEdit(state, limits, () => "unused");
  edit.attributes(binding.nodeId, { "data-word-style": undefined });
  const packageFiles = new Map(state.files);
  const styles = new SourceStyleEdit(packageFiles, state.snapshot.manifest.styles, limits, state.snapshot.styles);
  tableStyles.refreshWordTableStyles(word, edit, () => edit.parseCurrent(packageFiles).parsed, styles, new Set([table.nodeId]));
  const current = edit.parseCurrent(packageFiles).parsed;
  expect(current.hasNode(binding.nodeId)).toBe(true);
  expect(current.peekNode(binding.nodeId)!.attributes.class!.split(/\s+/).some((name) => name.startsWith("wt-"))).toBe(false);
  const retained = new Set(word.tables[0]!.styleContexts!.map(({ cssClass }) => cssClass));
  const resolver = styles.resolver();
  for (const name of previousClasses)
    if (!retained.has(name)) expect(resolver.specifiedClass(name)).toEqual({});
  session.dispose();
});

test("cloneTreeWithIndex indexes cloned elements and DocumentEdit maintains that same index", () => {
  const session = create(true);
  const state = contentSource(session)!;
  const clone = state.html.cloneTreeWithIndex!();
  const expected = new Map();
  const stack: Tree.Node[] = [clone.tree];
  while (stack.length) {
    const node = stack.pop()!;
    if ("tagName" in node) {
      const id = node.attrs.find(({ name }) => name === "data-node-id")?.value;
      if (id !== undefined) expected.set(id, node);
    }
    if ("childNodes" in node) stack.push(...node.childNodes);
  }
  expect([...clone.index.keys()]).toEqual(state.html.nodeIds());
  expect(clone.index.size).toBe(expected.size);
  for (const [id, node] of expected) expect(clone.index.get(id)).toBe(node);
  const indexedClone = vi.spyOn(state.html as unknown as { cloneTreeWithIndex: NonNullable<typeof state.html.cloneTreeWithIndex> }, "cloneTreeWithIndex").mockReturnValue(clone);
  const legacyClone = vi.spyOn(state.html as unknown as { cloneTree: NonNullable<typeof state.html.cloneTree> }, "cloneTree");
  const parseTree = vi.spyOn(htmlParser, "parseHtmlTree");
  const edit = new DocumentEdit(state, limits, () => "indexed-new");
  edit.attributes("paragraph-1", { title: "Private edit" });
  edit.insertSource("section-root-1", "<p>Indexed insertion</p>");
  expect(indexedClone).toHaveBeenCalledTimes(1);
  expect(legacyClone).not.toHaveBeenCalled();
  expect(parseTree).not.toHaveBeenCalled();
  expect(clone.index.get("paragraph-1")!.attrs).toContainEqual({ name: "title", value: "Private edit" });
  expect(clone.index.get("indexed-new")!.tagName).toBe("p");
  edit.removeSource("indexed-new");
  expect(clone.index.has("indexed-new")).toBe(false);
  expect(state.html.peekNode("paragraph-1")!.attributes.title).toBeUndefined();
  expect(state.html.hasNode("indexed-new")).toBe(false);
  expect(htmlParser.serializeHtmlTree(state.html.cloneTree!())).toBe(state.snapshot.html);
  session.dispose();
});

test("structural edits after text overlays preserve the current text", () => {
  const session = create(false);
  session.commit(prepare(session, {
    op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "Overlay 😀",
  }));
  session.commit(prepare(session, insertTable));
  expect(session.getNode("paragraph-1")!.text).toBe("Overlay 😀");
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
  session.dispose();
});

test("four recent history trees stay warm above the HTML budget while older trees evict", () => {
  const seed = buildDocumentState(files(), limits);
  const input = new Map(seed.files);
  input.set(seed.snapshot.manifest.entrypoint, new TextEncoder().encode(
    seed.snapshot.html.replace("</p>", "x".repeat(4 * 1024 * 1024 + 1) + "</p>"),
  ));
  const session = createDocumentSession(openDocument(input, { kind: "document" }));
  const trees = [contentSource(session)!.html];
  const releases = [vi.spyOn(trees[0]! as unknown as { releaseTree: NonNullable<typeof trees[0]["releaseTree"]> }, "releaseTree")];
  for (let step = 1; step <= 5; step++) {
    session.commit(prepare(session, {
      op: "insertFragment", nodeId: "paragraph-1", position: "after", html: `<p>Checkpoint ${step}</p>`,
    }));
    trees.push(contentSource(session)!.html);
    releases.push(vi.spyOn(trees.at(-1)! as unknown as { releaseTree: NonNullable<typeof trees[0]["releaseTree"]> }, "releaseTree"));
  }
  expect(new Set(trees).size).toBe(6);
  expect(releases.slice(0, 2).every((release) => release.mock.calls.length === 1)).toBe(true);
  expect(releases.slice(2).every((release) => release.mock.calls.length === 0)).toBe(true);
  const parseTree = vi.spyOn(htmlParser, "parseHtmlTree");
  for (let step = 0; step < 3; step++) {
    session.undo();
    expect(session.getNode("paragraph-1")!.text.length).toBe(4 * 1024 * 1024 + 1);
  }
  for (let step = 0; step < 3; step++) {
    session.redo();
    session.getNode("paragraph-1");
  }
  expect(parseTree).not.toHaveBeenCalled();
  for (let step = 0; step < 4; step++) session.undo();
  session.getNode("paragraph-1");
  expect(parseTree).toHaveBeenCalledTimes(1);
  session.dispose();
});
