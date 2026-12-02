import { afterEach, expect, test, vi } from "vitest";
import {
  createDocumentSession, createWordDocument, DEFAULT_DOCUMENT_READ_LIMITS, DocumentError,
  openDocument,
} from "../src/index.js";
import type { DocumentOperation, DocumentSession } from "../src/index.js";
import { DocumentEdit } from "../src/document/edit.js";
import * as htmlParser from "../src/document/html-parser.js";
import * as htmlValidation from "../src/document/html.js";
import { buildDocumentState } from "../src/document/state.js";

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
