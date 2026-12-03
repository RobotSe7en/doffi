import { expect, test, vi } from "vitest";
import { createDocumentSession, createWordDocument, openDocument } from "../src/index.js";
import { DocumentEdit } from "../src/document/edit.js";
import * as sourceText from "../src/document/text.js";
import { buildDocumentState } from "../src/document/state.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../src/index.js";
import type { DocumentOperation } from "../src/index.js";
test("overlapping run formats retain first appearance, partition authors and reject only the newly selected portion", () => {
  const session = createDocumentSession(
      openDocument(createWordDocument({ documentId: "overlap" }), { kind: "document" }),
    ),
    apply = (operations: DocumentOperation[]) =>
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: "overlap",
          baseRevision: session.snapshot().manifest.revision,
          operations,
        }),
      );
  apply([
    { op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "ABCDEF" },
    { op: "setWordReview", nodeId: "document-root", trackChanges: true, author: "甲" },
    {
      op: "formatWordText",
      nodeId: "paragraph-1",
      from: 0,
      to: 6,
      expectedText: "ABCDEF",
      properties: { "font-weight": "700" },
    },
    { op: "setWordParagraph", nodeId: "paragraph-1", properties: { "text-align": "right" } },
  ]);
  apply([
    { op: "setWordReview", nodeId: "document-root", trackChanges: true, author: "乙" },
    {
      op: "formatWordText",
      nodeId: "paragraph-1",
      from: 1,
      to: 4,
      expectedText: "BCD",
      properties: { "font-style": "italic" },
    },
    { op: "setWordParagraph", nodeId: "paragraph-1", properties: { "margin-top": "10pt" } },
  ]);
  const revisions = session.snapshot().metadata.word!.revisions;
  expect(
    revisions
      .filter((item) => item.property === "run")
      .map((item) => [session.getNode(item.nodeId)!.text, item.author])
      .sort(),
  ).toEqual([
    ["A", "甲"],
    ["BCD", "乙"],
    ["EF", "甲"],
  ]);
  expect(revisions.find((item) => item.property === "paragraph")!.author).toBe("乙");
  const middle = revisions.find((item) => item.property === "run" && item.author === "乙")!;
  apply([
    {
      op: "reviewWordRevision",
      nodeId: middle.nodeId,
      revisionId: middle.revisionId!,
      decision: "reject",
    },
  ]);
  expect(session.getNode(middle.nodeId)!.attributes.style).toBeUndefined();
  expect(
    session.snapshot().metadata.word!.revisions.filter((item) => item.property === "run"),
  ).toHaveLength(2);
  session.undo();
  expect(
    session.snapshot().metadata.word!.revisions.filter((item) => item.property === "run"),
  ).toHaveLength(3);
  apply([{ op: "reviewWordRevisions", nodeId: "document-root", decision: "reject" }]);
  expect(session.getNode("paragraph-1")!.text).toBe("ABCDEF");
  expect(session.snapshot().html).not.toContain("font-weight:700");
  expect(session.getNode("paragraph-1")!.attributes.style).toBeUndefined();
});
function setup() {
  const session = createDocumentSession(
    openDocument(createWordDocument({ documentId: "tracked" }), { kind: "document" }),
  );
  const apply = (operations: DocumentOperation[]) =>
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "tracked",
        baseRevision: session.snapshot().manifest.revision,
        operations,
      }),
    );
  apply([
    {
      op: "replaceText",
      nodeId: "paragraph-1",
      from: 0,
      to: 0,
      expectedText: "",
      text: "前漢\u{e0100}后",
    },
  ]);
  return { session, apply };
}
test("tracked text retains deleted styled source and accepts or rejects a replacement as one undoable group", () => {
  const { session, apply } = setup();
  apply([
    { op: "setWordReview", nodeId: "document-root", trackChanges: true, author: "甲" },
    {
      op: "replaceText",
      nodeId: "paragraph-1",
      from: 1,
      to: 4,
      expectedText: "漢\u{e0100}",
      text: "新😀",
    },
  ]);
  expect(session.getNode("paragraph-1")!.text).toBe("前漢\u{e0100}新😀后");
  const revisions = session.snapshot().metadata.word!.revisions;
  expect(revisions.map((item) => item.kind)).toEqual(["delete", "insert"]);
  const revision = revisions[0]!;
  apply([
    {
      op: "reviewWordRevision",
      nodeId: revision.nodeId,
      revisionId: revision.revisionId!,
      decision: "reject",
    },
  ]);
  expect(session.getNode("paragraph-1")!.text).toBe("前漢\u{e0100}后");
  expect(session.snapshot().metadata.word!.revisions).toEqual([]);
  session.undo();
  expect(session.snapshot().metadata.word!.revisions).toHaveLength(2);
  apply([
    {
      op: "reviewWordRevision",
      nodeId: revision.nodeId,
      revisionId: revision.revisionId!,
      decision: "accept",
    },
  ]);
  expect(session.getNode("paragraph-1")!.text).toBe("前新😀后");
  expect(session.snapshot().metadata.word!.revisions).toEqual([]);
});
test("editing a pending insertion folds into that insertion and invalid tracked ranges leave no partial state", () => {
  const { session, apply } = setup();
  apply([
    {
      op: "trackWordText",
      nodeId: "paragraph-1",
      from: 0,
      to: 0,
      expectedText: "",
      text: "AB",
      author: "甲",
    },
  ]);
  apply([
    {
      op: "trackWordText",
      nodeId: "paragraph-1",
      from: 1,
      to: 2,
      expectedText: "B",
      text: "CD",
      author: "甲",
    },
  ]);
  expect(session.snapshot().metadata.word!.revisions).toHaveLength(1);
  expect(session.getNode("paragraph-1")!.text).toBe("ACD前漢\u{e0100}后");
  const before = session.snapshot();
  expect(() =>
    apply([
      { op: "trackWordText", nodeId: "paragraph-1", from: 5, to: 6, expectedText: "漢", text: "X" },
    ]),
  ).toThrow();
  expect(session.snapshot()).toEqual(before);
});
test("copied stories receive independent revision groups and reviewing a copy keeps the original pending", () => {
  const { session, apply } = setup();
  apply([
    {
      op: "insertWordDrawing",
      nodeId: "paragraph-1",
      offset: 0,
      geometry: { x: 0, y: 0, width: 100, height: 60, rotation: 0, flipH: false, flipV: false },
      layout: { mode: "inline" },
      object: { kind: "textBox", text: "AB" },
    },
  ]);
  const original = session.snapshot().metadata.word!.drawings![0]!,
    story = "textStoryId" in original ? original.textStoryId! : "";
  const root = session
      .snapshot()
      .metadata.word!.stories.find((item) => item.storyId === story)!.rootNodeId,
    paragraph = session.getNode(root)!.childNodeIds[0]!;
  apply([
    {
      op: "trackWordText",
      nodeId: paragraph,
      from: 0,
      to: 1,
      expectedText: "A",
      text: "C",
      author: "甲",
    },
  ]);
  const originals = new Set(
    session.snapshot().metadata.word!.revisions.map((item) => item.revisionId),
  );
  apply([{ op: "copyWordDrawing", nodeId: original.nodeId }]);
  const copy = session
    .snapshot()
    .metadata.word!.revisions.find((item) => !originals.has(item.revisionId))!;
  apply([
    {
      op: "reviewWordRevision",
      nodeId: copy.nodeId,
      revisionId: copy.revisionId!,
      decision: "accept",
    },
  ]);
  expect(session.snapshot().metadata.word!.revisions).toHaveLength(2);
  expect(session.getNode(paragraph)!.text).toBe("ACB");
});

test("tracked paragraph splits keep unchanged text and rejecting the mark merges source with one undo step", () => {
  const { session, apply } = setup();
  apply([
    {
      op: "reconcileWordTracked",
      nodeId: "section-root-1",
      html: '<p data-node-id="paragraph-1" data-word-style="Normal" class="word-normal">前</p><p>漢\u{e0100}后</p>',
      textEdits: [
        { nodeId: "paragraph-1", from: 1, to: 5, expectedText: "漢\u{e0100}后", text: "" },
      ],
      author: "甲",
    },
  ]);
  const revision = session.snapshot().metadata.word!.revisions[0]!;
  expect(revision.kind).toBe("paragraphInsert");
  const ids = session.getNode("section-root-1")!.childNodeIds;
  expect(ids).toHaveLength(2);
  expect(session.getNode(ids[1]!)!.attributes["data-word-style"]).toBe("Normal");
  apply([
    {
      op: "reviewWordRevision",
      nodeId: revision.nodeId,
      revisionId: revision.revisionId!,
      decision: "reject",
    },
  ]);
  expect(session.getNode("section-root-1")!.childNodeIds).toHaveLength(1);
  expect(session.getNode("section-root-1")!.text).toBe("前漢\u{e0100}后");
  session.undo();
  expect(session.snapshot().metadata.word!.revisions[0]!.kind).toBe("paragraphInsert");
});

test("joining a pending paragraph break by its author cancels only the break and retains complete text", () => {
  const { session, apply } = setup();
  apply([
    {
      op: "reconcileWordTracked",
      nodeId: "section-root-1",
      html: '<p data-node-id="paragraph-1" data-word-style="Normal" class="word-normal">前</p><p>漢\u{e0100}后</p>',
      textEdits: [
        { nodeId: "paragraph-1", from: 1, to: 5, expectedText: "漢\u{e0100}后", text: "" },
      ],
      author: "甲",
    },
  ]);
  apply([
    {
      op: "reconcileWordTracked",
      nodeId: "section-root-1",
      html: '<p data-node-id="paragraph-1" data-word-style="Normal" class="word-normal">前漢\u{e0100}后</p>',
      textEdits: [
        { nodeId: "paragraph-1", from: 1, to: 1, expectedText: "", text: "漢\u{e0100}后" },
      ],
      author: "甲",
    },
  ]);
  expect(session.getNode("section-root-1")!.childNodeIds).toHaveLength(1);
  expect(session.getNode("section-root-1")!.text).toBe("前漢\u{e0100}后");
  expect(session.snapshot().metadata.word!.revisions).toEqual([]);
  session.undo();
  expect(session.snapshot().metadata.word!.revisions).toHaveLength(1);
});


test.each(["accept", "reject"] as const)("220 revisions %s with bounded tree checkpoints and one history step", decision => {
  const files = new Map(createWordDocument({ documentId: "bulk-review" }));
  const encoder = new TextEncoder(), decoder = new TextDecoder();
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  const metadata = JSON.parse(decoder.decode(files.get(manifest.metadata)));
  const revisions = Array.from({ length: 220 }, (_, index) => ({
    revisionId: `revision-${index}`, sourceId: String(index), nodeId: `change-${index}`,
    kind: index % 2 ? "delete" : "insert", author: "甲", date: "2026-12-03T00:00:00Z",
  }));
  metadata.word.revisions = revisions;
  const paragraphs = revisions.map((item, index) =>
    `<p data-node-id="bulk-${index}"><${item.kind === "insert" ? "ins" : "del"} data-node-id="${item.nodeId}">修订😀${index}</${item.kind === "insert" ? "ins" : "del"}></p>`).join("");
  const html = decoder.decode(files.get(manifest.entrypoint)).replace("</section>", paragraphs + "</section>");
  files.set(manifest.entrypoint, encoder.encode(html));
  files.set(manifest.metadata, encoder.encode(JSON.stringify(metadata)));
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const before = session.snapshot();
  const checkpoint = vi.spyOn(DocumentEdit.prototype, "parseCurrent");
  const views = vi.spyOn(DocumentEdit.prototype, "peekSource");
  try {
    const candidate = session.prepare({
      protocolVersion: 1, documentId: "bulk-review", baseRevision: 0,
      operations: [{ op: "reviewWordRevisions", nodeId: "document-root", decision }],
    });
    expect(checkpoint.mock.calls.length).toBeLessThan(10);
    expect(views).not.toHaveBeenCalled();
    expect(session.snapshot()).toBe(before);
    session.commit(candidate);
    expect(session.snapshot().metadata.word!.revisions).toEqual([]);
    for (const [index, item] of revisions.entries()) {
      expect(session.getNode(item.nodeId)).toBeUndefined();
      const retained = decision === "accept" ? item.kind === "insert" : item.kind === "delete";
      expect(session.getNode(`bulk-${index}`)!.text).toBe(retained ? `修订😀${index}` : "");
    }
    expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());
    session.undo();
    expect(session.snapshot().html).toBe(before.html);
    expect(session.snapshot().metadata.word!.revisions).toEqual(before.metadata.word!.revisions);
    session.redo();
    expect(session.snapshot().metadata.word!.revisions).toEqual([]);
  } finally {
    checkpoint.mockRestore();
    views.mockRestore();
    session.dispose();
  }
});

test("peekSource follows mutations without serializing and exposes no mutable parser objects", () => {
  const state = buildDocumentState(createWordDocument({ documentId: "peek" }), DEFAULT_DOCUMENT_READ_LIMITS);
  let serial = 0;
  const edit = new DocumentEdit(state, DEFAULT_DOCUMENT_READ_LIMITS, () => `peek-${++serial}`);
  const serialize = vi.spyOn(edit, "html");
  const parse = vi.spyOn(edit, "parseCurrent");
  expect(edit.hasSource("paragraph-1")).toBe(true);
  const original = edit.peekSource("paragraph-1")!;
  expect(original.hasTextContent).toBe(false);
  edit.attributes("paragraph-1", { title: "changed" });
  expect(original.attributes.title).toBeUndefined();
  expect(edit.peekSource("paragraph-1")!.attributes.title).toBe("changed");
  expect(Object.isFrozen(original.attributes)).toBe(true);
  expect(Object.isFrozen(original.childNodeIds)).toBe(true);
  const ids = edit.insertSource("paragraph-1", "<span>文本😀</span>");
  expect(ids.rootNodeIds.length).toBeGreaterThan(0);
  const child = edit.peekSource("paragraph-1")!.childNodeIds[0]!;
  expect(edit.peekSource(child)!.parentNodeId).toBe("paragraph-1");
  expect(edit.peekSource("paragraph-1")!.hasTextContent).toBe(true);
  edit.unwrapSource(child);
  expect(edit.peekSource(child)).toBeUndefined();
  expect(edit.hasSource(child)).toBe(false);
  expect(edit.peekSource("paragraph-1")!.hasTextContent).toBe(true);
  edit.removeSource("paragraph-1");
  expect(edit.peekSource("paragraph-1")).toBeUndefined();
  expect(edit.hasSource("paragraph-1")).toBe(false);
  expect(serialize).not.toHaveBeenCalled();
  expect(parse).not.toHaveBeenCalled();
  expect(state.html.hasNode("paragraph-1")).toBe(true);
});

test("local removal mapping matches full text positions through unwrap, text edits and content removal", () => {
  const files = new Map(createWordDocument({ documentId: "local-removal" }));
  const decoder = new TextDecoder(), encoder = new TextEncoder();
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  files.set(manifest.entrypoint, encoder.encode(decoder.decode(files.get(manifest.entrypoint)).replace("</p>",
    '<span data-node-id="wrapper"><span data-node-id="a">A😀</span><br data-node-id="b"><span data-node-id="c">文本</span></span><span data-node-id="d">尾</span></p>')));
  const state = buildDocumentState(files, DEFAULT_DOCUMENT_READ_LIMITS);
  const baseIds = new Set(state.html.nodeIds());
  let serial = 0;
  const edit = new DocumentEdit(state, DEFAULT_DOCUMENT_READ_LIMITS, () => `removal-${++serial}`);
  const remove = (nodeId: string, contents = false): void => {
    const before = edit.parseCurrent(state.files).parsed;
    const from = before.textOffset(nodeId)!, to = from + before.textLength(nodeId)!;
    const expected = before.nodeIds().flatMap(id => {
      if (!baseIds.has(id)) return [];
      const start = before.textOffset(id)!, end = start + before.textLength(id)!;
      return start < to && end > from ? [{
        nodeId: id, from: Math.max(start, from) - start,
        to: Math.min(end, to) - start, insertedLength: 0,
      }] : [];
    });
    const count = edit.textEdits.length;
    const positions = vi.spyOn(sourceText, "textPositions");
    try {
      edit.removeSource(nodeId, contents);
      expect(positions.mock.calls.some(([root]) => root.nodeName === "#document")).toBe(false);
    } finally { positions.mockRestore(); }
    expect(edit.textEdits.slice(count)).toEqual(expected);
    for (const item of expected) expect(edit.structuralTextNodes.has(item.nodeId)).toBe(true);
  };
  remove("c");
  edit.unwrapSource("wrapper");
  remove("b");
  edit.apply({ op: "replaceText", nodeId: "d", from: 0, to: 1, expectedText: "尾", text: "后😀" });
  remove("d");
  remove("paragraph-1", true);
  const inserted = edit.insertSource("paragraph-1", "<span>末</span>");
  remove(inserted.rootNodeIds[0]!);
  expect(edit.peekSource("paragraph-1")!.hasTextContent).toBe(false);
  expect(state.html.getNode("d")!.text).toBe("尾");
});
