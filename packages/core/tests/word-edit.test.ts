import { expect, test } from "vitest";
import {
  createWordDocument,
  createDocumentSession,
  openDocument,
  getWordTextDefaults,
  SourceStyleResolver,
  DEFAULT_DOCUMENT_READ_LIMITS,
} from "@doffi/core";
import type { SourceStyleNode, DocumentOperation } from "@doffi/core";
const create = () =>
  createDocumentSession(
    openDocument(createWordDocument({ documentId: "word-edits" }), { kind: "document" }),
  );
test("paragraph formatting and style application are atomic and share undo history", () => {
  const session = create();
  const apply = (operations: Parameters<typeof session.prepare>[0]["operations"]) =>
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "word-edits",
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
      text: "标题文字😀",
    },
  ]);
  apply([
    {
      op: "setWordParagraph",
      nodeId: "paragraph-1",
      styleId: "Heading1",
      properties: { "text-align": "justify", "margin-left": "24pt", "line-height": "2" },
    },
  ]);
  expect(session.getNode("paragraph-1")!.tagName).toBe("h1");
  expect(session.getNode("paragraph-1")!.html).toContain("text-align:justify");
  session.undo();
  expect(session.getNode("paragraph-1")!.tagName).toBe("p");
  session.redo();
  expect(session.getNode("paragraph-1")!.text).toBe("标题文字😀");
  const before = session.snapshot();
  expect(() =>
    apply([
      { op: "setWordParagraph", nodeId: "paragraph-1", properties: { "margin-top": "8pt" } },
      { op: "setWordParagraph", nodeId: "paragraph-1", styleId: "missing" },
    ]),
  ).toThrow();
  expect(session.snapshot()).toEqual(before);
});
test("numbering definitions and paragraph references are one transaction", () => {
  const session = create();
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "word-edits",
      baseRevision: 0,
      operations: [
        {
          op: "setWordNumbering",
          nodeId: "document-root",
          numberingId: "decimal",
          levels: [
            {
              level: 0,
              start: 5,
              format: "decimal",
              text: "%1.",
              suffix: "tab",
              cssClass: "numbering",
            },
          ],
        },
        { op: "setWordList", nodeId: "paragraph-1", numberingId: "decimal", level: 0 },
      ],
    }),
  );
  expect(session.getNode("paragraph-1")!.attributes["data-word-numbering"]).toBe("decimal");
  session.undo();
  expect(session.snapshot().metadata.word!.numbering).toEqual([]);
});
test("shared Word definitions cannot be written through a paragraph-scoped operation", () => {
  const session = create();
  expect(() =>
    session.prepare({
      protocolVersion: 1,
      documentId: "word-edits",
      baseRevision: 0,
      operations: [
        {
          op: "setWordStyle",
          nodeId: "paragraph-1",
          style: { styleId: "secret", kind: "paragraph", cssClass: "secret" },
        },
      ],
    }),
  ).toThrow();
  expect(session.history().undoSteps).toBe(0);
});
test("reset formatting resolves authored defaults and keeps partial ranges, Unicode and one-step history", () => {
  const s = create(),
    apply = (operations: DocumentOperation[]) =>
      s.commit(
        s.prepare({
          protocolVersion: 1,
          documentId: "word-edits",
          baseRevision: s.snapshot().manifest.revision,
          operations,
        }),
      );
  apply([
    { op: "replaceText", nodeId: "paragraph-1", from: 0, to: 0, expectedText: "", text: "A禰󠄀😀Z" },
    { op: "setWordParagraph", nodeId: "paragraph-1", styleId: "Heading1" },
    {
      op: "formatWordText",
      nodeId: "paragraph-1",
      from: 0,
      to: 7,
      expectedText: "A禰󠄀😀Z",
      properties: {
        "font-size": "32pt",
        "font-style": "italic",
        "text-decoration": "underline",
        "font-family": '"Liberation Mono"',
      },
    },
  ]);
  const before = s.snapshot();
  apply([{ op: "resetWordText", nodeId: "paragraph-1", from: 1, to: 6, expectedText: "禰󠄀😀" }]);
  const resolver = new SourceStyleResolver(
      s.snapshot().styles.map((style) => style.css),
      DEFAULT_DOCUMENT_READ_LIMITS,
    ),
    values: Record<string, string>[] = [];
  const visit = (id: string, parent?: SourceStyleNode): void => {
    const item = s.getNode(id)!,
      node = { tag: item.tagName, attrs: item.attributes, parent };
    values.push(resolver.get(node));
    for (const child of item.childNodeIds) visit(child, node);
  };
  visit("paragraph-1");
  expect(
    values.some((value) => value["font-size"] === "32pt" && value["font-style"] === "italic"),
  ).toBe(true);
  expect(
    values.some((value) => value["font-size"] === "18pt" && value["font-style"] === "normal"),
  ).toBe(true);
  expect(s.getNode("paragraph-1")!.text).toBe("A禰󠄀😀Z");
  s.undo();
  expect(s.snapshot().html).toBe(before.html);
  apply([
    {
      op: "resetWordText",
      nodeId: "paragraph-1",
      from: 0,
      to: 7,
      expectedText: "A禰󠄀😀Z",
      resetParagraph: true,
    },
  ]);
  expect(s.getNode("paragraph-1")!.tagName).toBe("p");
  expect(getWordTextDefaults(s, "paragraph-1")["font-size"]).toBe("12pt");
  expect(s.getNode("paragraph-1")!.text).toBe("A禰󠄀😀Z");
});

test("replaceText fast leaf path works on unrelated paragraphs and mixed-script runs alongside bookmarks and comments", () => {
  const s = create();
  const apply = (operations: DocumentOperation[]) => {
    const candidate = s.prepare({
      protocolVersion: 1,
      documentId: "word-edits",
      baseRevision: s.snapshot().manifest.revision,
      operations,
    });
    const fastPath =
      candidate.preview.metadata === s.snapshot().metadata &&
      candidate.preview.annotations === s.snapshot().annotations;
    s.commit(candidate);
    return fastPath;
  };
  // Create a native-style Word run with eastAsia script + a second paragraph with a bookmark and comment.
  apply([
    {
      op: "insertFragment",
      nodeId: "paragraph-1",
      position: "start",
      html: '<span data-word-run="true"><span data-word-script="eastAsia">中文段落</span></span>',
    },
    { op: "insertFragment", nodeId: "paragraph-1", position: "after", html: "<p>带批注与书签的段落</p>" },
  ]);
  const parent = s.getNode(s.getNode("paragraph-1")!.parentNodeId!)!;
  const secondId = parent.childNodeIds[1]!;
  apply([
    { op: "insertWordBookmark", nodeId: secondId, from: 0, to: 4, expectedText: "带批注与", name: "GoBack" },
    {
      op: "addAnnotation",
      annotation: {
        annotationId: "c1",
        documentId: "word-edits",
        baseRevision: s.snapshot().manifest.revision,
        status: "open",
        anchor: { kind: "text", nodeId: secondId, from: 0, to: 3, quote: "带批注" },
        instruction: "保留批注",
      },
    },
  ]);
  // Insert ASCII inside the eastAsia run so it gains a nested child script span.
  const runWrapperId = s.getNode("paragraph-1")!.childNodeIds[0]!;
  const firstRunId = s.getNode(runWrapperId)!.childNodeIds[0]!;
  apply([{ op: "replaceText", nodeId: firstRunId, from: 2, to: 2, expectedText: "", text: "ABC" }]);
  const mixedRun = s.getNode(firstRunId)!;
  expect(mixedRun.text).toBe("中文ABC段落");
  expect(mixedRun.childNodeIds.length).toBe(1);

  // Editing direct Chinese text BEFORE and AFTER the nested ASCII span uses the fast leaf path
  // (reusing snapshot.metadata) despite bookmarks and annotations elsewhere in the document.
  expect(apply([{ op: "replaceText", nodeId: firstRunId, from: 2, to: 2, expectedText: "", text: "你好" }])).toBe(true);
  expect(apply([{ op: "replaceText", nodeId: firstRunId, from: 9, to: 9, expectedText: "", text: "世界" }])).toBe(true);
  expect(s.getNode(firstRunId)!.text).toBe("中文你好ABC段落世界");
  expect(s.getNode("paragraph-1")!.text).toBe("中文你好ABC段落世界");

  // Materialized package round-trip and undo/redo match the fast path exactly.
  const reopened = openDocument(s.serialize(), { kind: "document" });
  expect(reopened.getNode(firstRunId)!.text).toBe("中文你好ABC段落世界");
  expect(reopened.getNode(secondId)!.text).toBe("带批注与书签的段落");
  expect(reopened.snapshot().annotations[0]!.anchor).toEqual({
    kind: "text",
    nodeId: secondId,
    from: 0,
    to: 3,
    quote: "带批注",
  });

  // Editing directly inside the annotated/bookmarked paragraph falls back safely and maps anchors.
  const annotatedTextId = s.getNode(secondId)!.childNodeIds.find((id) => s.getNode(id)!.text.includes("带批注")) ?? secondId;
  expect(apply([{ op: "replaceText", nodeId: annotatedTextId, from: 0, to: 0, expectedText: "", text: "前缀" }])).toBe(false);
  expect(s.getNode(secondId)!.text).toBe("前缀带批注与书签的段落");
  expect(s.snapshot().annotations[0]!.anchor).toEqual({
    kind: "text",
    nodeId: secondId,
    from: 2,
    to: 5,
    quote: "带批注",
  });

  s.undo();
  s.undo();
  s.undo();
  expect(s.getNode(firstRunId)!.text).toBe("中文ABC段落");
});

test("replaceText inside a styled Word table cell preserves table styles without rewriting styles.css", () => {
  const s = create();
  s.commit(
    s.prepare({
      protocolVersion: 1,
      documentId: "word-edits",
      baseRevision: s.snapshot().manifest.revision,
      operations: [
        {
          op: "insertWordTable",
          nodeId: "paragraph-1",
          position: "after",
          rows: 2,
          columns: 2,
          width: 400,
        },
      ],
    }),
  );
  const tableId = s.snapshot().metadata.word!.tables[0]!.nodeId;
  const tbodyId = s.getNode(tableId)!.childNodeIds.find((id) => s.getNode(id)!.tagName !== "colgroup")!;
  const rowId = s.getNode(tbodyId)!.tagName === "tr" ? tbodyId : s.getNode(tbodyId)!.childNodeIds[0]!;
  const cellId = s.getNode(rowId)!.childNodeIds[0]!;
  const cellParaId = s.getNode(cellId)!.childNodeIds[0]!;
  s.commit(
    s.prepare({
      protocolVersion: 1,
      documentId: "word-edits",
      baseRevision: s.snapshot().manifest.revision,
      operations: [
        {
          op: "insertFragment",
          nodeId: cellParaId,
          position: "start",
          html: '<span data-word-run="true"><span data-word-script="eastAsia">表格内容</span></span>',
        },
      ],
    }),
  );
  const runId = s.getNode(cellParaId)!.childNodeIds[0]!;
  const leafId = s.getNode(runId)!.childNodeIds[0]!;
  const stylesBefore = s.snapshot().styles;
  const metadataBefore = s.snapshot().metadata;
  const cellClassBefore = s.getNode(cellId)!.attributes.class;

  // Both same-script and mixed-script replaceText keep styles & metadata snapshot references and table classes intact.
  const sameScriptCand = s.prepare({
    protocolVersion: 1,
    documentId: "word-edits",
    baseRevision: s.snapshot().manifest.revision,
    operations: [{ op: "replaceText", nodeId: leafId, from: 2, to: 2, expectedText: "", text: "测试" }],
  });
  expect(sameScriptCand.preview.styles).toBe(stylesBefore);
  expect(sameScriptCand.preview.metadata).toBe(metadataBefore);
  s.commit(sameScriptCand);

  const mixedCand = s.prepare({
    protocolVersion: 1,
    documentId: "word-edits",
    baseRevision: s.snapshot().manifest.revision,
    operations: [{ op: "replaceText", nodeId: leafId, from: 2, to: 2, expectedText: "", text: "GPU" }],
  });
  expect(mixedCand.preview.styles).toBe(stylesBefore);
  expect(mixedCand.preview.metadata).toBe(metadataBefore);
  s.commit(mixedCand);
  expect(s.getNode(cellId)!.attributes.class).toBe(cellClassBefore);
  expect(s.getNode(cellParaId)!.text).toBe("表格GPU测试内容");
});
