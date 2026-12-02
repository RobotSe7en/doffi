import { expect, test } from "vitest";
import {
  createDocumentSession,
  createWordDocument,
  openDocument,
  parseWordMath,
} from "@doffi/core";
import type { DocumentOperation, DocumentPackage, WordDocumentMetadata } from "@doffi/core";

function setup(files = createWordDocument({ documentId: "equation-field" })) {
  const session = createDocumentSession(openDocument(files, { kind: "document" }));
  const apply = (operations: DocumentOperation[]) =>
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "equation-field",
        baseRevision: session.snapshot().manifest.revision,
        operations,
      }),
    );
  return { session, apply };
}

test.each(
  [
    { instruction: ' TOC \\o "1-3" ', cachedText: "目录条目" },
    { instruction: " PAGE ", cachedText: "123" },
  ].flatMap((field) => [0, 1, field.cachedText.length].map((offset) => ({ ...field, offset }))),
)("equations stay outside $instruction results at offset $offset", ({ instruction, cachedText, offset }) => {
  const { session, apply } = setup();
  apply([{ op: "insertWordField", nodeId: "paragraph-1", offset: 0, instruction, cachedText }]);
  const before = session.snapshot();
  const receipt = apply([
    { op: "insertWordEquation", nodeId: "paragraph-1", offset, math: parseWordMath("x^2") },
  ]);
  const inserted = session.snapshot();
  const field = inserted.metadata.word!.fields[0]!;
  const equation = inserted.metadata.word!.equations![0]!;
  expect(session.getNode(equation.nodeId)!.parentNodeId).toBe("paragraph-1");
  expect(session.getNode("paragraph-1")!.childNodeIds).toEqual(
    offset === 0 ? [equation.nodeId, field.nodeId] : [field.nodeId, equation.nodeId],
  );
  expect(session.getNode(field.nodeId)!.text).toBe(cachedText);
  expect(session.getNode(field.nodeId)!.html).not.toContain("data-word-equation");
  const snappedOffset = offset === 0 ? 0 : cachedText.length;
  expect(receipt.mapping.textEdits).toContainEqual({
    nodeId: "paragraph-1", from: snappedOffset, to: snappedOffset, insertedLength: 1,
  });

  apply(field.resultNodeIds!.map((nodeId) => ({
    op: "replaceText", nodeId, from: 0, to: cachedText.length, expectedText: cachedText, text: "更新结果",
  })));
  expect(session.getNode(field.nodeId)!.text).toBe("更新结果");
  expect(session.getNode(equation.nodeId)!.text).toBe("\ufffc");
  expect(openDocument(session.serialize(), { kind: "document" }).snapshot()).toEqual(session.snapshot());

  session.undo();
  expect(session.snapshot().html).toBe(inserted.html);
  session.undo();
  expect(session.snapshot().html).toBe(before.html);
  expect(session.snapshot().metadata.word).toEqual(before.metadata.word);
  session.redo();
  session.redo();
  expect(session.getNode(field.nodeId)!.text).toBe("更新结果");
  expect(session.getNode(equation.nodeId)!.text).toBe("\ufffc");
  session.dispose();
});

function resultFixture(nested: boolean, deleted = false): DocumentPackage {
  const files = new Map(createWordDocument({ documentId: "equation-field" }));
  const encoder = new TextEncoder(), decoder = new TextDecoder();
  const result = '<span data-node-id="result" data-word-field-result="field"><span data-node-id="run">目录条目</span></span>';
  const source = nested
    ? '<span data-node-id="field" data-word-field="simple">' + result + '</span>'
    : '<span data-node-id="field" data-word-field="begin"></span>' + result +
      '<span data-node-id="field-end" data-word-field-end="field"></span>';
  const content = deleted ? '<del data-node-id="deleted">' + source + '</del>' : source;
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")!).replace("</p>", content + "</p>")));
  const metadata = JSON.parse(decoder.decode(files.get("metadata.json")!)) as WordDocumentMetadata;
  metadata.word!.fields = [{
    nodeId: "field", instruction: " TOC ", resultState: "cached", resultNodeIds: ["result"],
    ...(!nested ? { endNodeId: "field-end" } : {}),
  }];
  if (deleted) metadata.word!.revisions = [{ nodeId: "deleted", sourceId: "1", kind: "delete" }];
  files.set("metadata.json", encoder.encode(JSON.stringify(metadata)));
  return files;
}

test.each([false, true].flatMap((nested) => [0, 1, 4].map((offset) => ({ nested, offset }))))(
  "equations snap outside the outermost field result (nested=$nested, offset=$offset)",
  ({ nested, offset }) => {
    const { session, apply } = setup(resultFixture(nested));
    apply([{ op: "insertWordEquation", nodeId: "paragraph-1", offset, math: parseWordMath("x") }]);
    const equation = session.snapshot().metadata.word!.equations![0]!;
    const boundary = nested ? "field" : "result";
    const siblings = session.getNode("paragraph-1")!.childNodeIds;
    expect(session.getNode(equation.nodeId)!.parentNodeId).toBe("paragraph-1");
    expect(siblings.indexOf(equation.nodeId)).toBe(siblings.indexOf(boundary) + (offset === 0 ? -1 : 1));
    apply([{ op: "replaceText", nodeId: "result", from: 0, to: 4, expectedText: "目录条目", text: "新目录" }]);
    expect(session.getNode("result")!.text).toBe("新目录");
    expect(session.getNode(equation.nodeId)!.text).toBe("\ufffc");
    session.dispose();
  },
);

test("inline field fragments also stay outside existing field results", () => {
  const { session, apply } = setup();
  apply([{ op: "insertWordField", nodeId: "paragraph-1", instruction: " TOC ", cachedText: "目录" }]);
  apply([{ op: "insertWordField", nodeId: "paragraph-1", offset: 1, instruction: " PAGE ", cachedText: "1" }]);
  const [toc, page] = session.snapshot().metadata.word!.fields;
  expect(session.getNode("paragraph-1")!.childNodeIds).toEqual([toc!.nodeId, page!.nodeId]);
  expect(session.getNode(toc!.nodeId)!.text).toBe("目录");
  session.dispose();
});

test.each([0, 1, 4])("fields inside deletions retain the outer atomic boundary at offset %s", (offset) => {
  const { session, apply } = setup(resultFixture(true, true));
  const before = session.snapshot();
  const insert = () => apply([
    { op: "insertWordEquation", nodeId: "paragraph-1", offset, math: parseWordMath("x") },
  ]);
  if (offset === 1) {
    expect(insert).toThrow("An atomic object cannot contain a partial insertion.");
    expect(session.snapshot()).toEqual(before);
  } else {
    insert();
    const equation = session.snapshot().metadata.word!.equations![0]!;
    expect(session.getNode("paragraph-1")!.childNodeIds).toEqual(
      offset === 0 ? [equation.nodeId, "deleted"] : ["deleted", equation.nodeId],
    );
  }
  session.dispose();
});

test("partial insertions into atomic content still reject the entire transaction", () => {
  const { session, apply } = setup();
  apply([{
    op: "insertWordControl", nodeId: "paragraph-1",
    control: { kind: "dropDown", level: "inline", items: [{ value: "a", displayText: "选项" }] },
  }]);
  const before = session.snapshot();
  expect(() => apply([
    { op: "insertWordEquation", nodeId: "paragraph-1", offset: 1, math: parseWordMath("x") },
  ])).toThrow("An atomic object cannot contain a partial insertion.");
  expect(session.snapshot()).toEqual(before);
  session.dispose();
});
