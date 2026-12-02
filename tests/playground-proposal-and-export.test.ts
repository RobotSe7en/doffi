import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { createDocumentSession, openDocument, parseContract } from "@doffi/core";
import type { Anchor, DocumentInteractionRequest, DocumentPackage, DocumentSession, EditProposal } from "@doffi/core";
import { importDocx } from "@doffi/office";
import { adaptWordSampleProposal } from "../apps/playground/src/word-proposal.js";

const reportFiles = new Map(
  ["manifest.json", "content.html", "styles.css", "metadata.json", "annotations.json"].map((path) =>
    [path, new Uint8Array(readFileSync(new URL("../examples/report/" + path, import.meta.url)))]),
);
const baseProposal = parseContract("edit-proposal", JSON.parse(
  readFileSync(new URL("../examples/report.proposal.json", import.meta.url), "utf8"),
));
const sessions: DocumentSession[] = [];

// Vitest runs in Node. Use core's existing HTML parser for the small DOMParser
// surface consumed by the helper, including decoded text and real HTML nesting.
interface HtmlNode {
  nodeName: string;
  tagName?: string;
  value?: string;
  attrs?: { name: string; value: string }[];
  childNodes?: HtmlNode[];
}
const { parse } = createRequire(import.meta.resolve("@doffi/core"))("parse5") as {
  parse(source: string): HtmlNode;
};
interface DomNode {
  nodeType: number;
  nodeName: string;
  localName: string | undefined;
  textContent: string | null;
  getAttribute(name: string): string | null;
  childNodes: DomNode[];
}
function domNode(node: HtmlNode): DomNode {
  return {
    nodeType: node.nodeName === "#text" ? 3 : 1,
    nodeName: node.tagName?.toUpperCase() ?? node.nodeName,
    localName: node.tagName,
    textContent: node.value ?? null,
    getAttribute: (name: string) => node.attrs?.find((attr) => attr.name === name)?.value ?? null,
    childNodes: (node.childNodes ?? []).map(domNode),
  };
}

beforeEach(() => {
  vi.stubGlobal("DOMParser", class {
    parseFromString(source: string) {
      const nodes: DomNode[] = [];
      function visit(node: DomNode): void {
        if (node.getAttribute("data-node-id") !== null) nodes.push(node);
        node.childNodes.forEach(visit);
      }
      visit(domNode(parse(source)));
      return { querySelectorAll: () => nodes };
    }
  });
});

afterEach(() => {
  sessions.splice(0).forEach((session) => session.dispose());
  vi.unstubAllGlobals();
});

function session(files: DocumentPackage = reportFiles): DocumentSession {
  const result = createDocumentSession(openDocument(files, { kind: "document" }));
  sessions.push(result);
  return result;
}

function synthetic(body: string, anchor: Anchor = { kind: "node", nodeId: "root" }) {
  const files = new Map(reportFiles), encoder = new TextEncoder();
  files.set("content.html", encoder.encode(
    '<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="styles.css"></head>' +
    '<body><article data-node-id="root" data-office-kind="document">' + body + '</article></body></html>',
  ));
  files.set("annotations.json", encoder.encode(JSON.stringify([{
    annotationId: "sample-note", documentId: "report-demo", baseRevision: 0,
    status: "open", instruction: "演示修订", anchor,
  }])));
  const current = session(files);
  return { current, request: current.buildInteractionRequest({ annotationIds: ["sample-note"] }) };
}

function prepareAndPreview(current: DocumentSession, request: DocumentInteractionRequest, proposal: EditProposal): void {
  expect(parseContract("edit-proposal", proposal)).toEqual(proposal);
  const before = current.snapshot(), history = current.history();
  const transaction = current.prepare({
    protocolVersion: proposal.protocolVersion, documentId: proposal.documentId,
    baseRevision: proposal.baseRevision, operations: proposal.operations,
  });
  const preview = current.prepareProposal(request, proposal);
  expect(preview.preview.html).toBe(transaction.preview.html);
  expect(preview.changes.length).toBeGreaterThan(0);
  expect(current.snapshot()).toEqual(before);
  expect(current.history()).toEqual(history);
  current.discard(transaction);
  current.discard(preview);
}

describe("Word sample proposals", () => {
  test("keeps the report operations and rebinds the active request and revision", () => {
    const current = session();
    current.commit(current.prepare({
      protocolVersion: 1, documentId: "report-demo", baseRevision: 0,
      operations: [{ op: "setStyle", nodeId: "n-summary", property: "font-weight", value: "700" }],
    }));
    const request = current.buildInteractionRequest({ annotationIds: ["a-summary", "a-heading"] });
    const proposal = adaptWordSampleProposal(baseProposal, request);
    expect(proposal.operations).toBe(baseProposal.operations);
    expect(proposal).toMatchObject({
      requestId: request.requestId, documentId: request.documentId, baseRevision: 1,
      annotationIds: ["a-summary", "a-heading"],
    });
    expect(baseProposal.baseRevision).toBe(0);
    expect(baseProposal.requestId).toBe("request-demo");
    prepareAndPreview(current, request, proposal);
  });

  test("prepares a scoped insertion for the imported comments/revisions DOCX", () => {
    const current = session(importDocx(new Uint8Array(readFileSync(
      new URL("../examples/docx/08-comments-revisions.docx", import.meta.url),
    )), { documentId: "comments-revisions" }));
    const request = current.buildInteractionRequest({
      annotationIds: current.getAnnotations().filter((annotation) => annotation.status === "open")
        .map((annotation) => annotation.annotationId),
    });
    const proposal = adaptWordSampleProposal(baseProposal, request);
    expect(proposal.operations).toHaveLength(1);
    const operation = proposal.operations[0]!;
    const target = current.getNode(operation.nodeId)!;
    expect(proposal.operations).toEqual([{
      op: "replaceText", nodeId: target.nodeId, from: target.text.length, to: target.text.length,
      expectedText: "", text: "（示例修订）",
    }]);
    expect(target.text).not.toContain("\ufffc");
    expect(proposal.documentId).toBe("comments-revisions");
    expect(proposal.annotationIds).toEqual(request.annotations.map((annotation) => annotation.annotationId));
    prepareAndPreview(current, request, proposal);
  });

  test.each([
    { name: "stale expected text", change: { expectedText: "旧内容" } },
    { name: "out-of-range offsets", change: { to: 9999 } },
    { name: "a missing target", change: { nodeId: "outside-context" } },
  ])("replaces the fixed operation when it has $name", ({ change }) => {
    const current = session(), request = current.buildInteractionRequest({ annotationIds: ["a-summary"] });
    const proposal = adaptWordSampleProposal({
      ...baseProposal, operations: [{
        op: "replaceText", nodeId: "n-summary", from: 0, to: 12,
        expectedText: "项目计划于第三季度完成。", text: "新内容", ...change,
      }],
    }, request);
    expect(proposal.operations).toEqual([{
      op: "replaceText", nodeId: "n-summary", from: 12, to: 12, expectedText: "", text: "（示例修订）",
    }]);
    prepareAndPreview(current, request, proposal);
  });

  test.each([
    { name: "annotated text before its paragraph", body: '<p data-node-id="p">正文<span data-node-id="span">批注文字</span></p>', anchor: { kind: "node", nodeId: "span" } as Anchor, target: "span" },
    { name: "headings before unannotated spans", body: '<span data-node-id="span">行内</span><h2 data-node-id="heading">标题</h2>', anchor: { kind: "node", nodeId: "root" } as Anchor, target: "heading" },
    { name: "a span when block text contains an atomic marker", body: '<p data-node-id="p">\ufffc<span data-node-id="span">正文</span></p>', anchor: { kind: "node", nodeId: "root" } as Anchor, target: "span" },
  ])("prefers $name", ({ body, anchor, target }) => {
    const { current, request } = synthetic(body, anchor);
    const proposal = adaptWordSampleProposal(baseProposal, request);
    expect(proposal.operations[0]!.nodeId).toBe(target);
    prepareAndPreview(current, request, proposal);
  });

  test("preserves canonical UTF-16 offsets across entities, line breaks and inline text", () => {
    const { current, request } = synthetic('<p data-node-id="p">A&amp;B<br><span data-node-id="span">🧪é</span></p>');
    const proposal = adaptWordSampleProposal(baseProposal, request);
    expect(proposal.operations[0]).toMatchObject({ nodeId: "p", from: "A&B\n🧪é".length, to: "A&B\n🧪é".length });
    prepareAndPreview(current, request, proposal);
  });

  test("fails explicitly when there is no editable text in the request", () => {
    const { request } = synthetic('<p data-node-id="empty"></p><p data-node-id="atomic">\ufffc</p>');
    expect(() => adaptWordSampleProposal(baseProposal, request))
      .toThrow("当前文档中没有可生成示例提案的正文节点。");
  });
});
