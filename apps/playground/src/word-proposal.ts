import type { DocumentInteractionRequest, EditProposal } from "@doffi/core";

function sourceText(node: Node): string {
  if (node.nodeType === 3) return node.textContent!;
  if (node.nodeName === "BR") return "\n";
  if (node.nodeName === "IMG") return "\ufffc";
  return Array.from(node.childNodes, sourceText).join("");
}

export function adaptWordSampleProposal(
  baseProposal: EditProposal,
  request: DocumentInteractionRequest,
): EditProposal {
  // Word requests carry complete HTML subtrees rather than a separate node list.
  const document = new DOMParser().parseFromString(
    request.context.blocks.map((block) => block.html).join(""),
    "text/html",
  );
  const contextNodes = new Map(
    Array.from(document.querySelectorAll("[data-node-id]"), (element) => {
      const node = {
        nodeId: element.getAttribute("data-node-id")!,
        tagName: element.localName,
        text: sourceText(element),
      };
      return [node.nodeId, node] as const;
    }),
  );
  let operations = baseProposal.operations;
  if (!operations.every((operation) => {
    const node = contextNodes.get(operation.nodeId);
    return node !== undefined && (operation.op !== "replaceText" ||
      (operation.to <= node.text.length &&
        node.text.slice(operation.from, operation.to) === operation.expectedText));
  })) {
    const annotationTargets = new Set(request.annotations.flatMap(({ anchor }) => {
      switch (anchor.kind) {
        case "text":
        case "node": return [anchor.nodeId];
        case "text-set": return anchor.ranges.map((range) => range.nodeId);
        case "node-set":
        case "region": return anchor.nodeIds;
        case "cells": return [];
      }
    }));
    const editable = [...contextNodes.values()].filter((node) =>
      /^(p|h[1-6]|span)$/.test(node.tagName) &&
      node.text.length > 0 && !node.text.includes("\ufffc"));
    const target = editable.find((node) => annotationTargets.has(node.nodeId)) ??
      editable.find((node) => node.tagName !== "span") ?? editable[0];
    if (!target) throw new Error("当前文档中没有可生成示例提案的正文节点。");
    operations = [{
      op: "replaceText",
      nodeId: target.nodeId,
      from: target.text.length,
      to: target.text.length,
      expectedText: "",
      text: "（示例修订）",
    }];
  }
  return {
    ...baseProposal,
    requestId: request.requestId,
    documentId: request.documentId,
    baseRevision: request.baseRevision,
    annotationIds: request.annotations.map((annotation) => annotation.annotationId),
    operations,
  };
}
