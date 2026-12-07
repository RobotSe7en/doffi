// Run after pnpm build:packages. Pass a DOCX path to benchmark that source;
// without an argument this uses the reproducible synthetic load below.
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import { importDocx } from "@doffi/office";
import { DocumentEdit } from "../packages/core/dist/document/edit.js";
import { contentSource } from "../packages/core/dist/document/model-source.js";

const docxPath = process.argv[2];
let files;
const encoder = new TextEncoder(), decoder = new TextDecoder();
if (docxPath) {
  files = importDocx(new Uint8Array(readFileSync(docxPath)), { documentId: "phase0-revisions" });
} else {
  files = new Map(createWordDocument({ documentId: "phase0-revisions" }));
  const manifest = JSON.parse(decoder.decode(files.get("manifest.json")));
  const metadata = JSON.parse(decoder.decode(files.get(manifest.metadata)));
  metadata.word.revisions = Array.from({ length: 220 }, (_, index) => ({
    nodeId: `change-${index}`, sourceId: String(index), revisionId: `revision-${index}`,
    kind: index % 2 ? "delete" : "insert", author: "甲",
  }));
  const paragraphs = metadata.word.revisions.map((revision, index) => {
    const tag = index % 2 ? "del" : "ins";
    const runs = Array.from({ length: 330 }, (_, run) =>
      `<span data-node-id="run-${index}-${run}">文本${run}</span>`).join("");
    return `<p data-node-id="bulk-${index}"><${tag} data-node-id="${revision.nodeId}">修订</${tag}>${runs}</p>`;
  }).join("");
  files.set(manifest.entrypoint, encoder.encode(decoder.decode(files.get(manifest.entrypoint))
    .replace("</section>", paragraphs + "</section>")));
  files.set(manifest.metadata, encoder.encode(JSON.stringify(metadata)));
}

const session = createDocumentSession(openDocument(files, { kind: "document" }));
const revisionCount = session.snapshot().metadata.word.revisions.length;
const source = contentSource(session).html;
const scopeNodeId = source.nodeIds().find(id => source.peekNode(id).parentNodeId === null);
if (!revisionCount) throw new Error("The benchmark source has no tracked revisions.");
const original = DocumentEdit.prototype.parseCurrent;
let checkpoints = 0;
DocumentEdit.prototype.parseCurrent = function (...args) {
  checkpoints++;
  return original.apply(this, args);
};
const samples = [];
try {
  for (const decision of ["accept", "reject"]) {
    for (let sample = 0; sample < 3; sample++) {
      checkpoints = 0;
      const start = performance.now();
      const candidate = session.prepare({
        protocolVersion: 1, documentId: "phase0-revisions", baseRevision: session.snapshot().manifest.revision,
        operations: [{ op: "reviewWordRevisions", nodeId: scopeNodeId, decision }],
      });
      session.commit(candidate);
      const elapsedMs = Math.round((performance.now() - start) * 1000) / 1000;
      if (candidate.preview.metadata.word.revisions.length)
        throw new Error("The complete revision batch was not reviewed.");
      samples.push({ decision, elapsedMs, checkpoints });
      session.undo();
      if (session.snapshot().metadata.word.revisions.length !== revisionCount)
        throw new Error("Undo did not restore the complete batch for the next sample.");
    }
  }
  const html = session.snapshot().html;
  const result = {
    source: docxPath ? basename(docxPath) : "synthetic",
    runtime: process.version,
    sourceNodes: [...html.matchAll(/data-node-id=/g)].length,
    htmlBytes: encoder.encode(html).byteLength,
    revisions: revisionCount,
    budgetMs: 350,
    samples,
    passed: samples.every(sample => sample.elapsedMs < 350 && sample.checkpoints === 1),
  };
  console.log(JSON.stringify(result, null, 2));
  if (!result.passed) process.exitCode = 1;
} finally {
  DocumentEdit.prototype.parseCurrent = original;
  session.dispose();
}
