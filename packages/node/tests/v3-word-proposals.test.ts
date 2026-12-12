import { expect, it } from "vitest";
import { createWordKernelSession } from "@doffi/core";
import { syntheticWordV3EditorStore } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import {
  readSemanticChunk,
  buildOpsFromAgentPatch,
  validateAgentPatchForCommit,
} from "../src/v3/agent-bridge.js";
import { appendOps } from "./v3-fixtures.js";

it("scopes a drawing proposal to its root record, preserving unrelated text and rejecting a competing rename", async () => {
  const store = await syntheticWordV3EditorStore(50),
    clientOptions = { inlineFallback: true };
  const session = createWordKernelSession({
    store,
    actorId: "person",
    clientOptions,
  });
  await session.open();
  const chunkId = "s0.c0";
  const id = await session.insertWordDrawing("p0", 0, {
    geometry: {
      x: 20,
      y: 20,
      width: 90,
      height: 40,
      rotation: 0,
      flipH: false,
      flipV: false,
    },
    layout: {
      mode: "floating",
      horizontal: "column",
      vertical: "paragraph",
      wrap: "none",
    },
    object: { kind: "shape", preset: "rect" },
  });
  await session.flush();
  const read = await readSemanticChunk(
    store,
    { objects: { chunkId, nodeIds: [id] } },
    { concurrency: "scoped" },
  );
  expect(read.chunks[0]!.nodes[0]!.properties.drawing).toMatchObject({
    kind: "shape",
    nodeId: id,
  });
  const patch = {
    documentId: read.documentId,
    versionVector: read.versionVector,
    operations: [
      { op: "wordDrawing", chunkId, nodeId: id, changes: { name: "总览" } },
    ],
  } as const;
  const options = {
    actorId: "bot",
    agentRunId: "drawing",
    concurrency: "scoped",
    scope: read.scope,
  } as const;
  await session.insertText("p1", 0, "正文");
  const result = await buildOpsFromAgentPatch(store, patch, options);
  expect(result.operations[0]?.condition?.previous).toBeDefined();
  await session.updateDrawing(id, { name: "变更" });
  await expect(
    validateAgentPatchForCommit(store, patch, options),
  ).rejects.toMatchObject({ code: "RevisionConflict" });
  await session.dispose();
});

it("anchors a reviewed Word comment to the original characters after concurrent typing", async () => {
  const store = await syntheticWordV3EditorStore(50),
    clientOptions = { inlineFallback: true };
  const session = createWordKernelSession({
    store,
    actorId: "person",
    clientOptions,
  });
  await session.open();
  const read = await readSemanticChunk(
    store,
    { nodeIds: ["p0"] },
    { concurrency: "scoped" },
  );
  await session.insertText("p0", 0, "前");
  const result = await buildOpsFromAgentPatch(
    store,
    {
      documentId: read.documentId,
      versionVector: read.versionVector,
      operations: [
        { op: "wordComment", nodeId: "p0", from: 0, to: 2, body: "批注" },
      ],
    },
    {
      actorId: "bot",
      agentRunId: "note",
      concurrency: "scoped",
      scope: read.scope,
    },
  );
  await appendOps(store, result.operations);
  await session.dispose();
  const reviewer = createWordKernelSession({
    store,
    actorId: "reviewer",
    clientOptions,
  });
  await reviewer.open();
  await reviewer.acceptBranch("sug:note");
  expect(reviewer.getAnnotations()).toMatchObject([
    { body: "批注", anchor: { quoteFallback: "中文" } },
  ]);
  await reviewer.dispose();
});
