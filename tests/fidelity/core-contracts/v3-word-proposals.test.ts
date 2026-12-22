import { expect, it } from "vitest";
import { createWordKernelSession } from "@doffi/core";
import { syntheticWordV3EditorStore } from "../../performance/stress/word-editor-benchmark.mjs";
import {
  readSemanticChunk,
  buildOpsFromAgentPatch,
  validateAgentPatchForCommit,
} from "../../../packages/node/src/chunked/agent-bridge.js";
import { appendOps } from "../shared/v3-fixtures.js";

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

it("authorizes an inline Word control by its permanent ID and accepts both value and display in one review", async () => {
  const store = await syntheticWordV3EditorStore(4),
    clientOptions = { inlineFallback: true };
  const author = createWordKernelSession({
    store,
    actorId: "human",
    clientOptions,
  });
  await author.open();
  const chunkId = "s0.c0",
    nodeId = await author.insertControl("p0", 0, {
      kind: "checkBox",
      alias: "确认",
    });
  await author.flush();
  await author.dispose();
  const read = await readSemanticChunk(
    store,
    { objects: { chunkId, nodeIds: [nodeId] } },
    { concurrency: "scoped" },
  );
  expect(read.chunks[0]!.nodes[0]!.properties.control).toMatchObject({
    checked: false,
  });
  const result = await buildOpsFromAgentPatch(
    store,
    {
      documentId: read.documentId,
      versionVector: read.versionVector,
      operations: [{ op: "wordControl", chunkId, nodeId, value: true }],
    },
    {
      actorId: "bot",
      agentRunId: "fill",
      concurrency: "scoped",
      scope: read.scope,
    },
  );
  expect(result.operations).toHaveLength(3);
  expect(result.operations.slice(0,2).every(op => !!op.condition?.previous)).toBe(true);
  expect(result.operations[2]?.payload).toMatchObject({kind:"map-set",key:expect.stringMatching(/^word-command:/)});
  await appendOps(store, result.operations);
  const reviewer = createWordKernelSession({
    store,
    actorId: "reviewer",
    clientOptions,
  });
  await reviewer.open();
  expect(reviewer.getControls()[0]?.checked).toBe(false);
  await reviewer.acceptBranch("sug:fill");
  expect(reviewer.getControls()[0]?.checked).toBe(true);
  const text = reviewer
    .getChunk(chunkId)!
    .nodes.get("p0")!
    .runs?.find((r) => r.embed)?.embed?.source.children;
  expect(text).toEqual([{ kind: "text", text: "☒" }]);
  await reviewer.dispose();
});
