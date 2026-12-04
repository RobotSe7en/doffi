import { expect, it } from "vitest";
import { createPresentationKernelSession } from "@doffi/core";
import { PresentationV3SceneBuilder } from "../src/presentation-v3/scene.js";
import { presentationV3Fixture } from "../../editor/tests/presentation-v3-harness.mjs";
it("projects one independent slide with shared inherited shapes and current CRDT geometry", async () => {
  const { store } = await presentationV3Fixture(3), session = createPresentationKernelSession({ actorId: "scene", store, clientOptions: { inlineFallback: true } }); await session.open();
  const builder = new PresentationV3SceneBuilder(session.getStyles()), scene = builder.build(session.getSlide("slide.0")!);
  expect(scene.objects.map(object => object.node.nodeId)).toEqual(["master-logo", "text-0", "picture-0", "shape-0"]); expect(scene.objects[0]!.inherited).toBe(true);
  expect(session.loadedChunkIds).toEqual(["slide.0"]); await session.moveObject({ chunkId: "slide.0", nodeId: "text-0" }, 31, 45);
  expect(builder.build(session.getSlide("slide.0")!).objects.find(object => object.node.nodeId === "text-0")!.geometry).toMatchObject({ x: 31, y: 45 }); await session.dispose();
});
