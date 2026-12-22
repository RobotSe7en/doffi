import { expect, it } from "vitest";
import { createPresentationKernelSession } from "@doffi/core";
import { PresentationV3SceneBuilder } from "../../../packages/render/src/presentation/stage/scene.js";
import { presentationV3Fixture } from "../shared/presentation-v3-harness.mjs";
it("projects one independent slide with shared inherited shapes and current CRDT geometry", async () => {
  const { store } = await presentationV3Fixture(3), session = createPresentationKernelSession({ actorId: "scene", store, clientOptions: { inlineFallback: true } }); await session.open();
  const builder = new PresentationV3SceneBuilder(session.getStyles()), scene = builder.build(session.getSlide("slide.0")!);
  const rebuilt = builder.build(session.getSlide("slide.0")!);
  expect(rebuilt.resolver).not.toBe(scene.resolver);
  expect(rebuilt.resolver.get(rebuilt.source)).toEqual(scene.resolver.get(scene.source));
  expect(scene.objects.map(object => object.node.nodeId)).toEqual(["master-logo", "text-0", "picture-0", "shape-0"]); expect(scene.objects[0]!.inherited).toBe(true);
  expect(session.loadedChunkIds).toEqual(["slide.0"]); await session.moveObject({ chunkId: "slide.0", nodeId: "text-0" }, 31, 45);
  expect(builder.build(session.getSlide("slide.0")!).objects.find(object => object.node.nodeId === "text-0")!.geometry).toMatchObject({ x: 31, y: 45 }); await session.dispose();
});

it("resolves slide/layout/master image backgrounds from direct image children in source order", async () => {
  const { store, imageSha256 } = await presentationV3Fixture(3), styles = await store.readStyles(), extension = styles.tokens.presentation!;
  const shared = structuredClone(extension.data) as unknown as import("@doffi/core").PresentationSharedData;
  const image = { kind: "element" as const, tagName: "img", attributes: { "data-office-background-image": "true", src: "assets/image.png" }, children: [] };
  const attach = (node: import("@doffi/core").PresentationSourceNode): import("@doffi/core").PresentationSourceNode => node.kind === "element" ? { ...node, children: node.attributes["data-node-id"] === "master-root-default" ? [...node.children, image] : node.children.map(attach) } : node;
  await store.writeStyles({ ...styles.tokens, presentation: { ...extension, data: { ...shared, shell: attach(shared.shell) } as unknown as import("@doffi/core").KernelValue } }, styles.themeCss);
  const session = createPresentationKernelSession({ actorId: "background", store, clientOptions: { inlineFallback: true } }); await session.open(); const scene = new PresentationV3SceneBuilder(session.getStyles()).build(session.getSlide("slide.0")!);
  expect(scene.background?.sha256).toBe(imageSha256); expect(scene.background?.path).toBe("assets/image.png"); await session.dispose();
});
