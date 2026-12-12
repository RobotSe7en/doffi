import { createOpaqueId } from "@doffi/core";
import type { PresentationKernelSession } from "@doffi/core";
import type { WorkbenchHostActions } from "@doffi/editor/react";

type Request = Parameters<NonNullable<WorkbenchHostActions["onRequestPresentationProposal"]>>[0];

/** The offline Playground is a deterministic host. It sends no file or
 * instruction to a provider. Even local suggestions require an explicit review. */
export async function proposePresentationEdit(session: PresentationKernelSession, request: Request): Promise<void> {
  const {scope,chunkId,nodeIds,instruction}=request;
  const view=session.getSlide(chunkId);
  if (!view || nodeIds.some(id=>!view.nodes.has(id)) || (scope==="presentation" && nodeIds.length))
    throw new Error("所选内容已变化，请重新选择。");
  const branchId = ("sug:" + createOpaqueId()) as `sug:${string}`;
  const color = /^(背景|填充)\s*(#[0-9A-Fa-f]{6})$/.exec(instruction.trim());
  if (color?.[1]==="背景" && session.canEditDefinitions) {
    await session.editDefinition(chunkId,{kind:"background",background:{kind:"solid",color:color[2]!},
      ...(scope==="slide"?{chunkId}:{})},{branchId});
    return;
  }
  if (scope==="slide") {
    if (color?.[1]==="填充" && nodeIds.length) {
      await session.applyAtomicEdits(nodeIds.map(nodeId=>({kind:"setObjectProperties",target:{chunkId,nodeId},properties:{fillColor:color[2]!}})),{branchId});
      return;
    }
    const notes = /^备注\s+([\s\S]+)$/.exec(instruction.trim());
    if (notes) {
      await session.setNotes(chunkId,notes[1]!,{branchId});
      return;
    }
  }
  throw new Error("本地示例支持“背景 #E8F1FF”。当前页还可输入“备注 讲稿内容”，或选中形状后输入“填充 #3464D8”。");
}
