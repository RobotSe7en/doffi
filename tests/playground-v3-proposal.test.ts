import { expect,it } from "vitest";
import { createPresentationKernelSession } from "@doffi/core";
import { proposePresentationEdit } from "../apps/playground/src/presentation-proposal.js";
import { nativeStore } from "../packages/node/tests/v3-fixtures.js";

it("keeps local presentation proposals in a review branch and enforces their selected scope",async()=>{
  const store = await nativeStore("pptx","pptx/03-masters-layouts.pptx");
  const session = createPresentationKernelSession({store,actorId:"host",clientOptions:{inlineFallback:true}});
  try {
    await session.open();
    const chunkId = session.getSlides()[0]!.chunkId;
    const request = {chunkId,scope:"presentation",instruction:"背景 #135791",nodeIds:[]} as const;
    await expect(proposePresentationEdit(session,{...request,instruction:"备注 仅供当前页"})).rejects.toThrow();
    await expect(proposePresentationEdit(session,{...request,scope:"slide",nodeIds:["absent"]})).rejects.toThrow();
    await proposePresentationEdit(session,request);
    const hunk = session.getSlide(chunkId)!.suggestions.find(item=>item.status==="pending")!;
    expect(session.reviewDefinition(hunk)?.affectedPages).toHaveLength(session.getSlides().length);
    expect(session.getStyles().backgrounds?.get("*")).toBeUndefined();
    await session.acceptBranch(hunk.branchId);
    expect(session.getStyles().backgrounds?.get("*")).toMatchObject({kind:"solid",color:"#135791"});
    await session.undo();
    expect(session.getStyles().backgrounds?.get("*")).toBeUndefined();
  } finally { await session.dispose(); }
});
