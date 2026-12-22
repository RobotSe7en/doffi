import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "../shared/workbench-v3-harness.js";

it("shrinks inherited source run boxes in preview and editing and restores them through undo", async () => {
  const h = await createWorkbenchV3Browser({ entry: `
import * as sdk from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")}; import * as source from ${JSON.stringify(workbenchRepository + "/packages/core/src/internal.ts")}; const core = { ...sdk, ...source };
import { mountWordEditor } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/editors/word/editor.ts")};
window.runStrut = async () => {
 const files = new Map(core.createWordDocumentSource({documentId:"font-strut"}));
 const html = new TextDecoder().decode(files.get("content.html")).replace(/<p data-node-id="paragraph-1"[^>]*><\\/p>/,'<p data-node-id="paragraph-1" style="font-size:12pt;line-height:1.15"><span data-node-id="large" style="font-size:48pt">ABCD</span></p>');
 files.set("content.html",new TextEncoder().encode(html));
 const plan=core.createWordChunkPlan(core.openDocument(files,{kind:"document"})),store=new core.InMemoryChunkStore(plan.manifest);
 await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);for(const snapshot of plan.snapshots)await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),Math.max(0,...snapshot.operations.map(op=>op.clock)));
 const session=core.createWordKernelSession({store,actorId:"font-editor",clientOptions:{inlineFallback:true}});await session.open();
 const errors=[],editor=mountWordEditor(document.getElementById("host"),{session,mode:"edit",canvas:{background:false},onError:error=>errors.push(String(error))});await editor.ready;await editor.idle();
 const measure=()=>{const p=editor.canvas.stage.querySelector('[data-node-id="paragraph-1"]'),run=p.querySelector('[data-word-source-node]');return {height:p.getBoundingClientRect().height,font:getComputedStyle(run).fontSize,text:p.textContent};};
 const before=measure(),chunkId=session.loadedChunkIds[0];editor.selection.set({chunkId,nodeId:"paragraph-1",offset:0},{chunkId,nodeId:"paragraph-1",offset:4});editor.changedSelection();
 await editor.commands.setFontSize(12);await editor.idle();const edited=measure(),stage=editor.canvas.stage;editor.setMode("readonly");await editor.idle();const preview=measure(),sameStage=stage===editor.canvas.stage;
 editor.setMode("edit");await editor.commands.undo();await editor.idle();const restored=measure();await editor.commands.redo();await editor.idle();const redone=measure();
 await editor.dispose();await session.dispose();return {before,edited,preview,restored,redone,sameStage,errors};
};` });
  try {
    const value = await h.page.evaluate(async () => (window as unknown as { runStrut(): Promise<{ before: { height: number }; edited: { height: number; font: string; text: string }; preview: { height: number }; restored: { height: number }; redone: { height: number }; sameStage: boolean; errors: string[] }> }).runStrut());
    expect(value.before.height).toBeGreaterThan(50);
    expect(value.edited.font).toBe("16px"); expect(value.edited.height).toBeLessThan(30); expect(value.edited.height).toBeLessThan(value.before.height / 2);
    expect(value.preview.height).toBeCloseTo(value.edited.height, 4); expect(value.redone.height).toBeCloseTo(value.edited.height, 4); expect(value.restored.height).toBeCloseTo(value.before.height, 4);
    expect(value.edited.text).toBe("ABCD"); expect(value.sameStage).toBe(true); expect(value.errors).toEqual([]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
