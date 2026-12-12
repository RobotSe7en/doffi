import { expect, it } from "vitest";
import { createWorkbookKernelSession, decodeSyncFrame } from "@doffi/core";
import { buildOpsFromAgentPatch, readDocumentOutline, readSemanticChunk, validateAgentPatchForCommit } from "../src/v3/agent-bridge.js";
import { nativeStore } from "./v3-fixtures.js";

it("keeps structure changes review-only, with host-granted sheet context and atomic undo", async () => {
    const store = await nativeStore("xlsx"), sheetId = (await readDocumentOutline(store)).sheets![0]!.sheetId;
    const read = await readSemanticChunk(store, {cells:{sheetId,row:5,column:3,rows:1,columns:1}}, {concurrency:"scoped"});
    const command = {kind:"freeze", sheetId, rows:2, columns:1} as const;
    const patch = {documentId:read.documentId, versionVector:read.versionVector, operations:[{op:"structure",command}]} as const;
    const agent = {actorId:"bot", agentRunId:"structure", scope:read.scope, concurrency:"scoped"} as const;
    const authorized = {...agent,allowStructureProposals:true};
    await expect(buildOpsFromAgentPatch(store,patch,agent)).rejects.toMatchObject({code:"InvalidOperation"});
    await expect(buildOpsFromAgentPatch(store,patch,{...authorized,mode:"direct_commit",allowDirectCommit:true})).rejects.toMatchObject({code:"InvalidOperation"});
    await expect(buildOpsFromAgentPatch(store,{...patch,operations:[{op:"structure",command:{...command,sheetId:"other"}}]},authorized)).rejects.toMatchObject({code:"RevisionConflict"});
    const human = createWorkbookKernelSession({store, actorId:"human", clientOptions:{inlineFallback:true}});
    try {
        await human.open();
        const original = (await human.querySheetAxisMetrics(sheetId)).frozenRows;
        await human.setCell(sheetId,5,6,{value:41});
        await human.flush();
        const result = await buildOpsFromAgentPatch(store,patch,authorized);
        await expect(validateAgentPatchForCommit(store,patch,agent)).rejects.toMatchObject({code:"InvalidOperation"});
        expect(decodeSyncFrame(result.syncFrame)).toMatchObject({operations:result.operations});
        await human.applyRemoteOps(result.operations);
        expect((await human.querySheetAxisMetrics(sheetId)).frozenRows).toBe(original);
        await human.acceptBranch("sug:structure");
        expect((await human.querySheetAxisMetrics(sheetId)).frozenRows).toBe(2);
        await human.flush();
        await expect(validateAgentPatchForCommit(store,patch,authorized)).rejects.toMatchObject({code:"RevisionConflict"});
        await human.undo();
        expect((await human.querySheetAxisMetrics(sheetId)).frozenRows).toBe(original);
        expect((await human.getCell(sheetId,5,6)).value).toBe(41);
    } finally { await human.dispose(); }
});
