import { expect, it } from "vitest";
import { createWorkbookKernelSession, decodeSyncFrame } from "@doffi/core";
import { buildOpsFromAgentPatch, readDocumentOutline, readSemanticChunk, validateAgentPatchForCommit } from "../../../packages/node/src/chunked/agent-bridge.js";
import { nativeStore } from "../shared/v3-fixtures.js";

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

it.each(["sortRange", "replaceAll", "small fillRange", "large fillRange"] as const)(
    "detects a concurrent %s in a scoped cell and permits proposals on its winning version", async command => {
        const store = await nativeStore("xlsx"), sheetId = (await readDocumentOutline(store)).sheets![0]!.sheetId;
        const human = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } });
        try {
            await human.open();
            if (command === "large fillRange") await human.insertRows(sheetId, 1, 33000);
            const from = { row: 4, column: 3 }, to = { row: 5, column: 3 };
            await human.setCell(sheetId, from.row, from.column, { value: 42 });
            await human.setCell(sheetId, to.row, to.column, { value: 17 });
            await human.flush();
            const read = () => readSemanticChunk(store, { cells: { sheetId, ...to, rows: 1, columns: 1 } }, { concurrency: "scoped" });
            const previous = await read();
            const patch = { documentId: previous.documentId, versionVector: previous.versionVector,
                operations: [{ op: "cell", sheetId, ...to, cell: { value: 123 } }] } as const;
            const agent = { actorId: "bot", agentRunId: "one", scope: previous.scope, concurrency: "scoped" } as const;
            if (command === "sortRange") await human.sortRange({ sheetId, from, to }, from.column);
            else if (command === "replaceAll") expect(await human.replaceAll({ sheetId, from, to }, { text: "17", wholeCell: true }, "42")).toBe(1);
            else await human.fillRange(sheetId, { from, to: from }, { from, to: command === "small fillRange" ? to : { ...to, row: 33000 } },
                { mode: "copy", axis: "row", format: "source" });
            await human.flush();
            expect((await human.getCell(sheetId, to.row, to.column)).value).toBe(42);
            await expect(validateAgentPatchForCommit(store, patch, agent)).rejects.toMatchObject({ code: "RevisionConflict" });
            await expect(buildOpsFromAgentPatch(store, patch, agent)).rejects.toMatchObject({ code: "RevisionConflict" });
            const latest = await read();
            const next = await buildOpsFromAgentPatch(store, { ...patch, versionVector: latest.versionVector }, { ...agent, scope: latest.scope });
            expect(next.operations[0]!.condition?.previous).toEqual(latest.scope.targets[0]!.registers.cell);
            await human.applyRemoteOps(next.operations);
            await human.acceptBranch("sug:one");
            expect((await human.getCell(sheetId, to.row, to.column)).value).toBe(123);
        } finally { await human.dispose(); }
    },
);
