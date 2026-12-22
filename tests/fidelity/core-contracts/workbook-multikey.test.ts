import { expect, it } from "vitest";
import { ColumnarWorkbookStore } from "../../../packages/core/src/workbook/columnar/columnar-store.js";
import { RangeTask, rowPermutation, scanTiles } from "../../../packages/core/src/workbook/columnar/range-task.js";

function sheet(rows: number) {
    const store = new ColumnarWorkbookStore({
        sheets: [{ sheetId: "s", name: "Sheet", rowCount: rows, columnCount: 40, tileIds: [] }],
        strings: [""], styles: [null], dateSystem: "1900",
    });
    const area = { sheetId: "s", from: {row: 0, column: 0}, to: {row: rows - 1, column: 39} };
    const reads: string[] = [];
    const task = new RangeTask([area], undefined, () => {});
    const run = (columns: number[], stride = 1, first = 0) =>
        rowPermutation(store, {...area, from:{row:first,column:0}}, columns.map(column => ({column, descending: column === 0})),
            stride, (range, active) => scanTiles(store,range,active,()=>true,async ids=>{reads.push(...ids);}), task,"en");
    return {store, run, reads};
}

it("scans each tile once for adjacent keys and merges ordered runs around edits", async () => {
    const rows = 19212, {store,run,reads} = sheet(rows);
    const value = (i:number) => i === 0 ? 400 : i;
    for (let i=0; i<rows; i++) {
        store.setCell("s",i,0,{value:value(i)});
        store.setCell("s",i,1,{value:-i});
    }
    const result = await run([0,1,0]);
    expect(Array.from(result)).toEqual(Array.from({length:rows},(_,i)=>i).sort((a,b)=>value(b)-value(a) || b-a));
    expect(reads.length).toBe(Math.ceil(rows/256));
    expect(new Set(reads).size).toBe(reads.length);
});

it("refines ties across more than four keys and tile columns while preserving multi-row records", async () => {
    const rows = 767, {store,run} = sheet(rows);
    const records = Array.from({length:383},(_,i)=>1+2*i);
    for (const i of records) {
        store.setCell("s",i,0,{value:i%3});
        store.setCell("s",i,4,{value:i%5===0 ? null : i%5});
        store.setCell("s",i,32,{value:i%7,formula:"=MOD("+i+",7)"});
        store.setCell("s",i,33,{value:i%11 < 5 ? "b" : "a"});
    }
    const expected = records.sort((a,b)=>b%3-a%3 || (a%5 || 5)-(b%5 || 5) || a%7-b%7 || Number(a%11<5)-Number(b%11<5));
    expect(Array.from(await run([0,1,2,3,4,32,33],2,1))).toEqual(expected.flatMap(i=>[i,i+1]));
});
