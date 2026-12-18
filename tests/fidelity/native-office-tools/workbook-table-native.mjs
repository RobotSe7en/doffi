// Generate an editable table with an overlapping scalar rule. A second run
// takes a native Excel resave with A2 changed to 9 and checks its calculation.
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, workbookV3SheetMetadata } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "@doffi/office";

const [output, resaved] = process.argv.slice(2);
assert(output);
async function open(bytes) {
  const store = new InMemoryWorkbookChunkStore();
  await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook-v3"});
  const s = createWorkbookKernelSession({store,actorId:"author",clientOptions:{inlineFallback:true}});
  await s.open();
  const sheet=()=>s.getStyles().workbook.sheets[0];
  return {store,s,sheetId:sheet().sheetId,metadata:()=>workbookV3SheetMetadata(sheet())};
}
async function verify(book, expected) {
  const {s,metadata,sheetId}=book;
  const {tables,conditionalRules}=metadata();
  assert.equal(tables.length,1);
  const [table]=tables;
  assert.equal(table.name,"Sales");
  assert.equal(table.columns.length,2);
  assert.match(table.columns[1].calculatedFormula,/Income/);
  assert.equal(conditionalRules.length,1);
  const [rule]=conditionalRules;
  const cells=await Promise.all([[1,0],[1,1],[2,1],[3,1]].map(async ([row,col])=>(await s.getCell(sheetId,row,col)).value));
  console.log(JSON.stringify({table:table.name,range:table.range,formula:table.columns[1].calculatedFormula,
    style:table.style,rule,cells}));
  assert.equal(rule.kind,"cellIs");
  assert.equal(rule.operator,"greaterThan");
  assert.equal(rule.stopIfTrue,true);
  assert(rule.cssClass);
  assert.deepEqual(rule.ranges,[{from:{row:1,column:1},to:{row:2,column:1}}]);
  assert.deepEqual(cells,[expected,expected*2,12,expected*2+12]);
}
const source=await open(await readFile(resaved ?? "examples/xlsx/01-values-text.xlsx"));
const {s,sheetId}=source;
try {
  if (!resaved) {
    await s.setCells([1,2].map(row=>({sheetId,row,column:0,cell:{value:row*3}})));
    await s.editTable(sheetId,{kind:"create",name:"Sales",range:{from:{row:0,column:0},to:{row:3,column:1}},totals:true,
      columns:[{index:0,name:"Income"},{index:1,name:"Double",calculatedFormula:"=[@Income]*2",totalFunction:"sum"}],
      style:{kind:"builtin",name:"TableStyleMedium2"},rowStripes:true,showFirstColumn:true});
    const origin={row:1,column:1};
    await s.editRule(sheetId,{kind:"conditional",version:null,colors:["#ffeb9c"],rule:{ruleId:"above",
      kind:"cellIs",operator:"greaterThan",formulas:["=10"],priority:1,stopIfTrue:true,
      origin,ranges:[{from:origin,to:{row:2,column:1}}]}});
  }
  await verify(source,resaved?9:3);
  await s.flush();
  const {bytes}=await exportChunkedPackageToXlsx(source.store);
  await writeFile(output,bytes,{flag:"wx"});
  const next=await open(bytes);
  try {await verify(next,resaved?9:3);} finally {await next.s.dispose();}
} finally {await s.dispose();}
