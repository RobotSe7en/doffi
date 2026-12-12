import {readFileSync} from "node:fs";
import {it,expect} from "vitest";
import {createWorkbookKernelSession,InMemoryWorkbookChunkStore,workbookV3SheetMetadata,workbookRuleVersion} from "@doffi/core";
import type {WorkbookDataValidation} from "@doffi/core";
import {importXlsxToChunkedPackage,exportChunkedPackageToXlsx} from "@doffi/office";

const point={row:8,column:4}, ranges=[{from:point,to:{row:20,column:4}}];
const common={ruleId:"check",origin:point,ranges,allowBlank:true,showErrorMessage:true,showInputMessage:true,
    errorStyle:"stop" as const,errorTitle:"数值",error:"输入不允许",promptTitle:"检查",prompt:"请输入允许的值"};
async function open(input?:Uint8Array) {
    const bytes=input??new Uint8Array(readFileSync(new URL("../../../examples/xlsx/06-rules-validation.xlsx",import.meta.url)));
    const store=new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook-v3"});
    const s=createWorkbookKernelSession({store,actorId:"admin",clientOptions:{inlineFallback:true}});
    await s.open();
    const sheet=()=>s.getStyles().workbook.sheets[0]!;
    const id=sheet().sheetId;
    return {s,id,sheet,meta:()=>workbookV3SheetMetadata(sheet()),save:async()=>{
        await s.flush();
        return (await exportChunkedPackageToXlsx(store)).bytes;
    }};
}
it("keeps existing DXF indices and live colors through rule ordering, undo, row insertion and strict reopen",async()=>{
    const b=await open();
    const prior=b.meta().conditionalRules?.length??0;
    const r={ruleId:"alert",kind:"cellIs" as const,operator:"greaterThan" as const,ranges,origin:point,priority:40,stopIfTrue:true,formulas:["=5"]};
    await b.s.editRule(b.id,{kind:"conditional",rule:r,colors:["#ffeb9c"],version:null});
    const version=workbookRuleVersion(b.sheet(),r.ruleId);
    await b.s.editRule(b.id,{kind:"visual",ruleId:"data",version:null,type:"dataBar",priority:41,showValue:true,ranges,color:"#0088cc",reverse:false});
    await b.s.editRule(b.id,{kind:"move",ruleId:r.ruleId,version,offset:1});
    expect(b.meta().conditionalRules?.find(i=>i.ruleId===r.ruleId)?.priority).toBe(41);
    await expect(b.s.editRule(b.id,{kind:"remove",ruleId:r.ruleId,version})).rejects.toMatchObject({code:"RevisionConflict"});
    await b.s.undo();
    expect(b.meta().conditionalRules?.find(i=>i.ruleId===r.ruleId)?.priority).toBe(40);
    await b.s.redo();
    await b.s.insertRows(b.id,5,1);
    const next=await open(await b.save());
    expect(next.meta().conditionalRules).toHaveLength(prior+1);
    expect(next.meta().conditionalRules?.find(i=>i.priority===41)).toMatchObject({kind:"cellIs",stopIfTrue:true,ranges:[{from:{row:9,column:4},to:{row:21,column:4}}]});
    expect(next.s.getStyles().workbook.visualRules?.some(r=>r.kind==="dataBar"&&r.priority===40)).toBe(true);
    await next.s.dispose();await b.s.dispose();
});
it("checks all seven validation types without mutating the live cell, preserves unavailable and directives in XLSX",async()=>{
    const {s,sheet,id,save}=await open();
    const rules:WorkbookDataValidation[]=[
        ...(["whole","decimal","date","time","textLength"] as const).map(kind=>({...common,kind,operator:"between" as const,formulas:["=1","=3"]})),
        {...common,kind:"list",expression:'="a,b"',dropdown:true},
        {...common,kind:"custom",expression:"=E9>2"},
    ];
    let version:string|null=null;
    for(const rule of rules) {
        await s.editRule(id,{kind:"validation",version,rule});
        version=workbookRuleVersion(sheet(),rule.ruleId);
        const text=rule.kind==="textLength",list=rule.kind==="list",custom=rule.kind==="custom";
        expect(await s.validateCellInput(id,8,4,{value:list?"B":text?"ok":3})).toMatchObject({state:"valid"});
        expect(await s.validateCellInput(id,8,4,{value:list?"C":text?"long":custom?1:7})).toMatchObject({state:"invalid"});
        expect((await s.getCell(id,8,4)).value).toBeNull();
    }
    const reopened=await open(await save());
    expect(reopened.meta().dataValidations?.find(v=>v.prompt===common.prompt)).toMatchObject({kind:"custom",expression:"=E9>2",errorTitle:"数值",ranges});
    await reopened.s.dispose();
    await s.editRule(id,{kind:"validation",version,rule:{...common,kind:"custom",expression:"=UNSUPPORTED(E9)"}});
    expect(await s.validateCellInput(id,8,4,{value:2})).toMatchObject({state:"unavailable"});
    await s.dispose();
});

it("rechecks the actual cell clock in the write queue after asynchronous validation prompts", async () => {
    const {s,id,sheet}=await open();
    try {
        const rule={...common,kind:"whole" as const,operator:"greaterThan" as const,formulas:["=0"],errorStyle:"warning" as const};
        await s.editRule(id,{kind:"validation",version:null,rule});
        const input={value:-1};
        const initial=(await s.validateCellInput(id,8,4,input))!.validated;
        await s.setCell(id,8,5,{value:87});
        await s.setCell(id,8,4,input,{validated:initial});
        const other={value:-4}, checked=(await s.validateCellInput(id,8,4,other))!.validated;
        await s.setCell(id,8,4,{value:7});
        await expect(s.setCell(id,8,4,other,{validated:checked})).rejects.toMatchObject({code:"RevisionConflict"});
        const after=(await s.validateCellInput(id,8,4,other))!.validated;
        await s.editRule(id,{kind:"validation",version:workbookRuleVersion(sheet(),rule.ruleId),rule:{...rule,errorStyle:"stop"}});
        await expect(s.setCell(id,8,4,other,{validated:after})).rejects.toMatchObject({code:"RevisionConflict"});
        expect((await s.getCell(id,8,4)).value).toBe(7);
        expect((await s.getCell(id,8,5)).value).toBe(87);
    } finally {await s.dispose();}
});
