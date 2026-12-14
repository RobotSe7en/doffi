import {it,expect} from "vitest";
import {createWorkbookUIBrowser} from "../../../scripts/phase3-2-workbook-ui-benchmark.mjs";

it("checks Worker validation on both inputs, refuses unknown results and leaves declined edits uncommitted",async()=>{
  const harness=await createWorkbookUIBrowser({rows:100,columns:20,formulas:20});
  try {
    const result=await harness.page.evaluate(async()=>{
      const w=window as any;
      await w.openWorkbook();
      const s=w.workbookSession, e=w.__workbookUIEditor;
      const id="s1", point={row:14,column:3}, area={from:point,to:point};
      const rule={ruleId:"positive",origin:point,ranges:[area],allowBlank:true,showInputMessage:true,showErrorMessage:true,
        errorStyle:"stop",errorTitle:"格式不符",error:"请输入正整数",promptTitle:"数量",prompt:"至少为 1",
        kind:"whole",operator:"greaterThan",formulas:["=0"]};
      const prompts:string[]=[];
      let approve=false;
      window.confirm=(message="")=>{prompts.push(message);return approve;};
      const install=async(change:object)=>{
        const version=s.getStyles().workbook.sheets[0].ruleVersions?.positive??null;
        await s.editRule(id,{kind:"validation",version,rule:{...rule,...change}});
        await e.settled();
      };
      const attempt=async(action:()=>Promise<void>)=>action().then(()=>"ok",(error:any)=>error.code);
      const value=async()=>(await s.getCell(id,point.row,point.column)).value;
      const before=await value();
      await install({});e.select(area);
      const hint=e.element.querySelector('[aria-label="数据验证提示"]')?.textContent;
      const stop=await attempt(()=>e.commitFormulaInput("-3"));
      const afterStop=await value();
      await install({errorStyle:"warning"});
      await e.beginEdit(point.row,point.column,"-4");
      const declined=await attempt(()=>e.floatingEditor.commit());
      const afterCancel=await value();
      e.cancelEdit();
      await install({errorStyle:"information"});
      approve=true;
      const accepted=await attempt(()=>e.commitFormulaInput("-2"));
      const afterEdit=await value();
      await install({kind:"whole",formulas:["=UNSUPPORTED(A1)"]});
      const unknown=await attempt(()=>e.commitFormulaInput("20"));
      const final=await value();
      e.select({from:{row:1,column:1},to:{row:1,column:1}});
      const released=!e.element.querySelector('[aria-label="数据验证提示"]');
      await e.dispose();await s.dispose();
      return {hint,stop,declined,accepted,before,afterStop,afterCancel,afterEdit,unknown,final,prompts,released};
    });
    expect(result).toMatchObject({hint:"数量 · 至少为 1",stop:"InvalidOperation",declined:"OperationCancelled",accepted:"ok",
      afterStop:result.before,afterCancel:result.before,afterEdit:-2,unknown:"UnsupportedFeature",final:-2,released:true});
    expect(result.prompts).toHaveLength(2);
    expect(result.prompts[0]).toContain("警告");
    expect(result.prompts[1]).toContain("信息");
  } finally { await harness.close(); }
},30000);
