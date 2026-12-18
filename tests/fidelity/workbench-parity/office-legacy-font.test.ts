import { expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "../shared/workbench-v3-harness.js";

it("uses the exact local GB2312 face before a hosted modern alias on a Chinese source run", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { resolvePreviewFontsInScope } from "@doffi/render";
    window.probe = async () => {
      const bytes = await (await fetch("/fonts/serif-regular.woff2")).arrayBuffer();
      document.fonts.add(await new FontFace("FangSong_GB2312", bytes).load());
      const span = document.createElement("span");
      span.style.fontFamily = '"仿宋_GB2312"';
      span.textContent = "中文字体";
      document.body.append(span);
      const hosted = new Map([["仿宋_gb2312", {family:"FangSong", equivalentAliases:true}]]);
      return resolvePreviewFontsInScope(document,document.body,"span",undefined,hosted);
    };`});
  try {
    const fonts = await h.page.evaluate(() => (window as any).probe());
    expect(fonts).toContainEqual(expect.objectContaining({
      requestedFamily:"仿宋_GB2312", selectedFamily:"FangSong_GB2312", substituted:false,
    }));
  } finally { await h.close(); }
});

it("paints single-weight Song script in the run's ink without thickening normal or Latin text", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { decorate } from ${JSON.stringify(workbenchRepository + "/packages/render/src/decorate.ts")};
    window.probe = () => {
      const story = document.createElement("section");
      story.dataset.officeStory = "textBox";
      story.innerHTML =
        '<p><span data-word-run style="font:700 35pt SimSun;color:red;letter-spacing:4pt">通知</span>' +
        '<span data-word-run style="font:400 35pt SimSun;color:red">普通</span>' +
        '<span data-word-run style="font:700 18px SimSun"><span data-sdk-word-script-view>标题</span>' +
        '<span data-sdk-word-script-view style="font-family:Arial">ABC</span></span>' +
        '<span data-word-run style="font:700 35pt SimSun;--word-run-native-w:90;letter-spacing:-1pt">测试</span>' +
        '<span data-word-run style="font:700 22pt SimSun;--word-run-native-w:110">测试</span></p>';
      document.body.append(story);
      // The legacy fixture doubles tracking on wide characters.
      decorate(document, {tables:[],stories:[],fields:[],balanceSingleByteDoubleByteWidth:true}, story);
      return [...story.querySelectorAll("span")].map(s => {
        const c = getComputedStyle(s);
        return { ink:c.webkitTextStrokeColor, stroke:parseFloat(c.webkitTextStrokeWidth),
          spacing:parseFloat(c.letterSpacing), weight:c.fontWeight, text:s.textContent };
      });
    };`});
  try {
    const values = await h.page.evaluate(() => (window as any).probe());
    expect(values[0]).toMatchObject({ink:"rgb(255, 0, 0)",weight:"700",text:"通知"});
    expect(values[0].stroke).toBeCloseTo(1.1, 1);
    expect(values[0].spacing).toBeCloseTo(11.6, 1);
    expect(values[1].stroke).toBe(0);
    expect(values[2].stroke).toBe(0);
    expect(values[3].stroke).toBeCloseTo(.63, 1);
    expect(values[4].stroke).toBe(0);
    expect((35 * 4 / 3 + values[5].spacing) * .9).toBeCloseTo(39.99, 2);
    expect((22 * 4 / 3 + values[6].spacing) * 1.1).toBeCloseTo(32.656, 2);
  } finally { await h.close(); }
});

it("projects the resolved face and legacy tracking independently for each Word script", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { decorate } from ${JSON.stringify(workbenchRepository + "/packages/render/src/decorate.ts")};
    window.read = (balanced) => {
      const story = document.createElement("section");
      story.innerHTML =
        '<p style="font:700 12pt Arial"><span data-word-run>' +
        '<span data-sdk-word-script-view data-word-script="eastAsia" style="font-family:黑体;letter-spacing:1.5pt">山川</span>' +
        '<span data-sdk-word-script-view data-word-script="ascii" style="letter-spacing:1.5pt">AB</span>' +
        '<span data-sdk-word-script-view data-word-script="eastAsia" style="font-family:KaiTi;--word-run-native-w:80;letter-spacing:-0.5pt">城市</span>' +
        '</span><span data-word-run style="font-family:FangSong">江河</span>' +
        '<span data-word-run style="font-family:NSimSun;-webkit-text-stroke:1.25px red">描边</span>' +
        '<span data-word-run style="font-family:SimHei;font-weight:400">常规</span>' +
        '<span data-word-run style="font-family:Microsoft YaHei">实字重</span></p>';
      document.body.append(story);
      const read = () => [...story.querySelectorAll("[data-sdk-word-script-view], [data-word-run]:not(:first-child)")].map(node => {
        const c = getComputedStyle(node);
        return [parseFloat(c.webkitTextStrokeWidth),parseFloat(c.letterSpacing)||0,c.fontWeight,c.webkitTextStrokeColor];
      });
      const word = {tables:[],stories:[],fields:[],balanceSingleByteDoubleByteWidth:balanced};
      decorate(document, word, story);
      const result = read();
      decorate(document, word, story);
      const repeated = read();
      story.remove();
      return {result,repeated};
    };`});
  try {
    for (const balance of [false, true]) {
      const {result, repeated} = await h.page.evaluate(flag => (window as any).read(flag), balance);
      expect(result).toEqual(repeated);
      const [hei, latin, kai, fang, outlined, regular, yahei] = result;
      expect(hei[0]).toBeCloseTo(.596, 2);
      expect(hei[1]).toBeCloseTo(16 * 5 / 256 + (balance ? 4 : 2), 3);
      expect(latin.slice(0,3)).toEqual([0,2,"700"]);
      expect(kai[0]).toBeCloseTo(.596, 2);
      expect((16 + kai[1]) * .8).toBeCloseTo(13 - (balance ? 4 : 2) / 3, 3);
      expect(fang[0]).toBeGreaterThan(hei[0]);
      expect(outlined).toEqual([1.25,0,"700","rgb(255, 0, 0)"]);
      expect(regular.slice(0,3)).toEqual([0,0,"400"]);
      expect(yahei.slice(0,3)).toEqual([0,0,"700"]);
    }
  } finally { await h.close(); }
});

it("prefers a loaded bold or variable face over synthesis and supports new host families", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { decorate } from ${JSON.stringify(workbenchRepository + "/packages/render/src/decorate.ts")};
    window.read = async () => {
      const bytes = await (await fetch("/fonts/serif-regular.woff2")).arrayBuffer();
      const read = () => {
        const story = document.createElement("section");
        story.innerHTML = ['Example', 'SimHei', 'Custom'].map(family =>
          '<span data-word-run style="font:bold 20px '+family+'">标题</span>').join("");
        document.body.append(story);
        decorate(document, {tables:[],stories:[],fields:[]}, story);
        const widths = [...story.children].map(n => parseFloat(getComputedStyle(n).webkitTextStrokeWidth));
        story.remove();
        return widths;
      };
      for (const [family,weight] of [['Example','400'],['SimHei','400 800'],['Custom','400'],['Custom','700']])
        document.fonts.add(await new FontFace(family, bytes, {weight}).load());
      const before = read();
      document.fonts.add(await new FontFace('Example', bytes, {weight:'bold'}).load());
      return {before,after:read()};
    };`});
  try {
    const {before,after} = await h.page.evaluate(() => (window as any).read());
    expect(before[0]).toBeGreaterThan(0);
    expect(before.slice(1)).toEqual([0,0]);
    expect(after).toEqual([0,0,0]);
  } finally { await h.close(); }
});

it("limits Mac substitutions to matching script roles and respects explicitly registered families", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { includeMacWordFaces, macWordBoldFace } from ${JSON.stringify(workbenchRepository + "/packages/render/src/word-mac-fonts.ts")};
    window.read = () => {
      const font = family => ({family, aliases:[], equivalentAliases:true});
      const fonts = ['SimSun','Cambria','Microsoft YaHei','Calibri'].map(font);
      const hosted = new Map(fonts.map(f => [f.family.toLowerCase(), f]));
      const node = document.createElement('span');
      const resolve = (family, script = 'eastAsia', language = 'zh-CN') => {
        node.lang = language;
        node.dataset.wordScript = script;
        node.textContent = script === 'eastAsia' ? '文件' : 'Document';
        return macWordBoldFace(node, family, hosted, name => name === 'Noto Sans SC') ?? null;
      };
      const names = platform => {
        const requested = new Set(['pingfang sc','osaka','noto sans syriac']);
        includeMacWordFaces(requested,fonts,{navigator:{platform}},()=>true);
        return [...requested];
      };
      const mac = names('MacIntel'), other = names('Linux');
      const changes = [resolve('PingFang SC'),resolve('PingFang SC','ascii'),resolve('Osaka'),resolve('Noto Sans Syriac','ascii')];
      const excluded = [resolve('PingFang SC','eastAsia','ja'),resolve('Osaka','eastAsia','ko-KR'),
        resolve('PingFang SC','cs'),resolve('Noto Sans SC'),resolve('Missing','eastAsia','ja-JP')];
      hosted.set('pingfang sc',font('PingFang SC'));
      hosted.set('heiti sc',{family:'User face'});
      excluded.push(resolve('PingFang SC'),resolve('Heiti SC'),resolve('Noto Sans Syriac','cs'));
      return {mac,other,changes,excluded};
    };`});
  try {
    const {mac,other,changes,excluded} = await h.page.evaluate(() => (window as any).read());
    expect(mac).toEqual(["pingfang sc","osaka","noto sans syriac","simsun","cambria","microsoft yahei","calibri"]);
    expect(other).toEqual(["pingfang sc","osaka","noto sans syriac"]);
    expect(changes).toEqual([
      {family:"SimSun",fallback:false},{family:"Cambria",fallback:false},{family:"Microsoft YaHei",fallback:true},
      {family:"Calibri",fallback:false},
    ]);
    expect(excluded).toEqual(Array(8).fill(null));
  } finally { await h.close(); }
});

it("keeps synthesized ink off the bold fallback inside one Word script span", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { separateWordFallback } from ${JSON.stringify(workbenchRepository + "/packages/render/src/word-mac-fonts.ts")};
    import { markViewNode, viewNodeRole } from ${JSON.stringify(workbenchRepository + "/packages/render/src/view-nodes.ts")};
    import { decorate } from ${JSON.stringify(workbenchRepository + "/packages/render/src/decorate.ts")};
    window.read = budget => {
      const story = document.createElement('section');
      story.innerHTML = '<span data-word-run style="font:bold 16px SimHei"><span data-sdk-word-script-view data-word-script="eastAsia">春秋冬</span></span>';
      document.body.append(story);
      const span = markViewNode(story.firstChild.firstChild, 'unwrap');
      const probe = {font:'',measureText(c){return {width:c === '秋' && this.font.includes('Songti') ? 2 : 1}}};
      const added = separateWordFallback(span,'SimHei','Microsoft YaHei',()=>probe,undefined,budget);
      decorate(document,{tables:[],stories:[],fields:[]},story);
      return {added, value:story.textContent, spans:[...story.firstChild.children].map(node =>
        [node.textContent,viewNodeRole(node),parseFloat(getComputedStyle(node).webkitTextStrokeWidth) > 0])};
    };`});
  try {
    const read = (n: number) => h.page.evaluate(limit => (window as any).read(limit), n);
    expect(await read(1)).toEqual({added:0,value:"春秋冬",spans:[["春秋冬","unwrap",true]]});
    expect(await read(2)).toEqual({added:2,value:"春秋冬",spans:[
      ["春","unwrap",true],["秋","unwrap",false],["冬","unwrap",true],
    ]});
  } finally { await h.close(); }
});

it("confines Mac face changes to script views and never applies tracking twice", async () => {
  const h = await createWorkbenchV3Browser({entry: `
    import { wordBoldProjection } from ${JSON.stringify(workbenchRepository + "/packages/render/src/word-bold.ts")};
    import { viewStyleSource } from ${JSON.stringify(workbenchRepository + "/packages/render/src/view-nodes.ts")};
    window.read = platform => {
      const scope = document.createElement("section");
      const faces = [['Avenir-Roman','ascii','ab'],['Mishafi','cs','نص'],['Apple Color Emoji','hAnsi','🎨'],
        ['ZapfDingbatsITC','hAnsi','✂'],['Arial','eastAsia','书'],['Mishafi','ascii','ab']];
      scope.style.cssText = 'font:700 16px Arial;letter-spacing:1px';
      document.body.append(scope);
      for (const [family,role,text] of faces) {
        const node = document.createElement('span');
        node.dataset.sdkWordScriptView = '';
        node.dataset.wordScript = role;
        node.style.fontFamily = family;
        node.textContent = text;
        scope.append(node);
      }
      const draw = () => {
        const effect = wordBoldProjection({fonts:document.fonts,defaultView:{navigator:{platform}}}, true);
        for(const node of scope.children) effect.measure(node,getComputedStyle(node));
        effect.apply();
        return [...scope.children].map(n=>[n.style.fontWeight,n.style.fontSize,n.style.getPropertyValue('font-size-adjust'),
          getComputedStyle(n).letterSpacing,viewStyleSource(n).style.fontWeight,viewStyleSource(n).style.fontSize]);
      };
      const result = [draw(),draw()];
      scope.remove();
      return result;
    };`});
  try {
    const read = (platform: string) => h.page.evaluate(name => (window as any).read(name), platform);
    const [first, repeated] = await read("MacIntel");
    expect(first).toEqual(repeated);
    expect(first[0][0]).toBe("400");
    expect(first[1][1]).toBe("1.12em");
    expect(first[2][2]).toBe("ch-width 1");
    expect(first[3][1]).toBe("1.08em");
    expect(first[4][3]).toBe("2px");
    expect(first[5][1]).toBe("0.78em");
    for (const row of first) expect(row.slice(4)).toEqual(["",""]);
    const [other] = await read("Linux");
    for (const row of other) expect(row.slice(0,3)).toEqual(["","",""]);
  } finally { await h.close(); }
});
