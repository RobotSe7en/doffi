import { describe, expect, it } from "vitest";
import { officeFontSegments } from "../src/font-scripts.js";
import { resolveWordWebFontPreview, type WordWebFont } from "../src/fonts.js";

describe("shared Office font script segmentation", () => {
  it("retains supplementary characters, IVS, combining marks and exact UTF-16 offsets", () => {
    const text = 'A\u0301é漢禰\u{e0100}😀ש', result = officeFontSegments(text);
    expect(result).toEqual([
      { role: 'ascii', text: 'A\u0301', from: 0, to: 2 }, { role: 'h-ansi', text: 'é', from: 2, to: 3 },
      { role: 'east-asia', text: '漢禰\u{e0100}', from: 3, to: 7 }, { role: 'h-ansi', text: '😀', from: 7, to: 9 }, { role: 'complex-script', text: 'ש', from: 9, to: 10 },
    ]);
    expect(result.map(run => text.slice(run.from, run.to)).join('')).toBe(text); expect(Object.isFrozen(result[0])).toBe(true);
  });
  it("keeps East Asian scripts and punctuation together, and can carry a base role across source runs", () => {
    expect(officeFontSegments('ひカ한，。Ａ')).toEqual([{ role: 'east-asia', text: 'ひカ한，。Ａ', from: 0, to: 6 }]);
    expect(officeFontSegments('\u{e0100}', 'east-asia')).toEqual([{ role: 'east-asia', text: '\u{e0100}', from: 0, to: 2 }]);
    expect(officeFontSegments('العربية')).toEqual([{ role: 'complex-script', text: 'العربية', from: 0, to: 7 }]);
    expect(officeFontSegments('')).toEqual([]);
  });
  it("routes East Asian ambiguous punctuation and enclosed numbers to east-asia only in East Asian context", () => {
    expect(officeFontSegments('“旗帜”—①', 'ascii', false, true)).toEqual([
      { role: 'east-asia', text: '“旗帜”—①', from: 0, to: 6 },
    ]);
    expect(officeFontSegments('“quote”—', 'ascii', false, false)).toEqual([
      { role: 'h-ansi', text: '“', from: 0, to: 1 },
      { role: 'ascii', text: 'quote', from: 1, to: 6 },
      { role: 'h-ansi', text: '”—', from: 6, to: 8 },
    ]);
  });
});

describe("resolveWordWebFontPreview", () => {
  const noopLoad = async () => new ArrayBuffer(0);
  const sampleFonts: readonly WordWebFont[] = [
    { family: "Doffi Kai SC", aliases: ["楷体", "LXGW WenKai"], fallbackOnly: true, load: noopLoad },
    { family: "Doffi Fangsong SC", aliases: ["仿宋"], fallbackOnly: true, load: noopLoad },
    { family: "KaiTi", aliases: ["楷体", "华文楷体"], weight: "400", style: "normal", equivalentAliases: true, load: noopLoad },
    { family: "FangSong", aliases: ["仿宋"], weight: "400", style: "normal", equivalentAliases: true, load: noopLoad },
    { family: "Microsoft YaHei", aliases: ["微软雅黑"], weight: "700", style: "normal", equivalentAliases: true, load: noopLoad },
    { family: "Microsoft YaHei", aliases: ["微软雅黑"], weight: "400", style: "normal", equivalentAliases: true, load: noopLoad },
  ];

  it("maps Chinese aliases to the hosted primary family and picks only the single regular face", () => {
    const kai = resolveWordWebFontPreview(sampleFonts, '"楷体"');
    expect(kai.stack).toBe('"KaiTi","楷体"');
    expect(kai.faces.map((f) => `${f.family}:${f.weight}`)).toEqual(["KaiTi:400"]);

    const yahei = resolveWordWebFontPreview(sampleFonts, "微软雅黑");
    expect(yahei.stack).toBe('"Microsoft YaHei","微软雅黑"');
    expect(yahei.faces.map((f) => `${f.family}:${f.weight}`)).toEqual(["Microsoft YaHei:400"]);
  });

  it("falls back to fallbackOnly faces and CJK heuristics for unhosted font names", () => {
    const wenkai = resolveWordWebFontPreview(sampleFonts, "LXGW WenKai");
    expect(wenkai.stack).toBe('"LXGW WenKai","Doffi Kai SC"');
    expect(wenkai.faces.map((f) => f.family)).toEqual(["Doffi Kai SC"]);

    const fandolFang = resolveWordWebFontPreview(sampleFonts, "FandolFang");
    expect(fandolFang.stack).toBe('"FandolFang","FangSong"');
    expect(fandolFang.faces.map((f) => f.family)).toEqual(["FangSong"]);
  });
});
