import { expect, it } from "vitest";
import { unzipSync, strFromU8 } from "fflate";
import { createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot, wordUnderlineStyles, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";
import { importDocx } from "../../../packages/office/src/docx-import.js";
async function seed() { const files = new Map(createWordDocumentSource({ documentId: "daily-native" })), encode = (s: string) => new TextEncoder().encode(s); files.set("content.html", encode(new TextDecoder().decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="p0">Native高级字体𠀀</p><p data-node-id="p1"></p><p data-node-id="p2">list</p>'))); const plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots)
    await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0); const session = createWordKernelSession({ store, actorId: "native-daily", clientOptions: { inlineFallback: true } }); await session.open(); return { session, store }; }
it("exports/reopens every stage3 character property, all eighteen underlines, paragraph marks and tabs", async () => {
    const { session, store } = await seed();
    try {
        await session.formatText("p0", 0, 6, { ascii: '"Arial"', hAnsi: '"Times New Roman"', eastAsia: '"Noto Sans CJK SC"', cs: '"Courier New"', bold: true, italic: true, dstrike: true, underline: true, underlineStyle: "dottedHeavy", underlineColor: "#226699", verticalAlign: "super", fontVariant: "small-caps", letterSpacing: 1.5, charScale: 120, charPosition: -7, vanish: true, emphasis: "underDot", charBorder: "0.5pt solid #112233", runShading: "#ddeeff", kerning: 12, snapToGrid: false, openTypeLigatures: "standardContextual", openTypeNumSpacing: "tabular", openTypeNumForm: "oldStyle", openTypeStylisticSet: "1,20", openTypeContextualAlternates: true, csFontSize: 14.5, csBold: true, csItalic: true, langVal: "en-US", langEastAsia: "zh-CN", langBidi: "ar-SA" });
        await session.formatParagraphMark("p1", { bold: true, fontSize: 20 });
        await session.setParagraphTabStops("p0", { defaultInterval: 48, stops: [{ position: 72, alignment: "decimal", leader: "dot" }] });
        await session.insertTab("p0", 6);
        const exported = await exportChunkedPackageToDocx(store), parts = unzipSync(exported.bytes), xml = strFromU8(parts["word/document.xml"]!);
        for (const token of ['w:dstrike', 'w:u', 'w:color="226699"', 'w:w w:val="120"', 'w:position w:val="-7"', 'w:vanish', 'w:em w:val="underDot"', 'w:bdr', 'w:shd', 'w:kern', 'w:snapToGrid w:val="0"', 'w14:ligatures', 'w14:numSpacing', 'w14:numForm', 'w14:styleSet', 'w14:cntxtAlts', 'w:szCs', 'w:bCs', 'w:iCs', 'w:lang', 'w:tabs', 'w:tab'])
            expect(xml).toContain(token);
        expect(strFromU8(parts["word/styles.xml"]!)).toContain('w:eastAsia="Noto Serif CJK SC"');
        expect(xml).toMatch(/<w:pPr>[^]*?<w:rPr>[^]*?<w:sz w:val="40"/);
        expect(() => openDocument(importDocx(exported.bytes, { documentId: "daily-reopen" }), { kind: "document" })).not.toThrow();
        const reopenedStore = new InMemoryChunkStore({ formatVersion: 2, documentId: "full-marks-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
        await importDocxToChunkedPackage(exported.bytes, reopenedStore, { documentId: "full-marks-reopen" });
        const reopenedSession = createWordKernelSession({ store: reopenedStore, actorId: "read-marks", clientOptions: { inlineFallback: true } });
        await reopenedSession.open();
        try {
            const reopenedStyles = reopenedSession.getStyles(), normal = reopenedStyles.word.metadata.word!.styles.find(style => style.kind === "paragraph" && style.default)!;
            const resolver = new SourceStyleResolver([reopenedStyles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS), normalCss = resolver.classStyle(normal.runCssClass ?? normal.cssClass, resolver.classStyle(normal.cssClass)); expect(normalCss["--word-font-eastAsia"]).toBe('"Noto Serif CJK SC"');
            const nodes = reopenedSession.loadedChunkIds.flatMap(id => [...reopenedSession.getChunk(id)!.nodes.values()]), run = nodes.flatMap(node => node.runs ?? []).find(run => run.text.includes("Native"))!;
            expect({ ...run.sourceMarks, ...run.marks }).toMatchObject({ ascii: '"Arial"', hAnsi: '"Times New Roman"', eastAsia: '"Noto Sans CJK SC"', cs: '"Courier New"', csFontSize: "14.5pt", strike: false, dstrike: true, underlineStyle: "dottedHeavy", underlineColor: "#226699", charScale: 120, charPosition: -7, vanish: true, emphasis: "underDot", snapToGrid: false, openTypeLigatures: "standardContextual", openTypeNumSpacing: "tabular", openTypeNumForm: "oldStyle", openTypeStylisticSet: "1,20", openTypeContextualAlternates: true, csBold: true, csItalic: true, langVal: "en-US", langEastAsia: "zh-CN", langBidi: "ar-SA" });
            expect(reopenedSession.getStyles().word.metadata.word!.tabs.some(tab => tab.stops.some(stop => stop.position === 72 && stop.alignment === "decimal"))).toBe(true);
            expect(nodes.some(node => node.runs?.some(run => run.embed?.kind === "paragraph-mark"))).toBe(true);
            const second = strFromU8(unzipSync((await exportChunkedPackageToDocx(reopenedStore)).bytes)["word/document.xml"]!);
            for (const token of ['w:position w:val="-7"', 'w:w w:val="120"', 'w14:styleSet', 'w:lang', 'w:szCs', 'w:tabs'])
                expect(second).toContain(token);
        }
        finally {
            await reopenedSession.dispose();
        }
        for (const underlineStyle of wordUnderlineStyles) {
            await session.formatText("p0", 0, 6, { underline: underlineStyle !== "none", underlineStyle });
            const output = await exportChunkedPackageToDocx(store);
            expect(() => openDocument(importDocx(output.bytes, { documentId: "u-" + underlineStyle }), { kind: "document" })).not.toThrow();
        }
        await session.undo();
        await session.flush();
        const undone = await exportChunkedPackageToDocx(store);
        expect(() => openDocument(importDocx(undone.bytes, { documentId: "undo-reopen" }), { kind: "document" })).not.toThrow();
    }
    finally {
        await session.dispose();
    }
});
it("exports current modified styles, table conditions and CAS PNG bullets without a prior checkpoint", async () => { const { session, store } = await seed(); try {
    await session.defineWordStyle({ styleId: "NativeStyle", name: "日常样式", kind: "paragraph", basedOn: "Normal", font: { color: "#123456", "font-size": "16pt" }, paragraph: { "margin-left": "24pt" } });
    await session.applyStyle("p0", "NativeStyle");
    await session.defineWordStyle({ styleId: "NativeStyle", kind: "paragraph", font: { color: "#654321" } });
    const bytes = new Uint8Array(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=", "base64"));
    await session.defineWordNumbering({ numberingId: "png-list", preset: "disc" }, { bytes, mimeType: "image/png" }, ["p2"], 0);
    const output = await exportChunkedPackageToDocx(store), parts = unzipSync(output.bytes);
    expect(strFromU8(parts["word/styles.xml"]!)).toContain('w:color w:val="654321"');
    expect(strFromU8(parts["word/numbering.xml"]!)).toContain("numPicBullet");
    expect(Object.keys(parts).some(path => /^word\/media\//.test(path))).toBe(true);
    expect(session.getStyles().themeCss).not.toMatch(/url\s*\(/i);
    const reopened = new InMemoryChunkStore({ formatVersion: 2, documentId: "bullet-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(output.bytes, reopened, { documentId: "bullet-reopen" });
    const again = createWordKernelSession({ store: reopened, actorId: "native-check", clientOptions: { inlineFallback: true } });
    await again.open();
    try {
        expect(again.getStyles().word.metadata.word!.numbering.some(n => n.levels.some(level => level.pictureBulletAssetPath))).toBe(true);
    }
    finally {
        await again.dispose();
    }
    await session.undo();
    expect(session.getStyles().word.metadata.word!.numbering.some(n => n.numberingId === "png-list")).toBe(false);
    await session.redo();
    await expect(exportChunkedPackageToDocx(store)).resolves.toBeDefined();
}
finally {
    await session.dispose();
} });

it("exports negative paragraph indents and 1.15 line spacing with one-step undo and native reopen", async () => {
 const { session, store } = await seed(); try {
  await session.setParagraphProperties(["p0", "p2"], { align: "right", lineHeight: 1.15, properties: { "margin-left": "-24pt", "margin-right": "-12pt", "--word-line-rule": "auto" } });
  const output = await exportChunkedPackageToDocx(store), xml = strFromU8(unzipSync(output.bytes)["word/document.xml"]!); expect(xml).toContain('w:left="-480"'); expect(xml).toContain('w:right="-240"'); expect(xml).toContain('w:line="276"');
  const reopened = new InMemoryChunkStore({ formatVersion: 2, documentId: "indent-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage(output.bytes, reopened, { documentId: "indent-reopen" }); const next = createWordKernelSession({ store: reopened, actorId: "indent-read", clientOptions: { inlineFallback: true } }); await next.open(); await next.ensureChunksLoaded(next.getStyles().word.chunks.map(chunk => chunk.chunkId)); try { const paragraphs = next.loadedChunkIds.flatMap(id => [...next.getChunk(id)!.nodes.values()]).filter(node => node.text?.includes("Native") || node.text?.startsWith("list")); expect(paragraphs).toHaveLength(2); for (const node of paragraphs) { expect(node.attributes.style).toContain("margin-left:-24pt"); expect(node.attributes.style).toContain("line-height:1.15"); } } finally { await next.dispose(); }
  await session.undo(); expect(session.canUndo).toBe(false); await session.redo(); expect(strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!)).toContain('w:left="-480"');
 } finally { await session.dispose(); }
});

it("overrides a heading style's outline with body text and restores it with a single undo", async () => { const { session, store } = await seed(); try { await session.applyStyle("p0", "Heading1"); await session.setParagraphProperties("p0", { outlineLevel: null }); expect(session.readOutline().some(entry => entry.nodeId === "p0")).toBe(false); const xml = strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!); expect(xml).toContain('<w:outlineLvl w:val="9"/>'); const reopened = new InMemoryChunkStore({ formatVersion: 2, documentId: "body-outline", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage((await exportChunkedPackageToDocx(store)).bytes, reopened, { documentId: "body-outline" }); const next = createWordKernelSession({ store: reopened, actorId: "body-check", clientOptions: { inlineFallback: true } }); await next.open(); try { expect(next.readOutline()).toHaveLength(0); } finally { await next.dispose(); } await session.undo(); expect(session.readOutline().some(entry => entry.nodeId === "p0" && entry.level === 1)).toBe(true); } finally { await session.dispose(); } });

it("exports five-component table styles, flags and bands and reopens their native definitions",async()=>{const{session,store}=await seed();try{
 await session.defineWordStyle({styleId:"NativeFive",kind:"table",hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3,font:{color:"#112233"},paragraph:{"margin-top":"2pt"},table:{border:"1pt solid #000000"},cell:{padding:"4pt","background-color":"#ddeeff"},row:{"--word-row-repeat-header":"1","break-inside":"avoid"},conditions:[{region:"firstRow",paragraph:{"margin-bottom":"3pt"},font:{"font-weight":"bold"},table:{border:"2pt solid #000000"},cell:{"background-color":"#abcdef"},row:{"--word-row-repeat-header":"1"}}]});
 const bytes=(await exportChunkedPackageToDocx(store)).bytes,xml=strFromU8(unzipSync(bytes)["word/styles.xml"]!);for(const token of ["w:hidden","w:semiHidden","w:unhideWhenUsed","w:locked","w:tblStyleRowBandSize","w:tblStyleColBandSize","w:trPr","w:tcPr","w:tblStylePr"])expect(xml).toContain(token);
 const model=openDocument(importDocx(bytes,{documentId:"native-five-reopen"}),{kind:"document"}),style=model.snapshot().metadata.word!.styles.find(s=>s.styleId==="NativeFive")!;expect(style).toMatchObject({hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3});for(const role of ["p","r","table","cell","row"]as const)expect(style.conditions![0]!.components![role]).toBeTruthy();
 }finally{await session.dispose();}});

it.each([["jpg","image/jpeg"],["webp","image/webp"]])("exports and reopens %s picture numbering",async(extension,mimeType)=>{const{readOnlyFiles}=await import("../shared/read-only-fixtures.js"),{session,store}=await seed();try{await session.defineWordNumbering({numberingId:"NativePicture",levels:[{level:0,start:1,format:"bullet",text:"•",suffix:"tab",pictureBullet:true}]},{bytes:readOnlyFiles("fidelity").get("assets/sample."+extension)!,mimeType},["p2"]);const bytes=(await exportChunkedPackageToDocx(store)).bytes,model=openDocument(importDocx(bytes,{documentId:"picture-"+extension}),{kind:"document"});expect(model.snapshot().metadata.word!.numbering.some(n=>n.levels.some(l=>l.pictureBulletAssetPath?.endsWith("."+extension)))).toBe(true);}finally{await session.dispose();}});

it.each([false, true])("preserves unflushed picture bullet assets when editing levels and restarting (new picture: %s)", async newPicture => {
  const { session, store } = await seed();
  try {
    const png = new Uint8Array(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=", "base64"));
    await session.defineWordNumbering({ numberingId: "EditPictures", levels: [0, 1].map(level => ({ level, start: 1, format: "bullet" as const, text: "•", suffix: "tab" as const, pictureBullet: level === 0 })) }, new Map([[0, { bytes: png, mimeType: "image/png" }]]), ["p0"]);
    const first = session.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === "EditPictures")!, nextPng = (await import("../shared/read-only-fixtures.js")).readOnlyFiles("fidelity").get("assets/sample.png")!;
    await session.defineWordNumbering({ numberingId: first.numberingId, levels: first.levels.map(l => ({ level: l.level, start: l.start, format: l.format, text: l.text, suffix: l.suffix, indent: l.level === 1 ? 42 : 18, ...(l.pictureBulletAssetPath ? { pictureBulletAssetPath: l.pictureBulletAssetPath, pictureBulletWidthPt: 9, pictureBulletHeightPt: 9 } : {}), ...(l.level === 1 ? { pictureBullet: newPicture } : {}) })) }, newPicture ? new Map([[1, { bytes: nextPng, mimeType: "image/png" }]]) : undefined, ["p0"]);
    if (newPicture) { const levels = session.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === "EditPictures")!.levels; expect(levels[0]!.pictureBulletAssetPath).not.toBe(levels[1]!.pictureBulletAssetPath); }
    const verify = async () => {
      const output = await exportChunkedPackageToDocx(store), model = openDocument(importDocx(output.bytes, { documentId: "edited-pictures" }), { kind: "document" }), definitions = model.snapshot().metadata.word!.numbering;
      expect(definitions.some(n => n.levels[0]?.pictureBulletAssetPath && (!newPicture || n.levels[1]?.pictureBulletAssetPath))).toBe(true);
      expect(Object.keys(model.snapshot().manifest.assets).length).toBeGreaterThan(0);
      expect(strFromU8(unzipSync(output.bytes)["word/numbering.xml"]!)).toContain("numPicBullet");
    };
    await verify();
    await session.setListNumbering("p0", "EditPictures", 0, { restart: true }); await verify();
  } finally { await session.dispose(); }
});
