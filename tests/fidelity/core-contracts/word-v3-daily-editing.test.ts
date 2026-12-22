import { overlayWordDefinitions } from "../../../packages/core/src/word-v3/definition-overlay.js";
import { describe, expect, it, vi } from "vitest";
import { createWordKernelSession, encodeChunkSnapshot, decodeChunkSnapshot, InMemoryChunkStore, wordNodeHtml, wordMarkCssEntries, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "../../../packages/core/src/index.js";
import { createWordDocumentSource, openDocument, createWordChunkPlan, assembleWordPackage } from "../../../packages/core/src/internal.js";
import type { WordFormat } from "../../../packages/core/src/index.js";
const encode = (s: string) => new TextEncoder().encode(s), decode = (b: Uint8Array) => new TextDecoder().decode(b);
export async function dailyWord(html = '<p data-node-id="p0">ab𠀀 CD. next word</p><p data-node-id="p1">second</p><p data-node-id="p2">cold</p>') {
    const files = new Map(createWordDocumentSource({ documentId: "daily-word" }));
    files.set("content.html", encode(decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
    const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
    await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
    for (const snapshot of plan.snapshots)
        await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
    const session = createWordKernelSession({ store, actorId: "daily-word", clientOptions: { inlineFallback: true } });
    await session.open();
    return { session, store, plan };
}
export const advancedWordFormat: WordFormat = { dstrike: true, underline: true, underlineStyle: "dashDotDotHeavy", underlineColor: "#226699", verticalAlign: "super", fontVariant: "small-caps", letterSpacing: 1.5, charScale: 120, charPosition: -7, vanish: true, emphasis: "underDot", charBorder: "0.5pt solid #112233", runShading: "#ddeeff", kerning: 12, snapToGrid: false, openTypeLigatures: "standardContextual", openTypeNumSpacing: "tabular", openTypeNumForm: "oldStyle", openTypeStylisticSet: "1,20", openTypeContextualAlternates: true, csFontSize: 14.5, csBold: true, csItalic: true, langVal: "en-US", langEastAsia: "zh-CN", langBidi: "ar-SA" };
it("matches reprojected tab definitions in linear work and reuses unchanged snapshots", async () => {
    const {setWordStyles}=await import("../../../packages/core/src/word-v3/storage.js"),{session,plan}=await dailyWord();
    try {
        let reads=0;
        const tabs=Array.from({length:200},(_,i)=>({get paragraphNodeId(){reads++;return "p"+i;},defaultInterval:36,stops:[]}));
        const current=setWordStyles(plan.styles.tokens,plan.styles.themeCss,{...plan.styles.word,metadata:{...plan.styles.word.metadata,word:{...plan.styles.word.metadata.word!,tabs}}});
        const records=tabs.map((tab,index)=>({field:"tabs",index,value:{paragraphNodeId:tab.paragraphNodeId,defaultInterval:36,stops:[]}}));
        const view=session.getChunk("s0.c0")!;reads=0;
        expect(overlayWordDefinitions(plan.styles,current,[{...view,records}])).toBe(current);
        expect(reads).toBeLessThan(1000);
        reads=0;
        expect(overlayWordDefinitions(plan.styles,current,[{...view,records:records.map(record=>({...record,value:{...record.value}}))}])).toBe(current);
        expect(reads).toBe(0);
        records[100]!.value.defaultInterval=48;reads=0;
        const changed=overlayWordDefinitions(plan.styles,current,[{...view,records:records.map(record=>({...record,value:{...record.value}}))}]);
        expect(changed.word.metadata.word!.tabs[100]!.defaultInterval).toBe(48);
        expect(changed.word.metadata.word!.tabs[99]).toBe(tabs[99]);expect(reads).toBeLessThan(1000);
    } finally {await session.dispose();}
});
describe("Word v3 daily editing transactions", () => {
    it("projects all advanced marks identically, clears inherited flags, validates primitive values and undoes atomically", async () => { const { session } = await dailyWord(); try {
        await session.formatText("p0", 0, 2, advancedWordFormat);
        const node = session.getChunk("s0.c0")!.nodes.get("p0")!, run = node.runs![0]!, css = Object.fromEntries(wordMarkCssEntries(run.marks, run.sourceMarks, run.text, run.path)), html = wordNodeHtml(node);
        for (const [key, value] of Object.entries(css))
            expect(html).toContain(key + ":" + value.replace(/"/g, "&quot;"));
        expect(css["--word-run-native-w"]).toBe("120");
        expect(css["--word-run-native-position"]).toBe("-7");
        expect(css["--word-run-snap-to-grid"]).toBe("0");
        expect(css["text-decoration-line"]).toBe("underline line-through");
        expect(run.marks.strike).toBe(false);
        await session.undo();
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks.charScale).toBeUndefined();
        await session.redo();
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks.charScale).toBe(120);
        await session.formatText("p0", 0, 2, { underline: false });
        expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain("--word-underline-style:none");
        await session.clearFormatting([{ target: "p0", from: 0, to: 2 }]);
        const reset = wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!);
        expect(reset).toContain("--word-run-native-w:100");
        expect(reset).toContain("--word-run-native-vanish:0");
        expect(reset).toContain("--word-opentype-contextual-alternates:0");
        for (const format of [{ charScale: 601 }, { charPosition: 3171 }, { langVal: "en-US;display:none" }, { underlineStyle: "dashed" }, { color: "red;display:none" }, { csFontSize: 14.1 }, { vanish: { bad: true } }, { langVal: true }])
            await expect(session.formatText("p0", 0, 2, format as WordFormat)).rejects.toThrow();
    }
    finally {
        await session.dispose();
    } });
    it("batches multiple paragraphs, outline levels 0–8, tabs replacement and embeds with undo", async () => { const { session } = await dailyWord(); try {
        await session.setParagraphProperties(["p0", "p1"], { outlineLevel: 8, align: "distributed", properties: { "margin-left": "24pt", "--word-kinsoku": "1", "break-after": "avoid" } });
        expect(session.readOutline().filter(n => n.level === 9)).toHaveLength(2);
        await session.undo();
        expect(session.readOutline()).toHaveLength(0);
        await session.setParagraphTabStops(["p0", "p1"], { defaultInterval: 36, stops: [{ position: 72, alignment: "decimal", leader: "dot" }] });
        await session.setParagraphTabStops(["p0", "p1"], { defaultInterval: 48, stops: [{ position: 96, alignment: "right", leader: "underscore" }] });
        expect(session.getStyles().word.metadata.word!.tabs).toHaveLength(2);
        expect(session.getStyles().word.metadata.word!.tabs[0]!.defaultInterval).toBe(48);
        await session.undo();
        expect(session.getStyles().word.metadata.word!.tabs[0]!.defaultInterval).toBe(36);
        await session.insertTab("p0", 2);
        expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain('data-word-tab="true"');
        await session.undo();
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ab𠀀 CD. next word");
    }
    finally {
        await session.dispose();
    } });
    it("creates paragraph marks for empty, split and existing paragraphs using reversible embed updates", async () => { const { session } = await dailyWord('<p data-node-id="p0"></p><p data-node-id="p1">abcd</p>'); try {
        await session.formatParagraphMark("p0", { bold: true, fontSize: 20 });
        const first = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(first.runs![0]!.embed?.source.attributes.style).toContain("font-size:20pt");
        await session.undo();
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("");
        const split = await session.splitParagraph("p1", 2);
        await session.formatParagraphMark(["p1", split], { italic: true });
        expect([...session.getChunk("s0.c1")!.nodes.values()].filter(n => n.runs?.some(r => r.embed?.kind === "paragraph-mark"))).toHaveLength(2);
        await session.undo();
        expect([...session.getChunk("s0.c1")!.nodes.values()].filter(n => n.runs?.some(r => r.embed?.kind === "paragraph-mark"))).toHaveLength(0);
    }
    finally {
        await session.dispose();
    } });
    it.each(["sentence", "lower", "upper", "title", "toggle"] as const)("changes %s case preserving supplementary letters, marks and undo", async (mode) => { const { session } = await dailyWord(); try {
        await session.formatText("p0", 0, 2, { bold: true });
        const before = session.getChunk("s0.c0")!.nodes.get("p0")!.text!;
        await session.changeCase([{ target: "p0", from: 0, to: before.length }], mode);
        const node = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(node.text).toBe({sentence:"Ab𠀀 cd. Next word",lower:"ab𠀀 cd. next word",upper:"AB𠀀 CD. NEXT WORD",title:"Ab𠀀 Cd. Next Word",toggle:"AB𠀀 cd. NEXT WORD"}[mode]);
        expect(node.runs?.find(r => r.from === 0)?.marks.bold).toBe(true);
        await session.undo();
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before);
        await expect(session.changeCase([{ target: "p0", from: 3, to: 4 }], mode)).rejects.toThrow(/surrogate/);
    }
    finally {
        await session.dispose();
    } });
    it("updates definitions without duplicate CSS and deletes references across cold chunks in one undo step", async () => { const { session, store } = await dailyWord(); try {
        await session.defineWordStyle({ styleId: "Daily", kind: "paragraph", basedOn: "Normal", font: { "font-weight": "bold" }, paragraph: { "margin-left": "18pt" } });
        await session.applyStyle(["p0", "p2"], "Daily");
        await session.flush();
        await session.dispose();
        const reopened = createWordKernelSession({ store, actorId: "reopened", clientOptions: { inlineFallback: true } });
        await reopened.open();
        try {
            expect(reopened.getChunk("s0.c2")).toBeUndefined();
            const oldTheme = reopened.getStyles().themeCss;
            await reopened.defineWordStyle({ styleId: "Daily", kind: "paragraph", font: { color: "#123456" } });
            const changed = reopened.getStyles().themeCss;
            expect(changed).not.toBe(oldTheme);
            await reopened.undo();
            expect(reopened.getStyles().themeCss).toBe(oldTheme);
            await reopened.redo();
            expect(reopened.getStyles().themeCss).toBe(changed);
            await reopened.deleteWordStyle("Daily", "Normal");
            expect(reopened.getChunk("s0.c2")!.nodes.get("p2")!.attributes["data-word-style"]).toBe("Normal");
            expect(reopened.getStyles().word.metadata.word!.styles.some(s => s.styleId === "Daily")).toBe(false);
            await reopened.undo();
            expect(reopened.getChunk("s0.c2")!.nodes.get("p2")!.attributes["data-word-style"]).toBe("Daily");
            expect(reopened.getStyles().themeCss).toBe(changed);
            await reopened.flush();
            const files = assembleWordPackage("daily-word", reopened.getStyles(), reopened.loadedChunkIds.map(id => reopened.getChunk(id)!), new Map());
            expect(() => openDocument(files, { kind: "document" })).not.toThrow();
        }
        finally {
            await reopened.dispose();
        }
    }
    finally {
        await session.dispose();
    } });
    it("applies character and table styles and supports all thirteen conditional regions and inheritance reset", async () => { const { session } = await dailyWord('<p data-node-id="p0">abcd</p><table data-node-id="t"><tbody data-node-id="tb"><tr data-node-id="r"><td data-node-id="c"><p data-node-id="p1">cell</p></td></tr></tbody></table>'); try {
        await session.applyStyle("p0", "Strong", { ranges: [{ target: "p0", from: 1, to: 3 }] });
        expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain('data-word-style="Strong"');
        const regions = ["wholeTable", "firstRow", "lastRow", "firstCol", "lastCol", "band1Vert", "band2Vert", "band1Horz", "band2Horz", "neCell", "nwCell", "seCell", "swCell"] as const;
        await session.defineWordStyle({ styleId: "TableDaily", kind: "table", table: { border: "1pt solid #123456" }, conditions: regions.map(region => ({ region, properties: { "background-color": "#eeeeee" } })) });
        await session.applyStyle("p1", "TableDaily");
        expect(session.getChunk("s0.c1")!.nodes.get("t")!.attributes["data-word-style"]).toBe("TableDaily");
        expect(session.getStyles().word.metadata.word!.styles.find(s => s.styleId === "TableDaily")!.conditions).toHaveLength(13);
        await session.defineWordStyle({ styleId: "TableDaily", kind: "table", resetTable: true, conditions: [{ region: "firstRow", clear: true }] });
        expect(session.getStyles().word.metadata.word!.styles.find(s => s.styleId === "TableDaily")!.conditions).toHaveLength(12);
    }
    finally {
        await session.dispose();
    } });
    it("keeps nine-level numbering counters consistent across cold chunks, restart and undo", async () => { const { session, store } = await dailyWord(); try {
        await session.defineWordNumbering({ numberingId: "list", preset: "lowerLetter" });
        await session.setListNumbering(["p0", "p1", "p2"], "list", 0);
        await session.flush();
        await session.dispose();
        const read = vi.spyOn(store, "readChunk"), s = createWordKernelSession({ store, actorId: "number-reopen", clientOptions: { inlineFallback: true } });
        await s.open();
        try {
            read.mockClear();
            await s.setListNumbering("p0", null);
            expect(s.getStyles().word.chunks[2]!.numberingStart.list?.[0]).toBe(1);
            expect(read).not.toHaveBeenCalled();
            expect(s.getChunk("s0.c1")).toBeUndefined();
            await s.undo();
            expect(s.getStyles().word.chunks[2]!.numberingStart.list?.[0]).toBe(2);
        }
        finally {
            await s.dispose();
        }
    }
    finally {
        await session.dispose();
    } });
});
it("clears a complete paragraph's direct character and paragraph overrides against the real default", async () => { const { session } = await dailyWord('<p data-node-id="p0" style="font-size:20pt;color:red;margin-left:24pt">abcd</p>'); try {
    await session.clearFormatting([{ target: "p0", from: 0, to: 4 }], { resetParagraph: true });
    const node = session.getChunk("s0.c0")!.nodes.get("p0")!;
    expect(node.properties["css:margin-left"]).toBeUndefined();
    expect(node.runs![0]!.marks.fontSize).not.toBe("20pt");
    expect(node.runs![0]!.marks.color).not.toBe("red");
    await session.undo();
    expect(session.getChunk("s0.c0")!.nodes.get("p0")!.properties["css:margin-left"]).toBe("24pt");
}
finally {
    await session.dispose();
} });
it("rejects malformed native numeric marks as an atomic batch and keeps valid px values in point range", async () => { const { session } = await dailyWord(); try {
    const before = session.getChunk("s0.c0");
    for (const format of [{ csFontSize: "12garbage" }, { kerning: "12garbage" }, { fontSize: "1px" }, { fontSize: "4000px" }, { runShading: "banana" }, { charBorder: "banana" }, { ascii: "12px" }])
        await expect(session.formatTextRanges([{ target: "p0", from: 0, to: 2 }, { target: "p1", from: 0, to: 1 }], format)).rejects.toThrow();
    expect(session.getChunk("s0.c0")).toBe(before);
    expect(session.canUndo).toBe(false);
    await session.formatText("p0", 0, 2, { fontSize: "16px", csFontSize: "16px" });
    expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks.fontSize).toBe("16px");
}
finally {
    await session.dispose();
} });
it("keeps baseline plus definition overlays stable regardless of cold legacy record load order",async()=>{const{session,store,plan}=await dailyWord();try{await session.defineWordStyle({styleId:"Versioned",kind:"paragraph",font:{color:"#123456"}});const initial=session.getStyles(),cold=plan.styles.word.chunks[2]!,record={field:"styleDefinitions",index:1000001,value:{style:initial.word.metadata.word!.styles.find(style=>style.styleId==="Versioned")!,css:initial.themeCss.split("\n/*doffi-word-overlay*/\n")[1]??""}};const snapshot=plan.snapshots.find(snapshot=>snapshot.chunkId===cold.chunkId)!;const operations=[...snapshot.operations],actor=snapshot.stateCheckpoint!.actors[0]!;operations.push({chunkId:cold.chunkId,branchId:"main",actorKind:"system",opId:{actor,seq:snapshot.versionVector[actor]!+1},clock:snapshot.stateCheckpoint!.clock!+1,payload:{kind:"map-set",nodeId:cold.rootNodeId,key:"record:styleDefinitions:Versioned",value:record as any}});await store.commitChunkSnapshot(cold.chunkId,encodeChunkSnapshot({...snapshot,operations}),0);await session.defineWordStyle({styleId:"Versioned",kind:"paragraph",font:{color:"#654321"}});const before=session.getStyles().themeCss;await session.ensureChunksLoaded([cold.chunkId]);expect(session.getStyles().themeCss).toBe(before);expect(new SourceStyleResolver([session.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS).classStyle("word-v3-style-Versioned").color).toBe("#654321");}finally{await session.dispose();}});

it("retains a created derived style's own formatting when deleting its base style", async () => { const { session } = await dailyWord(); try { await session.defineWordStyle({ styleId: "BaseDelete", kind: "paragraph", font: { color: "#123456" } }); await session.defineWordStyle({ styleId: "DerivedDelete", kind: "paragraph", basedOn: "BaseDelete", font: { "font-style": "italic", color: "#654321" } }); const before = session.getStyles().themeCss; await session.deleteWordStyle("BaseDelete", "Normal"); const styles = session.getStyles(), derived = styles.word.metadata.word!.styles.find(style => style.styleId === "DerivedDelete")!; expect(derived.basedOn).toBe("Normal"); expect(new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS).classStyle(derived.cssClass)).toMatchObject({ "font-style": "italic", color: "#654321" }); await session.undo(); expect(session.getStyles().themeCss).toBe(before); } finally { await session.dispose(); } });


it("reenables underline after explicit none and clear without replacing double underline on adjacent runs", async () => {
    const { session } = await dailyWord('<p data-node-id="p0">abcd</p>');
    try {
        await session.formatText("p0", 0, 2, { underlineStyle: "double" });
        await session.formatText("p0", 2, 4, { underlineStyle: "none" });
        await session.formatText("p0", 0, 4, { underline: true });
        let node = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(node.runs!.map(run => [run.text, run.marks.underline, run.marks.underlineStyle])).toEqual([["ab", true, "double"], ["cd", true, "single"]]);
        await session.clearFormatting([{ target: "p0", from: 0, to: 4 }]);
        await session.formatText("p0", 0, 4, { underline: true });
        node = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(node.runs!.every(run => run.marks.underline === true && run.marks.underlineStyle === "single")).toBe(true);
        await session.formatText("p0", 0, 4, { underline: false });
        await session.insertText("p0", 2, "X", { format: { underline: true } });
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.find(run => run.text === "X")!.marks).toMatchObject({ underline: true, underlineStyle: "single" });
        await session.applyFormatSnapshot([{ target: "p0", from: 0, to: 1 }], [], { format: { underline: true }, paragraph: {} });
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs![0]!.marks).toMatchObject({ underline: true, underlineStyle: "single" });
        expect(Object.fromEntries(wordMarkCssEntries({ underline: true }, { underline: false, underlineStyle: "none" }))).toMatchObject({ "--word-underline-style": "single", "text-decoration-style": "solid", "text-decoration-line": "underline" });
    } finally { await session.dispose(); }
});

it("preserves persisted custom styles across cold c20 tabs/numbering edits and later definition loading, editing and deletion", async () => {
    const { session, store } = await dailyWord(Array.from({ length: 22 }, (_, i) => `<p data-node-id="p${i}">paragraph ${i}</p>`).join(""));
    await session.defineWordStyle({ styleId: "ColdStyle", kind: "paragraph", basedOn: "Normal", font: { color: "#123456" }, paragraph: { "margin-left": "17pt" } });
    await session.flush(); await session.dispose();
    const read = vi.spyOn(store, "readChunk");
    const cold = createWordKernelSession({ store, actorId: "cold-overlay", clientOptions: { inlineFallback: true } });
    await cold.open({ initialChunkIds: ["s0.c20"] });
    try {
        const color = (): string | undefined => new SourceStyleResolver([cold.getStyles().themeCss], DEFAULT_DOCUMENT_READ_LIMITS).classStyle("word-v3-style-ColdStyle").color;
        expect(color()).toBe("#123456");
        await cold.setParagraphTabStops({ chunkId: "s0.c20", nodeId: "p20" }, { defaultInterval: 48, stops: [{ position: 96, alignment: "right", leader: "dot" }] });
        await cold.setListNumbering({ chunkId: "s0.c20", nodeId: "p20" }, "doffi-circle");
        const counters = cold.getStyles().word.chunks[21]!.numberingStart["doffi-circle"];
        expect(counters?.[0]).toBe(1);
        expect(color()).toBe("#123456");
        expect(read.mock.calls.map(call => call[0])).toEqual(["s0.c20"]);
        await cold.flush();
        const reopened = createWordKernelSession({ store, actorId: "cold-reopen", clientOptions: { inlineFallback: true } }); await reopened.open({ initialChunkIds: ["s0.c20"] });
        expect(new SourceStyleResolver([reopened.getStyles().themeCss], DEFAULT_DOCUMENT_READ_LIMITS).classStyle("word-v3-style-ColdStyle").color).toBe("#123456"); await reopened.dispose();
        await cold.ensureChunksLoaded(["s0.c0"]);
        expect(color()).toBe("#123456");
        await cold.defineWordStyle({ styleId: "ColdStyle", kind: "paragraph", font: { color: "#654321" } });
        expect(color()).toBe("#654321");
        const theme = cold.getStyles().themeCss; await cold.flush(); await cold.flush(); expect(cold.getStyles().themeCss).toBe(theme);
        expect(theme.match(/\/\*doffi-word-overlay:styles\*\//g)).toHaveLength(1);
        expect(theme.match(/\/\*doffi-word-overlay:numbering:doffi-circle\*\//g)).toHaveLength(1);
        await cold.deleteWordStyle("ColdStyle", "Normal"); await cold.flush();
        expect(cold.getStyles().themeCss).not.toContain("word-v3-style-ColdStyle");
    } finally { read.mockRestore(); await cold.dispose(); }
});

it("merges memoized definition fields into current indices and authorized non-overlay assets", async () => {
    const { session, plan } = await dailyWord();
    try {
        await session.defineWordStyle({ styleId: "Memo", kind: "paragraph", font: { color: "#123456" } });
        const views = session.loadedChunkIds.map(id => session.getChunk(id)!);
        const initial = overlayWordDefinitions(plan.styles, session.getStyles(), views);
        const chunks = initial.word.chunks.map((chunk, i) => i ? chunk : { ...chunk, numberingStart: { saved: [9] } }), bookmarkTargets = { added: { chunkId: "s0.c0", startNodeId: "p0", blockNodeId: "p0" } }, resource = { path: "assets/other.png", sha256: "a".repeat(64), mimeType: "image/png", byteLength: 1 };
        const current = { ...initial, word: { ...initial.word, chunks, bookmarkTargets, assets: { ...initial.word.assets, [resource.path]: resource } } };
        expect(overlayWordDefinitions(plan.styles, current, views)).toBe(current);
        expect(current.word.chunks).toBe(chunks); expect(current.word.bookmarkTargets).toBe(bookmarkTargets); expect(current.word.assets[resource.path]).toBe(resource);
    } finally { await session.dispose(); }
});

it.each(["insert", "delete", "replace", "ranges"])("protects trailing paragraph-mark identities during %s text commands", async mode => {
    const { session } = await dailyWord('<p data-node-id="p0">abc</p>');
    try {
        await session.formatParagraphMark("p0", { bold: true });
        const before = session.getChunk("s0.c0")!.nodes.get("p0")!, id = before.runs!.find(run => run.embed?.kind === "paragraph-mark")!.embed!.itemId;
        if (mode === "insert") await session.insertText("p0", before.text!.length, "X");
        else if (mode === "delete") await session.deleteText("p0", 0, before.text!.length);
        else if (mode === "replace") await session.replaceText("p0", 0, before.text!.length, "X");
        else await session.replaceTextRanges([{ target: "p0", from: 0, to: before.text!.length, text: "X" }]);
        const node = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(node.runs!.filter(run => run.embed?.kind === "paragraph-mark")).toHaveLength(1);
        expect(node.runs!.at(-1)!.embed!.itemId).toEqual(id);
        expect(node.text).toBe(mode === "delete" ? "\ufffc" : mode === "insert" ? "abcX\ufffc" : "X\ufffc");
        await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before.text);
    } finally { await session.dispose(); }
});

it.each([1, 2])("does not introduce an interior paragraph-mark when pasting %i paragraphs", async count => {
    const { session } = await dailyWord('<p data-node-id="p0">abcd</p>');
    try {
        await session.formatParagraphMark("p0", { italic: true });
        await session.pasteContent({ anchor: { chunkId: "s0.c0", nodeId: "p0", offset: 2 }, focus: { chunkId: "s0.c0", nodeId: "p0", offset: 2 } }, { version: 1, blocks: Array.from({ length: count }, () => ({ kind: "paragraph" as const, runs: [{ text: "X" }], paragraphMark: { "font-weight": "bold" } })) });
        const paragraphs = [...session.getChunk("s0.c0")!.nodes.values()].filter(node => node.text !== undefined);
        expect(paragraphs).toHaveLength(count);
        for (const node of paragraphs) for (const run of node.runs ?? []) if (run.embed?.kind === "paragraph-mark") expect(run.to).toBe(node.text!.length);
        expect(paragraphs.map(node => node.text)).toContain(count === 1 ? "abXcd\ufffc" : "Xcd\ufffc");
    } finally { await session.dispose(); }
});

it("removes heading tag/outline on style replacement and batches contiguous case changes", async () => {
    const { session } = await dailyWord('<p data-node-id="p0">' + "abcdef".repeat(80) + '</p>');
    try {
        await session.defineWordStyle({ styleId: "CustomHeading", kind: "paragraph", basedOn: "Normal", outlineLevel: 2 }); await session.applyStyle("p0", "CustomHeading");
        await session.deleteWordStyle("CustomHeading", "Normal");
        const paragraph = session.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(paragraph.tagName).toBe("p"); expect(paragraph.attributes["data-word-outline-level"]).toBeUndefined(); expect(session.readOutline()).toHaveLength(0);
        const apply = vi.spyOn((session as any).client, "applyLocalOps");
        await session.changeCase([{ target: "p0", from: 0, to: 480 }], "upper");
        const operations = apply.mock.calls.flatMap(call => call[0] as any[]);
        expect(operations.filter(op => op.payload.kind === "text-insert" || op.payload.kind === "text-delete")).toHaveLength(2);
        expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ABCDEF".repeat(80));
        await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("abcdef".repeat(80));
    } finally { await session.dispose(); }
});


it("clears persisted style components across sessions without baseline CSS leaking back", async () => {
  const {session,store}=await dailyWord();
  await session.defineWordStyle({styleId:"ResetPersisted",kind:"paragraph",font:{color:"#123456","word-spacing":"2pt"},paragraph:{"margin-left":"31pt","background-color":"#ddeeff"}});
  await session.flush();await session.dispose();
  const next=createWordKernelSession({store,actorId:"reset-persisted",clientOptions:{inlineFallback:true}});await next.open();
  try {
    await next.defineWordStyle({styleId:"ResetPersisted",kind:"paragraph",resetFont:true,resetParagraph:true});
    const style=next.getStyles().word.metadata.word!.styles.find(s=>s.styleId==="ResetPersisted")!,resolver=new SourceStyleResolver([next.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS);
    expect(resolver.specifiedClass(style.components!.r!).color).toBeUndefined();expect(resolver.specifiedClass(style.components!.p!)["margin-left"]).toBeUndefined();
    expect(next.getStyles().themeCss).not.toContain("#123456");expect(next.getStyles().themeCss.match(/\/\*doffi-word-overlay:styles\*\//g)).toHaveLength(1);
    await next.deleteWordStyle("ResetPersisted","Normal");expect(next.getStyles().themeCss).not.toContain("word-v3-style-ResetPersisted");
  } finally {await next.dispose();}
});

it("keeps native style flags, band sizes and all five conditional components", async()=>{
 const {session}=await dailyWord();try{
 await session.defineWordStyle({styleId:"FiveParts",kind:"table",hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3,cell:{padding:"4pt","background-color":"#abcdef"},row:{"break-inside":"avoid","--word-row-repeat-header":"1"},conditions:[{region:"firstRow",paragraph:{"margin-top":"2pt"},font:{color:"#123456"},table:{border:"1pt solid #000000"},cell:{padding:"6pt"},row:{"--word-table-row-height":"20pt"}}]});
 const style=session.getStyles().word.metadata.word!.styles.find(s=>s.styleId==="FiveParts")!,resolver=new SourceStyleResolver([session.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS);
 expect(style).toMatchObject({hidden:true,semiHidden:true,unhideWhenUsed:true,locked:true,rowBandSize:2,columnBandSize:3});
 for(const role of ["p","r","table","cell","row"]as const)expect(style.conditions![0]!.components![role]).toBeTruthy();
 expect(resolver.specifiedClass(style.components!.cell!)["padding-left"]).toBe("4pt");expect(resolver.specifiedClass(style.conditions![0]!.components!.row!)["--word-table-row-height"]).toBe("20pt");
 await session.defineWordStyle({styleId:"FiveParts",kind:"table",resetTable:true,conditions:[{region:"firstRow",clear:true}]});expect(session.getStyles().themeCss).not.toContain("word-v3-style-FiveParts-firstRow");
 }finally{await session.dispose();}
});

it("cycles multilevel bullets, builds hierarchical numbering and keeps pictures on explicitly chosen levels",async()=>{
 const {compileWordNumbering}=await import("../../../packages/core/src/word-v3/daily-format.js");
 expect(compileWordNumbering({numberingId:"cycle",preset:"circle"}).levels.slice(0,4).map(l=>l.text)).toEqual(["◦","▪","•","◦"]);
 expect(compileWordNumbering({numberingId:"hierarchy",preset:"decimal"}).levels[2]!.text).toBe("%1.%2.%3.");
 const levels=[0,1,2].map(level=>({level,start:1,format:"bullet" as const,text:"•",suffix:"tab" as const,pictureBullet:level!==1}));
 const value=compileWordNumbering({numberingId:"pictures",levels},undefined,new Map([[0,{path:"assets/a.png",width:9,height:9}],[2,{path:"assets/b.png",width:9,height:9}]]));
 expect(value.levels.map(l=>l.pictureBulletAssetPath)).toEqual(["assets/a.png",undefined,"assets/b.png"]);
 const cleared=compileWordNumbering({numberingId:"cleared",levels:value.levels.map(l=>({level:l.level,start:l.start,format:l.format,text:l.text,suffix:l.suffix,pictureBullet:false,...(l.pictureBulletAssetPath?{pictureBulletAssetPath:l.pictureBulletAssetPath,pictureBulletWidthPt:9,pictureBulletHeightPt:9}:{})}))});expect(cleared.levels.every(l=>!l.pictureBulletAssetPath)).toBe(true);
});

it("rebinds restarted numbering CSS and applies following cold paragraphs once while preserving levels",async()=>{
 const {session}=await dailyWord();try{
 await session.defineWordNumbering({numberingId:"Original",levels:[0,1,2].map(level=>({level,start:1,format:"decimal"as const,text:`%${level+1}.`,suffix:"tab"as const,indent:42+level*18,hanging:9,font:"Arial"}))});
 for(const [i,id]of ["p0","p1","p2"].entries())await session.setListNumbering(id,"Original",i);
 await session.setListNumbering("p0","Original",0,{restart:true,includeFollowingGroup:true});
 const nodes=["p0","p1","p2"].map((id,i)=>session.getChunk("s0.c"+i)!.nodes.get(id)!),id=nodes[0]!.attributes["data-word-numbering"]!;
 expect(nodes.map(n=>n.attributes["data-word-numbering"])).toEqual([id,id,id]);expect(nodes.map(n=>n.attributes["data-word-level"])).toEqual(["0","1","2"]);
 const definition=session.getStyles().word.metadata.word!.numbering.find(n=>n.numberingId===id)!,resolver=new SourceStyleResolver([session.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS);expect(resolver.classStyle(definition.levels[1]!.cssClass)).toMatchObject({"margin-left":"60pt","text-indent":"-9pt","font-family":'"Arial"'});
 await session.undo();expect(session.getChunk("s0.c2")!.nodes.get("p2")!.attributes["data-word-numbering"]).toBe("Original");
 }finally{await session.dispose();}
});

it("changes the Unicode word at a collapsed caret and undoes the whole word",async()=>{const{session}=await dailyWord();try{await session.changeCase([{target:"p0",from:14,to:14}],"upper");expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ab𠀀 CD. next WORD");await session.undo();expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ab𠀀 CD. next word");}finally{await session.dispose();}});

it.each([["jpg","image/jpeg"],["webp","image/webp"]])("accepts authorized %s picture bullets at multiple levels",async(extension,mimeType)=>{const{readOnlyFiles}=await import("../shared/read-only-fixtures.js"),{session}=await dailyWord();try{const bytes=readOnlyFiles("fidelity").get("assets/sample."+extension)!;await session.defineWordNumbering({numberingId:"MultiImage",levels:[0,1,2].map(level=>({level,start:1,format:"bullet"as const,text:"•",suffix:"tab"as const,pictureBullet:level!==1}))},new Map([[0,{bytes,mimeType}],[2,{bytes,mimeType}]]));const levels=session.getStyles().word.metadata.word!.numbering.find(n=>n.numberingId==="MultiImage")!.levels;expect(levels[0]!.pictureBulletAssetPath).toMatch(new RegExp("\\."+extension+"$"));expect(levels[1]!.pictureBulletAssetPath).toBeUndefined();expect(levels[2]!.pictureBulletWidthPt).toBe(9);}finally{await session.dispose();}});

it("strips imported baseline classes before resetting or deleting their definitions",async()=>{const {compileWordStyle}=await import("../../../packages/core/src/word-v3/daily-format.js"),{setWordStyles}=await import("../../../packages/core/src/word-v3/storage.js"),{session,plan}=await dailyWord();try{const imported={styleId:"ImportedReset",kind:"paragraph" as const,cssClass:"imported-reset",runCssClass:"imported-reset-r",components:{p:"imported-reset-p",r:"imported-reset-r"}},base=setWordStyles(plan.styles.tokens,plan.styles.themeCss+"\n.imported-reset{margin-left:47pt;color:#ab1234}.imported-reset-p{margin-left:47pt}.imported-reset-r{color:#ab1234}",{...plan.styles.word,metadata:{...plan.styles.word.metadata,word:{...plan.styles.word.metadata.word!,styles:[...plan.styles.word.metadata.word!.styles,imported]}}});const definition=compileWordStyle(base,{styleId:"ImportedReset",kind:"paragraph",resetFont:true,resetParagraph:true}),view=session.getChunk("s0.c0")!,views=[{...view,records:[{field:"styleDefinitions",index:0,value:definition as any}]}],current=overlayWordDefinitions(base,base,views);expect(current.themeCss).not.toContain("#ab1234");expect(current.themeCss).not.toContain("47pt");expect(overlayWordDefinitions(base,current,views)).toBe(current);const removed=overlayWordDefinitions(base,current,[{...view,records:[{field:"styleDefinitions",index:1,value:{styleId:"ImportedReset",deleted:true}}]}]);expect(removed.themeCss).not.toContain("imported-reset");}finally{await session.dispose();}});

it("preserves cross-document numbering CSS when clipboard identifiers collide",async()=>{const{session:source}=await dailyWord(),{session:target}=await dailyWord();try{await source.defineWordNumbering({numberingId:"SharedList",levels:[{level:0,start:1,format:"decimal",text:"%1.",suffix:"tab",font:"Arial",indent:42,hanging:9}]});await target.defineWordNumbering({numberingId:"SharedList",preset:"circle"});const definition=source.getStyles().word.metadata.word!.numbering.find(n=>n.numberingId==="SharedList")!,point={chunkId:"s0.c0",nodeId:"p0",offset:0};await target.pasteContent({anchor:point,focus:point},{version:2,blocks:[{kind:"paragraph",numberingId:"SharedList",level:0,runs:[{text:"copied"}]}],numbering:[{...definition,css:source.getStyles().themeCss} as any]});const imported=target.getStyles().word.metadata.word!.numbering.find(n=>n.numberingId!=="SharedList")!,resolver=new SourceStyleResolver([target.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS);expect(resolver.classStyle(imported.levels[0]!.cssClass)).toMatchObject({"margin-left":"42pt","text-indent":"-9pt","font-family":'"Arial"'});}finally{await source.dispose();await target.dispose();}});


it("loads a following list group lazily across cold chunks and undoes it in one step",async()=>{const{session,store}=await dailyWord();await session.defineWordNumbering({numberingId:"ColdGroup",preset:"decimal"});for(const[i,id]of ["p0","p1","p2"].entries())await session.setListNumbering(id,"ColdGroup",i);await session.flush();await session.dispose();const next=createWordKernelSession({store,actorId:"cold-group",clientOptions:{inlineFallback:true}});await next.open();try{expect(next.getChunk("s0.c2")).toBeUndefined();await next.setListNumbering("p0","ColdGroup",0,{restart:true,includeFollowingGroup:true});const nodes=["p0","p1","p2"].map((id,i)=>next.getChunk("s0.c"+i)!.nodes.get(id)!);expect(new Set(nodes.map(n=>n.attributes["data-word-numbering"])).size).toBe(1);expect(nodes.map(n=>n.attributes["data-word-level"])).toEqual(["0","1","2"]);await next.undo();expect(next.canUndo).toBe(false);expect(next.getChunk("s0.c2")!.nodes.get("p2")!.attributes["data-word-numbering"]).toBe("ColdGroup");}finally{await next.dispose();}});

it.each(["define", "apply"] as const)("%s changes selected list levels while preserving implicit following levels and unordered targets", async method => {
  const seeded = await dailyWord();
  await seeded.session.defineWordNumbering({ numberingId: "Group", preset: "decimal" });
  for (const [i, id] of ["p0", "p1", "p2"].entries()) await seeded.session.setListNumbering(id, "Group", i === 1 ? 1 : 0);
  await seeded.session.flush(); await seeded.session.dispose();
  const chunk = await seeded.store.readChunk("s0.c2"), snapshot = decodeChunkSnapshot(chunk.snapshot!);
  // Model an existing persisted implicit-zero paragraph without changing production APIs.
  await seeded.store.commitChunkSnapshot("s0.c2", encodeChunkSnapshot({ ...snapshot, operations: snapshot.operations.filter(op => !(op.payload.kind === "map-set" && op.payload.key === "attr:data-word-level")) }), Math.max(...snapshot.operations.map(op => op.clock)));
  const session = createWordKernelSession({ store: seeded.store, actorId: "implicit-list", clientOptions: { inlineFallback: true } }); await session.open();
  try {
    await session.ensureChunksLoaded(["s0.c0", "s0.c1", "s0.c2"]);
    const nodes = () => ["p0", "p1", "p2"].map((id, i) => session.getChunk("s0.c" + i)!.nodes.get(id)!);
    const before = nodes().map(node => ({ ...node.attributes }));
    expect(before[2]!["data-word-level"]).toBeUndefined();
    const apply = (targets: string[]) => method === "define" ? session.defineWordNumbering({ numberingId: "Group", preset: "decimal" }, undefined, targets, 2, { includeFollowingGroup: true }) : session.setListNumbering(targets, "Group", 2, { includeFollowingGroup: true });
    await apply(["p0"]); expect(nodes().map(n => n.attributes["data-word-level"])).toEqual(["2", "1", "0"]);
    await session.undo(); expect(nodes().map(n => n.attributes)).toEqual(before);
    await apply(["p2", "p0"]); expect(nodes().map(n => n.attributes["data-word-level"])).toEqual(["2", "1", "2"]);
    await session.undo(); expect(nodes().map(n => n.attributes)).toEqual(before);
    await session.setListNumbering("p0", null, 2, { includeFollowingGroup: true });
    expect(nodes().every(n => n.attributes["data-word-numbering-off"] === "true" && n.attributes["data-word-numbering"] === undefined && n.attributes["data-word-level"] === undefined)).toBe(true);
    await session.undo(); expect(nodes().map(n => n.attributes)).toEqual(before);
  } finally { await session.dispose(); }
});

it("clears every expanded border and padding property in base and conditional table components", async () => {
  const { session } = await dailyWord();
  try {
    await session.defineWordStyle({ styleId: "ClearShorthand", kind: "table", table: { border: "1pt solid #123456" }, cell: { padding: "4pt", border: "2pt dashed #abcdef" }, conditions: [{ region: "firstRow", table: { border: "3pt double #123456" }, cell: { padding: "6pt", border: "1pt solid #654321" } }] });
    const before = session.getStyles().themeCss;
    await session.defineWordStyle({ styleId: "ClearShorthand", kind: "table", table: { border: null }, cell: { padding: null, border: null }, conditions: [{ region: "firstRow", table: { border: null }, cell: { padding: null, border: null } }] });
    const styles = session.getStyles(), style = styles.word.metadata.word!.styles.find(s => s.styleId === "ClearShorthand")!, resolver = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS);
    for (const name of [style.components!.table!, style.components!.cell!, style.conditions![0]!.components!.table!, style.conditions![0]!.components!.cell!]) expect(Object.keys(resolver.specifiedClass(name)).filter(k => /^(border|padding)/.test(k))).toEqual([]);
    await session.undo(); expect(session.getStyles().themeCss).toBe(before);
  } finally { await session.dispose(); }
});

it("rejects clipboard selector injection and strips unauthorized numbering pictures without committing invalid input", async () => {
  const { session } = await dailyWord();
  try {
    const point = { chunkId: "s0.c0", nodeId: "p0", offset: 0 }, range = { anchor: point, focus: point }, blocks = [{ kind: "paragraph" as const, numberingId: "Safe", level: 0, runs: [{ text: "paste" }] }];
    const level = { level: 0, start: 1, format: "bullet" as const, text: "•", suffix: "tab" as const, cssClass: "source-level", pictureBulletAssetPath: "assets/private.png", pictureBulletWidthPt: 9, pictureBulletHeightPt: 9 };
    const before = session.getChunk("s0.c0");
    for (const definition of [null, { numberingId: 'x"]{color:red}/*', levels: [level] }, { numberingId: "Safe", levels: [] }, { numberingId: "Safe", levels: Array(10).fill(level) }]) await expect(session.pasteContent(range, { version: 2, blocks, numbering: [definition] } as any)).rejects.toMatchObject({ code: "InvalidOperation" });
    expect(session.getChunk("s0.c0")).toBe(before); expect(session.canUndo).toBe(false);
    await session.pasteContent(range, { version: 2, blocks, numbering: [{ numberingId: "Safe", levels: [level] }] });
    const imported = session.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === "Safe")!.levels[0]!;
    expect(imported.pictureBulletAssetPath).toBeUndefined(); expect(imported.pictureBulletWidthPt).toBeUndefined(); expect(imported.pictureBulletHeightPt).toBeUndefined();
    await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before!.nodes.get("p0")!.text);
  } finally { await session.dispose(); }
});

it("keeps restarted and pasted numbering CSS authored so Heading1 typography continues to win", async () => {
  const { session } = await dailyWord();
  try {
    await session.defineWordStyle({ styleId: "Heading1", kind: "paragraph", font: { "font-size": "28pt", color: "#123456" } }); await session.applyStyle("p0", "Heading1");
    await session.defineWordNumbering({ numberingId: "Authored", levels: [{ level: 0, start: 1, format: "decimal", text: "%1.", suffix: "tab", indent: 42, hanging: 9, font: "Arial" }] });
    await session.setListNumbering("p0", "Authored", 0, { restart: true });
    const definition = session.getStyles().word.metadata.word!.numbering.find(n => n.numberingId !== "Authored")!, point = { chunkId: "s0.c0", nodeId: "p0", offset: 0 };
    await session.pasteContent({ anchor: point, focus: point }, { version: 2, blocks: [{ kind: "paragraph", styleId: "Heading1", numberingId: definition.numberingId, level: 0, runs: [{ text: "heading" }] }], numbering: [{ ...definition, css: session.getStyles().themeCss } as any] });
    const styles = session.getStyles(), resolver = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS), node = session.getChunk("s0.c0")!.nodes.get("p0")!;
    for (const n of styles.word.metadata.word!.numbering.filter(n => n.numberingId !== "Authored")) {
      const props = resolver.specifiedClass(n.levels[0]!.cssClass); expect(props).toMatchObject({ "margin-left": "42pt", "text-indent": "-9pt", "font-family": '"Arial"' }); expect(props["font-size"]).toBeUndefined(); expect(props.color).toBeUndefined();
    }
    expect(resolver.get({ tag: node.tagName, attrs: node.attributes, parent: undefined })).toMatchObject({ "font-size": "28pt", color: "#123456", "margin-left": "42pt" });
  } finally { await session.dispose(); }
});
