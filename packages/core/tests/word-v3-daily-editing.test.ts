import { overlayWordDefinitions } from "../src/word-v3/definition-overlay.js";
import { describe, expect, it, vi } from "vitest";
import { createWordDocument, openDocument, createWordChunkPlan, createWordKernelSession, encodeChunkSnapshot, InMemoryChunkStore, wordNodeHtml, wordMarkCssEntries, assembleWordPackage, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "../src/index.js";
import type { WordFormat } from "../src/index.js";
const encode = (s: string) => new TextEncoder().encode(s), decode = (b: Uint8Array) => new TextDecoder().decode(b);
export async function dailyWord(html = '<p data-node-id="p0">ab𠀀 CD. next word</p><p data-node-id="p1">second</p><p data-node-id="p2">cold</p>') {
    const files = new Map(createWordDocument({ documentId: "daily-word" }));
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
it("keeps baseline plus definition overlays stable regardless of cold legacy record load order",async()=>{const{session,store,plan}=await dailyWord();try{await session.defineWordStyle({styleId:"Versioned",kind:"paragraph",font:{color:"#123456"}});const initial=session.getStyles(),cold=plan.styles.word.chunks[2]!,record={field:"styleDefinitions",index:1000001,value:{style:initial.word.metadata.word!.styles.find(style=>style.styleId==="Versioned")!,css:initial.themeCss.split("\n/*doffi-word-overlay*/\n")[1]??""}};const snapshot=plan.snapshots.find(snapshot=>snapshot.chunkId===cold.chunkId)!;const operations=[...snapshot.operations];const last=operations[operations.length-1]!;operations.push({...last,opId:{actor:last.opId.actor,seq:last.opId.seq+1},clock:last.clock+1,payload:{kind:"map-set",nodeId:cold.rootNodeId,key:"record:styleDefinitions:Versioned",value:record as any}});await store.commitChunkSnapshot(cold.chunkId,encodeChunkSnapshot({...snapshot,operations}),0);await session.defineWordStyle({styleId:"Versioned",kind:"paragraph",font:{color:"#654321"}});const before=session.getStyles().themeCss;await session.ensureChunksLoaded([cold.chunkId]);expect(session.getStyles().themeCss).toBe(before);expect(new SourceStyleResolver([session.getStyles().themeCss],DEFAULT_DOCUMENT_READ_LIMITS).classStyle("word-v3-style-Versioned").color).toBe("#654321");}finally{await session.dispose();}});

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
