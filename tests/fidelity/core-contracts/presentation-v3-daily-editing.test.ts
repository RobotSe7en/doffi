import { expect, it, vi } from "vitest";
import { createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot, slideNodeHtml, encodeSyncFrame, decodeChunkManifest, InMemorySyncRelay } from "../../../packages/core/src/index.js";
import { createPresentationSource, openDocument, createPresentationChunkPlan } from "../../../packages/core/src/internal.js";
import type { SyncTransport, OpEnvelope } from "../../../packages/core/src/kernel/types.js";
import { slideMarksStyle } from "../../../packages/core/src/presentation-v3/slide-projection.js";
import type { PresentationTextFormat } from "../../../packages/core/src/presentation-v3/index.js";
async function fixture(imported = false, decorated = false, transport?: SyncTransport, unwrapped = false) {
  const files = new Map(createPresentationSource({ documentId: "daily-ppt" }));
  if (imported) { const decoder = new TextDecoder(), encoder = new TextEncoder(), metadata = JSON.parse(decoder.decode(files.get("metadata.json"))); metadata.presentation.objects.push({ kind: "text", nodeId: "imported-text" }); files.set("metadata.json", encoder.encode(JSON.stringify(metadata))); files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")).replace('</section><section', '<div data-node-id="imported-text" data-office-kind="text" data-office-x="20" data-office-y="20" data-office-width="200" data-office-height="100"><p data-node-id="imported-p"><span data-node-id="imported-span" style="font-size:32pt;font-weight:bold;color:#ff0000">ABCDE</span></p></div></section><section'))); }
  if (decorated) { const decoder = new TextDecoder(); files.set("content.html", new TextEncoder().encode(decoder.decode(files.get("content.html")).replace('style="font-size:32pt;', 'style="text-decoration-line:underline line-through;text-decoration-style:dotted;--office-underline:dotted;--office-strike:single;font-size:32pt;').replace('<span data-node-id="imported-span"', '<u data-node-id="imported-span"').replace('</span></p>', '</u></p>'))); }
  if (unwrapped) files.set("content.html", new TextEncoder().encode(new TextDecoder().decode(files.get("content.html")).replace('<p data-node-id="imported-p">', "").replace('</span></p>', '</span>')));
  const plan = createPresentationChunkPlan(openDocument(files, { kind: "presentation" })), store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createPresentationKernelSession({ actorId: "daily", store, ...(transport ? { transport } : {}), clientOptions: { inlineFallback: true } }); await session.open();
  const chunkId = session.getSlides()[0]!.chunkId, nodeId = imported ? "imported-text" : await session.insertTextBox(chunkId, "AB𠀀CD", { x: 20, y: 20, width: 200, height: 100 }), target = { chunkId, nodeId };
  return { session, store, target, node: () => session.getSlide(chunkId)!.nodes.get(nodeId)!, html: () => slideNodeHtml(session.getSlide(chunkId)!.nodes.get(nodeId)!, session.getSlide(chunkId)!.projection) };
}
it("projects every daily character property, direct color and independent underline/strike and undoes one transaction", async () => {
  const { session, target, html } = await fixture();
  try { const applied = vi.spyOn(session.client, "applyLocalOps"), format: PresentationTextFormat = { bold: true, italic: true, underlineStyle: "dotted", strike: true, verticalAlign: "super", fontVariant: "small-caps", textTransform: "uppercase", letterSpacing: -2.5, color: "#123456", fontSize: 35.1, ascii: '"Liberation Serif"', eastAsia: '"宋体"', cs: '"Arial"' };
    await session.formatText(target, 0, 6, format); expect(applied).toHaveBeenCalledTimes(1); for (const expected of ["font-weight:bold", "font-style:italic", "text-decoration-line:underline line-through", "--office-underline:dotted", "--office-strike:single", "vertical-align:super", "small-caps", "uppercase", "letter-spacing:-2.5pt", "--office-text-color:#123456", "--office-text-source:direct", "font-size:35.1pt", "--office-font-h-ansi:&quot;Liberation Serif&quot;"]) expect(html()).toContain(expected);
    await session.undo(); expect(html()).not.toContain("small-caps"); await session.redo(); expect(html()).toContain("small-caps");
    await expect(session.formatText(target, 0, 2, { letterSpacing: 1000.1 })).rejects.toMatchObject({ code: "InvalidOperation" }); await expect(session.formatText(target, 0, 2, { fontSize: 4000.1 })).rejects.toMatchObject({ code: "InvalidOperation" }); expect(html()).toContain("font-size:35.1pt");
  } finally { await session.dispose(); }
});
it("splits/merges paragraphs without replacing character identities and restores the full structure with one undo", async () => {
  const { session, target, node, html } = await fixture();
  try { await session.formatText(target, 0, 2, { bold: true }); const before = session.getSlide(target.chunkId)!.projection.runs.filter(r => !r.deleted).flatMap(r => [...r.text.split("")].flatMap((char, i) => char === "\u001e" || char === "\u001f" ? [] : [r.start.actor + ":" + (r.start.seq + i)]));
    await session.splitParagraph(target, 2); expect(node().children.filter(n => n.tagName === "p")).toHaveLength(2); expect(node().children.map(n => n.text)).toEqual(["AB", "𠀀CD"]); expect(html()).toContain("font-weight:bold");
    expect(session.getSlide(target.chunkId)!.projection.runs.filter(r => !r.deleted).flatMap(r => [...r.text.split("")].flatMap((char, i) => char === "\u001e" || char === "\u001f" ? [] : [r.start.actor + ":" + (r.start.seq + i)]))).toEqual(before);
    await session.undo(); expect(node().children).toHaveLength(1); expect(node().text).toBe("AB𠀀CD"); await session.redo(); await session.mergeParagraphs(target, 1); expect(node().children).toHaveLength(1); expect(node().text).toBe("AB𠀀CD"); await session.undo(); expect(node().children).toHaveLength(2);
  } finally { await session.dispose(); }
});
it("batches paragraph lists, spacing and layout, clears stale autofit scale and persists all native source properties", async () => {
  const { session, target, node, store, html } = await fixture();
  try { await session.splitParagraph(target, 2); const before = session.getSlide(target.chunkId)!.projection;
    await session.applyAtomicEdits([{ kind: "setParagraphProperties", target, paragraphIndices: "all", properties: { textAlign: "justify", lineHeight: 1.5, marginTop: 6, marginBottom: 8 } }, { kind: "setParagraphList", target, paragraphIndices: "all", listKind: "number", level: 2 }, { kind: "setTextBoxProperties", target, changes: { autoFit: "normal", wrap: false, anchor: "ctr" } }]);
    expect(html()).toContain("<ol"); expect(html().match(/<li /g)).toHaveLength(2); expect(html()).toContain("line-height:1.5"); expect(html()).toContain("--office-text-anchor:ctr"); await session.undo(); expect(session.getSlide(target.chunkId)!.projection.text).toBe(before.text); expect(html()).not.toContain("<ol"); await session.redo();
    await session.setTextBoxProperties(target, { autoFit: null, wrap: null, anchor: null }); expect((node().properties.object as unknown as { text: object }).text).toEqual({});
    await session.flush(); const again = createPresentationKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } }); await again.open(); expect(again.getSlide(target.chunkId)!.nodes.get(target.nodeId)!.children[0]!.tagName).toBe("ol"); await again.dispose();
  } finally { await session.dispose(); }
});
it("clears only selected imported ancestor formatting, preserving adjacent text, identities, and undo", async () => {
  const { session, target, html, node } = await fixture(true);
  try { expect(node().text).toBe("ABCDE"); await session.clearTextFormat(target, 1, 4); expect(node().text).toBe("ABCDE"); const current = html(); expect(current).toMatch(/font-size:32pt[^>]*>A</); expect(current).toMatch(/>BCD</); expect(current).toMatch(/font-size:32pt[^>]*>E</); expect(current.match(/font-size:32pt/g)).toHaveLength(2); await session.undo(); expect(html().match(/font-size:32pt/g)).toHaveLength(1); expect(node().text).toBe("ABCDE");
  } finally { await session.dispose(); }
});
it("applies typing format to newly inserted permanent text in the same undo step", async () => {
  const { session, target, html, node } = await fixture();
  try { await session.applyAtomicEdits([{ kind: "replaceText", target, from: 2, to: 2, text: "新", format: { bold: true, ascii: '"Arial"', color: "#aabbcc" } }]); expect(node().text).toBe("AB新𠀀CD"); expect(html()).toMatch(/font-weight:bold[^>]*>新</); await session.undo(); expect(node().text).toBe("AB𠀀CD"); await session.redo(); expect(html()).toContain("--office-text-color:#aabbcc");
  } finally { await session.dispose(); }
});
it("removes only overridden ancestor decoration from selected shells and retains adjoining formatting through undo", async () => {
  const { session, target, html, node } = await fixture(true, true);
  try {
    await session.formatText(target, 1, 4, { underline: false }); const source = html(); expect(node().text).toBe("ABCDE"); expect(source).toMatch(/text-decoration-line:line-through[^>]*><span[^>]*>BCD</); expect(source.match(/text-decoration-line:underline line-through/g)).toHaveLength(2);
    await session.undo(); expect(html().match(/text-decoration-line:underline line-through/g)).toHaveLength(1); await session.formatText(target, 1, 4, { strike: false }); expect(html()).toMatch(/text-decoration-line:underline[^>]*><span[^>]*>BCD</); await session.undo(); expect(node().text).toBe("ABCDE");
  } finally { await session.dispose(); }
});
it("turns dotted underline off and on without a stale style mark overriding the toggle", async () => {
  const { session, target, html } = await fixture();
  try { await session.formatText(target, 0, 2, { underlineStyle: "dotted" }); await session.formatText(target, 0, 2, { underline: false }); expect(html()).not.toContain("text-decoration-line:underline"); expect(html()).toContain("--office-underline:none"); await session.formatText(target, 0, 2, { underline: true }); expect(html()).toContain("--office-underline:single"); await session.undo(); expect(html()).not.toContain("text-decoration-line:underline"); }
  finally { await session.dispose(); }
});
it("persists whole-object formatting on empty text boxes for subsequent typing, export defaults and single-step undo", async () => {
  const { session, target } = await fixture();
  try {
    const nodeId = await session.insertTextBox(target.chunkId, "", { x: 1, y: 1, width: 100, height: 40 }), empty = { chunkId: target.chunkId, nodeId }, html = () => slideNodeHtml(session.getSlide(target.chunkId)!.nodes.get(nodeId)!, session.getSlide(target.chunkId)!.projection);
    await session.formatText(empty, 0, 0, { fontSize: 24.5, ascii: '"Liberation Serif"', color: "#abcdef", strike: true }); expect(html()).toContain("font-size:24.5pt"); expect(html()).toContain("--office-font-h-ansi"); await session.undo(); expect(html()).not.toContain("font-size:24.5pt"); await session.redo(); await session.insertText(empty, 0, "A"); expect(html()).toContain("font-size:24.5pt"); expect(html()).toContain(">A<");
  } finally { await session.dispose(); }
});
it("normalizes the retained string font-size API in formatted atomic typing just like range formatting", async () => {
  const { session, target } = await fixture();
  try { await session.applyAtomicEdits([{ kind: "replaceText", target, from: 0, to: 0, text: "X", format: { fontSize: "24.5pt" } }]); expect(session.getSlide(target.chunkId)!.projection.marks.filter(mark => mark.key === "fontSize").map(mark => mark.value)).toEqual([24.5]); await session.undo(); expect(session.getSlide(target.chunkId)!.nodes.get(target.nodeId)!.text).toBe("AB𠀀CD"); }
  finally { await session.dispose(); }
});
it("rejects unsafe raw synchronized marks before both native and live CSS projection", async () => {
  const { session, target, node } = await fixture();
  try { const projection = session.getSlide(target.chunkId)!.projection, leaf = [...session.getSlide(target.chunkId)!.nodes.values()].find(node => node.tagName === "#text" && node.text?.length)!;
    for (const mark of [{ key: "color" as const, value: "red;background-image:url(https://unauthorized.invalid/image)" }, { key: "ascii" as const, value: '"Arial";background:url(https://unauthorized.invalid/image)' }, { key: "letterSpacing" as const, value: "1pt;background:url(https://unauthorized.invalid/image)" }, { key: "verticalAlign" as const, value: "super;color:red" }, { key: "fontSize" as const, value: { unsafe: true } }]) expect(() => slideNodeHtml(node(), { ...projection, marks: [{ ...mark, from: leaf.from!, to: leaf.to! }] })).toThrow(/Invalid presentation/);
  } finally { await session.dispose(); }
});
it("preflights complete remote batches before changing Kernel state, catalog, history or persistent bytes", async () => {
  for (const invalid of ["red;background-image:url(https://unauthorized.invalid/)", 42]) {
    let receive: ((bytes: Uint8Array) => void) | undefined;
    const transport: SyncTransport = { async connect() {}, disconnect() {}, sendSyncFrame() {}, sendPresence() {}, onSyncFrame(listener) { receive = listener; return () => { receive = undefined; }; }, onPresence() { return () => {}; } };
    const { session, store, target } = await fixture(false, false, transport);
    try {
      const before = session.getSlide(target.chunkId)!, manifest = await store.readManifest(), stored = await store.readChunk(target.chunkId), styles = session.getStyles(), undo = session.canUndo, redo = session.canRedo, text = [...before.nodes.values()].find(node => node.tagName === "#text" && node.text?.length)!, index = session.loadedChunk(target.chunkId).index;
      const apply = vi.spyOn(session.client, "applyRemoteFrame"), writes = [vi.spyOn(store, "writeManifest"), vi.spyOn(store, "writeStyles"), vi.spyOn(store, "writeChunkDelta"), vi.spyOn(store, "commitChunkSnapshot")], changed = vi.fn(), off = session.onChange(changed);
      const operations: OpEnvelope[] = [{ opId: { actor: "unsafe-peer", seq: 1 }, clock: 100000, actorKind: "human", branchId: "main", chunkId: target.chunkId, payload: { kind: "map-set", nodeId: target.nodeId, key: "x", value: 99 } }, { opId: { actor: "unsafe-peer", seq: 2 }, clock: 100001, actorKind: "human", branchId: "main", chunkId: target.chunkId, payload: { kind: "mark", start: index.itemAt(text.from!), end: index.itemAt(text.to! - 1), key: "color", value: invalid, expand: "after" } }];
      receive!(encodeSyncFrame({ kind: "opBatch", operations })); await expect(session.idle()).rejects.toMatchObject({ code: "InvalidDocument" });
      expect(session.getSlide(target.chunkId)).toBe(before); expect(session.getStyles()).toBe(styles); expect(session.canUndo).toBe(undo); expect(session.canRedo).toBe(redo); expect((await session.client.querySemanticSlice({ chunkIds: [target.chunkId] })).chunks[0]).toEqual(before.projection); expect(await store.readManifest()).toEqual(manifest); expect(await store.readChunk(target.chunkId)).toEqual(stored); expect(apply).not.toHaveBeenCalled(); expect(changed).not.toHaveBeenCalled(); writes.forEach(spy => expect(spy).not.toHaveBeenCalled()); off();
    } finally { await expect(session.dispose()).rejects.toMatchObject({ code: "InvalidDocument" }); }
  }
});
it("synchronizes new list shells, advanced formatting, structural typing and undo to another isolated session", async () => {
  const relay = new InMemorySyncRelay(), { session, store, target } = await fixture(false, false, relay.createTransport()); await session.flush();
  const manifest = await store.readManifest(), peerStore = new InMemoryChunkStore(manifest), styles = await store.readStyles(); await peerStore.writeStyles(styles.tokens, styles.themeCss);
  for (const [id, descriptor] of Object.entries(decodeChunkManifest(manifest).chunkIndex)) { const chunk = await store.readChunk(id); if (chunk.snapshot) await peerStore.commitChunkSnapshot(id, chunk.snapshot, descriptor.compactedClock ?? 0); if (chunk.opLog?.length) await peerStore.writeChunkDelta(id, chunk.opLog); }
  const peer = createPresentationKernelSession({ actorId: "daily-peer", store: peerStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await peer.open();
  try {
    await session.setParagraphList(target, "all", "number", 3); await peer.idle(); await session.splitParagraph(target, 2); await peer.idle(); await session.formatText(target, 0, 2, { fontSize: 22.5, ascii: '"Liberation Serif"', underlineStyle: "dotted", strike: true, color: "#123456" }); await peer.idle();
    const html = () => slideNodeHtml(peer.getSlide(target.chunkId)!.nodes.get(target.nodeId)!, peer.getSlide(target.chunkId)!.projection); expect(html()).toContain("<ol"); expect(html().match(/<li /g)).toHaveLength(2); expect(html()).toContain('data-office-level="3"'); expect(html()).toContain("--office-text-color:#123456"); expect(html()).toContain("--office-underline:dotted"); expect(peer.getSlide(target.chunkId)!.nodes.get(target.nodeId)!.text).toBe("AB𠀀CD");
    await session.undo(); await peer.idle(); expect(html()).not.toContain("--office-text-color:#123456"); expect(html().match(/<li /g)).toHaveLength(2); expect(peer.canUndo).toBe(false);
  } finally { await peer.dispose(); await session.dispose(); }
});

it("keeps both sides editable at paragraph boundaries", async () => {
  for (const at of [0, 6]) {
    const { session, target, node } = await fixture();
    try {
      await session.splitParagraph(target, at);
      const paragraphs = node().children.filter(child => child.tagName === "p"); expect(paragraphs).toHaveLength(2);
      for (const paragraph of paragraphs) {
        const length = paragraph.text?.length ?? 0;
        await session.insertText({ ...target, nodeId: paragraph.nodeId }, length, "X");
      }
      expect(node().children.map(child => child.text)).toEqual(at ? ["AB𠀀CDX", "X"] : ["X", "AB𠀀CDX"]);
      await session.undo(); await session.undo(); await session.undo(); expect(node().text).toBe("AB𠀀CD"); expect(node().children).toHaveLength(1);
    } finally { await session.dispose(); }
  }
});
it("adds editable empty leaves when splitting initially unwrapped text at either boundary", async () => {
  for (const at of [0, 5]) {
    const { session, target, node } = await fixture(true, false, undefined, true);
    try {
      await session.splitParagraph(target, at); expect(node().children.map(child => child.text)).toEqual(at ? ["ABCDE", ""] : ["", "ABCDE"]);
      for (const paragraph of node().children) await session.insertText({ ...target, nodeId: paragraph.nodeId }, paragraph.text?.length ?? 0, "X");
      expect(node().children.map(child => child.text)).toEqual(at ? ["ABCDEX", "X"] : ["X", "ABCDEX"]);
      await session.undo(); await session.undo(); await session.undo(); expect(node().text).toBe("ABCDE"); expect(node().children[0]!.tagName).toBe("span");
    } finally { await session.dispose(); }
  }
});
it("replaces cross-paragraph selections with one paragraph boundary and removes fully covered middle paragraphs", async () => {
  const { session, target, node } = await fixture();
  try {
    await session.splitParagraph(target, 2); await session.splitParagraph(target, 4);
    expect(node().children.map(child => child.text)).toEqual(["AB", "𠀀", "CD"]);
    await session.applyAtomicEdits([{ kind: "splitParagraph", target, offset: 1, to: 5, paragraphIndex: 0 }]);
    expect(node().children.map(child => child.text)).toEqual(["A", "D"]);
    await session.insertText({ ...target, nodeId: node().children[1]!.nodeId }, 0, "X"); expect(node().children.map(child => child.text)).toEqual(["A", "XD"]);
    await session.undo(); await session.undo(); expect(node().children.map(child => child.text)).toEqual(["AB", "𠀀", "CD"]);
  } finally { await session.dispose(); }
});
it("inserts unadorned text between imported decorated shells with atomic undo and replay", async () => {
  const { session, target, node, html, store } = await fixture(true, true);
  try {
    const before = html();
    await session.applyAtomicEdits([{ kind: "replaceText", target, from: 2, to: 2, text: "X", format: { underline: false, strike: false } }]);
    expect(node().text).toBe("ABXCDE"); expect(html()).toMatch(/text-decoration-line:none[^>]*><span[^>]*>X</); expect(html().match(/text-decoration-line:underline line-through/g)).toHaveLength(2);
    await session.undo(); expect(node().text).toBe("ABCDE"); expect(html()).toBe(before);
    await session.redo(); expect(node().text).toBe("ABXCDE"); expect(html()).toMatch(/text-decoration-line:none[^>]*><span[^>]*>X</); await session.undo(); await session.redo(); expect(html()).toMatch(/text-decoration-line:none[^>]*><span[^>]*>X</); await session.flush();
    const reopened = createPresentationKernelSession({ actorId: "replay", store, clientOptions: { inlineFallback: true } }); await reopened.open();
    try { const view = reopened.getSlide(target.chunkId)!; expect(view.nodes.get(target.nodeId)!.text).toBe("ABXCDE"); expect(slideNodeHtml(view.nodes.get(target.nodeId)!, view.projection)).toMatch(/text-decoration-line:none[^>]*><span[^>]*>X</); } finally { await reopened.dispose(); }
    await session.applyAtomicEdits([{ kind: "replaceText", target, from: 0, to: 0, text: "Y", format: {} }]); expect(node().text).toBe("YABXCDE");
  } finally { await session.dispose(); }
});
it("chains multiple insertions at the same source offset and replays their formatting with one undo step", async () => {
  const { session, target, node, html } = await fixture();
  try {
    await session.applyAtomicEdits([{ kind: "replaceText", target, from: 2, to: 2, text: "X", format: { bold: true } }, { kind: "replaceText", target, from: 2, to: 2, text: "Y", format: { italic: true } }]);
    expect(node().text).toBe("ABXY𠀀CD"); expect(html()).toMatch(/font-weight:bold[^>]*>X</); expect(html()).toMatch(/font-style:italic[^>]*>Y</);
    await session.undo(); expect(node().text).toBe("AB𠀀CD"); await session.redo(); expect(node().text).toBe("ABXY𠀀CD"); expect(html()).toMatch(/font-weight:bold[^>]*>X</); expect(html()).toMatch(/font-style:italic[^>]*>Y</);
  } finally { await session.dispose(); }
});
it("resolves underline style independently of mark declaration order and still validates overridden values", () => {
  const marks = [{ key: "underlineStyle", value: "dotted" }, { key: "underline", value: true }, { key: "strike", value: true }] as const;
  for (const order of [marks, [...marks].reverse()]) {
    const css = slideMarksStyle(order); expect(css).toContain("--office-underline:dotted"); expect(css).not.toContain("--office-underline:single"); expect(css).toContain("text-decoration-line:underline line-through");
  }
  expect(() => slideMarksStyle([{ key: "underlineStyle", value: "unsafe" }, { key: "underlineStyle", value: "dotted" }])).toThrow(/Invalid presentation/);
});
