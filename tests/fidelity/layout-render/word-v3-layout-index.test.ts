import { describe, expect, it } from "vitest";
import { createWordChunkPlan, createWordDocumentSource, openDocument } from "@doffi/core/internal";
import { wordV3NodePage } from "../../../packages/render/src/word-v3/page-projection.js";
import { WordLayoutIndex } from "../../../packages/render/src/word-v3/layout-index.js";

function index(count = 100): WordLayoutIndex {
  const shared = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "layout" }), { kind: "document" })).styles.word;
  return new WordLayoutIndex({ ...shared, chunks: Array.from({ length: count }, (_, i) => ({ chunkId: `c${i}`, rootNodeId: `root${i}`, ownerNodeId: "section-1", topNodeIds: ["p" + i], sectionIndex: 0, storyIds: ["main"], numberingStart: {} })) });
}
const exact = (heightPx: number, pageCount: number) => ({ heightPx, pageCount, estimated: false, blocks: [] });
describe("Word v3 prefix layout", () => {
  it("looks up 3,000 physical pages and shifts suffixes without enumerating records", () => {
    const layout = index(), pitch = layout.pitchForChunk("c0");
    for (const id of layout.chunkIds) layout.updateChunkMetrics(id, exact(30 * pitch, 30));
    expect(layout.pageCount()).toBe(3000);
    for (const page of [0, 1, 100, 1799, 2999]) {
      expect(layout.pageAtScrollY(layout.scrollTopForPage(page) + 20)).toBe(page);
      expect(layout.visiblePages(layout.scrollTopForPage(page), layout.scrollTopForPage(page) + 20).map(p => p.pageIndex)).toEqual([page]);
    }
    Object.defineProperty(layout.shared.chunks, Symbol.iterator, { value() { throw new Error("full rescan"); } });
    layout.updateChunkMetrics("c0", exact(32 * pitch, 32));
    expect(layout.pageCount()).toBe(3002);
    expect(layout.firstPageForChunk("c99")).toBe(2972);
    expect(layout.page(1800).chunkSlices[0]!.chunkId).toBe("c59");
  });
  it("returns the exact above-viewport delta while retaining a partial last page", () => {
    const layout = index(3), pitch = layout.pitchForChunk("c0");
    for (const id of layout.chunkIds) layout.updateChunkMetrics(id, exact(pitch, 1));
    const before = layout.chunkTop("c2");
    const { scrollDeltaPx } = layout.updateChunkMetrics("c0", exact(pitch * 1.5, 2), before + 10);
    expect(scrollDeltaPx).toBeCloseTo(pitch * .5);
    expect(layout.chunkTop("c2") - before).toBeCloseTo(scrollDeltaPx);
    expect(layout.pageCount()).toBe(4);
    expect(layout.page(1).chunkSlices.map(s => s.chunkId)).toEqual(["c0", "c1"]);
    expect(layout.updateChunkMetrics("c2", exact(pitch * 2, 2), 0).scrollDeltaPx).toBe(0);
  });
  it("anchors across rounded section bands with different paper geometry", () => {
    const source = index(1).shared, section = source.metadata.sections[0]!;
    const layout = new WordLayoutIndex({ ...source, metadata: { ...source.metadata, sections: [section, { ...section, sectionId: "second", rootNodeId: "second-root", pageSetup: { ...source.metadata.pageSetup, height: 400 } }] }, chunks: [
      { ...source.chunks[0]!, chunkId: "a", sectionIndex: 0 },
      { ...source.chunks[0]!, chunkId: "b", sectionIndex: 1 },
    ] });
    const firstPitch = layout.pitchForChunk("a"), secondPitch = layout.pitchForChunk("b");
    layout.updateChunkMetrics("a", exact(firstPitch * 1.5, 2)); layout.updateChunkMetrics("b", exact(secondPitch * 2, 2));
    expect(layout.pageCount()).toBe(4); const before = layout.scrollTopForPage(2);
    expect(before).toBe(firstPitch * 2);
    expect(layout.updateChunkMetrics("a", exact(firstPitch * 2.1, 3), before + 20).scrollDeltaPx).toBeCloseTo(firstPitch);
    expect(layout.scrollTopForPage(3)).toBeCloseTo(firstPitch * 3); expect(layout.page(3).sectionIndex).toBe(1);
  });
  it("indexes blocks and table estimates without body materialization", () => {
    const layout = index(3), pitch = layout.pitchForChunk("c0");
    layout.updateChunkMetrics("c1", { ...exact(pitch * 2, 2), blocks: [{ blockId: "target", relTopPx: 80, heightPx: 20, startPage: 0, endPage: 0, splitOffsets: [] }] });
    expect(layout.scrollTopForBlock("c1", "target")).toBe(layout.chunkTop("c1") + 80 + layout.setupForChunk("c1").margins.top * 4 / 3);
    expect(layout.getChunk("c0").estimated).toBe(true);
    expect(() => layout.updateChunkMetrics("c0", exact(NaN, 1))).toThrow();
    expect(() => layout.scrollTopForPage(999)).toThrow();
  });
});


it("keeps terminal zero-height field anchors on their own section's last physical page",()=>{
  const source=index(1).shared,section=source.metadata.sections[0]!;
  const layout=new WordLayoutIndex({...source,metadata:{...source.metadata,sections:[section,{...section,sectionId:"next",rootNodeId:"next-root"}]},chunks:[
    {...source.chunks[0]!,chunkId:"body",sectionIndex:0},{...source.chunks[0]!,chunkId:"field",sectionIndex:0},{...source.chunks[0]!,chunkId:"next",sectionIndex:1},
  ]});
  const pitch=layout.pitchForChunk("body");layout.updateChunkMetrics("body",exact(pitch,1));layout.updateChunkMetrics("field",{...exact(0,1),blocks:[{blockId:"xe",relTopPx:0,heightPx:0,startPage:0,endPage:0,splitOffsets:[]}]});layout.updateChunkMetrics("next",exact(pitch,1));
  expect(layout.pageCount()).toBe(2);expect(layout.firstPageForChunk("field")).toBe(0);expect(wordV3NodePage(layout,"field","xe")).toBe(0);expect(layout.firstPageForChunk("next")).toBe(1);
  layout.updateChunkMetrics("body",exact(pitch*2,2));expect(wordV3NodePage(layout,"field","xe")).toBe(1);expect(layout.firstPageForChunk("next")).toBe(2);
});

it("retains measured source and block metrics outside an edited physical section", () => {
  const source = index(1).shared, section = source.metadata.sections[0]!;
  const second = { ...section, sectionId: "second", rootNodeId: "second-root" };
  const shared = { ...source, metadata:{ ...source.metadata, sections:[section, second] }, chunks:[
    { ...source.chunks[0]!, chunkId:"body", sectionIndex:0 }, { ...source.chunks[0]!,chunkId:"other", sectionIndex:1 },
  ] };
  const layout = new WordLayoutIndex(shared);
  for (const id of layout.chunkIds) layout.updateChunkMetrics(id, exact(layout.pitchForChunk(id),1));
  const retained = layout.getChunk("body");
  const changed = { ...second, pageSetup: { ...shared.metadata.pageSetup, height: 470 }, headers:{default:"h"} };
  expect(layout.updateSections({...shared,metadata:{...shared.metadata,sections:[section,changed]}})).toEqual(["other"]);
  expect(layout.getChunk("body")).toBe(retained);
  expect(layout.setupForChunk("other").height).toBe(470);
  expect(layout.page(1).hasHeader).toBe(true);
  expect(layout.getChunk("other").estimated).toBe(true);
});

it("indexes inner breaks by source and rebuilds if a boundary moves with its section ID intact", () => {
  const source = index(1).shared, base = source.metadata.sections[0]!;
  const sections = [base, { ...base, sectionId: "inside", rootNodeId: "inside-root" }];
  const chunkId = source.chunks[0]!.chunkId;
  const shared = { ...source, metadata: { ...source.metadata, sections }, sectionStarts: [{chunkId}, {chunkId,nodeId:"start"}] };
  const layout = new WordLayoutIndex(shared);
  expect(layout.sectionBoundaries(chunkId)?.get("start")).toBe(1);
  expect(layout.sectionBoundaries("other")).toBeUndefined();
  expect(layout.updateSections({...shared, sectionStarts:[{chunkId},{chunkId,nodeId:"other"}]})).toBeUndefined();
});
