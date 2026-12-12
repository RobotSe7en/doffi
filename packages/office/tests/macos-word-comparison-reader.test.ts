import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWordKernelSession, InMemoryChunkStore, wordNodeHtml } from "@doffi/core";
import { readWordV3ComparisonDocument } from "../../../apps/playground/src/word-v3-comparison.js";
import { macosWordDocx, wordField, wordParagraph, wordRun } from "../../../tests/office-parity-v3/word-showcase-fixture.js";
import { dailyWord } from "../../core/tests/word-v3-parity-fixture.js";
import { importDocxToChunkedPackage } from "../src/docx-chunk-codec.js";

function file(bytes: Uint8Array, name = "comparison.docx"): File {
  return new File([new Uint8Array(bytes).buffer], name, {type:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"});
}
function comparisonFixture(): {bytes:Uint8Array; expected:string} {
  const paragraphs = Array.from({length:130}, (_, index) => `第${index}段𠀀😀`);
  const special = wordParagraph(wordRun("制表")+'<w:r><w:tab/></w:r>'+wordRun("后")+'<w:r><w:br/></w:r>'+wordField(" DATE ", "缓存日期"));
  const table = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>'+wordParagraph(wordRun("左一"))+wordParagraph(wordRun("左二"))+'</w:tc><w:tc>'+wordParagraph(wordRun("右𠀀"))+'</w:tc></w:tr></w:tbl>';
  const bytes = macosWordDocx(paragraphs.map(text => wordParagraph(wordRun(text))).join("")+special+wordParagraph("")+table+wordParagraph(wordRun("正文结尾")), {section:'<w:headerReference w:type="default" r:id="comparisonHeader"/><w:footerReference w:type="default" r:id="comparisonFooter"/>'});
  const parts = unzipSync(bytes), w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  for (const [kind, tag, text] of [["header", "hdr", "页眉不可比较"], ["footer", "ftr", "页脚不可比较"]] as const) {
    parts[`word/${kind}1.xml`] = strToU8(`<w:${tag} xmlns:w="${w}">${wordParagraph(wordRun(text))}</w:${tag}>`);
    parts["[Content_Types].xml"] = strToU8(strFromU8(parts["[Content_Types].xml"]!).replace("</Types>", `<Override PartName="/word/${kind}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/></Types>`));
    parts["word/_rels/document.xml.rels"] = strToU8(strFromU8(parts["word/_rels/document.xml.rels"]!).replace("</Relationships>", `<Relationship Id="comparison${kind === "header" ? "Header" : "Footer"}" Type="${r}/${kind}" Target="${kind}1.xml"/></Relationships>`));
  }
  return {bytes:zipSync(parts), expected:[...paragraphs,"制表\t后\n缓存日期","","左一","左二","右𠀀","正文结尾"].join("\n")};
}

it("MAC-WORD-COMPARE-DOCX reads cold body chunks, Unicode, cached fields and table paragraphs while excluding stories and isolating the active Kernel", async () => {
  const {bytes,expected} = comparisonFixture(), {session:active} = await dailyWord();
  try {
    await active.insertText("p0",0,"活跃源");
    const before = {html:wordNodeHtml(active.getChunk("s0.c0")!.nodes.get("p0")!), metadata:active.getStyles().word.metadata, vector:active.getVersionVector(), undo:active.canUndo};
    // Prove the input has actual cold body chunks and separate native stories.
    const store = new InMemoryChunkStore({formatVersion:2,documentId:"comparison-probe",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
    await importDocxToChunkedPackage(bytes,store,{documentId:"comparison-probe"});
    const probe = createWordKernelSession({store,actorId:"comparison-probe",clientOptions:{inlineFallback:true}});
    try {
      await probe.open();
      expect(probe.getStyles().word.chunks.filter(chunk => chunk.sectionIndex !== undefined).length).toBeGreaterThan(2);
      expect(probe.getStyles().word.chunks.some(chunk => chunk.sectionIndex === undefined)).toBe(true);
      expect(probe.loadedChunkIds.length).toBeLessThan(probe.getStyles().word.chunks.length);
    } finally { await probe.dispose(); }
    const [result,other] = await Promise.all([
      readWordV3ComparisonDocument(file(bytes),new AbortController().signal),
      readWordV3ComparisonDocument(file(macosWordDocx(wordParagraph(wordRun("另一文档𠀀")))),new AbortController().signal),
    ]);
    expect(result).toBe(expected);
    expect(result).not.toContain("页眉不可比较");
    expect(result).not.toContain("页脚不可比较");
    expect(result).not.toContain("\ufffc");
    expect(other).toBe("另一文档𠀀");
    expect({html:wordNodeHtml(active.getChunk("s0.c0")!.nodes.get("p0")!), metadata:active.getStyles().word.metadata, vector:active.getVersionVector(), undo:active.canUndo}).toEqual(before);
    await active.undo();
    expect(active.canUndo).toBe(false);
    expect(active.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ab𠀀 CD. next word");
  } finally { await active.dispose(); }
});

it("MAC-WORD-COMPARE-DOCX aborts bounded file reads and rejects oversize or malformed bytes without changing the active source", async () => {
  const {session:active} = await dailyWord();
  try {
    const initial = {html:wordNodeHtml(active.getChunk("s0.c0")!.nodes.get("p0")!), vector:active.getVersionVector(), undo:active.canUndo};
    let reads = 0, release: ((buffer:ArrayBuffer) => void) | undefined;
    class DelayedFile extends File {
      override arrayBuffer(): Promise<ArrayBuffer> { reads++; return new Promise(resolve => {release=resolve;}); }
    }
    const controller = new AbortController();
    controller.abort();
    await expect(readWordV3ComparisonDocument(new DelayedFile([],"abort.docx"),controller.signal)).rejects.toMatchObject({code:"OperationCancelled"});
    expect(reads).toBe(0);
    const during = new AbortController(), pending = readWordV3ComparisonDocument(new DelayedFile([],"delayed.docx"),during.signal);
    expect(reads).toBe(1);
    during.abort();
    await expect(pending).rejects.toMatchObject({code:"OperationCancelled"});
    release!(new ArrayBuffer(0));
    class OversizedFile extends DelayedFile { override get size():number { return 64*1024*1024+1; } }
    await expect(readWordV3ComparisonDocument(new OversizedFile([],"oversize.docx"),new AbortController().signal)).rejects.toMatchObject({code:"ResourceLimitExceeded"});
    expect(reads).toBe(1);
    await expect(readWordV3ComparisonDocument(file(new Uint8Array([1,2,3])),new AbortController().signal)).rejects.toBeInstanceOf(Error);
    expect({html:wordNodeHtml(active.getChunk("s0.c0")!.nodes.get("p0")!), vector:active.getVersionVector(), undo:active.canUndo}).toEqual(initial);
  } finally { await active.dispose(); }
});
