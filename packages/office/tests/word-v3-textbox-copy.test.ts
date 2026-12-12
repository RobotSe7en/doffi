import { expect, it } from "vitest";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "@doffi/office";
import { wordProducerDrawingFixture } from "../../../tests/office-parity-v3/word-producer-drawing-fixture.js";
import { strFromU8, strToU8, unzipSync, zipSync } from "../../../tests/office-parity-v3/word-zip.js";

function fixture() {
  const files = unzipSync(wordProducerDrawingFixture({ scale: 90 }));
  const xml = strFromU8(files["word/document.xml"]!)
    .replace("<w:p>", '<w:p><w:bookmarkStart w:name="dest" w:id="99"/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id="99"/>')
    .replace("<w:txbxContent><w:p>", '<w:txbxContent><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p>' +
      '<w:hyperlink w:anchor="dest"><w:r><w:t>go</w:t></w:r></w:hyperlink>' +
      '<w:hyperlink r:id="rId99"><w:r><w:t>remote</w:t></w:r></w:hyperlink>' +
      '<w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple>')
    .replace("合成文本框 Synthetic text", "合成文本框</w:t><w:br/><w:t>Synthetic text");
  const key = "word/_rels/document.xml.rels";
  files[key] = strToU8(strFromU8(files[key]!).replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/" TargetMode="External"/></Relationships>'));
  files["word/document.xml"] = strToU8(xml);
  return zipSync(files);
}

it.each([false, true])("preserves textbox bookmark, URL, field, table and break through paste and DOCX reopen (cut=%s)", async cut => {
  const makeStore = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "box", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const store = makeStore();
  await importDocxToChunkedPackage(fixture(), store, { documentId: "box" });
  const session = createWordKernelSession({ actorId: "copy", store, clientOptions: { inlineFallback: true } });
  try {
    await session.open();
    const box = (await session.readDrawings()).find(d => "textStoryId" in d && d.textStoryId)!;
    const paste = await session.copyDrawings([box.nodeId]);
    if (cut) await session.removeDrawings([box.nodeId]);
    const pasted = await paste();
    await (await session.copyDrawings(pasted))();
    await session.flush();
    const out = await exportChunkedPackageToDocx(store);
    const reopened = makeStore();
    await importDocxToChunkedPackage(out.bytes, reopened, { documentId: "box" });
    for (const bytes of [out.bytes, (await exportChunkedPackageToDocx(reopened)).bytes]) {
      const files = unzipSync(bytes), xml = strFromU8(files["word/document.xml"]!);
      expect(xml).toContain('w:name="dest"');
      expect(strFromU8(files["word/_rels/document.xml.rels"]!)).toContain("https://example.org/");
      const boxes = xml.match(/<w:txbxContent>.*?<\/w:txbxContent>/gs) ?? [];
      expect(boxes).toHaveLength(cut ? 2 : 3);
      for (const content of boxes) {
        expect(content).toContain('<w:hyperlink w:anchor="dest">');
        expect(content).toContain("<w:hyperlink r:id=");
        expect(content).toContain('w:instr="PAGE"');
        expect(content).toContain('<w:gridCol w:w="1800"');
        expect(content).toContain("cell");
        expect(content).toContain("<w:br");
        expect(content).toContain('<w:w w:val="90"');
      }
    }
  } finally { await session.dispose(); }
});
