import { openContentFixture as openDocument } from "../../../tests/content-fixture.js";
import { readFileSync, readdirSync } from "node:fs";
import { expect, test } from "vitest";
import { createDocumentSession, DocumentError } from "@doffi/core";
import { exportDocx, importDocx as importNativeDocx } from "@doffi/office";
// These historical rejection cases exercise the explicitly retained strict policy.
const importDocx: typeof importNativeDocx = (bytes, options) =>
  importNativeDocx(bytes, { ...options, unsupportedContent: "reject" });
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
const directory = new URL("../../../examples/docx/", import.meta.url);
const fixture = (name: string) => new Uint8Array(readFileSync(new URL(name, directory)));
const model = (name: string) =>
  openDocument(importNativeDocx(fixture(name), { documentId: "export-test" }));
const mainText = (document: ReturnType<typeof openDocument>) =>
  document
    .snapshot()
    .metadata.word!.stories.filter((story) => story.kind === "main")
    .map((story) => document.getNode(story.rootNodeId)!.text)
    .join("");
for (const producer of ["", "producer/"])
  for (const name of readdirSync(new URL(producer || ".", directory)).filter((name) =>
    name.endsWith(".docx"),
  )) {
    test("native export and reimport retain source semantics: " + producer + name, () => {
      const source = model(producer + name),
        snapshot = source.snapshot(),
        before = source.serialize();
      const result = exportDocx(source),
        native = unzipSync(result.bytes);
      expect(source.serialize()).toEqual(before);
      expect(Object.keys(native)).not.toContain("manifest.json");
      expect(strFromU8(native["word/document.xml"]!)).not.toContain("altChunk");
      expect(strFromU8(native["[Content_Types].xml"]!)).toContain('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"');
      expect(strFromU8(native["word/_rels/document.xml.rels"]!)).toContain('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"');
      const reopened = openDocument(importNativeDocx(result.bytes, { documentId: "reopened" }));
      expect(mainText(reopened)).toBe(mainText(source));
      const actual = reopened.snapshot();
      expect(actual.metadata.sections).toHaveLength(snapshot.metadata.sections!.length);
      expect(actual.metadata.locale).toBe(snapshot.metadata.locale);
      const word = actual.metadata.word!,
        expected = snapshot.metadata.word!;
      expect(
        word.fields.map((field) => ({
          instruction: field.instruction,
          locked: field.locked,
          dirty: field.dirty,
          complex: Boolean(field.endNodeId),
        })),
      ).toEqual(
        expected.fields.map((field) => ({
          instruction: field.instruction,
          locked: field.locked,
          dirty: field.dirty,
          complex: Boolean(field.endNodeId),
        })),
      );
      expect(word.revisions.map(({ kind, author, date }) => ({ kind, author, date }))).toEqual(
        expected.revisions.map(({ kind, author, date }) => ({ kind, author, date })),
      );
      expect(word.hyperlinks.map(({ target, bookmark }) => ({ target, bookmark }))).toEqual(
        expected.hyperlinks.map(({ target, bookmark }) => ({ target, bookmark })),
      );
      expect(word.tables.map(({ grid }) => grid)).toEqual(expected.tables.map(({ grid }) => grid));
      expect(actual.annotations).toHaveLength(snapshot.annotations.length);
      expect(result.report.unexportedAnnotations).toEqual([]);
      expect(exportDocx(source).bytes).toEqual(result.bytes);
    });
  }
test("native comments retain resolved state and precise ranges after an edit", () => {
  const session = createDocumentSession(model("08-comments-revisions.docx"));
  const annotation = session.getAnnotations()[0]!;
  const candidate = session.prepare({
    protocolVersion: 1,
    documentId: "export-test",
    baseRevision: 0,
    operations: [
      {
        op: "updateAnnotation",
        annotationId: annotation.annotationId,
        changes: { status: "resolved" },
      },
    ],
  });
  session.commit(candidate);
  const exported = exportDocx(session),
    parts = unzipSync(exported.bytes);
  expect(strFromU8(parts["word/commentsExtended.xml"]!)).toContain('w15:done="1"');
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "resolved" }));
  expect(reopened.snapshot().annotations[0]!.status).toBe("resolved");
  expect(exported.report.revision).toBe(1);
  session.dispose();
});
test("export is bounded and leaves source unchanged on failure", () => {
  const source = model("01-text-numbering.docx"),
    before = source.serialize();
  expect(() => exportDocx(source, { limits: { maxNodes: 20 } })).toThrow(DocumentError);
  expect(() => exportDocx(source, { maxZipBytes: 20 })).toThrow(DocumentError);
  expect(source.serialize()).toEqual(before);
});

import {
  crossSectionRangesFixture,
  editedChineseFontFixture,
  nestedFieldFixture,
  styleInheritanceFixture,
  indentedTabsFixture,
  body,
  mutateDocx,
  styles,
} from "./regression-fixtures.js";
import { readDocumentZip } from "@doffi/office";
for (const [name, input] of [
  ["cross-section ranges", () => crossSectionRangesFixture(false)],
  ["cross-section instruction", () => crossSectionRangesFixture(true)],
  ["nested complex field", () => nestedFieldFixture(false)],
  ["nested simple field", () => nestedFieldFixture(true)],
  ["style inheritance", styleInheritanceFixture],
  ["indented tabs", indentedTabsFixture],
] as const)
  test("exports declared reading regression: " + name, () => {
    const source = openDocument(importDocx(input(), { documentId: "regression" })),
      exported = exportDocx(source);
    const reopened = openDocument(importDocx(exported.bytes, { documentId: "roundtrip" }));
    expect(mainText(reopened)).toBe(mainText(source));
    expect(
      reopened.snapshot().metadata.word!.fields.map(({ instruction, instructionFields }) => ({
        instruction,
        offsets: instructionFields?.map(({ offset }) => offset),
      })),
    ).toEqual(
      source.snapshot().metadata.word!.fields.map(({ instruction, instructionFields }) => ({
        instruction,
        offsets: instructionFields?.map(({ offset }) => offset),
      })),
    );
    expect(reopened.snapshot().annotations).toHaveLength(source.snapshot().annotations.length);
    expect(exported.report.unexportedAnnotations).toEqual([]);
  });
test("exports the current edited Chinese font roles and complete IVS sequence", () => {
  const source = openDocument(readDocumentZip(editedChineseFontFixture())),
    exported = exportDocx(source);
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "fonts" }));
  expect(mainText(reopened)).toBe(mainText(source));
  const native = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!);
  expect(native).toContain('w:eastAsia="FandolFang"');
  expect(native).toContain("𠀀\u{e0100}");
});

function coalescingModel(content: string) {
  return openDocument(importDocx(mutateDocx("01-text-numbering.docx", {
    "word/styles.xml": () =>
      styles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>'),
    "word/document.xml": (source) => body(source, content),
  }), { documentId: "coalescing" }));
}

test("coalesces mixed script spans with identical run properties into one run and text element", () => {
  const text = "中文ABC &amp; &lt; &gt;𠀀\u{e0100}Z",
    source = coalescingModel('<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>');
  expect(source.snapshot().html.match(/data-word-script="eastAsia"/g)!.length).toBeGreaterThan(1);
  const exported = exportDocx(source),
    xml = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!);
  expect(xml.match(/<w:r\b/g)).toHaveLength(1);
  expect(xml.match(/<w:t\b/g)).toHaveLength(1);
  expect(xml).toContain('<w:r><w:t xml:space="preserve">' + text + '</w:t></w:r>');
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "coalesced" }));
  expect(mainText(reopened)).toBe("中文ABC & < >𠀀\u{e0100}Z");
  expect(mainText(reopened)).toBe(mainText(source));
});

test("keeps explicit script fonts and bold or italic formatting in separate runs", () => {
  const source = coalescingModel(
    '<w:p><w:r><w:t>前A</w:t></w:r>' +
    '<w:r><w:rPr><w:rFonts w:eastAsia="FandolFang"/></w:rPr><w:t>中文</w:t></w:r>' +
    '<w:r><w:t>后B</w:t></w:r>' +
    '<w:r><w:rPr><w:b/></w:rPr><w:t>粗体C</w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t>斜体D</w:t></w:r>' +
    '<w:r><w:t>尾E</w:t></w:r></w:p>',
  );
  const exported = exportDocx(source),
    xml = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!),
    runs = xml.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g)!;
  expect(runs).toHaveLength(6);
  expect(runs.map((run) => run.match(/<w:t\b[^>]*>(.*?)<\/w:t>/)![1])).toEqual([
    "前A", "中文", "后B", "粗体C", "斜体D", "尾E",
  ]);
  expect(runs[1]).toContain('w:eastAsia="FandolFang"');
  expect(runs[3]).toContain('<w:b w:val="1"/>');
  expect(runs[4]).toContain('<w:i w:val="1"/>');
  expect(runs[2]).not.toContain("<w:rPr>");
  expect(runs[5]).not.toContain("<w:rPr>");
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "formatting" }));
  expect(mainText(reopened)).toBe(mainText(source));
  expect(reopened.snapshot().html).toContain("FandolFang");
});

test("coalesces within tracked revisions while preserving deletion text, controls and revision boundaries", () => {
  const source = coalescingModel(
    '<w:p><w:r><w:t>前A</w:t></w:r>' +
    '<w:del w:id="7" w:author="Editor" w:date="2026-01-01T00:00:00Z">' +
    '<w:r><w:delText>旧B&#9;C&#10;文D</w:delText></w:r></w:del>' +
    '<w:ins w:id="8" w:author="Editor" w:date="2026-01-01T00:00:00Z">' +
    '<w:r><w:t>新E</w:t></w:r></w:ins><w:r><w:t>后F</w:t></w:r></w:p>',
  );
  const exported = exportDocx(source),
    xml = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!);
  expect(xml.match(/<w:r\b/g)).toHaveLength(4);
  expect(xml.match(/<w:del\b[^>]*>([\s\S]*?)<\/w:del>/)![1]).toBe(
    '<w:r><w:delText xml:space="preserve">旧B</w:delText><w:tab/>' +
    '<w:delText xml:space="preserve">C</w:delText><w:br/>' +
    '<w:delText xml:space="preserve">文D</w:delText></w:r>',
  );
  expect(xml.match(/<w:ins\b[^>]*>([\s\S]*?)<\/w:ins>/)![1]).toBe(
    '<w:r><w:t xml:space="preserve">新E</w:t></w:r>',
  );
  expect(xml).toContain('</w:del><w:ins ');
  expect(xml).toContain('</w:ins><w:r><w:t xml:space="preserve">后F</w:t></w:r>');
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "revisions" }));
  expect(mainText(reopened)).toBe(mainText(source));
  expect(reopened.snapshot().metadata.word!.revisions.map(({ kind, author }) => ({ kind, author })))
    .toEqual([{ kind: "delete", author: "Editor" }, { kind: "insert", author: "Editor" }]);
});

test("flushes coalesced text at precise inline comment boundaries", () => {
  const session = createDocumentSession(coalescingModel(
    '<w:p><w:r><w:t>前ABC中文DEF后</w:t></w:r></w:p>',
  ));
  const paragraphId = session.snapshot().html.match(/<p\b[^>]*data-node-id="([^"]+)"/)![1]!;
  session.commit(session.prepare({
    protocolVersion: 1,
    documentId: "coalescing",
    baseRevision: 0,
    operations: [{
      op: "addAnnotation",
      annotation: {
        annotationId: "inline",
        documentId: "coalescing",
        baseRevision: 0,
        status: "open",
        anchor: { kind: "text", nodeId: paragraphId, from: 2, to: 7, quote: "BC中文D" },
        instruction: "Review",
      },
    }],
  }));
  const exported = exportDocx(session),
    xml = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!);
  expect(xml).toContain(
    '<w:r><w:t xml:space="preserve">前A</w:t></w:r>' +
    '<w:commentRangeStart w:id="0"/>' +
    '<w:r><w:t xml:space="preserve">BC中文D</w:t></w:r>' +
    '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:t xml:space="preserve">EF后</w:t></w:r>',
  );
  expect(xml.match(/<w:commentRangeStart\b/g)).toHaveLength(1);
  expect(xml.match(/<w:commentRangeEnd\b/g)).toHaveLength(1);
  expect(exported.report.unexportedAnnotations).toEqual([]);
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "comment" }));
  expect(mainText(reopened)).toBe(mainText(session));
  expect(reopened.snapshot().annotations[0]!.anchor).toMatchObject({ quote: "BC中文D" });
  session.dispose();
});

test("orders text, tabs and line breaks across coalesced spans and explicit break runs", () => {
  const source = coalescingModel(
    '<w:p><w:r><w:t>中A&#9;B&#10;文C&#9;&#10;D</w:t></w:r>' +
    '<w:r><w:tab/><w:t>E</w:t><w:br/><w:t>尾F</w:t></w:r></w:p>',
  );
  const exported = exportDocx(source),
    xml = strFromU8(unzipSync(exported.bytes)["word/document.xml"]!);
  expect(xml.match(/<w:r\b/g)).toHaveLength(5);
  expect(xml).toContain(
    '<w:r><w:t xml:space="preserve">中A</w:t><w:tab/>' +
    '<w:t xml:space="preserve">B</w:t><w:br/>' +
    '<w:t xml:space="preserve">文C</w:t><w:tab/><w:br/>' +
    '<w:t xml:space="preserve">D</w:t></w:r><w:r><w:tab/></w:r>' +
    '<w:r><w:t xml:space="preserve">E</w:t></w:r><w:r><w:br/></w:r>' +
    '<w:r><w:t xml:space="preserve">尾F</w:t></w:r>',
  );
  const reopened = openDocument(importDocx(exported.bytes, { documentId: "controls" }));
  expect(mainText(reopened)).toBe("中A\tB\n文C\t\nD\tE\n尾F");
  expect(mainText(reopened)).toBe(mainText(source));
});

test.each([
  [
    "invalid boolean",
    (xml: string) => xml.replace('w15:done="0"', 'w15:done="2"'),
    "InvalidDocument",
  ],
  [
    "unknown paragraph",
    (xml: string) => xml.replace('w15:paraId="00000001"', 'w15:paraId="0000FFFF"'),
    "InvalidDocument",
  ],
  [
    "self reply parent",
    (xml: string) => xml.replace("<w15:commentEx ", '<w15:commentEx w15:paraIdParent="00000001" '),
    "InvalidDocument",
  ],
  [
    "unknown extension",
    (xml: string) => xml.replace("<w15:commentEx ", '<w15:commentEx w15:future="1" '),
    "UnsupportedFeature",
  ],
] as const)(
  "resolved-comment reader rejects ambiguous or unsupported extension: %s",
  (_name, mutate, code) => {
    const exported = exportDocx(model("08-comments-revisions.docx")),
      parts = unzipSync(exported.bytes);
    parts["word/commentsExtended.xml"] = strToU8(
      mutate(strFromU8(parts["word/commentsExtended.xml"]!)),
    );
    expect(() => importDocx(zipSync(parts), { documentId: "invalid" })).toThrowError(
      expect.objectContaining({ code }),
    );
  },
);
