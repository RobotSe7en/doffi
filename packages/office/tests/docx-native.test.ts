import { readFileSync } from "node:fs";
import { SaxesParser } from "saxes";
import { expect, test } from "vitest";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import {
  createAssetDescriptor,
  createWordDocument,
  createDocumentSession,
  openDocument,
} from "@doffi/core";
import {
  importDocx,
  importDocxWithReport,
  exportDocx,
  readDocumentZip,
  writeDocumentZip,
} from "@doffi/office";
import { body, mutateDocx, styles } from "./regression-fixtures.js";

test("run width and an East Asian font hint survive strict import and native reopen", () => {
  const bytes = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) =>
      body(source,
        '<w:p><w:r><w:rPr><w:w w:val="66"/></w:rPr><w:t>缩放</w:t></w:r>' +
        '<w:r><w:rPr><w:rFonts w:hint="default"/><w:w w:val="100"/></w:rPr><w:t>还原</w:t></w:r></w:p>',
      ),
    "word/styles.xml": () =>
      styles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1">' +
        '<w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Courier New" w:eastAsia="SimSun" w:hint="eastAsia"/>' +
        '<w:w w:val="125"/></w:rPr></w:style>'),
  });
  const read = (bytes: Uint8Array) =>
    openDocument(importDocx(bytes, { documentId: "width-and-hint", unsupportedContent: "reject" }), {
      kind: "document",
    });
  let model = read(bytes);
  for (let pass = 0; pass < 2; pass++) {
    const { html, styles } = model.snapshot();
    expect(html).toMatch(/--word-run-native-w:\s*66/);
    expect(html).toMatch(/--word-run-native-w:\s*100/);
    expect(html).toMatch(/--word-font-hint:\s*default/);
    expect(styles.some(({ css }) => /--word-run-native-w:\s*125/.test(css))).toBe(true);
    expect(styles.some(({ css }) => /--word-font-hint:\s*eastAsia/.test(css))).toBe(true);
    model = read(exportDocx(model).bytes);
  }
});

test("native paragraph-spacing attributes preserve the independent line rule and point spacing", () => {
  const bytes = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) => body(source,
      '<w:p><w:pPr><w:spacing w:afterLines="100" w:beforeAutospacing="true" ' +
      'w:after="240" w:line="360" w:lineRule="auto"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>',
    ),
    "word/styles.xml": () => styles(
      '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/>' +
      '<w:pPr><w:spacing w:line="360" w:lineRule="exact"/></w:pPr></w:style>',
    ),
  });
  const read = (input: Uint8Array) => openDocument(
    importDocx(input, { documentId: "native-paragraph-spacing" }), { kind: "document" },
  );
  const model = read(bytes);
  const html = model.snapshot().html;
  expect(html).toContain('data-word-line-rule="auto"');
  expect(html).toContain("line-height:1.5");
  expect(html).toContain("margin-bottom:12pt");
  const nodeId = html.match(/<p data-node-id="([^"]+)"/)![1]!;
  const session = createDocumentSession(model);
  session.commit(session.prepare({
    protocolVersion: 1,
    documentId: "native-paragraph-spacing",
    baseRevision: 0,
    operations: [{ op: "setStyle", nodeId, property: "line-height", value: "1.25" }],
  }));
  const output = exportDocx(session).bytes;
  const xml = strFromU8(unzipSync(output)["word/document.xml"]!);
  const spacing = xml.match(/<w:spacing\b[^>]*\bw:afterLines="100"[^>]*>/)?.[0];
  expect(spacing).toContain('w:beforeAutospacing="true"');
  expect(spacing).toContain('w:after="240"');
  expect(spacing).toContain('w:line="300"');
  expect(spacing).toContain('w:lineRule="auto"');
  const reopened = read(output).snapshot().html;
  expect(reopened).toContain('data-word-line-rule="auto"');
  expect(reopened).toContain("line-height:1.25");
});

const base = () =>
  unzipSync(
    new Uint8Array(
      readFileSync(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url)),
    ),
  );
function fixture(content: string): Uint8Array {
  const files = base();
  files["word/document.xml"] = strToU8(
    strFromU8(files["word/document.xml"]!).replace("<w:body>", "<w:body>" + content),
  );
  return zipSync(files);
}
function mainText(model: ReturnType<typeof openDocument>): string {
  if (model.kind !== "document") throw new Error("Expected Word");
  const main = model.snapshot().metadata.word!.stories.find((s) => s.kind === "main")!;
  return model.getNode(main.rootNodeId)!.text;
}
test("deleting one opaque object prunes its fragment and dependency graph, retains global parts and restores all bytes on undo", () => {
  const files = base();
  files["word/document.xml"] = strToU8(
    strFromU8(files["word/document.xml"]!).replace(
      "<w:body>",
      '<w:body><x:widget xmlns:x="urn:vendor" r:id="nativeA">private-removed-native-A-8274</x:widget><x:widget xmlns:x="urn:vendor" r:id="nativeB">private-kept-native-B-8274</x:widget>',
    ),
  );
  files["word/_rels/document.xml.rels"] = strToU8(
    strFromU8(files["word/_rels/document.xml.rels"]!).replace(
      "</Relationships>",
      ["A", "B", "Global"]
        .map(
          (id) =>
            '<Relationship Id="native' +
            id +
            '" Type="urn:vendor:data" Target="media/opaque' +
            id +
            '.bin"/>',
        )
        .join("") + "</Relationships>",
    ),
  );
  files["[Content_Types].xml"] = strToU8(
    strFromU8(files["[Content_Types].xml"]!).replace(
      "</Types>",
      ["A", "B", "Global"]
        .map(
          (id) =>
            '<Override PartName="/word/media/opaque' +
            id +
            '.bin" ContentType="application/octet-stream"/>',
        )
        .join("") + "</Types>",
    ),
  );
  for (const id of ["A", "B", "Global"])
    files["word/media/opaque" + id + ".bin"] = strToU8("opaque-content-" + id);
  const session = createDocumentSession(
      openDocument(importDocx(zipSync(files), { documentId: "native-gc" }), { kind: "document" }),
    ),
    before = session.snapshot(),
    fragment = before.metadata.word!.nativeContent!.fragments.find((fragment) =>
      fragment.relationshipIds?.includes("nativeA"),
    )!,
    oldAsset = fragment.assetPath;
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "native-gc",
      baseRevision: 0,
      operations: [{ op: "removeNode", nodeId: fragment.nodeId! }],
    }),
  );
  const native = session.snapshot().metadata.word!.nativeContent!;
  expect(native.parts.map((part) => part.sourcePart)).toContain("word/media/opaqueB.bin");
  expect(native.parts.map((part) => part.sourcePart)).toContain("word/media/opaqueGlobal.bin");
  expect(native.parts.map((part) => part.sourcePart)).not.toContain("word/media/opaqueA.bin");
  expect(native.relationships.some((relation) => relation.id === "nativeA")).toBe(false);
  expect(session.serialize().has(oldAsset)).toBe(false);
  expect(
    [...session.serialize().values()].some((bytes) =>
      strFromU8(bytes).includes("private-removed-native-A-8274"),
    ),
  ).toBe(false);
  const output = unzipSync(exportDocx(session).bytes);
  expect(Object.values(output).some((bytes) => strFromU8(bytes).includes("opaque-content-A"))).toBe(
    false,
  );
  expect(Object.values(output).some((bytes) => strFromU8(bytes).includes("opaque-content-B"))).toBe(
    true,
  );
  expect(
    Object.values(output).some((bytes) => strFromU8(bytes).includes("opaque-content-Global")),
  ).toBe(true);
  session.undo();
  expect(session.snapshot()).toEqual({
    ...before,
    manifest: { ...before.manifest, revision: session.snapshot().manifest.revision },
  });
  expect(session.serialize().has(oldAsset)).toBe(true);
  expect(strFromU8(unzipSync(exportDocx(session).bytes)["word/document.xml"]!)).toContain(
    "private-removed-native-A-8274",
  );
});
test("the earlier XML fragment collection format remains readable and exports intact after surrounding edits", () => {
  const original = openDocument(
      importDocx(
        fixture(
          '<w:p><w:r><w:t>before</w:t><x:widget xmlns:x="urn:vendor">legacy-native-XML-8274</x:widget><w:t>after</w:t></w:r></w:p>',
        ),
        { documentId: "legacy-native" },
      ),
      { kind: "document" },
    ),
    snapshot = original.snapshot(),
    files = new Map(original.serialize()),
    metadata = JSON.parse(JSON.stringify(snapshot.metadata)) as typeof snapshot.metadata,
    native = metadata.word!.nativeContent!,
    asset = native.fragments[0]!.assetPath,
    collection = JSON.parse(strFromU8(files.get(asset)!)) as { fragments: Record<string, string> },
    legacy = "assets/legacy-native-fragments.xml",
    bytes = strToU8(
      '<native:fragments xmlns:native="urn:doffi:word:native-fragments">' +
        Object.entries(collection.fragments)
          .map(([id, xml]) => '<native:item id="' + id + '">' + xml + "</native:item>")
          .join("") +
        "</native:fragments>",
    ),
    manifest = JSON.parse(JSON.stringify(snapshot.manifest));
  for (const fragment of native.fragments) {
    Reflect.set(fragment, "assetPath", legacy);
    Reflect.deleteProperty(fragment, "fragmentFormat");
    Reflect.deleteProperty(fragment, "relationshipIds");
  }
  files.delete(asset);
  files.set(legacy, bytes);
  manifest.assets = manifest.assets.filter(
    (descriptor: { path: string }) => descriptor.path !== asset,
  );
  manifest.assets.push(createAssetDescriptor(legacy, "application/xml", bytes));
  files.set("manifest.json", strToU8(JSON.stringify(manifest)));
  files.set(snapshot.manifest.metadata, strToU8(JSON.stringify(metadata)));
  const session = createDocumentSession(openDocument(files, { kind: "document" })),
    root = session.snapshot().metadata.word!.stories[0]!.rootNodeId,
    paragraph = (() => {
      const queue = [root];
      for (let index = 0; index < queue.length; index++) {
        const node = session.getNode(queue[index]!)!;
        if (node.tagName === "p" && node.text.startsWith("before")) return node.nodeId;
        queue.push(...node.childNodeIds);
      }
      throw new Error("Missing legacy paragraph");
    })();
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "legacy-native",
      baseRevision: 0,
      operations: [
        {
          op: "replaceText",
          nodeId: paragraph,
          from: 0,
          to: 6,
          expectedText: "before",
          text: "edited",
        },
      ],
    }),
  );
  const xml = strFromU8(unzipSync(exportDocx(session).bytes)["word/document.xml"]!);
  expect(xml).toContain("legacy-native-XML-8274");
  expect(xml).toContain("edited");
});
test("preserves unknown inline content while surrounding text remains editable across two native saves", () => {
  const bytes = fixture(
    '<w:p><w:r><w:t>before</w:t></w:r><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:rPr><m:brk m:alnAt="1"/></m:rPr><m:t>x+1</m:t></m:r></m:oMath><w:r><w:t>after</w:t></w:r></w:p>',
  );
  const { files, report } = importDocxWithReport(bytes, { documentId: "native" });
  expect(report.preserved).toHaveLength(1);
  expect(report.preserved[0]!.kind).toBe("inline");
  const model = openDocument(files, { kind: "document" }),
    session = createDocumentSession(model);
  const run = [...model.snapshot().html.matchAll(/data-node-id="([^"]+)"[^>]*>before</g)][0]?.[1];
  expect(run).toBeDefined();
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "native",
      baseRevision: 0,
      operations: [
        { op: "replaceText", nodeId: run!, from: 0, to: 6, expectedText: "before", text: "edited" },
      ],
    }),
  );
  session.undo();
  session.redo();
  let exported = exportDocx(session).bytes;
  for (let pass = 0; pass < 2; pass++) {
    const output = unzipSync(exported),
      xml = strFromU8(output["word/document.xml"]!);
    expect(xml).toContain("oMath");
    expect(xml).toContain("x+1");
    expect(xml).toContain("edited");
    expect(xml).not.toContain("transient:native");
    const reopened = openDocument(importDocx(exported, { documentId: "reopened" }), {
      kind: "document",
    });
    expect(mainText(reopened)).toContain("edited\ufffcafter");
    exported = exportDocx(reopened).bytes;
  }
  const saved = openDocument(readDocumentZip(writeDocumentZip(session.serialize())), {
    kind: "document",
  });
  expect(mainText(saved)).toContain("edited\ufffcafter");
});
test("preserves unsupported paragraph properties rather than losing the paragraph", () => {
  const bytes = fixture(
    '<w:p><w:pPr><w:mirrorIndents w:val="true"/></w:pPr><w:r><w:t>原生段落属性</w:t></w:r></w:p>',
  );
  const model = openDocument(importDocx(bytes, { documentId: "native-props" }), {
    kind: "document",
  });
  expect(mainText(model)).toContain("原生段落属性");
  const output = unzipSync(exportDocx(model).bytes);
  expect(strFromU8(output["word/document.xml"]!)).toContain("mirrorIndents");
  expect(() =>
    importDocx(bytes, { documentId: "strict", unsupportedContent: "reject" }),
  ).toThrowError(expect.objectContaining({ code: "UnsupportedFeature" }));
});
test("projects the point indent and retains the native character indent on reopen", () => {
  let bytes = fixture(
    '<w:p><w:pPr><w:ind w:left="120" w:firstLine="480" w:firstLineChars="200"/></w:pPr><w:r><w:t>INDENT</w:t></w:r></w:p>',
  );
  for (let pass = 0; pass < 2; pass++) {
    const model = openDocument(importDocx(bytes, { documentId: "character-indent" }), { kind: "document" });
    expect(model.snapshot().html).toMatch(/<p[^>]*style="[^"]*margin-left:6pt[^"]*text-indent:24pt/);
    bytes = exportDocx(model).bytes;
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    const indent = xml.match(/<w:ind\b[^>]*w:firstLineChars="200"[^>]*>/)?.[0];
    expect(indent).toContain('w:left="120"');
    expect(indent).toContain('w:firstLine="480"');
  }
});
test("preserves an unknown block and its embedded binary relationship", () => {
  const files = base();
  files["word/document.xml"] = strToU8(
    strFromU8(files["word/document.xml"]!).replace(
      "<w:body>",
      '<w:body><x:widget xmlns:x="urn:vendor" r:id="nativeId"/>',
    ),
  );
  files["word/_rels/document.xml.rels"] = strToU8(
    strFromU8(files["word/_rels/document.xml.rels"]!).replace(
      "</Relationships>",
      '<Relationship Id="nativeId" Type="urn:vendor:data" Target="media/opaque.bin"/></Relationships>',
    ),
  );
  files["[Content_Types].xml"] = strToU8(
    strFromU8(files["[Content_Types].xml"]!).replace(
      "</Types>",
      '<Override PartName="/word/media/opaque.bin" ContentType="application/octet-stream"/></Types>',
    ),
  );
  files["word/media/opaque.bin"] = new Uint8Array([0, 1, 2, 3, 255]);
  const model = openDocument(importDocx(zipSync(files), { documentId: "binary" }), {
    kind: "document",
  });
  const output = unzipSync(exportDocx(model).bytes);
  expect(Object.values(output).some((b) => b.length === 5 && b[4] === 255)).toBe(true);
  expect(strFromU8(output["word/document.xml"]!)).toContain("widget");
  expect(() =>
    importDocx(zipSync(files), { documentId: "strict", unsupportedContent: "reject" }),
  ).toThrow();
});
test("malformed XML remains rejected in preserving mode", () => {
  const files = base();
  files["word/document.xml"] = strToU8(
    '<!DOCTYPE a [<!ENTITY e SYSTEM "file:///etc/passwd">]><a>&e;</a>',
  );
  expect(() => importDocx(zipSync(files), { documentId: "bad" })).toThrow();
});
test("preserves section columns and document background at their native owners", () => {
  const files = base();
  let source = strFromU8(files["word/document.xml"]!);
  source = source
    .replace("<w:body>", '<w:background w:color="BEEFFF"/><w:body>')
    .replace("<w:sectPr>", '<w:sectPr><w:cols w:num="2"/>');
  files["word/document.xml"] = strToU8(source);
  const model = openDocument(importDocx(zipSync(files), { documentId: "layout" }), {
      kind: "document",
    }),
    output = unzipSync(exportDocx(model).bytes),
    xml = strFromU8(output["word/document.xml"]!);
  expect(xml).toContain("background");
  expect(xml).toContain("BEEFFF");
  expect(xml).toContain("cols");
  expect(xml).toContain('num="2"');
  expect(() => importDocx(exportDocx(model).bytes, { documentId: "layout-again" })).not.toThrow();
});
test("keeps recovered run properties while preserving only its unsupported native child", () => {
  const bytes = fixture(
    '<w:p><w:r><w:rPr><w:unknownProperty/></w:rPr><w:pict><x:shape xmlns:x="urn:vendor"/></w:pict></w:r></w:p>',
  );
  const model = openDocument(importDocx(bytes, { documentId: "nested" }), { kind: "document" });
  const out = strFromU8(unzipSync(exportDocx(model).bytes)["word/document.xml"]!);
  expect(out).toContain("unknownProperty");
  expect(out).toContain("shape");
  expect(model.snapshot().metadata.word!.nativeContent!.fragments).toHaveLength(2);
});
test("unsupported run children retain editable adjacent text and balanced field controls", () => {
  const bytes = fixture(
    '<w:p><w:r><w:rPr><w:unknownProperty/></w:rPr><w:fldChar w:fldCharType="begin"/><w:instrText> IF 1 = 1 "yes" "no" </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>before</w:t><w:pict><x:shape xmlns:x="urn:vendor"/></w:pict><w:t>after</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  );
  const model = openDocument(importDocx(bytes, { documentId: "narrow-native" }), {
    kind: "document",
  });
  expect(mainText(model)).toContain("before\ufffcafter");
  const session = createDocumentSession(model),
    run = [...model.snapshot().html.matchAll(/data-node-id="([^"]+)"[^>]*>before</g)][0]?.[1];
  expect(run).toBeDefined();
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "narrow-native",
      baseRevision: 0,
      operations: [
        { op: "replaceText", nodeId: run!, from: 0, to: 6, expectedText: "before", text: "edited" },
      ],
    }),
  );
  const result = exportDocx(session),
    xml = strFromU8(unzipSync(result.bytes)["word/document.xml"]!);
  expect(xml).toContain("unknownProperty");
  const stack: string[] = [];
  let found = false;
  const parser = new SaxesParser({ xmlns: true });
  parser.on("opentag", (tag) => {
    if (tag.local === "pict") {
      expect(stack.at(-1)).toBe("r");
      found = true;
    }
    stack.push(tag.local);
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  parser.write(xml).close();
  expect(found).toBe(true);
  expect(xml).not.toContain("transient:native");
  expect(
    mainText(
      openDocument(importDocx(result.bytes, { documentId: "narrow-again" }), { kind: "document" }),
    ),
  ).toContain("edited\ufffcafter");
});
test("keeps recovered style properties inside the owning style", () => {
  const files = base();
  files["word/styles.xml"] = strToU8(
    strFromU8(files["word/styles.xml"]!).replace(
      "</w:style>",
      "<w:pPr><w:unknownStyleProperty/></w:pPr></w:style>",
    ),
  );
  const model = openDocument(importDocx(zipSync(files), { documentId: "style" }), {
    kind: "document",
  });
  const out = strFromU8(unzipSync(exportDocx(model).bytes)["word/styles.xml"]!);
  expect(out).toContain("unknownStyleProperty");
  expect(() => importDocx(exportDocx(model).bytes, { documentId: "style-again" })).not.toThrow();
});
test("rejects partial native object edits atomically but permits whole object deletion and undo", () => {
  const model = openDocument(
      importDocx(
        fixture(
          '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:rPr><m:brk m:alnAt="1"/></m:rPr><m:t>x</m:t></m:r></m:oMath></w:p>',
        ),
        { documentId: "atomic" },
      ),
      { kind: "document" },
    ),
    session = createDocumentSession(model);
  const object = model
    .snapshot()
    .metadata.word!.nativeContent!.fragments.find((f) => f.kind === "inline")!;
  expect(() =>
    session.prepare({
      protocolVersion: 1,
      documentId: "atomic",
      baseRevision: 0,
      operations: [
        {
          op: "replaceText",
          nodeId: object.nodeId!,
          from: 0,
          to: 1,
          expectedText: "\ufffc",
          text: "broken",
        },
      ],
    }),
  ).toThrow();
  expect(session.snapshot()).toEqual(model.snapshot());
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "atomic",
      baseRevision: 0,
      operations: [{ op: "removeNode", nodeId: object.nodeId! }],
    }),
  );
  expect(strFromU8(unzipSync(exportDocx(session).bytes)["word/document.xml"]!)).not.toContain(
    "oMath",
  );
  session.undo();
  expect(strFromU8(unzipSync(exportDocx(session).bytes)["word/document.xml"]!)).toContain("oMath");
});
test("modern comment extension attributes cannot enter a placeholder retry loop", () => {
  const input = new Uint8Array(
    readFileSync(new URL("../../../examples/docx/08-comments-revisions.docx", import.meta.url)),
  );
  const model = openDocument(importDocx(input, { documentId: "classic" }), { kind: "document" }),
    parts = unzipSync(exportDocx(model).bytes);
  parts["word/commentsExtended.xml"] = strToU8(
    strFromU8(parts["word/commentsExtended.xml"]!).replace(
      "<w15:commentEx ",
      '<w15:commentEx w15:future="retained" ',
    ),
  );
  const imported = openDocument(importDocx(zipSync(parts), { documentId: "modern-extension" }), {
    kind: "document",
  });
  expect(
    imported
      .snapshot()
      .metadata.word!.nativeContent!.fragments.some(
        (fragment) => fragment.ownerName === "commentEx",
      ),
  ).toBe(true);
  expect(mainText(imported)).toBe(mainText(model));
  const exported = exportDocx(imported).bytes;
  expect(strFromU8(unzipSync(exported)["word/commentsExtended.xml"]!)).toContain(
    'future="retained"',
  );
  expect(() => importDocx(exported, { documentId: "modern-extension-again" })).not.toThrow();
});
test("more than 1024 unsupported native content nodes are accepted within normal document limits", () => {
  const content =
    "<w:p>" +
    Array.from(
      { length: 1025 },
      (_, index) => '<x:widget xmlns:x="urn:future" index="' + index + '"/>',
    ).join("") +
    "</w:p>";
  const model = openDocument(importDocx(fixture(content), { documentId: "many-native" }), {
    kind: "document",
  });
  expect(model.snapshot().metadata.word!.nativeContent!.fragments).toHaveLength(1025);
});

test("layout compatibility mode and unmodeled native settings survive repeated native export", () => {
  const session = createDocumentSession(
      openDocument(createWordDocument({ documentId: "settings-native" }), { kind: "document" }),
    ),
    files = unzipSync(exportDocx(session).bytes);
  files["word/settings.xml"] = strToU8(
    strFromU8(files["word/settings.xml"]!)
      .replace(/<w:trackRevisions[^>]*\/>/, "")
      .replace(
        "</w:settings>",
        '<w:trackRevisions/><w:compat><w:noColumnBalance/>' +
          '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>' +
          '<w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/>' +
          '</w:compat></w:settings>',
      ),
  );
  let bytes: Uint8Array = zipSync(files);
  for (let i = 0; i < 2; i++) {
    const model = openDocument(
      importDocxWithReport(bytes, { documentId: "preserved-settings" }).files,
      { kind: "document" },
    );
    expect(model.snapshot().metadata.word!.trackChanges).toBe(true);
    expect(model.snapshot().metadata.word!.compatibilityMode).toBe(14);
    expect(model.snapshot().metadata.word!.noColumnBalance).toBe(true);
    bytes = exportDocx(model).bytes;
    const settings = strFromU8(unzipSync(bytes)["word/settings.xml"]!);
    expect(settings).toMatch(/:trackRevisions\b/);
    expect(settings.match(/compatibilityMode/g)).toHaveLength(1);
    expect(settings.match(/doNotFlipMirrorIndents/g)).toHaveLength(1);
  }
});

test("unknown compatibility choices preserve their complete alternate and fallback with a declared raster cache", () => {
  const files = unzipSync(
    new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url))),
  );
  const source = strFromU8(files["word/document.xml"]!),
    drawing = source.match(/<w:drawing[\s>][\s\S]*?<\/w:drawing>/)![0];
  files["word/document.xml"] = strToU8(
    source.replace(
      drawing,
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:future"><mc:Choice Requires="x"><x:editableObject x:id="keep"/></mc:Choice><mc:Fallback>' +
        drawing +
        "</mc:Fallback></mc:AlternateContent>",
    ),
  );
  let model = openDocument(importDocx(zipSync(files), { documentId: "alternate" }), {
    kind: "document",
  });
  for (let pass = 0; pass < 2; pass++) {
    const native = model
      .snapshot()
      .metadata.word!.nativeContent!.fragments.find((item) => item.kind !== "property")!;
    expect(native.preview).toBeDefined();
    expect(
      model
        .snapshot()
        .manifest.assets.some(
          (asset) => asset.path === native.preview!.assetPath && asset.mimeType === "image/png",
        ),
    ).toBe(true);
    const output = exportDocx(model).bytes,
      xml = strFromU8(unzipSync(output)["word/document.xml"]!);
    const frameIds = [...xml.matchAll(/<(?:[\w.-]+:)?docPr\s[^>]*?\bid="(\d+)"/g)].map(
      (match) => match[1],
    );
    expect(new Set(frameIds).size).toBe(frameIds.length);
    expect(xml).toContain("AlternateContent");
    expect(xml).toContain("editableObject");
    expect(xml).toContain("Fallback");
    expect(xml).not.toContain("transient:native");
    model = openDocument(importDocx(output, { documentId: "alternate" }), { kind: "document" });
  }
});

test("Strict namespace text documents remain editable and export to the declared Transitional target", () => {
  const files = base();
  for (const [path, bytes] of Object.entries(files))
    if (path.endsWith(".xml") || path.endsWith(".rels"))
      files[path] = strToU8(
        strFromU8(bytes)
          .replaceAll(
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
          )
          .replaceAll(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
          ),
      );
  const model = openDocument(
    importDocx(zipSync(files), { documentId: "strict-namespaces", unsupportedContent: "reject" }),
    { kind: "document" },
  );
  expect(mainText(model)).toContain("第一项");
  expect(() =>
    importDocx(exportDocx(model).bytes, {
      documentId: "strict-reopen",
      unsupportedContent: "reject",
    }),
  ).not.toThrow();
});

test("repeated native properties stay distinct through repeated native saves", () => {
  let bytes = fixture(
    '<w:p><w:pPr><x:setting xmlns:x="urn:vendor" x:id="first"/><x:setting xmlns:x="urn:vendor" x:id="second"/></w:pPr><w:r><w:t>重复</w:t></w:r></w:p>',
  );
  for (let pass = 0; pass < 2; pass++) {
    const model = openDocument(importDocx(bytes, { documentId: "repeated" }), { kind: "document" });
    bytes = exportDocx(model).bytes;
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).toContain('id="first"');
    expect(xml).toContain('id="second"');
  }
});

test("native residual paths distinguish repeated numbering levels", () => {
  const files = base(),
    source = strFromU8(files["word/numbering.xml"]!);
  let serial = 0;
  files["word/numbering.xml"] = strToU8(
    source.replaceAll(
      "</w:lvl>",
      () => '<x:keep xmlns:x="urn:vendor" x:value="level-' + serial++ + '"/></w:lvl>',
    ),
  );
  let bytes: Uint8Array = zipSync(files);
  for (let pass = 0; pass < 2; pass++) {
    const model = openDocument(importDocx(bytes, { documentId: "level-paths" }), {
      kind: "document",
    });
    bytes = exportDocx(model).bytes;
    const xml = strFromU8(unzipSync(bytes)["word/numbering.xml"]!),
      values: string[][] = [];
    let level: string[] | undefined;
    const parser = new SaxesParser({ xmlns: true });
    parser.on("opentag", (tag) => {
      if (tag.local === "lvl") level = [];
      if (tag.local === "keep")
        level?.push(Object.values(tag.attributes).find((attr) => attr.local === "value")!.value);
    });
    parser.on("closetag", (tag) => {
      if (tag.local === "lvl" && level) {
        values.push(level);
        level = undefined;
      }
    });
    parser.write(xml).close();
    expect(values.filter((values) => values.length)).toEqual(
      Array.from({ length: serial }, (_, index) => ["level-" + index]),
    );
  }
});

test("native connector endpoints follow regenerated editable frame identities across native reopens", () => {
  const session = createDocumentSession(
      openDocument(createWordDocument({ documentId: "native-links" }), { kind: "document" }),
    ),
    geometry = { x: 0, y: 0, width: 80, height: 40, rotation: 0, flipH: false, flipV: false };
  const insert = (object: import("@doffi/core").DocumentOperation): void => {
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "native-links",
        baseRevision: session.snapshot().manifest.revision,
        operations: [object],
      }),
    );
  };
  insert({
    op: "insertWordDrawing",
    nodeId: "paragraph-1",
    offset: 0,
    geometry,
    layout: { mode: "floating", wrap: "none" },
    object: { kind: "shape", preset: "rect" },
  });
  insert({
    op: "insertWordDrawing",
    nodeId: "paragraph-1",
    offset: 1,
    geometry,
    layout: { mode: "floating", wrap: "none" },
    object: { kind: "shape", preset: "rect" },
  });
  const [start, end] = session.snapshot().metadata.word!.drawings!;
  insert({
    op: "insertWordDrawing",
    nodeId: "paragraph-1",
    offset: 2,
    geometry,
    layout: { mode: "floating", wrap: "none" },
    object: {
      kind: "connector",
      connector: { routing: "straight", startNodeId: start!.nodeId, endNodeId: end!.nodeId },
    },
  });
  const files = unzipSync(exportDocx(session).bytes);
  let source = strFromU8(files["word/document.xml"]!);
  source = source
    .replace(/\bid="([123])"/g, (_, id: string) => 'id="' + (Number(id) + 40) + '"')
    .replace(
      "</wps:cNvCnPr><wps:spPr>",
      '</wps:cNvCnPr><wps:spPr><x:future xmlns:x="urn:future"/>',
    );
  files["word/document.xml"] = strToU8(source);
  let bytes: Uint8Array = zipSync(files);
  for (let pass = 0; pass < 2; pass++) {
    const model = openDocument(importDocx(bytes, { documentId: "remap" }), { kind: "document" });
    expect(model.snapshot().metadata.word!.drawings).toHaveLength(2);
    bytes = exportDocx(model).bytes;
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).toMatch(/<a:stCxn[^>]*\bid="1"/);
    expect(xml).toMatch(/<a:endCxn[^>]*\bid="2"/);
    expect(xml).not.toContain("dn:identity");
    expect(xml).toContain("future");
  }
});

test("many unknown run properties recover together within a small declared work budget", () => {
  const count = 1800,
    bytes = fixture(
      Array.from(
        { length: count },
        () =>
          '<w:p><w:r><w:rPr><x:future xmlns:x="urn:future"/></w:rPr><w:t>保留</w:t></w:r></w:p>',
      ).join(""),
    );
  const result = importDocxWithReport(bytes, {
    documentId: "batched-native",
    limits: { maxNodes: 50000 },
  });
  expect(result.report.preserved).toHaveLength(count);
  expect(
    mainText(openDocument(result.files, { kind: "document", limits: { maxNodes: 50000 } })),
  ).toContain("保留保留");
});

test("extension attributes and revision provenance survive editable property changes without replacing their new values", () => {
  let model = openDocument(
    importDocx(
      fixture(
        '<w:p xmlns:x="urn:extension" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" x:paragraph="keep" w:rsidR="00FF0012"><w:pPr x:property="keep"><w:jc w:val="left" x:alignment="keep"/></w:pPr><w:r x:run="keep"><w:rPr x:font="keep"/><w:t>扩展属性</w:t></w:r></w:p>',
      ),
      { documentId: "attributes" },
    ),
    { kind: "document" },
  );
  const session = createDocumentSession(model),
    paragraph = [
      ...model.snapshot().html.matchAll(/<p[^>]*data-node-id="([^"]+)"[^>]*>[\s\S]*?扩展属性/g),
    ][0]![1]!;
  session.commit(
    session.prepare({
      protocolVersion: 1,
      documentId: "attributes",
      baseRevision: 0,
      operations: [
        { op: "setWordParagraph", nodeId: paragraph, properties: { "text-align": "right" } },
      ],
    }),
  );
  let bytes = exportDocx(session).bytes;
  for (let pass = 0; pass < 2; pass++) {
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    for (const value of [
      'paragraph="keep"',
      'property="keep"',
      'alignment="keep"',
      'run="keep"',
      'font="keep"',
      'rsidR="00FF0012"',
    ])
      expect(xml).toContain(value);
    expect(xml).toMatch(/<w:jc[^>]*w:val="right"/);
    expect(xml).not.toContain("transient:native");
    model = openDocument(importDocx(bytes, { documentId: "attributes" }), { kind: "document" });
    bytes = exportDocx(model).bytes;
  }
});

test.each(["pict", "vendor"] as const)(
  "many %s elements recover as a grammar class while preserving adjacent editable text",
  (kind) => {
    const count = 900,
      content =
        kind === "pict"
          ? '<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_s1"/></w:pict>'
          : '<x:widget xmlns:x="urn:vendor"/>';
    const bytes = fixture(
      Array.from(
        { length: count },
        (_, index) =>
          "<w:p><w:r><w:t>前</w:t>" +
          content.replace("_x0000_s1", "_x0000_s" + (1024 + index)) +
          "<w:t>后</w:t></w:r></w:p>",
      ).join(""),
    );
    const result = importDocxWithReport(bytes, {
      documentId: "many-native",
      limits: { maxNodes: 50000 },
    });
    expect(result.report.preserved).toHaveLength(count);
    const model = openDocument(result.files, { kind: "document", limits: { maxNodes: 50000 } });
    expect(mainText(model)).toContain("前\ufffc后");
  },
);

test("property compatibility alternatives stay native properties instead of becoming nested run placeholders", () => {
  const bytes = fixture(
    '<w:p><w:r><w:rPr><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:future"><mc:Choice Requires="x"><x:bold/></mc:Choice><mc:Fallback><w:b/></mc:Fallback></mc:AlternateContent></w:rPr><w:t>可编辑</w:t></w:r></w:p>',
  );
  let model = openDocument(importDocx(bytes, { documentId: "property-alternate" }), {
    kind: "document",
  });
  for (let pass = 0; pass < 2; pass++) {
    expect(mainText(model)).toContain("可编辑");
    expect(mainText(model)).not.toContain("\ufffc");
    const output = exportDocx(model).bytes;
    expect(strFromU8(unzipSync(output)["word/document.xml"]!)).toContain("AlternateContent");
    model = openDocument(importDocx(output, { documentId: "property-alternate" }), {
      kind: "document",
    });
  }
});

test("compact native fragment serialization omits unreferenced root namespaces while preserving required prefixes", () => {
  const doc = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) =>
      body(
        source,
        '<w:p w:rsidR="00123456"><w:pPr><w:jc w:val="left"/><w:keepNext w:val="1"/></w:pPr><w:r><w:t>正文</w:t></w:r></w:p>',
      ).replace(
        "<w:document ",
        '<w:document xmlns:unusedext="urn:unused-extension" ',
      ),
  });
  const imported = importDocx(doc, { documentId: "compact-fragments" });
  const fragmentsRaw = strFromU8(imported.get("assets/native-fragments.json")!);
  expect(fragmentsRaw).toContain("00123456");
  expect(fragmentsRaw).not.toContain("urn:unused-extension");
  expect(fragmentsRaw).not.toContain("drawingml/2006/picture");
  const model = openDocument(imported, { kind: "document" });
  const exported = exportDocx(model).bytes;
  expect(strFromU8(unzipSync(exported)["word/document.xml"]!)).toContain('rsidR="00123456"');
});

test("VML type references and OLE shape aliases follow renumbered native identities", () => {
  let bytes = fixture(
    '<w:p><w:r><w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shapetype id="_x0000_t75" o:spt="75"/><v:shape id="PictureName" o:spid="_x0000_s1025" type="#_x0000_t75"/><o:OLEObject ShapeID="_x0000_s1025"/></w:object></w:r></w:p>',
  );
  for (let pass = 0; pass < 2; pass++) {
    const model = openDocument(importDocx(bytes, { documentId: "vml" }), { kind: "document" });
    bytes = exportDocx(model).bytes;
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!),
      ids: { type?: string; shape?: string; alias?: string; reference?: string; ole?: string } = {};
    const parser = new SaxesParser({ xmlns: true });
    parser.on("opentag", (tag) => {
      const attrs = Object.fromEntries(
        Object.values(tag.attributes).map((attr) => [attr.local, attr.value]),
      );
      if (tag.local === "shapetype") ids.type = attrs.id!;
      if (tag.local === "shape") {
        ids.shape = attrs.id!;
        ids.alias = attrs.spid!;
        ids.reference = attrs.type!;
      }
      if (tag.local === "OLEObject") ids.ole = attrs.ShapeID!;
    });
    parser.write(xml).close();
    expect(ids.shape).not.toBe("PictureName");
    expect(ids.alias).toBe(ids.shape);
    expect(ids.ole).toBe(ids.shape);
    expect(ids.reference).toBe("#" + ids.type);
  }
});

test("valid numeric fitText is preserved instead of being rejected as a malformed Boolean", () => {
  const bytes = fixture(
      '<w:p><w:r><w:rPr><w:fitText w:val="2000" w:id="7"/></w:rPr><w:t>宽度</w:t></w:r></w:p>',
    ),
    model = openDocument(importDocx(bytes, { documentId: "fit-text" }), { kind: "document" });
  expect(mainText(model)).toContain("宽度");
  expect(strFromU8(unzipSync(exportDocx(model).bytes)["word/document.xml"]!)).toMatch(
    /<w:fitText[^>]*w:val="2000"/,
  );
});

test("newly added user comment on property-only native DOCX strips transient dn:comment-reference marker", () => {
  const doc = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) =>
      body(
        source,
        '<w:p w:rsidR="00123456"><w:r><w:t>批注段落</w:t></w:r></w:p>',
      ),
  });
  const imported = openDocument(importDocx(doc, { documentId: "prop-plus-comment" }), {
    kind: "document",
  });
  expect(imported.snapshot().metadata.word?.nativeContent?.fragments.every((f) => f.kind === "property")).toBe(true);
  const paragraphId = [...imported.snapshot().html.matchAll(/<p[^>]*data-node-id="([^"]+)"/g)].find(
    (m) => imported.getNode(m[1]!)?.text.includes("批注段落"),
  )![1]!;
  const session = createDocumentSession(imported);
  try {
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "prop-plus-comment",
        baseRevision: 0,
        operations: [
          {
            op: "addAnnotation",
            annotation: {
              annotationId: "user-comment",
              documentId: "prop-plus-comment",
              baseRevision: 0,
              status: "open",
              anchor: { kind: "node", nodeId: paragraphId },
              instruction: "新增用户批注",
            },
          },
        ],
      }),
    );
    const { bytes, report } = exportDocx(session);
    expect(report.unexportedAnnotations).toEqual([]);
    const documentXml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(documentXml).not.toContain("urn:doffi:transient:native");
    expect(documentXml).not.toContain("comment-reference");
    expect(documentXml).not.toContain("doffiXml");
    expect(documentXml).toContain('rsidR="00123456"');
    const reopened = openDocument(importDocx(bytes, { documentId: "reopen-comment" }), {
      kind: "document",
    });
    expect(reopened.snapshot().annotations).toHaveLength(1);
    expect(reopened.getNode(reopened.snapshot().annotations[0]!.bodyNodeId!)!.text).toBe("新增用户批注");
  } finally {
    session.dispose();
  }
});

test("annotations inside a header textBox survive export despite out-of-order story DOM offsets", () => {
  const doc = mutateDocx("04-styles-sections.docx", {
    "word/document.xml": (source) => {
      const section = source.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/)![0];
      return body(source, '<w:p><w:pPr>' + section + '</w:pPr><w:r><w:t>正文</w:t></w:r></w:p>');
    },
    "word/header1.xml": () =>
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="900000"/><wp:docPr id="1" name="HeaderBox"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="900000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
      '<wps:txbx><w:txbxContent><w:p><w:r><w:t>页眉文本框</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
      '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:hdr>',
  });
  const imported = openDocument(importDocx(doc, { documentId: "header-textbox-comment" }), {
    kind: "document",
  });
  const stories = imported.snapshot().metadata.word!.stories;
  const headerStoryIndex = stories.findIndex((s) => s.kind === "header");
  const textBoxStory = stories.find((s) => s.kind === "textBox")!;
  const textBoxStoryIndex = stories.indexOf(textBoxStory);
  expect(headerStoryIndex).toBeGreaterThan(-1);
  expect(textBoxStoryIndex).toBeGreaterThan(headerStoryIndex);
  const textBoxParagraphId = [...imported.snapshot().html.matchAll(/<p[^>]*data-node-id="([^"]+)"/g)].find(
    (m) => imported.getNode(m[1]!)?.text.includes("页眉文本框"),
  )![1]!;
  const session = createDocumentSession(imported);
  try {
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: "header-textbox-comment",
        baseRevision: 0,
        operations: [
          {
            op: "addAnnotation",
            annotation: {
              annotationId: "hdr-box-ann",
              documentId: "header-textbox-comment",
              baseRevision: 0,
              status: "open",
              anchor: { kind: "node", nodeId: textBoxParagraphId },
              instruction: "页眉文本框批注",
            },
          },
        ],
      }),
    );
    const { bytes, report } = exportDocx(session);
    expect(report.unexportedAnnotations).toEqual([]);
    expect(report.exportedAnnotationIds).toEqual(["hdr-box-ann"]);
    const headerXml = strFromU8(unzipSync(bytes)["word/header1.xml"]!);
    expect(headerXml).toContain("commentRangeStart");
    expect(strFromU8(unzipSync(bytes)["word/comments.xml"]!)).toContain("页眉文本框批注");
  } finally {
    session.dispose();
  }
});

test("exportDocx includes pre-parsed XML nodes in restoreDocxNative maxNodes budget", () => {
  const plainDoc = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) =>
      body(source, "<w:p><w:r><w:t>预算测试</w:t></w:r></w:p>"),
  });
  const nativeDoc = mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (source) =>
      body(
        source,
        '<w:p><w:pPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:tabs>' +
          Array.from({ length: 40 }, (_, i) => `<w:tab w:val="left" w:pos="${(i + 1) * 120}"/>`).join("") +
          "</w:tabs></w:pPr></w:pPrChange></w:pPr><w:r><w:t>预算测试</w:t></w:r></w:p>",
      ),
  });
  const plainModel = openDocument(importDocx(plainDoc, { documentId: "plain-budget" }), { kind: "document" });
  const nativeModel = openDocument(importDocx(nativeDoc, { documentId: "native-budget" }), { kind: "document" });
  const baseline = exportDocx(plainModel);
  let generatedOnlyNodes = 0;
  for (const [name, data] of Object.entries(unzipSync(baseline.bytes))) {
    if (name.endsWith(".xml") || name.endsWith(".rels")) {
      const parser = new SaxesParser({ xmlns: true });
      parser.on("opentag", () => { generatedOnlyNodes++; });
      parser.on("text", () => { generatedOnlyNodes++; });
      parser.write(strFromU8(data)).close();
    }
  }
  expect(exportDocx(plainModel, { limits: { maxNodes: generatedOnlyNodes } }).bytes.byteLength).toBeGreaterThan(0);
  expect(() => exportDocx(nativeModel, { limits: { maxNodes: generatedOnlyNodes } })).toThrowError(
    expect.objectContaining({ code: "ResourceLimitExceeded" }),
  );
});
