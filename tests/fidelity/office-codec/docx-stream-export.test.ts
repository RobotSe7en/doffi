import * as internal from "@doffi/core/internal";
import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { afterEach, expect, it, vi } from "vitest";
import * as core from "@doffi/core";
import { xml as parseXml, W, type XmlNode } from "../../../packages/office/src/ooxml/xml.js";
import * as streamSource from "../../../packages/office/src/docx-stream-source.js";
import { openOpcZipWriter } from "../../../packages/office/src/document-zip.js";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../../packages/office/src/docx-chunk-codec.js";
import { bandTable, body, crossSectionRangesFixture, mutateDocx } from "../shared/regression-fixtures.js";
import { wordNativeContentFixture } from "../shared/word-native-content-fixture.js";
import { rowExceptionFixture } from "../shared/row-exception-fixture.js";
import { nativeThreadDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import { wordProducerDrawingFixture } from "../macos-1to1/word-producer-drawing-fixture.js";
import { rowGapFixture } from "../shared/row-gap-fixture.js";

const documentId = "stream";
const examples = new URL("../../../examples/docx/", import.meta.url);
const sample = (name: string) => new Uint8Array(readFileSync(new URL(name, examples)));
const empty = () =>
  new core.InMemoryChunkStore({
    formatVersion: 2,
    documentId,
    kind: "document",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
const docx = (blocks: string) =>
  mutateDocx("01-text-numbering.docx", { "word/document.xml": (xml) => body(xml, blocks) });
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const referenceExport: import("@doffi/office").DocxChunkExportOptions & { forceAssemble: true } = { forceAssemble: true };
const options = { documentId, streamThresholdBytes: 1, blocksPerChunk: 1 };
afterEach(() => vi.restoreAllMocks());

async function load(bytes: Uint8Array, blocksPerChunk = 1) {
  const store = empty();
  await importDocxToChunkedPackage(bytes, store, { ...options, blocksPerChunk });
  return store;
}
function compare(left: Uint8Array, right: Uint8Array) {
  const a = new Map(Object.entries(unzipSync(left))),
    b = new Map(Object.entries(unzipSync(right)));
  assert.deepEqual([...a.keys()].sort(), [...b.keys()].sort());
  for (const [path, bytes] of a) {
    const other = b.get(path)!;
    if (Buffer.compare(bytes, other) === 0) continue;
    const pos = bytes.findIndex((byte, i) => other[i] !== byte);
    throw new Error(
      path +
        " differs near " +
        pos +
        " streamed " +
        strFromU8(bytes.slice(Math.max(0, pos - 35), pos + 130)) +
        " assembled " +
        strFromU8(other.slice(Math.max(0, pos - 35), pos + 130)),
    );
  }
}
async function equivalent(store: core.InMemoryChunkStore, fallback?: boolean) {
  const assemble = vi.spyOn(internal, "assembleWordPackage"),
    model = vi.spyOn(internal, "openContentModelFromCas");
  const a = await exportChunkedPackageToDocx(store);
  if (fallback !== undefined) {
    expect(assemble).toHaveBeenCalledTimes(Number(fallback));
    expect(model).toHaveBeenCalledTimes(Number(fallback));
    expect(Object.keys(unzipSync(a.bytes))[0] === "word/document.xml").toBe(!fallback);
  }
  vi.restoreAllMocks();
  const b = await exportChunkedPackageToDocx(store, { ...referenceExport });
  assert.deepEqual(a.report, b.report);
  compare(a.bytes, b.bytes);
  await load(a.bytes, 64);
  const xml = strFromU8(unzipSync(a.bytes)["word/document.xml"]!);
  expect(xml).not.toMatch(/dn:|xmlns:dn/);
  return xml;
}
for (const blocks of [1, 64])
  for (const dir of ["", "producer/"]) {
    const names = readdirSync(new URL(dir || ".", examples)).filter((name) => name.endsWith(".docx"));
    it.each(names)("compiles " + dir + "%s at " + blocks + " blocks per chunk", async (name) => {
      await equivalent(await load(sample(dir + name), blocks));
    });
  }
const cases: [string, () => Uint8Array, boolean?][] = [
  ["section ranges", () => crossSectionRangesFixture(), false],
  ["table gaps", () => rowGapFixture()],
  ["table exceptions", () => rowExceptionFixture(3, true)],
  ["comment threads", () => nativeThreadDocxV3Fixture()],
  ["producer drawings", () => wordProducerDrawingFixture()],
  ["native graph", () => wordNativeContentFixture(true), true],
  [
    "main properties",
    () =>
      docx(
        '<w:p w:rsidR="12345678"/>' +
          p("clean") +
          '<w:p w:rsidR="22222222"/><w:sectPr w:rsidSect="11111111"><w:pgNumType w:fmt="chicago"/></w:sectPr>',
      ),
    false,
  ],
  [
    "body root",
    () =>
      mutateDocx("01-text-numbering.docx", {
        "word/document.xml": (xml) =>
          xml.replace("<w:document ", '<w:document w:conformance="transitional" '),
      }),
    false,
  ],
];
it.each(cases)("preserves %s", async (_, bytes, fallback) => {
  await equivalent(await load(bytes()), fallback);
});
it.each(["metadata", "content", "zip"] as const)("cancels export at %s", async (phase) => {
  const store = await load(sample("03-images.docx")),
    signal = { aborted: false };
  await expect(
    exportChunkedPackageToDocx(store, {
      signal,
      onProgress: (p) => {
        signal.aborted = p.phase === phase;
      },
    }),
  ).rejects.toMatchObject({ code: "OperationCancelled" });
});
it("streams a 5,000 row banded table", async () => {
  await equivalent(await load(bandTable(5000), 64), false);
}, 120000);
it("exports and reopens over 50 MiB without an assembled source", async () => {
  const store = await load(docx(p("流式输出".repeat(1024)).repeat(4300)), 64);
  await equivalent(store, false);
}, 120000);
if (process.env.DOFFI_STRESS_DOCX)
  it("streams the authorized original", async () => {
    await equivalent(await load(new Uint8Array(readFileSync(process.env.DOFFI_STRESS_DOCX!)), 64), false);
  }, 120000);

async function edit(
  bytes: Uint8Array,
  blocksPerChunk: number,
  work: (session: core.WordKernelSession, store: core.InMemoryChunkStore, ids: string[]) => Promise<void>,
) {
  const store = await load(bytes, blocksPerChunk);
  const session = core.createWordKernelSession({
    store,
    actorId: "editor",
    allowDirectCommit: true,
    clientOptions: { inlineFallback: true },
  });
  try {
    await session.open();
    const chunks = session.getStyles().word.chunks.map((d) => d.chunkId);
    await session.ensureChunksLoaded(chunks);
    const ids = chunks.flatMap((id) => session.getChunk(id)!.blocks.map((n) => n.nodeId));
    await work(session, store, ids);
  } finally {
    await session.dispose();
  }
}

it("splits one chunk into sections, inserts an implicit table body and removes the break", async () => {
  await edit(docx(p("beforeafter") + p("end")), 64, async (s, store, ids) => {
    const next = await s.insertSectionBreak(ids[0]!, 6, "nextPage");
    await equivalent(store, false);
    await s.insertTable(ids[0]!, 2, 2);
    await equivalent(store, false);
    await s.removeSectionBreak(next.sectionId);
    await equivalent(store, false);
  });
});
it("projects a live body-owned header and footnote and retires the header", async () => {
  await edit(docx(p("plain")), 1, async (s, store, ids) => {
    const sectionId = s.getStyles().word.metadata.sections[0]!.sectionId;
    await s.insertWordStory(sectionId, "header", "default", "heading");
    await s.insertNote(ids[0]!, 1, "footnote", "my note");
    await equivalent(store, false);
    await s.removeWordStory({ sectionId, kind: "header", variant: "default" });
    await equivalent(store, false);
  });
});
it("joins cross-chunk paragraph continuations and remaps an annotation in the tail", async () => {
  await edit(docx(p("one") + p("two") + p("last")), 1, async (s, store, ids) => {
    await s.addAnnotation(await s.createTextAnchor(ids[1]!, 0, 2), "tail");
    await s.mergeParagraphs(ids[0]!, ids[1]!);
    await equivalent(store, false);
  });
});
const png = new Uint8Array(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=",
    "base64",
  ),
);
const tabParagraph = (text: string) =>
  '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>' +
  "<w:r><w:tab/><w:t>" +
  text +
  "</w:t></w:r></w:p>";
const withHeader = (main: string, header: string) =>
  mutateDocx("04-styles-sections.docx", {
    "word/document.xml": (source) => body(source, main + source.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/)![0]),
    "word/header1.xml": () => '<w:hdr xmlns:w="' + W + '">' + header + "</w:hdr>",
    "word/footer1.xml": () => '<w:ftr xmlns:w="' + W + '">' + p("footer") + "</w:ftr>",
  });
const tabStops = (defaultInterval: number): core.WordTabStops => ({
  defaultInterval,
  stops: [{ position: defaultInterval + 6, alignment: "right", leader: "dot" }],
});

it("keeps a complex page field in a block content control across both export paths", async () => {
  const control =
    '<w:sdt><w:sdtPr><w:id w:val="-1"/></w:sdtPr><w:sdtContent><w:p>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>';
  const store = await load(withHeader(p("body"), control + p("after")));
  await equivalent(store, false);
  const parts = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
  const header = strFromU8(parts["word/header1.xml"]!);
  expect(header).toMatch(/<w:sdt>[\s\S]*PAGE[\s\S]*>2<[^]*<\/w:sdt>/);
  expect(header.match(/<w:fldChar /g)).toHaveLength(3);
});

it("overrides imported body and header tabs before and after checkpoints", async () => {
  await edit(withHeader(tabParagraph("body"), tabParagraph("header")), 1, async (s, store) => {
    const targets = s
      .getStyles()
      .word.chunks.flatMap(({ chunkId }) =>
        [...s.getChunk(chunkId)!.nodes.values()]
          .filter((n) => n.textRange && (n.text?.includes("body") || n.text?.includes("header")))
          .map((n) => n.nodeId),
      );
    expect(targets).toHaveLength(2);
    for (const interval of [72, 48]) {
      await s.setParagraphTabStops(targets, tabStops(interval));
      const xml = await equivalent(store, false);
      expect(xml).toContain('w:pos="' + (interval + 6) * 20 + '"');
      await s.flush();
      await equivalent(store, false);
      const parts = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
      expect(strFromU8(parts["word/settings.xml"]!)).toContain(
        '<w:defaultTabStop w:val="' + interval * 20 + '"',
      );
      expect(strFromU8(parts["word/header1.xml"]!)).toContain('w:pos="' + (interval + 6) * 20 + '"');
    }
  });
});

it.each(["remove", "merge"])("discards retired tabs after paragraph %s", async (action) => {
  await edit(docx(p("head") + tabParagraph("tail") + p("end")), 1, async (s, store, ids) => {
    await s.setParagraphTabStops(ids[1]!, tabStops(72));
    await s.flush();
    if (action === "remove") await s.removeNode(ids[1]!);
    else await s.mergeParagraphs(ids[0]!, ids[1]!);
    await s.setParagraphTabStops(ids[0]!, tabStops(48));
    expect(await equivalent(store, false)).not.toContain('w:pos="1560"');
    await s.flush();
    await equivalent(store, false);
  });
});

it("chooses the winning tab register by clock, actor and index, independent of arrival order", async () => {
  await edit(docx(tabParagraph("body")), 1, async (s, store, ids) => {
    const { chunkId, rootNodeId } = s.getStyles().word.chunks[0]!;
    const kernel = core.createDocumentKernel({ actorId: "peer" });
    const versions = [
      [2, "b", 2, 72],
      [2, "b", 1, 50],
      [2, "a", 4, 40],
      [1, "z", 5, 36],
    ] as const;
    const ops = versions.map(([versionClock, versionActor, index, defaultInterval]) =>
      kernel.createLocalOp(chunkId, {
        kind: "map-set",
        nodeId: rootNodeId,
        key: "record:tabs:peer-" + index,
        value: {
          field: "tabs",
          versionClock,
          versionActor,
          index,
          value: {
            paragraphNodeId: ids[0]!,
            defaultInterval,
            stops: [{ position: defaultInterval, alignment: "left", leader: "none" }],
          },
        },
      }),
    );
    await store.writeChunkDelta(chunkId, core.encodeOpLogFrame(ops));
    expect(await equivalent(store, false)).toContain('w:pos="1440"');
  });
});

it.each([{ versionClock: -1 }, { versionClock: NaN }, { versionActor: 7 }])(
  "rejects an invalid version on a dead tab register (%o)",
  async (version) => {
    const store = await load(docx(p("safe")));
    project((view) => ({
      ...view,
      records: [
        ...view.records,
        {
          field: "tabs",
          index: 1,
          ...version,
          value: { paragraphNodeId: "gone", defaultInterval: 36, stops: [] },
        } as core.WordRecord,
      ],
    }));
    await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({
      code: "InvalidDocument",
      message: "Invalid Word definition version.",
    });
  },
);

function stealTabs(owner: string, paragraphNodeId: string) {
  project((view) =>
    view.chunkId !== owner
      ? view
      : {
          ...view,
          records: [
            ...view.records,
            {
              field: "tabs",
              index: 100,
              value: { paragraphNodeId, defaultInterval: 36, stops: [] },
            },
          ],
        },
  );
}
it("rejects an auxiliary tab register targeting a body paragraph", async () => {
  await edit(withHeader(p("body"), p("header")), 1, async (s, store, ids) => {
    const aux = s.getStyles().word.chunks.find((d) => d.sectionIndex === undefined)!;
    stealTabs(aux.chunkId, ids[0]!);
    await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
  });
});
it.each([1, 2])("rejects a continuation tail stealing its head's tabs at block size %i", async (size) => {
  const text = size === 1 ? ["head", "tail"] : ["first", "head", "tail", "sibling"];
  await edit(docx(text.map(p).join("")), size, async (s, store, ids) => {
    const head = ids[size - 1]!;
    await s.mergeParagraphs(head, ids[size]!);
    stealTabs(s.getStyles().word.chunks[1]!.chunkId, head);
    await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
  });
});

it("joins a three-chunk chain with run properties, image, link, footnote and a tail sibling", async () => {
  const tail = '<w:p><w:r w:rsidRPr="12345678"><w:t>last</w:t></w:r></w:p>';
  const bytes = docx(p("first") + p("head") + p("middle") + p("remove") + tail + p("sibling"));
  await edit(bytes, 2, async (s, store, ids) => {
    await s.removeNode(ids[3]!);
    await s.formatText(ids[2]!, 0, 6, { hyperlink: "https://example.com/test" });
    await s.insertNote(ids[4]!, 4, "footnote", "continued note");
    await s.insertImage(ids[4]!, 0, png, "image/png");
    await s.mergeParagraphs(ids[1]!, ids[2]!);
    await s.mergeParagraphs(ids[1]!, ids[4]!);
    const xml = await equivalent(store, false);
    for (const token of [
      'w:rsidRPr="12345678"',
      "<w:footnoteReference",
      "<w:drawing",
      "<w:hyperlink",
      "sibling",
    ])
      expect(xml).toContain(token);
  });
});

it("preserves tabs in a textbox story owned by the continuation tail", async () => {
  await edit(docx(p("head") + p("tail")), 1, async (s, store, ids) => {
    await s.insertWordDrawing(ids[1]!, 1, {
      geometry: { x: 20, y: 20, width: 90, height: 40, rotation: 0, flipH: false, flipV: false },
      layout: { mode: "floating", horizontal: "column", vertical: "paragraph", wrap: "none" },
      object: { kind: "textBox", text: "box story" },
    });
    const chunkId = s.getStyles().word.chunks[1]!.chunkId;
    const paragraph = [...s.getChunk(chunkId)!.nodes.values()].find((n) => n.text?.includes("box story"))!;
    await s.setParagraphTabStops(paragraph.nodeId, tabStops(72));
    await s.mergeParagraphs(ids[0]!, ids[1]!);
    expect(await equivalent(store, false)).toMatch(/<w:txbxContent>[\s\S]*w:pos="1560"/);
  });
});

it("rescans a simple first chunk for a node-set comment stored on the last chunk", async () => {
  await edit(docx(p("A😀") + p("B")), 1, async (s, store, ids) => {
    const [first, last] = s.getStyles().word.chunks;
    const chunkId = last!.chunkId;
    const kernel = core.createDocumentKernel({ actorId: "annotator" });
    const op = kernel.createLocalOp(chunkId, {
      kind: "map-set",
      nodeId: "annotation:later",
      key: "annotation",
      value: {
        annotationId: "later",
        body: "back reference",
        chunkId,
        status: "open",
        anchor: { kind: "node-item", nodeId: ids[1]! },
        original: {
          annotationId: "later",
          documentId,
          baseRevision: 0,
          status: "open",
          instruction: "back reference",
          anchor: { kind: "node-set", nodeIds: ids },
        },
      },
    });
    await store.writeChunkDelta(chunkId, core.encodeOpLogFrame([op]));
    const read = store.readChunk.bind(store);
    let reads = 0,
      builds = 0;
    const build = streamSource.buildChunkSource;
    vi.spyOn(streamSource, "buildChunkSource").mockImplementation((...args) => {
      if (args[0][0]?.nodeId === ids[0]) builds++;
      return build(...args);
    });
    vi.spyOn(store, "readChunk").mockImplementation((id) => {
      if (id === first!.chunkId) reads++;
      return read(id);
    });
    expect(await equivalent(store, false)).toMatch(
      /commentRangeStart[\s\S]*A😀[\s\S]*B[\s\S]*commentRangeEnd/,
    );
    // Initial fast probe, targeted rescan, then emission. Only the latter two build trees.
    expect(reads).toBe(3);
    expect(builds).toBe(2);
  });
});

it("drops the surviving header bookmark marker when one endpoint is deleted", async () => {
  const header =
    '<w:p><w:bookmarkStart w:id="1" w:name="old"/><w:r><w:t>start</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>end</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
  await edit(withHeader(p("body"), header), 1, async (s, store) => {
    const nodes = s
      .getStyles()
      .word.chunks.flatMap(({ chunkId }) => [...s.getChunk(chunkId)!.nodes.values()]);
    const end = nodes.find((n) => n.text?.includes("end"))!;
    await s.removeNode(end.nodeId);
    await equivalent(store, false);
  });
});

it("recompiles external marks, style splits, field caches and revision decisions", async () => {
  await edit(docx(p("abcdef") + p("last")), 1, async (s, store, ids) => {
    await s.formatText(ids[0]!, 1, 4, { hyperlink: "https://example.com", bold: true });
    await s.insertToc(ids[1]!, 0);
    await equivalent(store, false);
    await s.formatText(ids[0]!, 2, 3, { hyperlink: null });
    await equivalent(store, false);
  });
  await edit(sample("08-comments-revisions.docx"), 1, async (s, store) => {
    await s.reviewRevisions("all", "accept");
    await equivalent(store, false);
  });
});
it("resolves a cross-chunk comment on both sides of a section edit", async () => {
  const bytes = mutateDocx("08-comments-revisions.docx", {
    "word/document.xml": (xml) =>
      body(
        xml,
        '<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>first</w:t></w:r></w:p>' +
          p("middle") +
          '<w:p><w:r><w:t>last</w:t></w:r><w:commentRangeEnd w:id="0"/></w:p><w:p><w:r><w:commentReference w:id="0"/></w:r></w:p>',
      ),
  });
  await edit(bytes, 1, async (s, store, ids) => {
    await equivalent(store, false);
    await s.insertSectionBreak(ids[1]!, 2, "continuous");
    await equivalent(store, false);
  });
});
it("keeps native properties on an otherwise empty section", async () => {
  const xml = await equivalent(
    await load(
      docx('<w:p><w:pPr><w:sectPr w:rsidSect="12345678"/></w:pPr></w:p><w:sectPr w:rsidSect="87654321"/>'),
    ),
    false,
  );
  expect(xml).toContain('w:rsidSect="12345678"');
  expect(xml).toContain('w:rsidSect="87654321"');
});
it("does not retain native identity or reference markers for a small-part-only residual", async () => {
  for (const name of ["03-images.docx", "08-comments-revisions.docx"]) {
    const bytes = mutateDocx(name, {
      "word/styles.xml": (xml) => xml.replace("<w:styles ", '<w:styles w:rsid="AAAA0000" '),
    });
    await equivalent(await load(bytes), false);
  }
});

async function updateShared(store: core.InMemoryChunkStore, edit: (word: core.WordMetadata) => void) {
  const { tokens, themeCss } = await store.readStyles();
  const shared = structuredClone(core.readWordStyles(tokens, themeCss).word);
  edit(shared.metadata.word as core.WordMetadata);
  await store.writeStyles(core.setWordStyles(tokens, themeCss, shared).tokens, themeCss);
}
it.each(["03-images.docx", "08-comments-revisions.docx"])(
  "suppresses every main marker in a property-only package with %s",
  async (name) => {
    const store = await load(sample(name));
    await updateShared(store, (word) => {
      word.nativeContent = { mainPart: "word/document.xml", parts: [], fragments: [], relationships: [] };
    });
    await equivalent(store, false);
  },
);

it("writes a foreign namespace locally without repeating the standard declarations", async () => {
  const bytes = docx(
    p("one") +
      '<w:p xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" w15:collapsed="1"><w:r><w:t>two</w:t></w:r></w:p>' +
      p("three"),
  );
  const store = await load(bytes),
    a = await exportChunkedPackageToDocx(store),
    b = await exportChunkedPackageToDocx(store, { ...referenceExport });
  const xml = strFromU8(unzipSync(a.bytes)["word/document.xml"]!);
  expect(Object.keys(unzipSync(a.bytes))[0]).toBe("word/document.xml");
  expect(xml.match(/xmlns:w=/g)).toHaveLength(1);
  expect(xml).toContain("xmlns:w15=");
  expect(xml).not.toMatch(/xmlns:dn|dn:/);
  assert.deepEqual(a.report, b.report);
  function expanded(n: XmlNode | string): unknown {
    return typeof n === "string"
      ? n
      : [
          n.uri,
          n.name,
          new Map([...n.attrs].filter(([name]) => !name.startsWith("http://www.w3.org/2000/xmlns/ "))),
          n.content.map(expanded),
        ];
  }
  const normalized = (bytes: Uint8Array) =>
    new Map(
      Object.entries(unzipSync(bytes)).map(([path, raw]) => [
        path,
        path === "word/document.xml" ? expanded(parseXml(raw, path, internal.readLimits(), { nodes: 0 })) : raw,
      ]),
    );
  assert.deepEqual(normalized(a.bytes), normalized(b.bytes));
  const props = async (bytes: Uint8Array) => {
    const reopened = await load(bytes),
      { tokens, themeCss } = await reopened.readStyles();
    return core.readWordStyles(tokens, themeCss).word.metadata;
  };
  assert.deepEqual(await props(a.bytes), await props(b.bytes));
});

it("does not read an erased picture and defers a reused image exactly once", async () => {
  await edit(docx(p("Q") + p("Z")), 1, async (s, store, ids) => {
    for (const id of ids) await s.insertImage(id, 0, png, "image/png");
    await s.flush();
    const get = vi.spyOn(store, "readRange");
    const result = await exportChunkedPackageToDocx(store);
    expect(get).toHaveBeenCalledTimes(1);
    expect(Object.keys(unzipSync(result.bytes)).filter((path) => path.includes("/media/"))).toHaveLength(1);
    for (const id of ids) await s.deleteText(id, 0, 1);
    get.mockClear();
    await exportChunkedPackageToDocx(store);
    expect(get).not.toHaveBeenCalled();
  });
});
it("checks short reads and raster signatures when flushing the archive", async () => {
  const store = await load(sample("03-images.docx")),
    read = store.readRange.bind(store);
  vi.spyOn(store, "readRange")
    .mockResolvedValueOnce(new Uint8Array())
    .mockImplementation(async (...args) => {
      const bytes = await read(...args);
      bytes[0] = 0;
      return bytes;
    });
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "AssetUnavailable" });
  await expect(exportChunkedPackageToDocx(store)).rejects.toThrow(/raster/);
});
it("rejects cycles in shared style definitions", async () => {
  const store = await load(sample("01-text-numbering.docx"));
  await updateShared(store, (word) => {
    const item = word.styles[0]!;
    item.basedOn = item.styleId;
  });
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
});

function project(transform: (view: core.WordChunkView) => core.WordChunkView) {
  const real = core.projectWordChunk;
  vi.spyOn(core, "projectWordChunk").mockImplementation((...args) => transform(real(...args)));
}
it.each(["script", "onclick", "data-node-id", "control", "surrogate", "javascript:", "width", "xmlns:a"])(
  "rejects a corrupt projected %s",
  async (key) => {
    const store = await load(docx(p("safe")));
    project((view) => {
      const n = view.blocks[0]!;
      const runs = n.runs!.map((r) => ({
        ...r,
        ...(key === "javascript:" ? { marks: { hyperlink: "javascript:alert(1)" } } : {}),
        ...(key === "control" ? { text: "a\u0001" } : key === "surrogate" ? { text: "\ud800" } : {}),
      }));
      const attributes = {
        ...n.attributes,
        ...(["onclick", "data-node-id", "width", "xmlns:a"].includes(key)
          ? { [key]: key === "data-node-id" ? "" : "unsafe" }
          : {}),
      };
      return {
        ...view,
        blocks: [{ ...n, tagName: key === "script" ? "script" : n.tagName, attributes, runs }],
      };
    });
    await expect(exportChunkedPackageToDocx(store)).rejects.toBeInstanceOf(core.DocumentError);
  },
);
it.each(["tables", "tabs"])("rejects a %s record stolen from another chunk", async (field) => {
  const store = await load(docx(p("first") + p("second")));
  const { tokens, themeCss } = await store.readStyles(),
    desc = core.readWordStyles(tokens, themeCss).word.chunks;
  const id = desc[1]!.topNodeIds[0]!;
  project((view) =>
    view.chunkId === desc[0]!.chunkId
      ? {
          ...view,
          records: [
            ...view.records,
            {
              field,
              index: 100,
              value:
                field === "tabs"
                  ? { paragraphNodeId: id, stops: [], defaultInterval: 36 }
                  : { nodeId: id, grid: [12] },
            },
          ],
        }
      : view,
  );
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
});

it("preserves an unreviewed section change and accepts a review", async () => {
  const before = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
  const bytes = docx(
    p("tracked") +
      '<w:sectPr><w:pgSz w:w="11520" w:h="16000"/><w:sectPrChange w:id="9" w:author="Reviewer">' +
      before +
      "</w:sectPrChange></w:sectPr>",
  );
  await edit(bytes, 1, async (s, store) => {
    const xml = await equivalent(store, false);
    expect(xml).toContain("w:sectPrChange");
    await s.reviewRevisions("all", "reject");
    expect(await equivalent(store, false)).not.toContain("w:sectPrChange");
  });
});
it("restores sharded main properties across clean chunks and reports unattached owners", async () => {
  const bytes = docx(
    Array.from(
      { length: 12 },
      (_, i) => '<w:p w:rsidR="00000001"><w:r><w:t>' + i + "</w:t></w:r></w:p>" + p("plain"),
    ).join(""),
  );
  const store = await load(bytes);
  const xml = await equivalent(store, false);
  expect(xml.match(/w:rsidR=/g)).toHaveLength(12);
  project((view) => ({
    ...view,
    records: view.records.map((r) =>
      r.field !== "nativeFragments"
        ? r
        : { ...r, value: { ...(r.value as Record<string, core.KernelValue>), ownerName: "missing" } },
    ),
  }));
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({
    code: "ExportFailed",
    details: [{ code: "UnattachedNativeContent" }],
  });
});

it("emits editable charts next to body-owned text boxes and bound connectors", async () => {
  await edit(docx(p("drawing") + p("chart")), 1, async (s, store, ids) => {
    const geometry = { x: 20, y: 20, width: 90, height: 40, rotation: 0, flipH: false, flipV: false };
    const layout = { mode: "floating", horizontal: "column", vertical: "paragraph", wrap: "none" } as const;
    const a = await s.insertWordDrawing(ids[0]!, 0, {
      geometry,
      layout,
      object: { kind: "shape", preset: "rect" },
    });
    const b = await s.insertWordDrawing(ids[0]!, 1, {
      geometry: { ...geometry, x: 240 },
      layout,
      object: { kind: "textBox", text: "story" },
    });
    const connector = {
      routing: "straight",
      startNodeId: a,
      endNodeId: b,
      startSite: 3,
      endSite: 1,
    } as const;
    await s.insertWordDrawing(ids[0]!, 2, { geometry, layout, object: { kind: "connector", connector } });
    // The native canvas is a paragraph. Separate paragraphs may not be bound.
    await expect(
      s.insertWordDrawing(ids[1]!, 0, { geometry, layout, object: { kind: "connector", connector } }),
    ).rejects.toThrow();
    await s.insertWordDrawing(ids[1]!, 0, {
      geometry,
      layout: { mode: "inline" },
      object: {
        kind: "chart",
        chart: {
          kind: "column",
          title: "季度",
          legend: "right",
          showLabels: true,
          categories: ["Q1", "Q2"],
          series: [{ seriesId: "s1", name: "sales", values: [1, 3], color: "#2266AA" }],
        },
      },
    });
    const xml = await equivalent(store, false);
    expect(xml).toContain("w:txbxContent");
    expect(xml).toContain("c:chart");
  });
});
it("enforces global note identity across locally valid chunks", async () => {
  await edit(docx(p("a") + p("b")), 1, async (s, store, ids) => {
    for (const id of ids) await s.insertNote(id, 0, "footnote", id);
    let first: string | undefined;
    project((view) => ({
      ...view,
      records: view.records.map((r) => {
        if (r.field !== "noteReferences") return r;
        const value = r.value as Record<string, core.KernelValue>;
        first ??= String(value.noteId);
        return { ...r, value: { ...value, noteId: first } };
      }),
    }));
    await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
  });
});
it("rejects cyclic field instructions", async () => {
  const store = await load(sample("07-fields.docx"));
  project((view) => ({
    ...view,
    records: view.records.map((r) => {
      if (r.field !== "fields") return r;
      const v = r.value as Record<string, core.KernelValue>;
      return { ...r, value: { ...v, instructionFields: [{ fieldNodeId: String(v.nodeId), offset: 0 }] } };
    }),
  }));
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
});
it("reserves opaque descendant IDs before allocating mark and field cache wrappers", () => {
  const leaf = { kind: "element" as const, tagName: "span", attributes: {}, children: [] };
  const source = {
    ...leaf,
    attributes: { class: "sdk-field-lines", "data-node-id": "f", style: "width:100%" },
    children: [leaf, leaf],
  };
  const node: core.WordNodeView = {
    nodeId: "p",
    kind: "paragraph",
    tagName: "p",
    properties: {},
    attributes: { "data-node-id": "p" },
    children: [],
    runs: [
      {
        from: 0,
        to: 1,
        text: "\ufffc",
        marks: { bold: true },
        path: [],
        embed: { itemId: { actor: "a", seq: 1 }, kind: "field", path: [], source },
      },
    ],
  };
  const allocated = new Set<string>(),
    baseReservedIds = new Set(["p-v3-0", "f-v3cache.0"]);
  core.walkWordNode(node, { enter() {}, leave() {}, text() {}, chunks() {} }, { baseReservedIds, allocated });
  expect([...allocated]).toEqual(["f-v3cache.0-1", "f-v3cache.1", "p-v3-0-1"]);
  expect(baseReservedIds.size).toBe(2);
});

it("keeps a revision alias after an interrupted source path in the original ID order", async () => {
  const bytes = docx(
    '<w:p><w:ins w:author="A" w:id="1"><w:r><w:t>abc</w:t></w:r></w:ins></w:p>' +
      '<w:p><w:ins w:author="B" w:id="2"><w:r><w:t>xyz</w:t></w:r></w:ins></w:p>',
  );
  const store = await load(bytes);
  project((view) => {
    const n = view.blocks[0]!,
      original = n.runs![0]!;
    const r = {
      ...original,
      path: original.path.map((item) =>
        item.tagName === "ins"
          ? { ...item, attributes: { ...item.attributes, "data-word-revision": "insert" } }
          : item,
      ),
    };
    const runs = [
      { ...r, text: "a", from: 0, to: 1 },
      { ...r, text: "b", from: 1, to: 2, path: [] },
      { ...r, text: "c", from: 2, to: 3 },
    ];
    const node = { ...n, runs };
    return { ...view, blocks: [node], nodes: new Map(view.nodes).set(node.nodeId, node) };
  });
  const a = await exportChunkedPackageToDocx(store),
    b = await exportChunkedPackageToDocx(store, { ...referenceExport });
  compare(a.bytes, b.bytes);
  const xml = strFromU8(unzipSync(a.bytes)["word/document.xml"]!);
  expect(xml.match(/<w:ins /g)).toHaveLength(4);
  expect(Object.keys(unzipSync(a.bytes))[0]).toBe("word/document.xml");
  vi.restoreAllMocks();
  await load(a.bytes);
});
it("shares the CSS limit across chunks without rebilling comment probes", async () => {
  const store = await load(sample("08-comments-revisions.docx"));
  let lo = 1,
    hi = 25000;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    try {
      await exportChunkedPackageToDocx(store, { ...referenceExport, limits: { maxCssNodes: mid } });
      hi = mid;
    } catch (e) {
      expect(e).toMatchObject({ code: "ResourceLimitExceeded" });
      lo = mid + 1;
    }
  }
  const limits = { maxCssNodes: hi };
  compare(
    (await exportChunkedPackageToDocx(store, { limits })).bytes,
    (await exportChunkedPackageToDocx(store, { limits, ...referenceExport })).bytes,
  );
});
it("rejects a drawing whose text story recursively owns it", async () => {
  await edit(docx(p("textbox")), 1, async (s, store, ids) => {
    const geometry = { x: 0, y: 0, width: 100, height: 50, rotation: 0, flipH: false, flipV: false },
      layout = { mode: "inline" as const };
    const id = await s.insertWordDrawing(ids[0]!, 0, {
      geometry,
      layout,
      object: { kind: "textBox", text: "story" },
    });
    const drawing = s.getDrawings().find((d) => d.nodeId === id)!;
    if (drawing.kind !== "textBox") throw Error("Missing text box");
    const story = s.getStyles().word.metadata.word!.stories.find((st) => st.storyId === drawing.textStoryId)!;
    const paragraph = s.getChunk("s0.c0")!.nodes.get(story.rootNodeId)!.children[0]!;
    const nested = await s.insertWordDrawing(paragraph.nodeId, 0, {
      geometry,
      layout,
      object: { kind: "textBox", text: "inner" },
    });
    project((view) => ({
      ...view,
      records: view.records.map((r) => {
        const v = r.value as Record<string, core.KernelValue>;
        if (r.field !== "drawings" || v.nodeId !== nested) return r;
        return { ...r, value: { ...v, textStoryId: drawing.textStoryId } };
      }),
    }));
    await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "InvalidDocument" });
  });
});

it.each(["background", "identity", "inherit"])(
  "restarts safely for %s outside local property restoration",
  async (mode) => {
    const store = await load(docx(p("safe") + p("later")));
    const { tokens, themeCss } = await store.readStyles(),
      styles = core.readWordStyles(tokens, themeCss);
    const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const path = "assets/special.xml",
      mainPart = "word/document.xml",
      nodeId = styles.word.chunks[1]!.topNodeIds[0]!;
    const bytes = new TextEncoder().encode(
      mode === "background"
        ? '<w:background xmlns:w="' + w + '" w:color="ABCDEF"/>'
        : mode === "identity"
          ? '<w:pPr xmlns:w="' + w + '"><w:pPrChange w:id="0" w:author="x"><w:pPr/></w:pPrChange></w:pPr>'
          : '<w:p xmlns:w="' + w + '" w:rsidR="11223344"/>',
    );
    const ref = await store.putAsset(bytes, "application/xml");
    const word = structuredClone(styles.word.metadata.word) as core.WordMetadata;
    word.nativeContent = {
      mainPart,
      parts: [],
      relationships: [],
      fragments: [
        {
          sourcePart: mainPart,
          assetPath: path,
          nativeId: "frag1",
          label: "special",
          ownerName: mode === "background" ? "document" : "p",
          ...(mode === "background" ? {} : { nodeId }),
          propertyPath: [],
          kind: "property",
        },
      ],
    };
    if (mode === "inherit")
      word.revisions.push({
        nodeId,
        sourceId: "3",
        kind: "format",
        property: "paragraph",
        before: { inheritNativeProperties: true },
      });
    const next = core.setWordStyles(tokens, themeCss, {
      ...styles.word,
      metadata: { ...styles.word.metadata, word },
      assets: {
        ...styles.word.assets,
        [path]: { path, sha256: ref.sha256, mimeType: "application/xml", byteLength: bytes.length },
      },
    });
    await store.writeStyles(next.tokens, themeCss);
    await equivalent(store, true);
  },
);

it("reserves main revision identities before reattaching header and footer properties", async () => {
  const store = await load(
    mutateDocx("04-styles-sections.docx", {
      "word/document.xml": (source) =>
        body(
          source,
          '<w:p><w:ins w:id="2" w:author="A"><w:r><w:t>new</w:t></w:r></w:ins></w:p>' +
            source.match(/<w:sectPr>[\s\S]*?<\/w:sectPr>/)![0],
        ),
      "word/header1.xml": () => '<w:hdr xmlns:w="' + W + '">' + p("head") + "</w:hdr>",
      "word/footer1.xml": () => '<w:ftr xmlns:w="' + W + '">' + p("foot") + "</w:ftr>",
    }),
  );
  const { tokens, themeCss } = await store.readStyles();
  const styles = core.readWordStyles(tokens, themeCss);
  const word = structuredClone(styles.word.metadata.word) as core.WordMetadata;
  const path = "assets/change.xml";
  const bytes = new TextEncoder().encode(
    '<w:rPrChange xmlns:w="' + W + '" w:author="A" w:id="0"><w:rPr><w:b/></w:rPr></w:rPrChange>',
  );
  const ref = await store.putAsset(bytes, "application/xml");
  word.nativeContent = {
    mainPart: "word/document.xml",
    parts: [],
    relationships: [],
    fragments: (["header", "footer"] as const).map((kind) => ({
      sourcePart: "word/" + kind + "1.xml",
      nativeId: "frag-" + kind,
      label: kind,
      kind: "property",
      nodeId: word.stories.find((s) => s.kind === kind)!.rootNodeId,
      ownerName: kind === "header" ? "hdr" : "ftr",
      propertyPath: ["p", "r", "rPr"].map((name) => W + " " + name),
      assetPath: path,
    })),
  };
  const next = core.setWordStyles(tokens, themeCss, {
    ...styles.word,
    metadata: { ...styles.word.metadata, word },
    assets: {
      ...styles.word.assets,
      [path]: { path, sha256: ref.sha256, mimeType: "application/xml", byteLength: bytes.length },
    },
  });
  await store.writeStyles(next.tokens, themeCss);
  await equivalent(store, false);
  const parts = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
  const ids = Object.keys(parts)
    .filter((path) => /^word\/(?:document|header\d+|footer\d+)\.xml$/.test(path))
    .map((path) => strFromU8(parts[path]!).match(/<w:(?:ins|rPrChange)\b[^>]*\bw:id="(\d+)"/)![1]);
  expect(new Set(ids).size).toBe(3);
});

it("enforces exclusive ZIP entry ownership and incremental output budgets", async () => {
  const writer = openOpcZipWriter({}, async () => {});
  const entry = writer.openStream("word/document.xml");
  const bytes = new Uint8Array([1, 2, 3]);
  expect(() => writer.openStream("second.xml")).toThrow();
  await expect(writer.addPart("second.xml", bytes)).rejects.toMatchObject({ code: "InvalidDocument" });
  expect(() => writer.finish()).toThrow();
  entry.push(bytes);
  entry.end();
  expect(() => entry.push(bytes)).toThrow();
  await writer.addPart("image.png", bytes);
  expect(unzipSync(writer.finish())).toEqual({ "word/document.xml": bytes, "image.png": bytes });
  for (const options of [
    { maxZipBytes: 1 },
    { limits: { maxPackageBytes: 5 } },
    { limits: { maxFiles: 1 } },
    { limits: { maxFileBytes: 2 } },
  ]) {
    const write = async () => {
      const archive = openOpcZipWriter(options, async () => {});
      const part = archive.openStream("word/document.xml");
      part.push(bytes.subarray(0, 1));
      part.push(bytes.subarray(1));
      part.end();
      await archive.addPart("image.png", bytes);
      archive.finish();
    };
    await expect(write()).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  }
});

it("keeps an East Asian title's direct face distinct from the direct Latin font", async () => {
  const run = '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Arial" w:eastAsia="SimHei"/></w:rPr>';
  const xml = await equivalent(await load(docx("<w:p>" + run + "<w:t>章节标题</w:t></w:r></w:p>")));
  expect(xml).toContain('w:eastAsia="SimHei"');
  expect(xml).not.toContain('w:eastAsia="Times New Roman"');
});
