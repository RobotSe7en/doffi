import assert from "node:assert/strict";
import { readFileSync, readdirSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterEach, expect, it, vi } from "vitest";
import * as zip from "../src/document-zip.js";
import * as core from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../src/docx-chunk-codec.js";
import { body, crossSectionRangesFixture, mutateDocx } from "./regression-fixtures.js";
import { wordNativeContentFixture } from "./word-native-content-fixture.js";
import { rowExceptionFixture } from "./row-exception-fixture.js";
import { nativeThreadDocxV3Fixture } from "./docx-v3-complete-fixture.js";
import { wordProducerDrawingFixture } from "../../../tests/office-parity-v3/word-producer-drawing-fixture.js";
import { rowGapFixture } from "./row-gap-fixture.js";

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
const options = { documentId, streamThresholdBytes: 1, blocksPerChunk: 1 };
afterEach(() => vi.restoreAllMocks());

async function read(bytes: Uint8Array, threshold = 1, capacity = 1) {
  const store = empty(),
    phases = new Set<string>();
  const result = await importDocxToChunkedPackage(bytes, store, {
    documentId,
    blocksPerChunk: capacity,
    streamThresholdBytes: threshold,
    onProgress: (event) => phases.add(event.phase),
  });
  const { tokens, themeCss } = await store.readStyles();
  const styles = core.readWordStyles(tokens, themeCss);
  async function view(id: string) {
    const kernel = core.createDocumentKernel({ actorId: "compare" });
    kernel.loadDecodedChunk(core.decodeChunkSnapshot((await store.readChunk(id)).snapshot!));
    return core.projectWordChunk(kernel.projectChunk(id), styles);
  }
  return { ...result, store, styles, view, phases };
}

// Fragment containers can be split at different boundaries. Compare the
// actual exported native parts as well as every chunk's projected contents.
function canonical(view: core.WordChunkView) {
  return JSON.parse(
    JSON.stringify(view, (_, value) => {
      if (value instanceof Map) return [...value];
      if (typeof value?.assetPath === "string" && /^assets\/native-fragments/.test(value.assetPath))
        return { ...value, assetPath: "shard", sha256: undefined };
      return value;
    }),
  );
}
async function equivalent(bytes: Uint8Array, capacity = 1, fallback = false) {
  const original = await read(bytes, Number.MAX_SAFE_INTEGER, capacity);
  const tree = vi.spyOn(core, "openContentModelFromTree");
  const streamed = await read(bytes, 1, capacity);
  expect(tree).toHaveBeenCalledTimes(fallback ? 1 : 0);
  tree.mockRestore();
  if (!fallback) expect(streamed.phases.has("metadata")).toBe(true);
  async function compare(left: typeof original, right: typeof original) {
    assert.deepEqual(left.chunkIds, right.chunkIds);
    assert.deepEqual(left.manifest.outline, right.manifest.outline);
    for (const key of [
      "chunks",
      "nodeChunkIndex",
      "annotationFragments",
      "annotationChunks",
      "revisionChunks",
      "drawingDirectory",
      "bookmarkTargets",
      "noteTargets",
      "shell",
    ] as const)
      assert.deepEqual(left.styles.word[key], right.styles.word[key]);
    assert.deepEqual(Object.keys(left.styles.word.annotationChunks), Object.keys(right.styles.word.annotationChunks));
    for (const id of left.chunkIds)
      assert.deepEqual(canonical(await left.view(id)), canonical(await right.view(id)));
  }
  await compare(original, streamed);
  const a = await exportChunkedPackageToDocx(original.store);
  const b = await exportChunkedPackageToDocx(streamed.store);
  assert.deepEqual(unzipSync(a.bytes), unzipSync(b.bytes));
  await compare(await read(a.bytes, Number.MAX_SAFE_INTEGER, capacity), await read(b.bytes, 1, capacity));
  return streamed;
}

const cases: [string, () => Uint8Array][] = readdirSync(examples)
  .filter((name) => name.endsWith(".docx"))
  .map((name) => [name, () => sample(name)]);
cases.push(
  ["native content", () => wordNativeContentFixture(true)],
  ["section ranges", () => crossSectionRangesFixture()],
  ["row omissions", () => rowGapFixture()],
  ["row exceptions", () => rowExceptionFixture(3, true)],
);
it.each(cases)("matches tree projection and editable native reopen for %s", async (_, fixture) => {
  await equivalent(fixture());
});
if (process.env.DOFFI_STRESS_DOCX)
  it("matches the authorized external original", async () => {
    await equivalent(new Uint8Array(readFileSync(process.env.DOFFI_STRESS_DOCX!)), 64);
  }, 120_000);

// Observe private staging, before finish() seals any builders still pending at EOF.
function traceStream() {
  const staged: string[] = [], tables: number[] = [];
  const create = core.createWordChunkStream;
  vi.spyOn(core, "createWordChunkStream").mockImplementationOnce((input) => {
    let finished = false;
    const stream = create({
      ...input,
      stage(snapshot) {
        if (!finished) staged.push(snapshot.chunkId);
        input.stage(snapshot);
      },
    });
    return {
      ...stream,
      table(node, total) {
        tables.push(total);
        return stream.table(node, total);
      },
      finish(...args) {
        finished = true;
        return stream.finish(...args);
      },
    };
  });
  return { staged, tables };
}

const start = (id: number) => `<w:commentRangeStart w:id="${id}"/>`;
const ref = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const end = (id: number) => `<w:commentRangeEnd w:id="${id}"/>` + ref(id);
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const commented = (blocks: string, ...extra: number[]) =>
  mutateDocx("08-comments-revisions.docx", {
    "word/document.xml": (xml) => body(xml, blocks),
    "word/comments.xml": (xml) => xml.replace("</w:comments>",
      extra.map((id) => `<w:comment w:id="${id}">${p("review " + id)}</w:comment>`).join("") + "</w:comments>"),
  });

it("keeps overlapping root comments on shared text until both have closed", async () => {
  const blocks = `<w:p>${start(99)}${start(0)}${run("shared")}${end(0)}</w:p>` +
    p("middle") + `<w:p>${run("last")}${end(99)}</w:p>`;
  const result = await equivalent(commented(blocks, 99));
  expect(result.styles.word.annotationFragments).toEqual({
    "comment-0": ["s0.c0"], "comment-99": ["s0.c0", "s0.c1", "s0.c2"],
  });
  // Repeat away from the section hold so the shorter range cannot release the shared node.
  await equivalent(commented(p("prefix") + blocks, 99));
});

it("retains a thread beside a single comment without pinning a reply-only block", async () => {
  const files = unzipSync(nativeThreadDocxV3Fixture());
  files["word/comments.xml"] = strToU8(strFromU8(files["word/comments.xml"]!).replace(
    "</w:comments>", `<w:comment w:id="2">${p("single")}</w:comment></w:comments>`));
  files["word/document.xml"] = strToU8(body(strFromU8(files["word/document.xml"]!),
    p("prefix") + `<w:p>${start(0)}${start(2)}${run("shared")}${end(2)}${end(0)}</w:p>` +
    `<w:p>${start(1)}${run("reply")}${end(1)}</w:p>` + p("unrelated")));
  const trace = traceStream();
  const result = await equivalent(zipSync(files));
  expect(trace.staged).toEqual(["s0.c2", "s0.c3"]);
  expect((await result.view("s0.c1")).annotations.find(a => a.annotationId === "comment-0")?.original?.replies).toHaveLength(1);
});

it("distinguishes a native placeholder reference from a collapsed empty span", async () => {
  const opaque = (content: string) => `<w:customXml w:element="opaque">${content}</w:customXml>`;
  const result = await equivalent(commented(
    p("prefix") + `<w:p>${opaque(ref(0))}${ref(1)}</w:p>` +
    `<w:p>${start(2)}${opaque(run("native"))}${end(2)}</w:p>`, 1, 2));
  const { annotations } = await result.view("s0.c1");
  expect(annotations.find(a => a.annotationId === "comment-0")?.anchor.kind).toBe("node-item");
  expect(annotations.find(a => a.annotationId === "comment-1")?.anchor).toMatchObject({ collapsed: true });
  expect((await result.view("s0.c2")).annotations[0]!.anchor).toMatchObject({ quoteFallback: "\ufffc" });
});

it("orders annotation chunks by source even when comment 1 closes before comment 0", async () => {
  const result = await equivalent(commented(
    `<w:p>${start(1)}${run("first")}${end(1)}</w:p><w:p>${start(0)}${run("next")}${end(0)}</w:p>`, 1));
  expect(Object.keys(result.styles.word.annotationChunks)).toEqual(["comment-0", "comment-1"]);
});

it("keeps a text box comment isolated from its containing body paragraph", async () => {
  const xml = strFromU8(unzipSync(wordProducerDrawingFixture())["word/document.xml"]!);
  const drawing = xml.match(/<w:drawing\b[\s\S]*?<\/w:drawing>/)![0].replace(
    "<w:txbxContent><w:p>", `<w:txbxContent><w:p>${start(0)}`).replace("</w:p></w:txbxContent>", `${end(0)}${ref(1)}</w:p></w:txbxContent>`);
  const trace = traceStream();
  const result = await equivalent(commented(p("prefix") + `<w:p><w:r>${drawing}</w:r></w:p>` + p("after"), 1));
  expect(result.styles.word.annotationChunks["comment-0"]).toMatch(/^story\.box\./);
  expect(trace.staged).toEqual(["s0.c1", "s0.c2"]);
});

it("preserves late section child residuals on the first chunk without section attributes", async () => {
  const result = await equivalent(docx(p("first") + p("middle") + p("last") +
    '<w:sectPr><w:pgNumType w:fmt="chicago"/><w:pgSz w:w="11906" w:h="16838" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:extra="1"/></w:sectPr>'));
  expect((await result.view("s0.c0")).records.filter(r => r.field === "nativeFragments")).toHaveLength(2);
});

it("stages each preceding section head at the section boundary before EOF", async () => {
  const trace = traceStream();
  const sections = Array.from({ length: 5 }, (_, i) => {
    const properties = `<w:sectPr w:rsidSect="0000000${i}"/>`;
    return p("first") + p("second") + (i === 4 ? properties : `<w:p><w:pPr>${properties}</w:pPr></w:p>`);
  });
  await equivalent(docx(sections.join("")));
  for (let i = 0; i < 4; i++) {
    const head = trace.staged.indexOf(`s${i}.c0`);
    expect(head).toBeGreaterThanOrEqual(0);
    expect(head).toBeLessThan(trace.staged.indexOf(`s${i + 1}.c1`));
  }
  expect(trace.staged).not.toContain("s4.c0");
});

it("restarts safely for section properties in nested AlternateContent", async () => {
  const alternate = (content: string) =>
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    `<mc:Choice Requires="w">${content}</mc:Choice><mc:Fallback/></mc:AlternateContent>`;
  const result = await equivalent(docx(p("first") +
    alternate(alternate("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>")) + p("second")), 1, true);
  expect(result.chunkIds).toContain("s1.c0");
});

function mergedTable(rows: number, extra = "") {
  const cells = Array.from({ length: rows }, (_, i) =>
    '<w:tr><w:tc><w:tcPr><w:cnfStyle w:val="100000000000"/>' +
    `<w:vMerge w:val="${i % 3 ? "continue" : "restart"}"/>` +
    '<w:tcBorders><w:bottom w:val="single" w:sz="4" w:color="112233"/></w:tcBorders>' +
    `<w:shd w:fill="${i % 3 === 2 ? "ABCDEF" : "FFEEDD"}"/>` +
    '<w:tcMar><w:left w:w="80" w:type="dxa"/></w:tcMar><w:vAlign w:val="center"/>' +
    (i === 1 ? extra : "") + "</w:tcPr><w:p/></w:tc></w:tr>");
  return docx(p("before") + '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>' +
    cells.join("") + "</w:tbl><w:p/>");
}

it("streams styled vertical merge continuations with matching and independent shading", async () => {
  const trace = traceStream();
  const result = await equivalent(mergedTable(300), 32);
  expect(trace.tables).toEqual([300]);
  const table = (await result.view("s0.c1")).records.find(r => r.field === "tables")!.value;
  const formats = core.WordMetadataSchema.shape.tables.element.parse(table).continuationFormats!;
  expect(formats).toHaveLength(200);
  expect(formats[0]!.cellCssClass).toBeUndefined();
  expect(formats[1]).toMatchObject({ row: 2, cellCssClass: expect.any(String) });
});

it.each(["<w:unknown/>", '<other:shd xmlns:other="urn:other"/>'])(
  "recovers a merge continuation with %s locally at table level", async (extra) => {
    const trace = traceStream();
    await equivalent(mergedTable(3, extra));
    expect(trace.tables).toEqual([]);
  },
);

it("keeps a range open through its later reference and excludes revision display marks", async () => {
  const bytes = mutateDocx("08-comments-revisions.docx", {
    "word/document.xml": (s) =>
      s
        .replace("第三季度</w:t></w:r>", "第三季度</w:t></w:r></w:p><w:p>")
        .replace('<w:commentRangeEnd w:id="0"/>', '<w:commentRangeEnd w:id="0"/></w:p><w:p>'),
  });
  await equivalent(bytes);
  const result = await read(bytes);
  expect(result.styles.word.annotationFragments?.["comment-0"]).toEqual(["s0.c0", "s0.c1"]);
  expect((await result.view("s0.c2")).records.some((r) => r.field === "comments")).toBe(true);
  expect(JSON.stringify((await result.view("s0.c3")).blocks)).not.toMatch(/#006400|#a00000/);
});

it("keeps the main part deferred without settings and maps a single large content control", async () => {
  const files = unzipSync(
    docx(
      '<w:sdt><w:sdtPr><w:id w:val="1"/><w:richText/></w:sdtPr><w:sdtContent>' +
        p("nested").repeat(3000) +
        "</w:sdtContent></w:sdt>",
    ),
  );
  delete files["word/settings.xml"];
  for (const path of ["word/_rels/document.xml.rels", "[Content_Types].xml"])
    files[path] = strToU8(strFromU8(files[path]!).replace(/<[^<>]*settings\.xml[^<>]*\/>/g, ""));
  const result = await read(zipSync(files));
  expect(result.chunkIds).toHaveLength(1);
  expect(core.wordChunkHtml(await result.view("s0.c0")).match(/nested/g)).toHaveLength(3000);
  const { bytes } = await exportChunkedPackageToDocx(result.store);
  expect(strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/nested/g)).toHaveLength(3000);
});

it("binds each residual to its own validated shard and restores every rsid", async () => {
  const result = await read(
    docx(
      ["12345678", "AA000001", "000001BB"]
        .map((id) => p(id).replace("<w:p>", `<w:p w:rsidR="${id}">`))
        .join(""),
    ),
  );
  for (const [index, id] of result.chunkIds.entries()) {
    const path = `assets/native-fragments-${index}.json`;
    const view = await result.view(id);
    expect(view.blocks[0]!.properties[`nativeResidual:native-${index + 1}`]).toMatchObject({
      assetPath: path,
      sha256: result.styles.word.assets[path]!.sha256,
    });
  }
  const { bytes } = await exportChunkedPackageToDocx(result.store);
  expect(strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/w:rsidR="[^"]+"/g)).toEqual([
    'w:rsidR="12345678"',
    'w:rsidR="AA000001"',
    'w:rsidR="000001BB"',
  ]);
  expect((await read(bytes)).report.preserved).toHaveLength(3);
});

function untouched() {
  const store = empty();
  const writes = [
    vi.spyOn(store, "putAsset"),
    vi.spyOn(store, "writeManifest"),
    vi.spyOn(store, "writeStyles"),
    vi.spyOn(store, "commitChunkSnapshot"),
  ];
  return {
    store,
    check: () => {
      for (const call of writes) expect(call).not.toHaveBeenCalled();
    },
  };
}

it.each(["nested link", "javascript", "duplicate names", "raster", "crc", "abort", "late failure"])(
  "makes no host writes for %s",
  async (kind) => {
    const { store, check } = untouched();
    const controller = new AbortController();
    let bytes: Uint8Array;
    if (kind === "nested link")
      bytes = docx(
        '<w:p><w:hyperlink w:anchor="a"><w:hyperlink w:anchor="b"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:hyperlink></w:p>',
      );
    else if (kind === "javascript")
      bytes = mutateDocx("06-links-tabs.docx", {
        "word/_rels/document.xml.rels": (s) =>
          s.replace(/https?:\/\/[^"]+" TargetMode/, 'javascript:bad" TargetMode'),
      });
    else if (kind === "duplicate names")
      bytes = docx(
        [1, 2]
          .map(
            (id) => `<w:p><w:bookmarkStart w:id="${id}" w:name="same"/><w:bookmarkEnd w:id="${id}"/></w:p>`,
          )
          .join(""),
      );
    else if (kind === "raster") {
      const files = unzipSync(sample("03-images.docx"));
      files[Object.keys(files).find((k) => k.endsWith(".png"))!] = new Uint8Array([
        137, 80, 78, 71, 13, 10, 26, 10,
      ]);
      bytes = zipSync(files);
    } else if (kind === "crc") {
      const files = unzipSync(sample("03-images.docx"));
      bytes = zipSync(files, { level: 0 });
      const offset = Buffer.from(bytes).indexOf(files["word/document.xml"]!);
      // Keep the XML well-formed so the CRC check is the failing gate.
      const end = Buffer.from(bytes).indexOf("</w:document>", offset);
      expect(end).toBeGreaterThan(offset);
      const name = Buffer.from(bytes).indexOf("xmlns:w", offset);
      expect(name).toBeGreaterThan(offset);
      const space = Buffer.from(bytes).lastIndexOf(32, name);
      expect(space).toBeGreaterThan(offset);
      bytes[space] = 9;
    } else
      bytes = docx(
        p("valid").repeat(2500) +
          (kind === "late failure" ? '<w:sectPr><w:pgMar w:left="20000" w:right="20000"/></w:sectPr>' : ""),
      );
    await expect(
      importDocxToChunkedPackage(bytes, store, {
        ...options,
        blocksPerChunk: 32,
        signal: controller.signal,
        onProgress(event) {
          if (kind === "abort" && event.phase === "content") controller.abort();
        },
      }),
    ).rejects.toMatchObject({ code: kind === "abort" ? "OperationCancelled" : "InvalidDocument" });
    check();
  },
);

function bandTable(rows: number) {
  const table = (content: string) =>
    '<w:tbl><w:tblPr><w:tblStyle w:val="Band"/><w:tblLook w:val="0060"/><w:tblStyleRowBandSize w:val="1"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    content +
    "</w:tbl>";
  const row = (i: number) =>
    "<w:tr>" +
    (i === 0 ? "<w:trPr><w:tblHeader/></w:trPr>" : "") +
    "<w:tc><w:tcPr>" +
    (i % 5 ? "<w:vMerge/>" : '<w:vMerge w:val="restart"/>') +
    "</w:tcPr><w:p/></w:tc><w:tc><w:p><w:pPr>" +
    (i % 100 ? "" : '<w:pStyle w:val="Heading1"/>') +
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>row ' +
    i +
    "</w:t></w:r></w:p>" +
    (i === 2 ? table("<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>") : "") +
    "</w:tc></w:tr>";
  return mutateDocx("01-text-numbering.docx", {
    "word/document.xml": (xml) =>
      body(xml, table(Array.from({ length: rows }, (_, i) => row(i)).join("")) + "<w:p/>"),
    "word/styles.xml": (xml) =>
      xml.replace(
        "</w:styles>",
        '<w:style w:type="table" w:styleId="Band"><w:name w:val="Band"/>' +
          '<w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:fill="FFAABB"/></w:tcPr></w:tblStylePr>' +
          '<w:tblStylePr w:type="lastRow"><w:tcPr><w:shd w:fill="112233"/></w:tcPr></w:tblStylePr></w:style></w:styles>',
      ),
  });
}

it("streams 5,000 direct rows with a single implicit tbody, active merge heads and nested tables", async () => {
  const tree = vi.spyOn(core, "openContentModelFromTree");
  const result = await read(bandTable(5000), 1, 64);
  expect(tree).not.toHaveBeenCalled();
  tree.mockRestore();
  expect(result.chunkIds).toEqual(["s0.c0", "s0.c1"]);
  const first = result.styles.word.chunks[0]!;
  expect(first.tableRows).toMatchObject({ from: 0, to: 5000, total: 5000 });
  expect(first.numberingEffects?.["1"]?.[0]?.increment).toBe(5000);
  expect(result.manifest.outline.map((o) => o.title)).toEqual(
    Array.from({ length: 50 }, (_, i) => "row " + i * 100),
  );
  const tbody = (await result.view(first.chunkId)).blocks[0]!.children[0]!;
  expect(tbody.nodeId).toBe("s0.c0.anonymous.0");
  expect(tbody.kind).toBe("container");
  expect(tbody.properties.sourceIdentity).toBe(false);
  const rows = tbody.children;
  expect(rows).toHaveLength(5000);
  expect(rows[0]!.attributes["data-word-repeat-header"]).toBe("true");
  expect(rows[2]!.children[0]!.children.some((n) => n.kind === "table")).toBe(true);
  expect(rows.filter((_, i) => i % 5 === 0).every((r) => r.children[0]!.attributes.rowspan === "5")).toBe(
    true,
  );
  const css = (await result.store.readStyles()).themeCss;
  for (const [i, color] of [
    [1, "ffaabb"],
    [4999, "112233"],
  ] as const) {
    const name = rows[i]!.children.at(-1)!.attributes.class!;
    expect(css.toLowerCase()).toContain(("." + name).repeat(5) + "{");
    expect(
      css
        .toLowerCase()
        .split(("." + name).repeat(5) + "{")[1]!
        .split("}")[0],
    ).toContain("#" + color);
  }
  const exported = await exportChunkedPackageToDocx(result.store);
  const reopened = await read(exported.bytes, 1, 64);
  expect(reopened.styles.word.chunks[0]!.tableRows?.total).toBe(5000);
  expect(reopened.manifest.outline.map((o) => o.title)).toEqual(
    result.manifest.outline.map((o) => o.title),
  );
}, 60_000);

it("discards staged chunks and restarts the whole table for nonempty merge continuation content", async () => {
  const bytes = docx(
    p("prefix") +
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc></w:tr>' +
      "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>" +
      p("independent") +
      "</w:tc></w:tr></w:tbl><w:p/>",
  );
  const tree = vi.spyOn(core, "openContentModelFromTree"),
    store = empty();
  const save = vi.spyOn(store, "commitChunkSnapshot");
  const result = await importDocxToChunkedPackage(bytes, store, options);
  expect(tree).toHaveBeenCalledTimes(1);
  expect(save.mock.calls.map(([id]) => id)).toEqual(result.chunkIds);
  const exported = await exportChunkedPackageToDocx(store);
  expect(strFromU8(unzipSync(exported.bytes)["word/document.xml"]!)).toContain("independent");
});

it.each(["maxCssNodes", "maxDepth", "maxNodes", "maxFiles", "maxFileBytes", "maxPackageBytes"])(
  "keeps the exact accepted %s boundary including implied elements and rowspans",
  async (key) => {
    const bytes = bandTable(10);
    const attempt = (limit: number, streamThresholdBytes: number, store = empty()) =>
      importDocxToChunkedPackage(bytes, store, {
        ...options,
        streamThresholdBytes,
        limits: { [key]: limit },
      });
    let low = 0,
      high = 1 << 20;
    while (high > low + 1) {
      const mid = (high + low) >>> 1;
      try {
        await attempt(mid, Number.MAX_SAFE_INTEGER);
        high = mid;
      } catch (error) {
        expect(error).toBeInstanceOf(core.DocumentError);
        low = mid;
      }
    }
    await attempt(high, 1);
    const { store, check } = untouched();
    await expect(attempt(low, 1, store)).rejects.toBeInstanceOf(core.DocumentError);
    check();
  },
);

it("reads over 50 MiB of main XML in two passes at the default threshold", async () => {
  const text = "流式输入".repeat(1024);
  const bytes = docx(p(text).repeat(4300));
  const tree = vi.spyOn(core, "openContentModelFromTree");
  const inflate = vi.spyOn(zip, "inflatePart");
  const store = empty();
  const result = await importDocxToChunkedPackage(bytes, store, { documentId });
  expect(tree).not.toHaveBeenCalled();
  expect(
    inflate.mock.calls.filter(
      ([part]) => part.entry.path === "word/document.xml" && part.entry.size > 50 * 1024 * 1024,
    ),
  ).toHaveLength(2);
  vi.restoreAllMocks();
  const exported = await exportChunkedPackageToDocx(store);
  const reopened = await read(exported.bytes, 4 * 1024 * 1024, 64);
  expect(reopened.chunkIds).toEqual(result.chunkIds);
  expect((await reopened.view("s0.c0")).blocks[0]!.text).toBe(text);
}, 120_000);

it("restricts incremental CSS to committed table classes on a private resolver", () => {
  const limits = core.DEFAULT_DOCUMENT_READ_LIMITS,
    budget = { nodes: 0 };
  const resolver = new core.SourceStyleResolver([], limits);
  const rules = ".wt-c1.wt-c1{color:red}";
  resolver.appendRules(rules, limits, budget);
  expect(budget.nodes).toBeGreaterThan(0);
  expect(() => resolver.appendRules("p{color:red}", limits, budget)).toThrow(core.DocumentError);
  const fork = resolver.fork();
  for (const value of [resolver, fork])
    expect(() => value.appendRules(rules, limits, budget)).toThrow(core.DocumentError);
});

it("cancels at the last checkpoint before uploading media or publishing metadata", async () => {
  const { store, check } = untouched(),
    controller = new AbortController();
  await expect(
    importDocxToChunkedPackage(sample("03-images.docx"), store, {
      ...options,
      signal: controller.signal,
      onProgress: (event) => {
        if (event.phase === "validate") controller.abort();
      },
    }),
  ).rejects.toMatchObject({ code: "OperationCancelled" });
  check();
});
