import * as internal from "@doffi/core/internal";
import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { afterEach, expect, it, vi } from "vitest";
import * as core from "@doffi/core";
import * as state from "../../../packages/core/dist/document/state.js";
import * as parser from "../../../packages/core/dist/document/html-parser.js";
import * as digest from "../../../packages/core/dist/document/assets.js";
import * as parse5 from "parse5";
import * as zip from "../../../packages/office/src/document-zip.js";
import * as opc from "../../../packages/office/src/ooxml/package.js";
import { DocxStyles } from "../../../packages/office/src/ooxml/styles.js";
import { OutputOpc } from "../../../packages/office/src/export/opc.js";
import { sourceAssets, sourceTreeFromModel, parseSource } from "../../../packages/office/src/export/source.js";
import { XmlParts } from "../../../packages/office/src/export/xml.js";
import { WordChartWriter } from "../../../packages/office/src/docx-chart-export.js";
import { exportDocx } from "../../../packages/office/src/docx-export.js";
import { DocxNativeImport, RestartWordImport } from "../../../packages/office/src/docx-native-import.js";
import { importDocxModel } from "../../../packages/office/src/docx-import.js";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../../packages/office/src/docx-chunk-codec.js";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "../../../packages/office/src/pptx-chunk-codec.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { body, crossSectionRangesFixture, mutateDocx } from "../shared/regression-fixtures.js";

vi.mock("parse5", async importOriginal => {
  const api = await importOriginal<typeof import("parse5")>();
  return { ...api, parse: vi.fn(api.parse) };
});

const documentId = "codec";
const options = { documentId };
const read = (name: string) => new Uint8Array(readFileSync(new URL("../../../examples/" + name, import.meta.url)));
const empty = (kind: "document" | "presentation" = "document") =>
  new core.InMemoryChunkStore({ documentId, kind, formatVersion: 2, outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
const docx = (content: string) => mutateDocx("01-text-numbering.docx", {
  "word/document.xml": source => body(source, content),
});
const p = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>';
afterEach(() => vi.restoreAllMocks());

it("allows missing optional assets and exports images from a serialize-only model", () => {
  const { model } = importDocxModel(read("docx/03-images.docx"), options, true);
  expect(sourceAssets(model).get("customXml/missing.xml")).toBeUndefined();
  const { getAsset, ...host } = model, path = model.snapshot().manifest.assets[0]!.path;
  expect(sourceAssets(host).get(path)).toEqual(getAsset!(path));
  expect(unzipSync(exportDocx(host).bytes)["word/media/image1.png"]).toEqual(getAsset!(path));
});

it("reports ExportFailed when a new chart series needs a missing embedded workbook", () => {
  const files = sourceAssets(importDocxModel(docx(p("chart")), options, true).model);
  const limits = core.DEFAULT_DOCUMENT_READ_LIMITS, budget = { bytes: 0, nodes: 0, files: 0 };
  const writer = new WordChartWriter(new OutputOpc(new XmlParts(limits, budget)), files, limits, budget);
  expect(() => writer.write({
    kind: "column", legend: "none", showLabels: false, categories: ["A"],
    series: [{ seriesId: "new", name: "New", values: [1] }],
    native: { chartPart: "chart.xml", workbookPart: "book.xlsx", bindings: [], relationships: [],
      parts: [{ sourcePart: "book.xlsx", assetPath: "assets/book.xlsx", contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }] },
  }, "word/document.xml")).toThrow(expect.objectContaining({ code: "ExportFailed" }));
});

it("rejects malformed content tree nodes with InvalidDocument", () => {
  const direct = vi.spyOn(internal, "openContentModelFromTree");
  importDocxModel(docx(p("text")), options, true);
  const input = direct.mock.calls[0]![0];
  for (const root of [null, { ...input.root, tag: 1 }, { ...input.root, attrs: null },
    { ...input.root, attrs: [] }, { ...input.root, children: {} }, { tag: "table", attrs: {}, children: [null] }]) {
    expect(() => internal.openContentModelFromTree({ ...input, root: root as internal.ContentTreeNode }))
      .toThrow(expect.objectContaining({ name: "DocumentError", code: "InvalidDocument", message: "Invalid HTML node." }));
  }
});

it.each(["javascript:alert(1)", "file:///private/test"])("rejects unsafe DOCX links (%s)", async uri => {
  const bytes = mutateDocx("06-links-tabs.docx", {
    "word/_rels/document.xml.rels": source => source.replace("https://example.com/document", uri),
  });
  await expect(importDocxToChunkedPackage(bytes, empty(), options)).rejects.toBeInstanceOf(core.DocumentError);
});

it("checks raster signatures and rejects executable CSS before writing chunks", async () => {
  const bytes = read("docx/03-images.docx"), parts = unzipSync(bytes);
  parts["word/media/sample.png"]![0] = 0;
  await expect(importDocxToChunkedPackage(zipSync(parts), empty(), options)).rejects.toThrow(/raster/);
  vi.spyOn(DocxStyles.prototype, "stylesheet").mockReturnValue('p{background-image:url(javascript:alert)}');
  const store = empty(), write = vi.spyOn(store, "putAsset");
  await expect(importDocxToChunkedPackage(bytes, store, options)).rejects.toBeInstanceOf(core.DocumentError);
  expect(write).not.toHaveBeenCalled();
});

it.each(["maxNodes", "maxDepth", "maxCssNodes", "maxFileBytes", "maxPackageBytes"])("enforces %s", async limit => {
  await expect(importDocxToChunkedPackage(docx(p("test")), empty(), {
    documentId, limits: { [limit]: 1 },
  })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
});

it("checks exact normalized byte budgets and isolates visitor data and asset buffers", () => {
  const direct = vi.spyOn(internal, "openContentModelFromTree");
  const { model } = importDocxModel(read("docx/03-images.docx"), options, true);
  const source = direct.mock.calls[0]![0], files = model.serialize();
  const assets = new Map(source.manifest.assets.map(asset => [asset.path, files.get(asset.path)!]));
  const open = (maxPackageBytes: number) => internal.openContentModelFromTree({ ...source, assets }, { limits: { maxPackageBytes } });
  const size = [...files.values()].reduce((sum, bytes) => sum + bytes.length, 0);
  expect(open(size).serialize()).toEqual(files);
  expect(() => open(size - 1)).toThrow(/maxPackageBytes/);
  const first = assets.values().next().value!;
  first[25] = first[25]! ^ 1;
  expect(() => open(size)).toThrow(/SHA-256/);
  const before = model.snapshot().html;
  internal.walkContentDocumentTree(model, { enter(_, attrs) { Reflect.set(attrs, "title", "changed"); },
    text() {}, other() {}, leave() {} });
  const actual = sourceTreeFromModel(model, core.DEFAULT_DOCUMENT_READ_LIMITS);
  const expected = parseSource(before, core.DEFAULT_DOCUMENT_READ_LIMITS);
  const projection = (source: typeof actual) => source.elements.map(node => [node.tag, node.from, node.to, node.attrs, node.parent?.tag]);
  expect(projection(actual)).toEqual(projection(expected));
  expect(projection(sourceTreeFromModel({ ...model }, core.DEFAULT_DOCUMENT_READ_LIMITS))).toEqual(projection(expected));
  expect([...actual.byId.keys()]).toEqual([...expected.byId.keys()]);
});

it.each(["document", "presentation"] as const)("uses one digest per %s descriptor, no import parse or model serialization, and only the presentation export parse", async kind => {
  const word = kind === "document", store = empty(kind);
  const parse = vi.spyOn(parser, "parseHtmlTree"), serialize = vi.spyOn(parser, "serializeHtmlTree");
  const second = parse5.parse, sha = vi.spyOn(digest, "assetDigest");
  const create = vi.spyOn(internal, "createTreeAssetDescriptor");
  const materialize = vi.spyOn(state, "materializeDocumentFiles");
  const direct = internal.openContentModelFromTree;
  vi.spyOn(internal, "openContentModelFromTree").mockImplementation((input, opts) => {
    const model = direct(input, opts);
    expect(sha).toHaveBeenCalledTimes(input.manifest.assets.length);
    expect(create).toHaveBeenCalledTimes(input.manifest.assets.length);
    return model;
  });
  if (word) await importDocxToChunkedPackage(read("docx/03-images.docx"), store, options);
  else await importPptxToChunkedPackage(read("pptx/07-images.pptx"), store, options);
  expect(parse).not.toHaveBeenCalled();
  expect(serialize).not.toHaveBeenCalled();
  expect(second).not.toHaveBeenCalled();
  sha.mockClear();
  if (word) await exportChunkedPackageToDocx(store);
  else await exportChunkedPackageToPptx(store);
  expect(parse).toHaveBeenCalledTimes(word ? 0 : 1);
  expect(second).not.toHaveBeenCalled();
  expect(sha).not.toHaveBeenCalled();
  expect(materialize).not.toHaveBeenCalled();
});

function videoSource() {
  const files = unzipSync(read("pptx/07-images.pptx"));
  const change = (path: string, fn: (s: string) => string) => { files[path] = strToU8(fn(strFromU8(files[path]!))); };
  change("ppt/slides/slide1.xml", s => s.replace("<p:nvPr/></p:nvPicPr>", '<p:nvPr><a:videoFile r:link="vid"/></p:nvPr></p:nvPicPr>')
    .replace("</p:sld>", '<p:transition><p:wipe dir="r"/></p:transition></p:sld>'));
  change("ppt/slides/_rels/slide1.xml.rels", s => s.replace("</Relationships>",
    '<Relationship Id="vid" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="../media/test.mp4"/></Relationships>'));
  change("[Content_Types].xml", s => s.replace("</Types>", '<Override PartName="/ppt/media/test.mp4" ContentType="video/mp4"/></Types>'));
  files["ppt/media/test.mp4"] = new Uint8Array([0,0,0,16,102,116,121,112,105,115,111,109,0,0,0,0]);
  return zipSync(files);
}

it("detaches video and retains the transition with one ZIP read and one final ZIP write", async () => {
  const open = vi.spyOn(opc, "openOpc"), decode = vi.spyOn(zip, "readDocumentZip"), encode = vi.spyOn(zip, "writeOpcZip");
  const store = empty("presentation");
  await importPptxToChunkedPackage(videoSource(), store, { documentId, mode: "compatible" });
  expect(open).toHaveBeenCalledTimes(1);
  expect(decode).toHaveBeenCalledTimes(1);
  expect(encode).not.toHaveBeenCalled();
  vi.clearAllMocks();
  const output = await exportChunkedPackageToPptx(store);
  expect(open).not.toHaveBeenCalled();
  expect(decode).not.toHaveBeenCalled();
  expect(encode).toHaveBeenCalledTimes(1);
  const xml = strFromU8(unzipSync(output.bytes)["ppt/slides/slide1.xml"]!);
  expect(xml).toContain("videoFile");
  expect(xml).toContain("transition");
  vi.clearAllMocks();
  await exportChunkedPackageToPptx(store, { verifyReopen: true });
  expect(open).toHaveBeenCalledTimes(1);
  expect(decode).toHaveBeenCalledTimes(1);
  expect(encode).toHaveBeenCalledTimes(1);
});

it("rejects another Office kind before opening its main XML", async () => {
  const files = unzipSync(read("docx/03-images.docx"));
  files["word/document.xml"] = strToU8("<invalid>");
  await expect(importPptxToChunkedPackage(zipSync(files), empty("presentation"), options))
    .rejects.toMatchObject({ code: "UnsupportedFormat" });
});

function compareRecovery(bytes: Uint8Array) {
  const start = vi.spyOn(DocxNativeImport.prototype, "startBlock");
  start.mockImplementationOnce(() => { throw new RestartWordImport("range"); });
  const original = importDocxModel(bytes, options).model.serialize();
  start.mockClear();
  const recover = vi.spyOn(DocxNativeImport.prototype, "recoverBlock");
  const begin = vi.spyOn(DocxNativeImport.prototype, "beginAttempt");
  const { model } = importDocxModel(bytes, options, true);
  const files = model.serialize();
  expect([...files.keys()].sort()).toEqual([...original.keys()].sort());
  for (const [path, bytes] of original) {
    const next = files.get(path)!;
    const at = bytes.findIndex((byte, i) => byte !== next[i]);
    expect(at, path + " " + strFromU8(bytes.subarray(Math.max(0, at - 40), at + 40)) + " vs " + strFromU8(next.subarray(Math.max(0, at - 40), at + 40))).toBe(-1);
    expect(next.length).toBe(bytes.length);
  }
  return { start, recover, begin, model };
}

it("learns element, attribute, collection and AlternateContent recovery once across hundreds of blocks", () => {
  const bad = '<w:p><w:pPr><w:cnfStyle w:unknown="yes"/><w:strange/></w:pPr>' +
    '<w:r><w:t>text</w:t><w:unsupported/></w:r></w:p>';
  const alternate = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:unsupported">' +
    '<mc:Choice Requires="x"><x:widget/></mc:Choice><mc:Fallback>' + p("fallback") + '</mc:Fallback></mc:AlternateContent>';
  const { begin, start, recover } = compareRecovery(docx(p("prefix").repeat(100) + (bad + alternate).repeat(300)));
  expect(begin).toHaveBeenCalledTimes(1);
  expect(start).toHaveBeenCalledTimes(700);
  expect(recover).toHaveBeenCalledTimes(4);
});

it("rolls back a field end, comment range and bookmark from a failing paragraph", () => {
  const files = unzipSync(crossSectionRangesFixture());
  files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]!)
    .replace('<w:bookmarkEnd w:id="0"/>', '<w:bookmarkEnd w:id="0"/><w:r><w:unsupported/></w:r>'));
  const { begin, recover } = compareRecovery(zipSync(files));
  expect(begin).toHaveBeenCalledTimes(1);
  expect(recover).toHaveBeenCalledTimes(1);
});

it.each(["bookmark", "moveFromRange"])("restarts once for a cross-block %s inside a native placeholder", async family => {
  const start = '<w:' + family + 'Start w:id="1" w:name="test" w:author="a" w:date="2025-01-01T00:00:00Z"/>';
  const end = '<w:' + family + 'End w:id="1"/>';
  const bytes = docx('<w:p>' + start + '</w:p><w:unknown><w:p>' + end + '</w:p></w:unknown>');
  const init = vi.spyOn(DocxNativeImport.prototype, "initialize");
  const { model } = importDocxModel(bytes, options, true);
  expect(init.mock.instances.map(value => (value as DocxNativeImport).local)).toEqual([true, false]);
  const boundaries = model.snapshot().metadata.word!.nativeContent!.fragments.flatMap(f => f.rangeBoundaries ?? []);
  expect(boundaries.map(b => b.side).sort()).toEqual(["end", "start"]);
  expect(boundaries[0]!.rangeId).toBe(boundaries[1]!.rangeId);
  init.mockClear();
  const store = empty();
  await importDocxToChunkedPackage(bytes, store, { ...options, ...{ streamThresholdBytes: 1 }, blocksPerChunk: 1 });
  expect(init.mock.instances.map(value => (value as DocxNativeImport).local)).toEqual([true, true, false]);
  expect(strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!)).toContain(family + "End");
});

it("falls back for a connector whose target in another paragraph has been degraded", async () => {
  const { session, store } = await dailyWord();
  try {
    const geometry = { x: 20, y: 20, width: 90, height: 40, rotation: 0, flipH: false, flipV: false };
    const layout = { mode: "floating", horizontal: "column", vertical: "paragraph", wrap: "none" } as const;
    const left = await session.insertWordDrawing("p0", 0, { geometry, layout, object: { kind: "shape", preset: "rect" } });
    const right = await session.insertWordDrawing("p0", 1, { geometry: { ...geometry, x: 240 }, layout, object: { kind: "shape", preset: "rect" } });
    await session.insertWordDrawing("p0", 2, { geometry, layout, object: { kind: "connector",
      connector: { routing: "straight", startNodeId: left, endNodeId: right, startSite: 3, endSite: 1 } } });
    await session.flush();
    const files = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
    const xml = strFromU8(files["word/document.xml"]!);
    const drawing = xml.match(/<w:drawing\b[^>]*>[\s\S]*?<\/w:drawing>/)![0];
    files["word/document.xml"] = strToU8(xml.replace(drawing, "").replace("<w:body>", '<w:body><w:unknown>' + p("").replace("<w:t></w:t>", drawing) + '</w:unknown>'));
    const init = vi.spyOn(DocxNativeImport.prototype, "initialize");
    const { model } = importDocxModel(zipSync(files), options, true);
    expect(init.mock.instances.map(value => (value as DocxNativeImport).local)).toEqual([true, false]);
    expect(model.snapshot().metadata.word!.nativeContent!.fragments.length).toBeGreaterThan(1);
    init.mockClear();
    const result = await importDocxToChunkedPackage(zipSync(files), empty(), { ...options, ...{ streamThresholdBytes: 1 } });
    expect(init.mock.instances.map(value => (value as DocxNativeImport).local)).toEqual([true, true, false]);
    expect(result.report.preserved.length).toBeGreaterThan(1);
  } finally { await session.dispose(); }
});

it("finishes unsupported header recovery before mapping any body paragraphs", () => {
  const bytes = mutateDocx("04-styles-sections.docx", {
    "word/header1.xml": source => source.replace("</w:hdr>", "<w:unknown/></w:hdr>"),
  });
  const { start, begin, model } = compareRecovery(bytes);
  expect(model.snapshot().metadata.word!.nativeContent!.fragments.some(f => f.label.includes("unknown"))).toBe(true);
  expect(begin.mock.calls.length).toBeGreaterThan(1);
  expect(begin.mock.invocationCallOrder.at(-1)).toBeLessThan(start.mock.invocationCallOrder[0]!);
});

it("keeps paired range boundaries in a single block without a document restart", () => {
  const bytes = docx('<w:p><w:bookmarkStart w:id="1" w:name="local"/><w:unknown><w:bookmarkEnd w:id="1"/></w:unknown></w:p>');
  const { begin, model } = compareRecovery(bytes);
  expect(begin).toHaveBeenCalledTimes(1);
  expect(model.snapshot().metadata.word!.nativeContent!.fragments.flatMap(f => f.rangeBoundaries ?? [])).toHaveLength(2);
});

it("checks CAS range lengths and raster formats even on the digest-addressed export path", async () => {
  const store = empty();
  await importDocxToChunkedPackage(read("docx/03-images.docx"), store, options);
  const get = store.readRange.bind(store);
  const ranges = vi.spyOn(store, "readRange").mockResolvedValueOnce(new Uint8Array());
  await expect(exportChunkedPackageToDocx(store)).rejects.toMatchObject({ code: "AssetUnavailable" });
  ranges.mockImplementation(async (...args) => {
    const data = await get(...args);
    data[0] = 0;
    return data;
  });
  await expect(exportChunkedPackageToDocx(store)).rejects.toThrow(/raster/);
});
