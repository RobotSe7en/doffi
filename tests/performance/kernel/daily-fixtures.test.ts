import { mkdtempSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { cachedFixture } from "../shared/fixture-cache.mjs";
import { strFromU8, unzipSync } from "fflate";
import { afterEach, expect, it, vi } from "vitest";
import { fixture } from "../shared/fixtures.mjs";

afterEach(() => vi.unstubAllEnvs());

function standard(format: "word" | "excel" | "ppt") {
  const extension = { word: "DOCX", excel: "XLSX", ppt: "PPTX" }[format];
  vi.stubEnv("DOFFI_BENCH_" + extension, undefined);
  const { bytes, external } = fixture(format, "standard");
  expect(external).toBe(false);
  expect(Buffer.from(bytes).equals(fixture(format, "standard").bytes)).toBe(true);
  return unzipSync(bytes);
}

it("keeps Word headings, tables, wrapped images, annotations and revisions in the daily input", () => {
  const parts = standard("word");
  const body = strFromU8(parts["word/document.xml"]!);
  expect(body.match(/<w:pStyle w:val="V3Heading"/g)).toHaveLength(12);
  expect(body.match(/<w:tbl>/g)).toHaveLength(2);
  expect(body.match(/<wp:inline\b/g)).toHaveLength(3);
  expect(body.match(/<wp:anchor\b/g)).toHaveLength(3);
  expect(body.match(/<w:commentRangeStart\b/g)).toHaveLength(15);
  expect(body.match(/<w:(ins|del) /g)).toHaveLength(20);
});

it("keeps the Workbook dependency chain and drawing workload", () => {
  const parts = standard("excel");
  const sheet = strFromU8(parts["xl/worksheets/sheet1.xml"]!);
  const drawing = strFromU8(parts["xl/drawings/drawing1.xml"]!);
  expect(strFromU8(parts["xl/workbook.xml"]!).match(/<sheet /g)).toHaveLength(3);
  expect(sheet.match(/<row /g)).toHaveLength(5000);
  expect(sheet.match(/<f>/g)).toHaveLength(1000);
  expect(sheet).toContain("A1+Sheet2!A1");
  expect(sheet).toContain("T999+B1000");
  expect(sheet.match(/<cfRule /g)).toHaveLength(3);
  expect(drawing.match(/<xdr:pic>/g)).toHaveLength(2);
  expect(Object.keys(parts).filter((path) => /^xl\/charts\/chart\d+\.xml$/.test(path))).toHaveLength(2);
});

it("keeps all daily presentation pages, transitions, notes and media", () => {
  const parts = standard("ppt");
  const paths = Object.keys(parts);
  const slides = paths
    .filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path))
    .map((path) => strFromU8(parts[path]!));
  expect(slides).toHaveLength(30);
  expect(slides.every((xml) => xml.includes("<p:transition "))).toBe(true);
  expect(slides.filter((xml) => xml.includes("<a:tbl>"))).toHaveLength(8);
  expect(slides.filter((xml) => xml.includes("<p:pic>"))).toHaveLength(10);
  expect(paths.filter((path) => /^ppt\/charts\/chart\d+\.xml$/.test(path))).toHaveLength(6);
  expect(paths.filter((path) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(path))).toHaveLength(30);
  expect(paths.filter((path) => /^ppt\/comments\/comment\d+\.xml$/.test(path))).toHaveLength(10);
});

it("reuses generated inputs, rebuilds corrupt entries and bypasses the cache for local files", () => {
  const dir = mkdtempSync(join(tmpdir(), "doffi-fixture-"));
  try {
    vi.stubEnv("DOFFI_BENCH_DOCX", undefined);
    const get = () => cachedFixture("word", "standard", dir);
    const original = get();
    expect(original.cacheHit).toBe(false);
    expect(get()).toMatchObject({ cacheHit: true, sha256: original.sha256 });
    const entry = join(dir, readdirSync(dir)[0]!);
    writeFileSync(entry, "corrupted");
    expect(get()).toMatchObject({ cacheHit: false, sha256: original.sha256 });
    vi.stubEnv("DOFFI_BENCH_DOCX", entry);
    expect(get()).toMatchObject({ external: true, cacheHit: false });
    expect(readdirSync(dir)).toHaveLength(1);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
