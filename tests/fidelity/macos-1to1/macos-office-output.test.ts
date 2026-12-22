import { execFileSync } from "node:child_process";
import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importPptxToChunkedPackage, readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { nativeStore } from "../shared/v3-fixtures.js";

const executable = resolveLocalBrowserExecutable();
const options = executable ? { browserExecutable: executable } : {};
it("MAC-XLSX-PDF prints two physical landscape A4 pages, repeated headers, footers and every row once", async () => {
  const store = await nativeStore("xlsx", "xlsx/11-print-layout.xlsx");
  const pdf = await renderToPdfPng(store, options);
  expect(pdf.report.pages).toHaveLength(2);
  const info = execFileSync("pdfinfo", ["-"], { input: pdf.bytes, encoding: "utf8", env: { ...process.env, LC_ALL: "C" } });
  expect(info).toMatch(/Pages:\s+2\b/);
  const size = /Page size:\s+([\d.]+) x ([\d.]+) pts/.exec(info)!;
  expect(Math.abs(Number(size[1]) - 841.89)).toBeLessThan(1);
  expect(Math.abs(Number(size[2]) - 595.28)).toBeLessThan(1);
  const pages = execFileSync("pdftotext", ["-layout", "-", "-"], { input: pdf.bytes, encoding: "utf8", env: { ...process.env, LC_ALL: "C" } }).split("\f").filter(p => p.trim());
  expect(pages).toHaveLength(2);
  for (const [index, page] of pages.entries()) {
    const compact = page.replace(/\s/g, "");
    expect(compact).toContain("独立打印");
    expect(compact).toContain("标题");
    expect(compact).toContain(`第${index + 1}页/2页`);
  }
  expect(pages[0]).toMatch(/记录\s*24\b/);
  expect([...pages.join("\n").matchAll(/记录[ \t]*(\d+)(?=\s|$)/g)].map(m => Number(m[1]))).toEqual(Array.from({ length: 44 }, (_, i) => i + 2));
}, 60000);

it.each([0, 7])("MAC-PPT-REPORT returns the displayed slide number %i and its field in the PDF report", async first => {
  const parts = new Map(readDocumentZip(await readFile(new URL("../../../examples/pptx/01-rich-text.pptx", import.meta.url))));
  const change = (path: string, pattern: RegExp, value: string) => parts.set(path, new TextEncoder().encode(new TextDecoder().decode(parts.get(path)!).replace(pattern, value)));
  change("ppt/presentation.xml", /<p:presentation /, `<p:presentation firstSlideNum="${first}" `);
  change("ppt/slides/slide1.xml", /<a:r>[\s\S]*?<\/a:r>/, '<a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:rPr sz="1000"/><a:t>999</a:t></a:fld>');
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "slide-numbers", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importPptxToChunkedPackage(writeOpcZip(parts), store, { documentId: "slide-numbers" });
  const pdf = await renderToPdfPng(store, options);
  expect(pdf.report.pages[0]).toMatchObject({ index: 0, number: first, label: String(first) });
  expect(pdf.report.fields[0]).toMatchObject({ kind: "PAGE", value: String(first) });
  expect(execFileSync("pdftotext", ["-", "-"], { input: pdf.bytes, encoding: "utf8", env: { ...process.env, LC_ALL: "C" } }).split("\n")).toContain(String(first));
}, 60000);
