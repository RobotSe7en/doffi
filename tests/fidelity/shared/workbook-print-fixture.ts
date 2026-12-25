import { readFile } from "node:fs/promises";
import { execFileSync } from "node:child_process";
import { readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { emptyChunkPackage } from "../../../packages/node/src/chunked/package-io.js";
import { importOfficeToChunkedPackage } from "../../../packages/node/src/chunked/codec.js";
import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";

const executable = resolveLocalBrowserExecutable();
export const printOptions = { ...(executable ? { browserExecutable: executable } : {}), timeoutMs: 30000 };
export function pdfText(input: Uint8Array): string {
  return execFileSync("pdftotext", ["-layout", "-", "-"], { input, encoding: "utf8", env: { ...process.env, LC_ALL: "C" } });
}

/** Only change the in-memory worksheet. Independent chart references, styles
 * and native caches still go through the ordinary XLSX importer. */
export async function printFixture(edit: (xml: string) => string, fixture = "07-three-charts") {
  const files = new Map(readDocumentZip(await readFile(new URL("../../../examples/xlsx/" + fixture + ".xlsx", import.meta.url))));
  const path = "xl/worksheets/sheet1.xml";
  files.set(path, new TextEncoder().encode(edit(new TextDecoder().decode(files.get(path)!))));
  const documentId = "native-print-values", store = emptyChunkPackage("workbook", documentId);
  await importOfficeToChunkedPackage(writeOpcZip(files), store, { documentId });
  return store;
}
