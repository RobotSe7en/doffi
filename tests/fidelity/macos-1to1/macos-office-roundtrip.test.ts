import { readdirSync } from "node:fs";
import { expect, it } from "vitest";
import { readDocumentZip } from "@doffi/office";
import { exportChunkedPackageToOffice } from "../../../packages/node/src/chunked/codec.js";
import { nativeStore } from "../shared/v3-fixtures.js";

// Same independent inputs used in the desktop acceptance. This gate ends at SDK reopen.
for (const [kind, count] of [["docx",9],["pptx",16],["xlsx",16]] as const) {
  const names = readdirSync("examples/" + kind).filter(name => name.endsWith("." + kind)).sort();
  it.each(names)("MAC-OFFICE-REOPEN exports and verifies %s through the public Node codec", async name => {
    expect(names.length).toBeGreaterThanOrEqual(count);
    const store = await nativeStore(kind,kind + "/" + name);
    const result = await exportChunkedPackageToOffice(store,{ verifyReopen:true });
    expect(result.kind).toBe(kind);
    if (name === "10-modern-threads.xlsx") {
      const files = readDocumentZip(result.bytes);
      expect(new TextDecoder().decode(files.get("xl/threadedComments/threadedComment1.xml"))).toContain("threadedComment");
      expect(new TextDecoder().decode(files.get("xl/persons/person.xml"))).toContain("person");
    }
    if (name === "05-long-page-break.docx") {
      const xml = new TextDecoder().decode(readDocumentZip(result.bytes).get("word/document.xml"));
      expect(xml.match(/第\s*\d+\s*段/g)).toHaveLength(40);
      expect(xml).toMatch(/明确分页前[\s\S]*?<w:br\b[^>]*w:type="page"[\s\S]*?明确分页后/);
    }
  });
}
