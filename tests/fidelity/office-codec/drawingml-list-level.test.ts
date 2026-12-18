import { expect, it } from "vitest";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { parseSource } from "../../../packages/office/src/export/source.js";
import { PresentationTextWriter } from "../../../packages/office/src/pptx-export/text.js";
import type { PresentationExportContext, NativeSurface } from "../../../packages/office/src/pptx-export/context.js";

it("preserves explicit list levels and derives nested fallbacks from their actual parent", () => {
  for (const level of [undefined, 3]) {
    const tree = parseSource('<html><body><div data-office-kind="presentation" data-node-id="text"><ul><li' + (level === undefined ? "" : ' data-office-level="' + level + '"') + '>parent<ul><li>nested</li></ul></li></ul></div></body></html>', DEFAULT_DOCUMENT_READ_LIMITS, "presentation");
    // This source adapter test isolates structural native list traversal from CSS compilation.
    const context = { styles: { get: () => ({}), own: () => ({}), raw: () => ({}) }, hyperlinksByNodeId: new Map() } as unknown as PresentationExportContext;
    const writer = new PresentationTextWriter(context), xml = writer.body(tree.root, { part: "ppt/slides/slide1.xml" } as NativeSurface);
    const levels: number[] = [], pattern = /<a:pPr lvl="(\d+)"/g; let match: RegExpExecArray | null;
    while ((match = pattern.exec(xml)) !== null) levels.push(Number(match[1]));
    expect(levels).toEqual([level ?? 0, (level ?? 0) + 1]);
    expect(writer.bodies.get("text")?.text).toBe("parent\rnested");
  }
});
