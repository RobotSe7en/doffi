import * as internal from "@doffi/core/internal";
import { readFileSync } from "node:fs";
import { expect, it, vi } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbookKernelSession, DEFAULT_DOCUMENT_READ_LIMITS, InMemoryWorkbookChunkStore } from "@doffi/core";
import { projectWorkbookV3Preview } from "@doffi/core/internal";
import type { WorkbookDrawingAnchor, WorkbookKernelSession } from "@doffi/core";
import { exportChunkedPackageToXlsx, importXlsxToChunkedPackage } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";
import * as drawingPatch from "../../../packages/office/src/xlsx/chunk-codec/drawing-patch.js";
import { patchWorkbookStructure } from "../../../packages/office/src/xlsx/chunk-codec/structural-patch.js";
const source = (name: string) => unzipSync(new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + name + ".xlsx", import.meta.url))));
async function open(bytes: Uint8Array) {
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "drawing-edits", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importXlsxToChunkedPackage(bytes, store, { documentId: "drawing-edits" });
  const session = createWorkbookKernelSession({ store, actorId: "drawings", clientOptions: { inlineFallback: true } }); await session.open(); return { session, store };
}
const preview = (session: WorkbookKernelSession) => projectWorkbookV3Preview(session.getStyles().workbook, "drawing-edits", session.previewRevision, session.getStyles().themeCss);
async function rect(session: WorkbookKernelSession, anchor: WorkbookDrawingAnchor) {
  if (anchor.kind !== "two-cell") throw new Error("Expected retained two-cell anchor");
  const sheetId = session.getStyles().workbook.sheets[0]!.sheetId, [from, to] = await session.queryDrawingPositions(sheetId, [anchor.from, anchor.to]);
  const x = from!.left * .75 + anchor.from.offsetXPt, y = from!.top * .75 + anchor.from.offsetYPt;
  return { x, y, width: to!.left * .75 + anchor.to.offsetXPt - x, height: to!.top * .75 + anchor.to.offsetYPt - y };
}
function unequalAxes(files: Record<string, Uint8Array>): void {
  const path = "xl/worksheets/sheet1.xml";
  files[path] = strToU8(strFromU8(files[path]!).replace("<sheetData>", '<cols><col min="1" max="1" width="20" customWidth="1"/><col min="4" max="4" width="30" customWidth="1"/></cols><sheetData>').replace('<row r="1">', '<row r="1" ht="30" customHeight="1">').replace("</sheetData>", '<row r="4" ht="45" customHeight="1"/><row r="12"><c r="L12"><v>1</v></c></row></sheetData>'));
}
it.each(["08-images-shapes", "09-classic-notes", "07-three-charts"])("only parses drawing/note parts for anchor updates in %s", async name => {
  const files = source(name), { session } = await open(zipSync(files));
  const projection = vi.spyOn(internal, "projectWorkbookV3Preview"), anchors = vi.spyOn(drawingPatch, "patchNativeDrawingAnchors");
  try {
    const sheet = session.getStyles().workbook.sheets[0]!.sheetId;
    await session.renameSheet(sheet, "Renamed"); projection.mockClear();
    patchWorkbookStructure(new Map(Object.entries(files)), session.getStyles().workbook, DEFAULT_DOCUMENT_READ_LIMITS);
    expect(projection).not.toHaveBeenCalled(); expect(anchors).not.toHaveBeenCalled();
    await session.insertRows(sheet, 0); anchors.mockClear();
    patchWorkbookStructure(new Map(Object.entries(files)), session.getStyles().workbook, DEFAULT_DOCUMENT_READ_LIMITS);
    expect(anchors.mock.calls.length).toBeGreaterThan(0);
    for (const [xml] of anchors.mock.calls) {
      expect(xml).not.toMatch(/<sheetData\b|<c:chartSpace\b|<table\b/);
      expect(xml).toMatch(/<(?:\w+:)?wsDr\b|<comments\b|<xml\b/);
    }
  } finally { projection.mockRestore(); anchors.mockRestore(); await session.dispose(); }
});

it("enforces XML byte, node, depth and DTD limits when patching native drawing anchors", async () => {
  const files = source("08-images-shapes"), { session } = await open(zipSync(files));
  try {
    const snapshot = preview(session), xml = strFromU8(files["xl/drawings/drawing1.xml"]!), sheet = session.getStyles().workbook.sheets[0]!.sheetId;
    for (const override of [{ maxFileBytes: strToU8(xml).byteLength - 1 }, { maxNodes: 1 }, { maxDepth: 1 }]) {
      expect(() => drawingPatch.patchNativeDrawingAnchors(xml, sheet, snapshot.metadata.workbook, snapshot.annotations, { ...DEFAULT_DOCUMENT_READ_LIMITS, ...override })).toThrow(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    }
    const dtd = xml.replace(/<\?xml[^>]*\?>/, "");
    expect(() => drawingPatch.patchNativeDrawingAnchors("<!DOCTYPE wsDr>" + dtd, sheet, snapshot.metadata.workbook, snapshot.annotations, DEFAULT_DOCUMENT_READ_LIMITS)).toThrow(/DTD/);
  } finally { await session.dispose(); }
});

it.each(["twoCell", "oneCell", "absolute"])("keeps %s drawing response, physical dimensions and untouched native object XML through two exports", async mode => {
  const files = source("08-images-shapes"); unequalAxes(files); const drawing = "xl/drawings/drawing1.xml";
  files[drawing] = strToU8(strFromU8(files[drawing]!).replace('editAs="twoCell"', `editAs="${mode}"`));
  let current = await open(zipSync(files));
  const getAnchor = (session: WorkbookKernelSession) => preview(session).metadata.workbook.objects!.find(object => object.nativeId === "2")!.anchor;
  try {
    const s = current.session, sheet = s.getStyles().workbook.sheets[0]!.sheetId, before = await rect(s, getAnchor(s));
    await s.insertRows(sheet, 0); await s.insertColumns(sheet, 0); await s.insertRows(sheet, 5);
    const after = await rect(s, getAnchor(s)), expected = getAnchor(s);
    if (mode === "absolute") { expect(after.x).toBeCloseTo(before.x); expect(after.y).toBeCloseTo(before.y); }
    else { expect(after.x).toBeGreaterThan(before.x); expect(after.y).toBeGreaterThan(before.y); }
    expect(after.width).toBeCloseTo(before.width); if (mode === "twoCell") expect(after.height).toBeGreaterThan(before.height); else expect(after.height).toBeCloseTo(before.height);
    await s.deleteRows(sheet, 4); await s.undo(); expect(await rect(s, getAnchor(s))).toEqual(after);
    for (let pass = 0; pass < 2; pass++) {
      await current.session.flush(); const bytes = (await exportChunkedPackageToXlsx(current.store)).bytes; await current.session.dispose(); current = await open(bytes);
      const actual = getAnchor(current.session); expect(actual.kind).toBe("two-cell");
      if (actual.kind !== "two-cell" || expected.kind !== "two-cell") throw new Error("Missing anchor");
      expect(actual.moveWithCells).toBe(expected.moveWithCells); expect(actual.sizeWithCells).toBe(expected.sizeWithCells);
      const reopened = await rect(current.session, actual); for (const key of ["x", "y", "width", "height"] as const) expect(reopened[key]).toBeCloseTo(after[key], 3);
      const output = unzipSync(bytes); expect(output["xl/media/blue.png"]).toEqual(files["xl/media/blue.png"]); expect(strFromU8(output[drawing]!)).toContain('<a:t>随单元格移动缩放</a:t>');
    }
  } finally { await current.session.dispose(); }
});

it.each([[true, true], [true, false], [false, false], [false, true]] as const)("updates classic VML and commentPr anchors with move=%s size=%s, Undo and native reopen", async (move, size) => {
  const files = source("09-classic-notes"); unequalAxes(files);
  const path = "xl/drawings/comments.vml";
  files[path] = strToU8(strFromU8(files[path]!).replace("visibility:hidden", "visibility:visible").replace("<x:MoveWithCells/>", move ? "<x:MoveWithCells/>" : "").replace("<x:SizeWithCells/>", size ? "<x:SizeWithCells/>" : ""));
  const comments = "xl/comments/comment1.xml", marker = (name: string, row: number, column: number) => `<xdr:${name}><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${name}>`;
  files[comments] = strToU8(strFromU8(files[comments]!).replace("</comment>", `<commentPr><anchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" moveWithCells="1" sizeWithCells="0">${marker("from", 1, 2)}${marker("to", 5, 5)}</anchor></commentPr></comment>`));
  let current = await open(zipSync(files));
  const boxes = (session: WorkbookKernelSession) => { const comment = preview(session).metadata.workbook.comments![0]!; if (comment.format !== "classic") throw new Error("Missing classic note"); return [comment.box!.anchor, comment.commentPrBox!.anchor]; };
  try {
    const s = current.session, sheet = s.getStyles().workbook.sheets[0]!.sheetId, before = await Promise.all(boxes(s).map(anchor => rect(s, anchor)));
    await s.insertRows(sheet, 0); await s.insertColumns(sheet, 0); await s.insertRows(sheet, 3);
    const after = await Promise.all(boxes(s).map(anchor => rect(s, anchor)));
    if (!move) { expect(after[0]!.x).toBeCloseTo(before[0]!.x); expect(after[0]!.y).toBeCloseTo(before[0]!.y); }
    if (!size) { expect(after[0]!.width).toBeCloseTo(before[0]!.width); expect(after[0]!.height).toBeCloseTo(before[0]!.height); }
    expect(after[1]!.height).toBeCloseTo(before[1]!.height);
    await s.undo(); await s.redo(); expect(await Promise.all(boxes(s).map(anchor => rect(s, anchor)))).toEqual(after);
    for (let pass = 0; pass < 2; pass++) {
      await current.session.flush(); const bytes = (await exportChunkedPackageToXlsx(current.store)).bytes; await current.session.dispose(); current = await open(bytes);
      const reopened = await Promise.all(boxes(current.session).map(anchor => rect(current.session, anchor)));
      for (let i = 0; i < 2; i++) for (const key of ["x", "y", "width", "height"] as const) expect(reopened[i]![key]).toBeCloseTo(after[i]![key], 3);
      expect(preview(current.session).annotations[0]!.anchor).toMatchObject({ ranges: [{ from: { row: 2, column: 2 } }] });
    }
  } finally { await current.session.dispose(); }
});
