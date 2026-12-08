import { createColumnarTile, decodeChunkManifest, encodeChunkManifest, encodeWorkbookTile, readWorkbookV3Styles } from "@doffi/core";
import type { InMemoryWorkbookChunkStore, KernelValue } from "@doffi/core";
import { importXlsxToChunkedPackage, writeDocumentZip } from "@doffi/office";

export const blankWorkbookStyleLabels = ["默认", "表头加粗", "浅色强调", "货币", "百分比", "日期"] as const;

/** A native OPC source is created locally, then goes through the ordinary XLSX importer. */
export async function initializeBlankWorkbook(store: InMemoryWorkbookChunkStore, documentId: string): Promise<void> {
  const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const xml = (body: string): Uint8Array => new TextEncoder().encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + body);
  const files = new Map<string, Uint8Array>([
    ["[Content_Types].xml", xml('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>')],
    ["_rels/.rels", xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
    ["xl/workbook.xml", xml(`<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`)],
    ["xl/_rels/workbook.xml.rels", xml(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`)],
    // The default blank corner preserves the intended grid extent through native reopens.
    ["xl/worksheets/sheet1.xml", xml(`<worksheet xmlns="${S}"><dimension ref="A1:Z1000"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1000"><c r="Z1000"/></row></sheetData></worksheet>`)],
    ["xl/styles.xml", xml(`<styleSheet xmlns="${S}"><numFmts count="2"><numFmt numFmtId="164" formatCode="&quot;¥&quot;#,##0.00"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE7F3ED"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`)],
  ]);
  await importXlsxToChunkedPackage(writeDocumentZip(files, { container: "opc" }), store, { documentId });
  const styles = await store.readStyles(), workbook = readWorkbookV3Styles(styles.tokens), first = workbook.sheets[0]!;
  const tileId = first.sheetId + ".t0.0", next = { ...workbook, sheets: [{ ...first, rowCount: 1000, columnCount: 26, tileIds: [tileId, ...first.tileIds.filter(id => id !== tileId)] }, ...workbook.sheets.slice(1)] };
  const manifest = decodeChunkManifest(await store.readManifest());
  await store.writeManifest(encodeChunkManifest({ ...manifest, outline: [{ nodeId: first.sheetId, chunkId: tileId, title: first.name, level: 0 }], chunkIndex: { ...manifest.chunkIndex, [tileId]: { snapshotPath: `chunks/${tileId}.snap.bin` } } }));
  await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: next as unknown as KernelValue } }, styles.themeCss);
  await store.commitChunkSnapshot(tileId, encodeWorkbookTile(createColumnarTile(0, 0)), 0);
}
