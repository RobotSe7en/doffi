import { expect, it } from "vitest";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { printFixture, printOptions, pdfText } from "../shared/workbook-print-fixture.js";
import { pngColorCount } from "../shared/fixtures.js";

it("prints the selected formula values, badge, visible formula counts and chart series", async () => {
  const store = await printFixture(xml => xml.replace('<c r="B2"><v>2</v>', '<c r="B2"><f>412+11</f><v>713</v>')
    .replace('<c r="B3"><v>5</v>', '<c r="B3"><f>3+3</f><v>3</v>')
    .replace("第二季度", "FilterHit")
    .replace("</sheetData>", '</sheetData><autoFilter ref="A1:C4"><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="4"/></customFilters></filterColumn></autoFilter>'));
  for (const formulaValues of ["current", "cached"] as const) {
    const current = formulaValues === "current";
    const workbook = { formulaValues, context: { locale: "en-US" } };
    const pdf = await renderToPdfPng(store, { ...printOptions, workbook });
    const text = pdfText(pdf.bytes).replace(/\s+/g, " ");
    expect(text).toContain(current ? "423" : "713");
    expect(text).not.toContain(current ? "713" : "423");
    expect(text.includes("FilterHit")).toBe(current);
    expect(text.includes("cached formula values")).toBe(!current);
    // Baseline assembly currently labels every saved cache valid.
    expect(pdf.report).toMatchObject({ formulaValues, formulaCells: { valid: current ? 2 : 1, imported: 0, stale: 0, unavailable: 0 } });
    // Both chart axes rescale with B2, and chart categories follow the filter.
    expect(text).toMatch(current ? /column 500 .*line 500/ : /column 800 .*line 800/);
    expect(text.split("FilterHit").length - 1).toBe(current ? 4 : 0);
    const png = await renderToPdfPng(store, { ...printOptions, workbook, format: "png", pageIndex: 0 });
    expect(await pngColorCount(png.bytes, [68,114,196], 2)).toBeGreaterThan(100);
  }
}, 60000);
