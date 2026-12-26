import { expect, it } from "vitest";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { printFixture, printOptions } from "../shared/workbook-print-fixture.js";
import { pngColorCount } from "../shared/fixtures.js";

it("uses one value context for condition fills, data bars and icons when saved values differ from current values", async () => {
  const rules = '<conditionalFormatting sqref="A1"><cfRule type="dataBar" priority="1"><dataBar showValue="0" minLength="0" maxLength="100"><cfvo type="num" val="0"/><cfvo type="num" val="100"/><color rgb="FF3366CC"/></dataBar></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B1"><cfRule type="iconSet" priority="2"><iconSet iconSet="3Arrows" percent="0"><cfvo type="num" val="0"/><cfvo type="num" val="33"/><cfvo type="num" val="67"/></iconSet></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="C1"><cfRule type="cellIs" dxfId="0" priority="3" operator="greaterThan"><formula>50</formula></cfRule></conditionalFormatting>';
  async function colors(formulaValues: "current" | "cached", constant?: number) {
    const value = constant === undefined ? "<f>89+1</f><v>10</v>" : "<v>" + constant + "</v>";
    const store = await printFixture(xml => xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
      '<sheetData><row r="1">' + ["A1","B1","C1"].map(ref => '<c r="' + ref + '">' + value + '</c>').join("") + '</row></sheetData>' + rules), "01-values-text");
    const result = await renderToPdfPng(store, { ...printOptions, format: "png", pageIndex: 0, scale: 2, workbook: { formulaValues } });
    return { bar: await pngColorCount(result.bytes, [51,102,204], 12), icon: await pngColorCount(result.bytes, [81,166,106], 1),
      fill: await pngColorCount(result.bytes, [255,199,206]) };
  }
  const high = await colors("current", 90), low = await colors("current", 10);
  const current = await colors("current"), cached = await colors("cached");
  expect(high.bar).toBeGreaterThan(low.bar);
  expect(high.icon).toBeGreaterThan(low.icon);
  expect(high.fill).toBeGreaterThan(low.fill);
  expect(cached).toEqual(low);
  expect(current).toEqual(high);
}, 60000);

it("suppresses a data bar with a missing saved formula on both sides of the streaming cutoff", async () => {
  for (const rows of [32768, 32769]) {
    const store = await printFixture(xml => xml.replace(/<sheetData>[\s\S]*?<\/sheetData>/,
      '<sheetData><row r="1"><c r="A1"><v>10</v></c></row><row r="2"><c r="A2"><v>90</v></c></row>' +
      '<row r="3"><c r="A3"><f>5+5</f></c></row></sheetData>' +
      '<conditionalFormatting sqref="A1:A' + rows + '"><cfRule type="dataBar" priority="1">' +
      '<dataBar showValue="0"><cfvo type="min"/><cfvo type="max"/><color rgb="FF3366CC"/></dataBar>' +
      '</cfRule></conditionalFormatting>'), "01-values-text");
    const png = await renderToPdfPng(store, { ...printOptions, format: "png", workbook: { formulaValues: "cached" } });
    expect(png.report.diagnostics).toContainEqual(expect.objectContaining({ code: "NativeFormatting", message: "calculation-required" }));
    expect(await pngColorCount(png.bytes, [51,102,204], 12)).toBe(0);
  }
});
