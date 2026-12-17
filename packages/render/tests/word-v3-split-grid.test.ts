import { expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { body, mutateDocx, wordNamespace } from "../../office/tests/regression-fixtures.js";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

it.each([false, true])("keeps centered table borders and empty grid slots when only the middle cell continues, aligned=%s", async aligned => {
  const center = '<w:jc w:val="center"/>';
  const line = (text: string) => '<w:p><w:pPr><w:spacing w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>' + text + '</w:t></w:r></w:p>';
  const cell = (text: string, align?: string) =>
    '<w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/><w:shd w:fill="D9E2F3"/>' +
    (align ? `<w:vAlign w:val="${align}"/>` : "") + '</w:tcPr>' + text + '</w:tc>';
  const bytes = mutateDocx("02-table-merges.docx", {
    "word/settings.xml": () => `<w:settings xmlns:w="${wordNamespace}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>`,
    "word/document.xml": xml => body(xml, '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>' + center +
      '<w:tblCellMar><w:left w:w="140" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tblCellMar><w:tblBorders>' + ["top","left","bottom","right","insideV","insideH"].map(side => `<w:${side} w:val="single" w:sz="8" w:color="000000"/>`).join("") +
      '</w:tblBorders></w:tblPr><w:tblGrid>' + '<w:gridCol w:w="2100"/>'.repeat(3) + '</w:tblGrid><w:tr><w:trPr>' + center + '</w:trPr>' +
      cell(line("Left"), aligned ? "center" : undefined) + cell(Array.from({length:18}, (_, i) => line("Middle" + i)).join("")) + cell(line("Right"), aligned ? "bottom" : undefined) +
      '</w:tr></w:tbl><w:sectPr><w:pgSz w:w="8000" w:h="6000"/><w:pgMar w:top="720" w:right="900" w:bottom="720" w:left="900"/></w:sectPr>'),
  });
  const store = new InMemoryChunkStore({formatVersion:2, documentId:"grid", kind:"document", outline:[], chunkIndex:{}, assetIndex:{}, versionVector:{}});
  await importDocxToChunkedPackage(bytes, store, {documentId:"grid"});
  const harness = await createMacosWordBrowser();
  try {
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>;
      const session = w.wordV3.createWordKernelSession({actorId:"grid",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});
      await session.open();
      const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), {session, mode:"readonly", canvas:{background:false}});
      await editor.ready;
      await editor.canvas.measureAll();
      const print = await w.wordV3.renderWordV3Print(session);
      const check = (page: HTMLElement) => {
        const cells = [...page.querySelectorAll("tr:first-child > td")];
        const first = cells[0]!, bounds = first.getBoundingClientRect();
        const edge = page.ownerDocument.elementFromPoint(bounds.left + 1, bounds.top + 2);
        return { values: cells.map(cell => cell.textContent), boxed: !!page.querySelector(".sdk-word-row-exception-content"),
          fill: getComputedStyle(first).backgroundColor, overhang: bounds.left < page.querySelector(".word-v3-body")!.getBoundingClientRect().left,
          edgeVisible: edge && page.getRootNode() instanceof ShadowRoot && (page.getRootNode() as ShadowRoot).elementFromPoint(bounds.left + 1, bounds.top + 2)?.closest("td") === first };
      };
      const align = (page: HTMLElement) => {
        const cells = page.querySelectorAll("tr:first-child > td");
        const box = cells[0]!.getBoundingClientRect();
        const first = cells[0]!.querySelector("p")!.getBoundingClientRect();
        const last = cells[2]!.querySelector("p")!.getBoundingClientRect();
        return {
          centerError: Math.abs(first.top + first.height / 2 - box.top - box.height / 2),
          bottomError: Math.abs(last.bottom - box.bottom),
        };
      };
      const alignment = [align(print.pages[0])];
      const results = [];
      for (const mode of ["readonly", "edit"]) {
        editor.setMode(mode);
        await editor.canvas.jumpToPage(0);
        await editor.canvas.syncViewport();
        await editor.idle();
        alignment.push(align(editor.canvas.stage.querySelector('[data-word-page-index="0"]')));
        await editor.canvas.jumpToPage(1);
        await editor.canvas.syncViewport();
        await editor.idle();
        results.push(check(editor.canvas.stage.querySelector('[data-word-page-index="1"]')));
      }
      const printed = check(print.pages[1]);
      print.dispose();
      await editor.dispose();
      await session.dispose();
      return {results,printed,alignment};
    }, await wordStoreData(store));
    if (aligned) for (const layout of result.alignment) {
      expect(layout.centerError).toBeLessThan(2);
      expect(layout.bottomError).toBeLessThan(2);
    }
    for (const view of [...result.results, result.printed]) {
      expect(view.values).toEqual(["", expect.stringContaining("Middle17"), ""]);
      expect(view.boxed).toBe(false);
      expect(view.fill).toBe("rgb(217, 226, 243)");
      expect(view.overhang).toBe(true);
    }
    expect(result.results.map(view => view.edgeVisible)).toEqual([true,true]);
  } finally { await harness.close(); }
}, 30000);
