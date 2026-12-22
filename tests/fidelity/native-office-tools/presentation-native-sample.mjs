// Build the editable native Office sample with the installed SDK, then verify
// its contents using an independent strict import before writing a new file.
// Generate: node presentation-native-sample.mjs original.pptx
// In PowerPoint, append " DoffiP16" to the first slide's title and Save As.
// Verify: node presentation-native-sample.mjs reexported.pptx edited.pptx
import assert from "node:assert/strict";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { createPresentationKernelSession, encodeChunkSnapshot, InMemoryChunkStore } from "@doffi/core";
import { createPresentationSource, createPresentationChunkPlan, openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "@doffi/office";
import { unzipSync, strFromU8 } from "fflate";

const output = resolve(process.argv[2] ?? ".cache/stage8/presentation-native.pptx");
assert.match(output, /\.pptx$/i);
const input = process.argv[3] ? resolve(process.argv[3]) : undefined;
if (input) {
  assert.match(input, /\.pptx$/i);
  assert.notEqual(input, output, "The edited file must never be overwritten.");
}
function session(store, actorId) {
  return createPresentationKernelSession({ store, actorId, clientOptions: { inlineFallback: true } });
}
const names = ["设计与交付", "数据处理", "客户运营"];
const values = [24, 36, 28];
const title = "各团队本季度交付量";
const layout = "交付分析";
async function generate() {
  const documentId = "presentation-acceptance";
  const plan = createPresentationChunkPlan(
    openDocument(createPresentationSource({ documentId }), { kind: "presentation" }),
  );
  const source = new InMemoryChunkStore(plan.manifest);
  await source.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const part of plan.snapshots) await source.commitChunkSnapshot(part.chunkId, encodeChunkSnapshot(part), 0);
  const edit = session(source, "author");
  try {
    await edit.open();
    const first = edit.getSlides()[0].chunkId;
    const define = (change) => edit.editDefinition(first, change);
    await define({ kind: "size", size: { unit: "pt", width: 960, height: 540 } });
    await define({
      kind: "theme",
      themeId: "theme-default",
      colors: { accent1: "#176B80", accent2: "#C96A2B" },
      fonts: { "major-ascii": "Georgia" },
    });
    await define({
      kind: "template",
      surface: "master",
      action: "clone",
      sourceId: "master-default",
      id: "analysis-master",
      name: "交付情况",
    });
    await define({
      kind: "template",
      surface: "layout",
      action: "clone",
      sourceId: "layout-blank",
      parentId: "analysis-master",
      id: "analysis-layout",
      name: layout,
    });
    await define({
      kind: "placeholder",
      surface: "master",
      id: "analysis-master",
      index: 11,
      type: "ftr",
      visible: true,
      text: "季度运营回顾",
      x: 52,
      y: 496,
      width: 260,
      height: 24,
    });
    await define({
      kind: "placeholder",
      surface: "layout",
      id: "analysis-layout",
      index: 12,
      type: "sldNum",
      visible: true,
      text: "2",
      x: 860,
      y: 496,
      width: 52,
      height: 24,
    });
    await define({ kind: "background", background: { kind: "solid", color: "#F4F8FA" } });
    await define({
      kind: "background",
      chunkId: first,
      background: { kind: "gradient", angle: 32, from: "#F7FAFC", to: "#CEE5E8" },
    });
    const second = await edit.addSlide({ layoutId: "analysis-layout", name: layout });
    const label = async (chunkId, text, x, y, width, height, fontSize, color, bold = false) => {
      const nodeId = await edit.insertTextBox(chunkId, text, { x, y, width, height });
      await edit.formatText({ chunkId, nodeId }, 0, text.length, { fontSize, color, bold });
    };
    await label(first, "季度运营回顾", 58, 94, 810, 86, 48, "#173B48", true);
    await label(first, "三支团队共交付 88 个项目", 58, 206, 830, 58, 30, "#176B80");
    await label(first, "数据处理团队完成 36 个项目，占总量的 41%。", 58, 300, 800, 55, 21, "#244759");
    await edit.setNotes(first, "请在放映时介绍团队分工，并切换至下一页查看明细。");
    await label(second, "数据处理团队交付量居首", 46, 34, 878, 66, 33, "#173B48", true);
    const chart = await edit.insertChart(
      second,
      "column",
      { categories: names, series: [{ seriesId: "completed", name: "项目数", values }] },
      { x: 44, y: 125, width: 494, height: 306 },
    );
    await edit.setChartAppearance(second, chart, {
      title,
      legend: "bottom",
      showLabels: true,
      showMajorGridlines: true,
      minimum: 0,
      maximum: 40,
      majorUnit: 10,
    });
    const table = {
      chunkId: second,
      nodeId: await edit.insertTable(second, 4, 2, { x: 575, y: 151, width: 340, height: 240 }),
    };
    const lines = [["团队", "项目数"], ...names.map((n, i) => [n, String(values[i])])];
    for (const [row, cells] of lines.entries())
      for (const [column, value] of cells.entries()) {
        await edit.setTableCellText(table, row, column, value);
        await edit.setTableCellProperties(table, row, column, {
          align: column ? "center" : "left",
          vertical: "middle",
          fill: { kind: "solid", color: !row ? "#B7DCE3" : row % 2 ? "#FFFFFF" : "#E3EFF2" },
          height: 60,
          width: column ? 116 : 224,
          borders: { bottom: { width: 1, color: "#77A9B4" } },
          options: { bandRow: true, firstRow: true },
        });
      }
    await edit.setNotes(second, "图表与右侧表格分别可编辑。按项目数比较三个团队。");
    await edit.flush();
  } finally {
    await edit.dispose();
  }
  return source;
}

const stages = [];
async function verify(bytes, phase) {
  const documentId = "sample-" + phase;
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId,
    kind: "presentation",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  const strict = await importPptxToChunkedPackage(bytes, store, { documentId, mode: "strict" });
  assert.equal(strict.chunkIds.length, 2);
  const reopened = session(store, "reader");
  try {
    await reopened.open();
    const [cover, analysis] = await reopened.ensureChunksLoaded(strict.chunkIds);
    const p = reopened.getStyles().presentation.metadata.presentation;
    assert.deepEqual([p.size.width, p.size.height], [960, 540]);
    assert.equal(p.masters.length, 2);
    const target = p.layouts.find((l) => l.layoutId === analysis.descriptor.slide.layoutId);
    assert.equal(target.name, layout);
    assert.notEqual(
      target.masterId,
      p.layouts.find((l) => l.layoutId === cover.descriptor.slide.layoutId).masterId,
    );

    // Read the visible title from the page object, not from the master footer
    // or a raw XML substring. PowerPoint can split the edit into multiple runs.
    const expected = "季度运营回顾" + (input ? "DoffiP16" : "");
    const titles = cover.objects
      .map((o) => cover.nodes.get(o.nodeId).text.trim())
      .filter((text) => text.replace(/\s/g, "") === expected);
    assert.equal(titles.length, 1, phase + " must contain exactly one edited cover title " + expected);
    const tables = analysis.objects.filter((o) => o.kind === "table");
    assert.equal(tables.length, 1);
    assert.equal(tables[0].grid.length, 2);
    const rows = [];
    const readRows = (node) => {
      if (node.tagName === "tr") {
        rows.push(
          node.children.filter((child) => ["td", "th"].includes(child.tagName)).map((cell) => cell.text.trim()),
        );
      } else {
        node.children.forEach(readRows);
      }
    };
    readRows(analysis.nodes.get(tables[0].nodeId));
    assert.deepEqual(rows, [["团队", "项目数"], ...names.map((name, i) => [name, String(values[i])])]);
    assert.equal(analysis.records.charts.length, 1);
    const chart = analysis.records.charts[0];
    assert.equal(chart.kind, "column");
    const data = analysis.records.dataSets.find((d) => d.dataSetId === chart.dataSetId);
    assert.deepEqual(data.series[0].values, values);
    assert.deepEqual(data.categories, names);
    assert.equal(analysis.nodes.get(chart.titleNodeId).text.trim(), title);
    const parts = unzipSync(bytes);
    const xml = (prefix) =>
      Object.entries(parts)
        .filter(([path]) => path.startsWith("ppt/" + prefix) && path.endsWith(".xml"))
        .map(([, v]) => strFromU8(v))
        .join("");
    const text = (prefix) => xml(prefix).replace(/<[^>]+>/g, "");
    assert.match(xml("theme/theme"), /176B80/i);
    assert.match(xml("theme/theme"), /C96A2B/i);
    assert.match(xml("theme/theme"), /Georgia/i);
    assert.match(text("slideMasters/slideMaster"), /季度运营回顾/);
    assert.match(xml("slideLayouts/slideLayout"), /sldNum/);
    assert.match(xml("slides/slide1"), /CEE5E8/i);
    assert.match(xml("slides/slide1"), /F7FAFC/i);
    assert.match(xml("slides/slide2"), /F4F8FA/i);
    assert.match(xml("slides/slide2"), /bandRow="(?:1|true)"/);
    assert.match(text("charts/chart"), new RegExp(title));
    assert.match(text("notesSlides/notesSlide1"), /团队分工/);
    assert.match(text("notesSlides/notesSlide2"), /按项目数/);
    stages.push({
      phase,
      bytes: bytes.byteLength,
      mode: "strict",
      pages: strict.chunkIds.length,
      cover: titles[0],
      masters: p.masters.length,
      layout: target.name,
      chart: title,
      values: data.series[0].values,
      table: rows.length + "×" + tables[0].grid.length,
      notes: 2,
    });
    return store;
  } finally {
    await reopened.dispose();
  }
}

const source = input ? await verify(await readFile(input), "edited-input") : await generate();
const { bytes } = await exportChunkedPackageToPptx(source);
await verify(bytes, input ? "sdk-reexport" : "generated");
await mkdir(dirname(output), { recursive: true });
await writeFile(output, bytes, { flag: "wx" });
console.log(JSON.stringify({ input, output, ...stages[stages.length - 1], stages }));
