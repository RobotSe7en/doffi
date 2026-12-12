// Build the editable native Office sample with the installed SDK, then verify
// its contents using an independent strict import before writing a new file.
import assert from "node:assert/strict";
import { mkdir, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import {
  createPresentation,
  createPresentationChunkPlan,
  createPresentationKernelSession,
  encodeChunkSnapshot,
  InMemoryChunkStore,
  openDocument,
} from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "@doffi/office";
import { unzipSync, strFromU8 } from "fflate";

const output = resolve(process.argv[2] ?? ".cache/stage8/presentation-native.pptx");
assert.match(output, /\.pptx$/i);
const documentId = "presentation-acceptance";
const plan = createPresentationChunkPlan(
  openDocument(createPresentation({ documentId }), { kind: "presentation" }),
);
const source = new InMemoryChunkStore(plan.manifest);
await source.writeStyles(plan.styles.tokens, plan.styles.themeCss);
for (const part of plan.snapshots) await source.commitChunkSnapshot(part.chunkId, encodeChunkSnapshot(part), 0);
function session(store, actorId) {
  return createPresentationKernelSession({ store, actorId, clientOptions: { inlineFallback: true } });
}
const edit = session(source, "author");
const names = ["设计与交付", "数据处理", "客户运营"];
const values = [24, 36, 28];
const title = "各团队本季度交付量";
const layout = "交付分析";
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
const { bytes } = await exportChunkedPackageToPptx(source);
const store = new InMemoryChunkStore({
  formatVersion: 2,
  documentId: "sample-reopen",
  kind: "presentation",
  outline: [],
  chunkIndex: {},
  assetIndex: {},
  versionVector: {},
});
const strict = await importPptxToChunkedPackage(bytes, store, { documentId: "sample-reopen", mode: "strict" });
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
  assert.notEqual(target.masterId, p.layouts.find((l) => l.layoutId === cover.descriptor.slide.layoutId).masterId);
  assert.equal(analysis.objects.filter((o) => o.kind === "table").length, 1);
  assert.equal(analysis.records.charts[0].kind, "column");
  assert.deepEqual(analysis.records.dataSets[0].series[0].values, values);
  assert.deepEqual(analysis.records.dataSets[0].categories, names);
  const parts = unzipSync(bytes);
  const xml = (prefix) =>
    Object.entries(parts)
      .filter(([path]) => path.startsWith("ppt/" + prefix) && path.endsWith(".xml"))
      .map(([, v]) => strFromU8(v))
      .join("");
  assert.match(xml("theme/theme"), /176B80/i);
  assert.match(xml("slideMasters/slideMaster"), /季度运营回顾/);
  assert.match(xml("slideLayouts/slideLayout"), /sldNum/);
  assert.match(xml("slides/slide1"), /CEE5E8/i);
  assert.match(xml("slides/slide2"), /F4F8FA/i);
  assert.match(xml("slides/slide2"), /bandRow="1"/);
  assert.match(xml("charts/chart"), new RegExp(title));
  assert.match(xml("notesSlides/notesSlide2"), /按项目数/);
  await mkdir(dirname(output), { recursive: true });
  await writeFile(output, bytes, { flag: "wx" });
  console.log(
    JSON.stringify({
      output,
      bytes: bytes.byteLength,
      mode: "strict",
      pages: strict.chunkIds.length,
      masters: p.masters.length,
      layout: target.name,
      chart: title,
      values,
      table: "4×2",
      notes: 2,
    }),
  );
} finally {
  await reopened.dispose();
}
