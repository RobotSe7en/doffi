// Generate a DOCX, or verify a Word resave with "MacQA " inserted at the start.
import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot, wordNativeText } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import {
  importDocxToChunkedPackage,
  exportChunkedPackageToDocx,
} from "@doffi/office";

const [output, input] = process.argv.slice(2);
assert(output && output !== input);
const documentId = "word-native-review";
const session = (store) =>
  createWordKernelSession({
    store,
    actorId: "review",
    clientOptions: { inlineFallback: true },
  });
async function generate() {
  const files = new Map(createWordDocumentSource({ documentId }));
  const body = new TextDecoder().decode(files.get("content.html"));
  const paragraphs = [
    "季度报告",
    "项目名称　",
    "审核意见　",
    "审核通过　",
    "负责团队　",
    "提交日期　",
    "本季度交付量",
  ].map((label, i) => '<p data-node-id="p' + i + '">' + label + "</p>");
  files.set(
    "content.html",
    new TextEncoder().encode(
      body.replace(
        /<p data-node-id="paragraph-1"[^>]*><\/p>/,
        paragraphs.join(""),
      ),
    ),
  );
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }));
  const store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const part of plan.snapshots)
    await store.commitChunkSnapshot(
      part.chunkId,
      encodeChunkSnapshot(part),
      Math.max(0, ...part.operations.map((op) => op.clock)),
    );
  const word = session(store);
  try {
    await word.open();
    const section = word.getStyles().word.metadata.sections[0].sectionId;
    await word.setWordWatermark(section, { kind: "text", text: "草稿" });
    await word.insertControl(
      "p1",
      5,
      { kind: "text", alias: "项目名称" },
      "季度交付",
    );
    await word.insertControl(
      "p2",
      5,
      { kind: "richText", alias: "审核意见" },
      "符合要求",
    );
    await word.insertControl(
      "p3",
      5,
      { kind: "checkBox", alias: "审核通过" },
      true,
    );
    await word.insertControl(
      "p4",
      5,
      {
        kind: "dropDown",
        alias: "负责团队",
        items: [
          { displayText: "设计部", value: "design" },
          { displayText: "工程部", value: "eng" },
        ],
      },
      "eng",
    );
    await word.insertControl(
      "p5",
      5,
      { kind: "date", alias: "提交日期", dateFormat: "yyyy年M月d日" },
      "2026-12-12",
    );
    await word.insertWordDrawing("p6", 6, {
      geometry: {
        x: 0,
        y: 0,
        width: 300,
        height: 180,
        rotation: 0,
        flipH: false,
        flipV: false,
      },
      layout: { mode: "inline" },
      object: {
        kind: "chart",
        chart: {
          kind: "column",
          title: "季度比较",
          legend: "right",
          showLabels: true,
          categories: ["甲", "乙", "丙"],
          series: [
            {
              seriesId: "s1",
              name: "交付量",
              values: [1, 3, 6],
              color: "#2266AA",
            },
          ],
        },
      },
    });
    await word.flush();
    return (await exportChunkedPackageToDocx(store)).bytes;
  } finally {
    await word.dispose();
  }
}

async function verify(bytes) {
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId,
    kind: "document",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  await importDocxToChunkedPackage(bytes, store, { documentId });
  const word = session(store);
  try {
    await word.open();
    const ids = word.getStyles().word.chunks.map((c) => c.chunkId);
    await word.ensureChunksLoaded(ids);
    const content = ids
      .flatMap((id) =>
        [...word.getChunk(id).nodes.values()].map(wordNativeText),
      )
      .join("");
    const controls = word
      .getControls()
      .map((c) => c.kind)
      .sort();
    const drawings = word.getDrawings(),
      chart = drawings.find((d) => d.kind === "chart")?.chart;
    const evidence = {
      edited: content.includes("MacQA"),
      controls,
      watermark: drawings.some((d) => d.watermark),
      chart: chart?.title,
      values: chart?.series[0].values,
    };
    console.log(evidence);
    assert.deepEqual(controls, [
      "checkBox",
      "date",
      "dropDown",
      "richText",
      "text",
    ]);
    assert(evidence.watermark);
    assert.equal(chart.title, "季度比较");
    assert.deepEqual(evidence.values, [1, 3, 6]);
    if (input) assert(evidence.edited);
    for (const value of ["季度交付", "符合要求", "工程部", "2026年12月12日"])
      assert(content.includes(value), value);
    return store;
  } finally {
    await word.dispose();
  }
}
const bytes = input ? await readFile(input) : await generate();
const store = await verify(bytes);
const result = input ? (await exportChunkedPackageToDocx(store)).bytes : bytes;
if (input) await verify(result);
await writeFile(output, result, { flag: "wx" });
