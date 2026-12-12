import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import {
  createPresentation,
  createPresentationChunkPlan,
  createPresentationKernelSession,
  InMemoryChunkStore,
  encodeChunkSnapshot,
  openDocument,
} from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../src/pptx-chunk-codec.js";
async function create() {
  const plan = createPresentationChunkPlan(
    openDocument(createPresentation({ documentId: "advanced" }), { kind: "presentation" }),
  );
  const store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots)
    await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createPresentationKernelSession({
    store,
    actorId: "advanced",
    clientOptions: { inlineFallback: true },
  });
  await session.open();
  return { session, store, chunkId: session.loadedChunkIds[0]! };
}
async function reopen(store: InMemoryChunkStore) {
  const output = await exportChunkedPackageToPptx(store);
  const target = new InMemoryChunkStore({
    formatVersion: 2,
    documentId: "advanced-reopen",
    kind: "presentation",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  await importPptxToChunkedPackage(output.bytes, target, { documentId: "advanced-reopen" });
  const files = unzipSync(output.bytes);
  return { target, xml: (path: string) => strFromU8(files["ppt/" + path + ".xml"]!) };
}
it("round trips shared dimensions, gradients, layouts, slide settings and positioned notes twice", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    await s.editDefinition(chunkId, {
      kind: "template",
      action: "clone",
      id: "copied",
      surface: "layout",
      sourceId: "layout-body",
      name: "Copied",
    });
    await s.setSlideOptions(chunkId, { layoutId: "copied", hidden: true });
    await expect(
      s.editDefinition(chunkId, { kind: "template", action: "delete", id: "copied", surface: "layout" }),
    ).rejects.toThrow();
    await s.editDefinition(chunkId, {
      kind: "placeholder",
      id: "copied",
      surface: "layout",
      type: "sldNum",
      visible: true,
      index: 11,
      text: "1",
      x: 648,
      y: 498,
      width: 50,
      height: 25,
    });
    await s.editDefinition(chunkId, { kind: "template", action: "create", id: "nm", surface: "notes-master" });
    await s.setNotes(chunkId, "Native notes");
    await s.setNotesPlacement(chunkId, {
      notesMasterId: "nm",
      geometry: { x: 12, y: 120, width: 200, height: 80 },
    });
    await s.editDefinition(chunkId, { kind: "size", size: { width: 720, height: 540, unit: "pt" } });
    await s.editDefinition(chunkId, {
      kind: "theme",
      themeId: "theme-default",
      colors: { accent1: "#c0ffee" },
      fonts: { "major-ascii": "Georgia" },
    });
    await s.editDefinition(chunkId, {
      kind: "background",
      background: { kind: "gradient", angle: 24, from: "#ffaa44", to: "#223366" },
    });
    await s.flush();
    let current = store;
    for (let round = 0; round < 2; round++) {
      const { target, xml } = await reopen(current);
      expect(xml("presentation")).toContain('cx="9144000" cy="6858000"');
      expect(xml("slides/slide1")).toContain('show="0"');
      expect(xml("slides/slide1")).toContain("<a:gradFill");
      expect(xml("slides/slide1")).toMatch(/ffaa44/i);
      expect(xml("theme/theme1")).toMatch(/c0ffee/i);
      expect(xml("theme/theme1")).toContain("Georgia");
      expect(xml("notesSlides/notesSlide1")).toContain("Native notes");
      expect(xml("notesSlides/notesSlide1")).toContain('x="152400" y="1524000"');
      expect(xml("notesMasters/notesMaster1")).toContain("<p:notesMaster");
      current = target;
    }
  } finally {
    await s.dispose();
  }
});
it("round trips list metrics, direction, columns, gradients, theme stroke, shadow and unbound endpoints", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    const geometry = { x: 10, y: 10, width: 240, height: 120 };
    const textId = await s.insertTextBox(chunkId, "动词", geometry),
      text = { chunkId, nodeId: textId };
    await s.setTextBoxProperties(text, { direction: "vertical270", columns: 2, columnSpacing: 8 });
    await s.applyAtomicEdits([
      {
        kind: "setParagraphList",
        target: text,
        paragraphIndices: "all",
        listKind: "number",
        level: 2,
        listOptions: { numbering: "romanUcPeriod", start: 4, indent: 39, hanging: 12 },
      },
    ]);
    const shape = {
      chunkId,
      nodeId: await s.insertObject(chunkId, {
        object: { kind: "geometry", nodeId: "box", preset: "rect" },
        geometry,
      }),
    };
    await s.setAppearance(shape, {
      fill: {
        kind: "gradient",
        angle: 45,
        stops: [
          { position: 0, color: "#1177aa" },
          { position: 1, color: "#334466", opacity: 0.5 },
        ],
      },
      stroke: { color: "theme:accent1", dash: "dashDot", width: 2 },
      shadow: { color: "#123456", opacity: 0.4, distance: 8, direction: 45, blur: 4 },
    });
    const connector = {
      chunkId,
      nodeId: await s.insertObject(chunkId, {
        object: { kind: "connector", nodeId: "link", routing: "straight" },
        geometry,
      }),
    };
    await s.bindConnector(connector, { startNodeId: textId, startSite: 0, endNodeId: shape.nodeId, endSite: 2 });
    await s.unbindConnector(connector, "start");
    await s.flush();
    const { xml, target } = await reopen(store);
    const page = xml("slides/slide1");
    for (const token of [
      'numCol="2"',
      'spcCol="101600"',
      'vert="vert270"',
      'type="romanUcPeriod"',
      'startAt="4"',
      "<a:gradFill",
      '<a:schemeClr val="accent1"',
      "<a:outerShdw",
      'val="dashDot"',
      "<a:endCxn",
    ])
      expect(page).toContain(token);
    expect(page).not.toContain("<a:stCxn");
    const second = await reopen(target);
    expect(second.xml("slides/slide1")).toContain('numCol="2"');
  } finally {
    await s.dispose();
  }
});
it("keeps table options, diagonal borders, row/column dimensions and native chart title/data", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    const geometry = { x: 10, y: 10, width: 240, height: 120 };
    const table = { chunkId, nodeId: await s.insertTable(chunkId, 2, 2, geometry) };
    const style = { color: "#773322", width: 2, dash: "dash" } as const;
    await s.setTableCellText(table, 0, 1, "单元格");
    await s.setTableCellProperties(table, 0, 1, {
      width: 150,
      height: 84,
      direction: "vertical",
      vertical: "middle",
      align: "center",
      fill: { kind: "solid", color: "#ffdd33" },
      borders: { down: style, up: style, left: style },
      options: { bandRow: true, firstRow: true },
    });
    const chart = await s.insertChart(
      chunkId,
      "column",
      { categories: ["a", "b"], series: [{ seriesId: "s1", name: "Sales", values: [1, 3] }] },
      geometry,
    );
    await s.setChartAppearance(chunkId, chart, {
      kind: "line",
      title: "Trend",
      legend: "bottom",
      showLabels: true,
      showMajorGridlines: true,
      minimum: 0,
      maximum: 10,
    });
    await expect(s.setChartAppearance(chunkId, chart, { minimum: 99 })).rejects.toThrow();
    await s.flush();
    let current = store;
    for (let i = 0; i < 2; i++) {
      const { xml, target } = await reopen(current);
      for (const token of [
        'firstRow="1"',
        'bandRow="1"',
        "<a:lnTlToBr",
        "<a:lnBlToTr",
        'w="1905000"',
        'h="1066800"',
        'vert="eaVert"',
        "单元格",
      ])
        expect(xml("slides/slide1")).toContain(token);
      expect(xml("charts/chart1")).toContain("Trend");
      expect(xml("charts/chart1")).toContain("<c:majorGridlines");
      expect(xml("charts/chart1")).toContain("<c:lineChart>");
      current = target;
    }
  } finally {
    await s.dispose();
  }
});
it("keeps precise modern comment threads and classic bodies across edit, reanchor, delete and native reopen", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    const nodeId = await s.insertTextBox(chunkId, "a😀BC", { x: 5, y: 5, width: 200, height: 80 });
    const anchor = await s.createTextAnchor({ chunkId, nodeId }, 1, 3);
    const modern = await s.addAnnotation(chunkId, anchor, "Original");
    await s.updateAnnotation(chunkId, modern, { body: "Updated" });
    await s.replyToAnnotation(chunkId, modern, "Reply");
    const classic = await s.addAnnotation(chunkId, { kind: "node-item", nodeId }, "Legacy", "classic");
    await s.removeAnnotation(chunkId, classic);
    expect(s.getSlide(chunkId)!.annotations).toHaveLength(1);
    await s.undo();
    await s.flush();
    const { target, xml } = await reopen(store);
    expect(xml("comments/modern2")).toContain("Reply");
    const again = createPresentationKernelSession({
      store: target,
      actorId: "again",
      clientOptions: { inlineFallback: true },
    });
    await again.open();
    try {
      const view = again.getSlide(again.loadedChunkIds[0]!)!;
      expect(view.annotations.find((a) => a.format === "classic")?.body).toBe("Legacy");
      const thread = view.annotations.find((a) => a.format === "modern")!;
      expect(thread.body).toBe("Updated");
      expect(thread.original?.replies).toHaveLength(1);
      expect(thread.anchor.kind === "item-range" && thread.anchor.quoteFallback).toBe("😀");
      await again.updateAnnotation(view.chunkId, thread.annotationId, {
        anchor: { kind: "node-item", nodeId: view.descriptor.rootNodeId },
        body: "Moved",
      });
      await again.flush();
      const second = await reopen(target);
      expect(second.xml("comments/modern2")).toContain("Moved");
    } finally {
      await again.dispose();
    }
  } finally {
    await s.dispose();
  }
});
it("reuses one CAS image for background, cropped object and an atomic same-session snapshot paste", async () => {
  const { session: s, store, chunkId } = await create();
  try {
    const bytes = Uint8Array.from(
      Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+BlGkAAAAASUVORK5CYII=",
        "base64",
      ),
    );
    const id = await s.insertImage(chunkId, bytes, "image/png", { x: 10, y: 10, width: 200, height: 100 });
    const target = { chunkId, nodeId: id };
    await s.setAppearance(target, {
      crop: { left: 0.1, right: 0.2, top: 0.05, bottom: 0.25 },
      scale: { x: 0.5, y: 1.5 },
    });
    const snapshot = s.captureObjects(chunkId, [id]);
    await s.resizeObject(target, 300, 300);
    const [copy] = await s.cloneObjects(chunkId, [id], chunkId, { x: 5, y: 5 }, { snapshot });
    const view = s.getSlide(chunkId)!;
    expect(view.nodes.get(copy!)!.properties).toMatchObject({
      width: 100,
      height: 150,
      asset: view.nodes.get(id)!.properties.asset,
    });
    await s.setSlideImageBackground(chunkId, bytes, "image/png", true);
    await s.flush();
    const { xml, target: reopened } = await reopen(store);
    expect(xml("slides/slide1")).toContain("<p:bg><p:bgPr><a:blipFill>");
    expect(xml("slides/slide1")).toContain('l="10000"');
    const second = await reopen(reopened);
    expect(second.xml("slides/slide1")).toContain('r="20000"');
  } finally {
    await s.dispose();
  }
});
