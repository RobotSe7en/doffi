import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createPresentationKernelSession, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { assemblePresentationPackage, createPresentationSource, createPresentationChunkPlan, openDocument } from "@doffi/core/internal";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../../../packages/office/src/pptx-chunk-codec.js";
async function create(documentId = "advanced") {
  const plan = createPresentationChunkPlan(
    openDocument(createPresentationSource({ documentId }), { kind: "presentation" }),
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
    await s.setChartData(
      chunkId,
      chart,
      {
        categories: ["first", "second"],
        series: [{ seriesId: "s1", name: "Revised sales", values: [4, 7] }],
      },
      { expectedDataVersion: null },
    );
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
      expect(xml("charts/chart1")).toContain("Revised sales");
      expect(xml("charts/chart1")).toContain("<c:v>7</c:v>");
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
it("copies a closed document's formatted objects as one edit, deduplicates resources and strictly reopens native output", async () => {
  const { tinyPng } = await import("../shared/tiny-png.js");
  const first = await create("copy-source"),
    second = await create("paste-target");
  const from = first.session,
    to = second.session,
    chunk = first.chunkId;
  const geometry = { x: 35, y: 30, width: 260, height: 100 };
  const text = await from.insertTextBox(chunk, "来源😀", geometry);
  await from.formatText({ chunkId: chunk, nodeId: text }, 0, 2, { bold: true, color: "#176B80" });
  await from.editDefinition(chunk, { kind: "theme", themeId: "theme-default", colors: { accent1: "#EF5223" } });
  const shape = await from.insertObject(chunk, {
    object: { kind: "geometry", nodeId: "shape", preset: "roundRect" },
    geometry,
  });
  await from.setAppearance({ chunkId: chunk, nodeId: shape }, { fill: { kind: "solid", color: "theme:accent1" } });
  const connector = await from.insertObject(chunk, {
    object: { kind: "connector", nodeId: "bound", routing: "straight" },
    geometry,
  });
  await from.bindConnector(
    { chunkId: chunk, nodeId: connector },
    { startNodeId: text, startSite: 0, endNodeId: shape, endSite: 2 },
  );
  const image = await from.insertImage(chunk, tinyPng(), "image/png", geometry);
  const copy = await from.insertImage(chunk, tinyPng(), "image/png", geometry);
  const table = await from.insertTable(chunk, 2, 2, geometry);
  await from.setTableCellText({ chunkId: chunk, nodeId: table }, 0, 1, "保留样式");
  await from.setTableCellProperties({ chunkId: chunk, nodeId: table }, 0, 1, {
    fill: { kind: "solid", color: "#12A4F9" },
  });
  const chart = await from.insertChart(
    chunk,
    "column",
    { categories: ["Jan", "Feb"], series: [{ seriesId: "s", name: "Units", values: [14, 28] }] },
    geometry,
  );
  await from.setChartAppearance(chunk, chart, { title: "Sales", showLabels: true });
  const ids = [
    text,
    shape,
    connector,
    image,
    copy,
    table,
    from.getSlide(chunk)!.objects.find((o) => o.kind === "chart")!.nodeId,
  ];
  const snapshot = from.captureObjects(chunk, ids);
  await from.replaceText({ chunkId: chunk, nodeId: text }, 0, 2, "已变");
  await from.dispose();
  const original = second.store.putAsset.bind(second.store);
  let uploads = 0;
  second.store.putAsset = async (...args) => {
    uploads++;
    return original(...args);
  };
  const paste = () => to.cloneObjects(chunk, ids, second.chunkId, { x: 17, y: 9 }, { snapshot });
  try {
    await expect(to.cloneObjects(chunk, ids, second.chunkId, { x: 17, y: 9 }, { snapshot: {} })).rejects.toThrow();
    await expect(
      to.cloneObjects(chunk, ids, second.chunkId, { x: 17, y: 9 }, { snapshot, removeSources: true }),
    ).rejects.toThrow();
    const pasted = await paste();
    const v = to.getSlide(second.chunkId)!;
    expect(v.objects).toHaveLength(ids.length);
    expect(v.nodes.get(pasted[0]!)!.text).toBe("来源😀");
    expect(v.nodes.get(pasted[0]!)!.properties.x).toBe(52);
    expect(v.nodes.get(pasted[1]!)!.attributes.style).toMatch(/ef5223/i);
    expect(v.nodes.get(pasted[2]!)!.properties.object).toMatchObject({
      startNodeId: pasted[0],
      endNodeId: pasted[1],
    });
    expect(v.projection.marks.some((m) => m.key === "bold" && m.value === true)).toBe(true);
    await to.undo();
    expect(to.getSlide(second.chunkId)!.objects).toHaveLength(0);
    await to.redo();
    await paste();
    expect(uploads).toBe(1);
    expect(to.getSlide(second.chunkId)!.objects).toHaveLength(2 * ids.length);
    await to.flush();
    const { target, xml } = await reopen(second.store);
    expect(xml("slides/slide1")).toContain("保留样式");
    expect(xml("slides/slide1")).toMatch(/12A4F9/i);
    expect(xml("slides/slide1")).toMatch(/ef5223/i);
    expect(xml("charts/chart1")).toContain("Sales");
    // An imported deck stores the image reference on a nested img and
    // its appearance in stylesheet classes, unlike new in-session objects.
    const imported = createPresentationKernelSession({
      actorId: "imported",
      store: target,
      clientOptions: { inlineFallback: true },
    });
    const receiver = await create("from-native");
    try {
      await imported.open();
      const page = imported.getSlides()[0]!.chunkId;
      const objects = imported.getSlide(page)!.objects.map((o) => o.nodeId);
      const transferred = imported.captureObjects(page, objects);
      await receiver.session.cloneObjects(
        page,
        objects,
        receiver.chunkId,
        { x: 10, y: 10 },
        { snapshot: transferred },
      );
      await receiver.session.flush();
      const native = await reopen(receiver.store);
      expect(native.xml("slides/slide1")).toContain("保留样式");
      expect(native.xml("slides/slide1")).toMatch(/12A4F9/i);
      expect(native.xml("slides/slide1")).toMatch(/ef5223/i);
      expect(native.xml("charts/chart1")).toContain("Sales");
    } finally {
      await imported.dispose();
      await receiver.session.dispose();
    }
    const firstReopen = await exportChunkedPackageToPptx(target);
    const fresh = new InMemoryChunkStore({
      formatVersion: 2,
      documentId: "cross-reopen",
      kind: "presentation",
      outline: [],
      chunkIndex: {},
      assetIndex: {},
      versionVector: {},
    });
    await importPptxToChunkedPackage(firstReopen.bytes, fresh, { documentId: "cross-reopen", mode: "strict" });
  } finally {
    await to.dispose();
  }
});
it("uses unique master and layout numbers plus native notes-body placeholders on newly authored pages", async () => {
  const { session: s, store, chunkId } = await create("new-presenter-notes");
  try {
    await s.editDefinition(chunkId, {
      kind: "template",
      surface: "master",
      action: "clone",
      sourceId: "master-default",
      id: "second-master",
    });
    await s.editDefinition(chunkId, {
      kind: "template",
      surface: "layout",
      action: "clone",
      sourceId: "layout-blank",
      id: "second-layout",
      parentId: "second-master",
    });
    const second = await s.addSlide({ layoutId: "second-layout" });
    await s.setNotes(chunkId, "First speaker note");
    await s.setNotes(second, "Second speaker note");
    await s.flush();
    let source = store;
    for (let round = 0; round < 2; round++) {
      const { bytes } = await exportChunkedPackageToPptx(source);
      const files = unzipSync(bytes);
      const part = (path: string) => strFromU8(files["ppt/" + path]!);
      const all =
        part("presentation.xml") + part("slideMasters/slideMaster1.xml") + part("slideMasters/slideMaster2.xml");
      const ids = Array.from(all.matchAll(/<p:sld(?:Master|Layout)Id id="(\d+)"/g), (match) => match[1]);
      expect(ids.length).toBeGreaterThan(3);
      expect(new Set(ids).size).toBe(ids.length);
      expect(part("presentation.xml")).toContain("<p:notesMasterId ");
      expect(part("_rels/presentation.xml.rels")).toContain('Target="notesMasters/notesMaster1.xml"');
      expect(part("notesMasters/notesMaster1.xml")).toContain('<p:ph type="body" idx="1"');
      const theme = (path: string) => part(path).match(/Target="[^"]*\/(theme\d+\.xml)"/)?.[1];
      const noteTheme = theme("notesMasters/_rels/notesMaster1.xml.rels");
      expect(noteTheme).toBeDefined();
      const assigned = [noteTheme, ...[1, 2].map((i) => theme("slideMasters/_rels/slideMaster" + i + ".xml.rels"))];
      expect(new Set(assigned).size).toBe(3);
      expect(Object.keys(files).filter((path) => /^ppt\/theme\/theme\d+\.xml$/.test(path)).sort()).toEqual(
        assigned.map((name) => "ppt/theme/" + name).sort(),
      );
      for (const name of assigned) expect(part("theme/" + name)).toBe(part("theme/" + noteTheme));
      for (const index of [1, 2]) {
        expect(theme("slideMasters/_rels/slideMaster" + index + ".xml.rels")).not.toBe(noteTheme);
        expect(part("notesSlides/_rels/notesSlide" + index + ".xml.rels")).toContain(
          'Target="../notesMasters/notesMaster1.xml"',
        );
        const notes = part("notesSlides/notesSlide" + index + ".xml");
        expect(notes).toContain('<p:ph type="body" idx="1"');
        expect(notes).not.toContain('txBox="1"');
      }
      const documentId = "reopened-notes-" + round;
      source = new InMemoryChunkStore({
        formatVersion: 2,
        documentId,
        kind: "presentation",
        outline: [],
        chunkIndex: {},
        assetIndex: {},
        versionVector: {},
      });
      const strict = await importPptxToChunkedPackage(bytes, source, { documentId, mode: "strict" });
      const reopened = createPresentationKernelSession({
        store: source,
        actorId: "notes-reader",
        clientOptions: { inlineFallback: true },
      });
      try {
        await reopened.open();
        const masters = reopened.getStyles().presentation.metadata.presentation.notesMasters;
        expect(masters).toHaveLength(1);
        const slides = await reopened.ensureChunksLoaded(strict.chunkIds);
        expect(
          slides.map((slide) => {
            const notes = (
              slide.records.stories as unknown as { kind: string; bodyNodeId: string; notesMasterId: string }[]
            ).find((story) => story.kind === "notes")!;
            expect(notes.notesMasterId).toBe(masters[0]!.notesMasterId);
            return slide.nodes.get(notes.bodyNodeId)?.text;
          }),
        ).toEqual(["First speaker note", "Second speaker note"]);
      } finally {
        await reopened.dispose();
      }
    }
  } finally {
    await s.dispose();
  }
});

it("detaches only live previews at native assembly without mutating the editable source", async () => {
  const {session, chunkId} = await create();
  try {
    const view = session.getSlide(chunkId)!;
    const fragment = {feature:"transition", ownerId:view.descriptor.slideId, part:"ppt/slides/slide1.xml", xml:"<p:transition/>"};
    const live = {...view, records:{...view.records, nativePreview:[fragment]}};
    const removed = {...live, descriptor:{...view.descriptor, deleted:true}};
    const extracted: NonNullable<Parameters<typeof assemblePresentationPackage>[4]> = [];
    const styles = session.getStyles();
    const native = assemblePresentationPackage("advanced", styles, [live,removed], undefined, extracted);
    expect(extracted).toEqual([fragment]);
    expect(JSON.parse(strFromU8(native.get("metadata.json")!)).presentation.nativePreview).toEqual([]);
    const editable = assemblePresentationPackage("advanced", styles, [live]);
    expect(JSON.parse(strFromU8(editable.get("metadata.json")!)).presentation.nativePreview).toEqual([fragment]);
  } finally { await session.dispose(); }
});
