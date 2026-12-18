import { readFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { A, P, R, PKG, attr, child, elements, xml } from "../../../packages/office/src/ooxml/xml.js";
import { relationshipPartPath, resolveResourcePath } from "../../../packages/office/src/ooxml/opc-paths.js";
import { DEFAULT_DOCUMENT_READ_LIMITS, createPresentationKernelSession, InMemoryChunkStore } from "@doffi/core";
import { exportChunkedPackageToPptx, importPptxToChunkedPackage } from "../../../packages/office/src/pptx-chunk-codec.js";

// Microsoft PowerPoint 16.114.1 observations, 2026-11-25, 0c96afe3.
// Only the independent public source is used; no V1 model/session is loaded.
const original = async () => new Uint8Array(await readFile(new URL("../../../examples/pptx/01-rich-text.pptx", import.meta.url)));
const empty = () => new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
async function session(bytes: Uint8Array) {
  const store = empty();
  await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt" });
  const kernel = createPresentationKernelSession({ store, actorId: "mac-parity", clientOptions: { inlineFallback: true } });
  await kernel.open();
  return { store, kernel };
}

describe("macOS PowerPoint parity through the current v3 Kernel and codec", () => {
  it.each(["10-notes", "13-multi-slide"])("gives the notes master an independent theme part across two exports of %s", async name => {
    let bytes: Uint8Array = await readFile(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url));
    for (let pass = 0; pass < 2; pass++) {
      const store = empty();
      await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt" });
      bytes = (await exportChunkedPackageToPptx(store, { verifyReopen: true })).bytes;
      const parts = unzipSync(bytes);
      const theme = (path: string) => strFromU8(parts[path]!).match(/Target="\.\.\/(theme\/theme\d+\.xml)"/)?.[1];
      const slide = theme("ppt/slideMasters/_rels/slideMaster1.xml.rels");
      const notes = theme("ppt/notesMasters/_rels/notesMaster1.xml.rels");
      expect(slide).toBeDefined();
      expect(notes).toBeDefined();
      expect(notes).not.toBe(slide);
      expect(Object.keys(parts).filter(key => /^ppt\/theme\/theme\d+\.xml$/.test(key))).toHaveLength(2);
      expect(strFromU8(parts["ppt/" + notes]!)).toBe(strFromU8(parts["ppt/" + slide]!));
      expect(parts["ppt/notesSlides/notesSlide1.xml"]).toBeDefined();
    }
  });
  it("replays native formats and defaults on both themes and shifts each surface reference once", async () => {
    const parts = unzipSync(await readFile(new URL("../../../examples/pptx/10-notes.pptx", import.meta.url)));
    const theme = "ppt/theme/theme1.xml";
    const gradient = '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>';
    const defaults = '<a:objectDefaults><a:spDef><a:spPr><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:spPr><a:bodyPr/><a:lstStyle/></a:spDef></a:objectDefaults>';
    parts[theme] = strToU8(strFromU8(parts[theme]!)
      .replace("<a:bgFillStyleLst>", "<a:bgFillStyleLst>" + gradient)
      .replace("</a:theme>", defaults + "</a:theme>"));
    const surfaces = ["slideMasters/slideMaster1", "slideLayouts/slideLayout1", "slides/slide1", "notesMasters/notesMaster1", "notesSlides/notesSlide1"];
    const style = '<p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent3"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style>';
    const shape = '<p:sp><p:nvSpPr><p:cNvPr id="99" name="Theme shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' + style + '</p:sp>';
    for (const surface of surfaces) {
      const key = "ppt/" + surface + ".xml";
      parts[key] = strToU8(strFromU8(parts[key]!)
        .replace("<p:spTree>", '<p:bg><p:bgRef idx="1002"><a:schemeClr val="accent4"/></p:bgRef></p:bg><p:spTree>')
        .replace("</p:spTree>", shape + "</p:spTree>"));
    }
    let bytes: Uint8Array = zipSync(parts);
    for (let pass = 0; pass < 2; pass++) {
      const store = empty();
      await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt", mode: "compatible" });
      bytes = (await exportChunkedPackageToPptx(store, { verifyReopen: true })).bytes;
      const output = unzipSync(bytes);
      const read = (part: string) => xml(output[part]!, part, DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
      const target = (part: string) => {
        const rel = elements(read(relationshipPartPath(part)), "Relationship", PKG).find(n => attr(n, "Type", "") === R + "/theme");
        return resolveResourcePath(attr(rel, "Target", "")!, part);
      };
      const main = target("ppt/slideMasters/slideMaster1.xml"), notes = target("ppt/notesMasters/notesMaster1.xml");
      expect(main).not.toBe(notes);
      expect(Object.keys(output).filter(part => /^ppt\/theme\/theme\d+\.xml$/.test(part)).sort()).toEqual([main, notes].sort());
      const offset = 3 * (pass + 1);
      for (const path of [main, notes]) {
        const root = read(path), format = child(child(root, "themeElements", A), "fmtScheme", A)!;
        const props = child(child(child(root, "objectDefaults", A), "spDef", A), "spPr", A);
        expect(attr(child(child(props, "solidFill", A), "srgbClr", A), "val", "")).toBe("00FF00");
        const list = (name: string) => elements(child(format, name, A)!, undefined, A);
        for (const name of ["fillStyleLst", "lnStyleLst", "effectStyleLst"]) expect(list(name)).toHaveLength(offset + 3);
        const backgrounds = list("bgFillStyleLst");
        expect(backgrounds).toHaveLength(offset + 4);
        expect(attr(child(backgrounds[0], "path", A), "path", "")).toBe("circle");
        expect(attr(list("lnStyleLst")[2], "w", "")).toBe("38100");
        for (const surface of surfaces.filter(name => name.startsWith("notes") === (path === notes))) {
          const content = child(read("ppt/" + surface + ".xml"), "cSld", P);
          const bg = child(child(content, "bg", P), "bgRef", P);
          const index = Number(attr(bg, "idx", ""));
          expect(index, surface).toBe(1000 + offset + 2);
          expect(attr(child(backgrounds[index - 1001], "schemeClr", A), "val", "")).toBe("phClr");
          const shape = elements(child(content, "spTree", P)!, "sp", P).at(-1);
          const refs = child(shape, "style", P);
          expect(attr(child(refs, "fontRef", A), "idx", "")).toBe("minor");
          const ref = (name: string) => Number(attr(child(refs, name, A), "idx", ""));
          expect([ref("lnRef"), ref("fillRef"), ref("effectRef")], surface).toEqual([offset + 1, offset + 1, 0]);
          expect(attr(list("lnStyleLst")[ref("lnRef") - 1], "w", "")).toBe("25400");
          expect(attr(child(list("fillStyleLst")[ref("fillRef") - 1], "schemeClr", A), "val", "")).toBe("phClr");
        }
      }
    }
  });
  it("retains the deck's paragraph-level fonts without inventing end runs on re-export", async () => {
    const parts = unzipSync(await original());
    const deck = "ppt/presentation.xml", slide = "ppt/slides/slide1.xml";
    const level = (n: number, face: string) =>
      `<a:lvl${n}pPr><a:defRPr><a:ea typeface="${face}"/></a:defRPr></a:lvl${n}pPr>`;
    parts[deck] = strToU8(strFromU8(parts[deck]!).replace("</p:presentation>",
      "<p:defaultTextStyle>" + level(1, "Noto Serif CJK SC") + level(2, "Noto Sans CJK SC") +
      "</p:defaultTextStyle></p:presentation>"));
    const heading = '<a:p><a:r><a:rPr sz="2100" b="1"/><a:t>无显式段落标记</a:t></a:r></a:p>';
    const body = '<a:p><a:pPr lvl="1"/><a:r><a:t>正文</a:t></a:r><a:endParaRPr sz="1400"/></a:p>';
    parts[slide] = strToU8(strFromU8(parts[slide]!).replace(/<a:p>[\s\S]*<\/a:p>/, heading + body));
    let bytes: Uint8Array = zipSync(parts);
    for (let pass = 0; pass < 2; pass++) {
      const store = empty();
      await importPptxToChunkedPackage(bytes, store, { documentId: "mac-ppt" });
      bytes = (await exportChunkedPackageToPptx(store, { verifyReopen: true })).bytes;
      const output = unzipSync(bytes);
      const read = (part: string) => xml(output[part]!, part, DEFAULT_DOCUMENT_READ_LIMITS, { nodes: 0 });
      const defaults = child(read(deck), "defaultTextStyle", P);
      const face = (n: number) => attr(child(child(child(defaults, "lvl" + n + "pPr", A), "defRPr", A), "ea", A), "typeface", "");
      expect([face(1), face(2)]).toEqual(["Noto Serif CJK SC", "Noto Sans CJK SC"]);
      const tree = child(child(read(slide), "cSld", P), "spTree", P);
      const paragraphs = elements(child(child(tree, "sp", P), "txBody", P), "p", A);
      expect(paragraphs).toHaveLength(2);
      expect(child(paragraphs[0], "endParaRPr", A)).toBeUndefined();
      expect(attr(child(paragraphs[1], "endParaRPr", A), "sz", "")).toBe("1400");
    }
  });

  it.each([0, 7, 9999])("MAC-PPT-NUM preserves firstSlideNum=%i across live editing, undo and two native reopens", async first => {
    const parts = unzipSync(await original());
    parts["ppt/presentation.xml"] = strToU8(strFromU8(parts["ppt/presentation.xml"]!).replace("<p:presentation ", `<p:presentation firstSlideNum="${first}" `));
    let bytes: Uint8Array = zipSync(parts);
    for (let pass = 0; pass < 2; pass++) {
      const { store, kernel } = await session(bytes);
      try {
        expect(kernel.getStyles().presentation.metadata.presentation.firstSlideNumber).toBe(first);
        const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
        await kernel.insertText(target, 0, "编辑𠀀");
        expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe("编辑𠀀" + before);
        await kernel.undo();
        expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
        expect(kernel.canUndo).toBe(false);
        await kernel.redo();
        await kernel.flush();
        bytes = (await exportChunkedPackageToPptx(store)).bytes;
        expect(strFromU8(unzipSync(bytes)["ppt/presentation.xml"]!)).toContain(`firstSlideNum="${first}"`);
      } finally { await kernel.dispose(); }
    }
  });

  it.each([-1, 10000, 1.5])("MAC-PPT-NUM rejects the original invalid firstSlideNum=%i before accepting a package", async first => {
    const parts = unzipSync(await original());
    parts["ppt/presentation.xml"] = strToU8(strFromU8(parts["ppt/presentation.xml"]!).replace("<p:presentation ", `<p:presentation firstSlideNum="${first}" `));
    await expect(importPptxToChunkedPackage(zipSync(parts), empty(), { documentId: "mac-ppt" })).rejects.toMatchObject({ code: "InvalidDocument" });
  });

  it("MAC-PPT-FONT preserves an out-of-order East Asian font as inactive and exports only the effective cascade", async () => {
    const parts = unzipSync(await original()), path = "ppt/slides/slide1.xml";
    const xml = strFromU8(parts[path]!);
    expect(xml).toContain('<a:ea typeface="Noto Sans CJK SC"/><a:cs typeface="Liberation Sans"/>');
    parts[path] = strToU8(xml.replace('<a:ea typeface="Noto Sans CJK SC"/><a:cs typeface="Liberation Sans"/>', '<a:cs typeface="Liberation Sans"/><a:ea typeface="Noto Serif CJK SC"/>'));
    const { store, kernel } = await session(zipSync(parts));
    try {
      const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, ignored = [...view.nodes.values()].find(node => node.attributes.style?.includes("--office-ignored-font-east-asia"));
      expect(ignored).toBeDefined();
      expect(ignored!.attributes.style).toContain('--office-ignored-font-east-asia:"Noto Serif CJK SC"');
      expect(ignored!.attributes.style).not.toMatch(/(?:^|;)--office-font-east-asia:/);
      const object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
      await kernel.insertText(target, 0, "原生字体 ");
      await kernel.flush();
      const output = (await exportChunkedPackageToPptx(store)).bytes;
      expect(strFromU8(unzipSync(output)[path]!)).not.toContain('typeface="Noto Serif CJK SC"');
      const again = await session(output);
      try { const slide = again.kernel.getSlide(again.kernel.loadedChunkIds[0]!)!; expect(slide.nodes.get(slide.objects.find(o => o.kind === "text")!.nodeId)!.text).toBe("原生字体 " + before); }
      finally { await again.kernel.dispose(); }
      await kernel.undo();
      expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
    } finally { await kernel.dispose(); }
  });

  it("MAC-PPT-CSS accepts repeated native formatting under the original CSS budget and preserves live edits on native reopen", async () => {
    const parts = unzipSync(await original()), path = "ppt/slides/slide1.xml", xml = strFromU8(parts[path]!), run = xml.match(/<a:r>[\s\S]*?<\/a:r>/)![0];
    parts[path] = strToU8(xml.replace(run, run.repeat(6000)));
    const bytes = zipSync(parts), untouched = bytes.slice(), { store, kernel } = await session(bytes);
    try {
      const view = kernel.getSlide(kernel.loadedChunkIds[0]!)!, object = view.objects.find(o => o.kind === "text")!, target = { chunkId: view.chunkId, nodeId: object.nodeId }, before = view.nodes.get(object.nodeId)!.text!;
      expect(before).toContain("中文与 Latin 😀，".repeat(6000));
      expect(bytes).toEqual(untouched);
      await kernel.insertText(target, 0, "新增");
      await kernel.flush();
      const again = await session((await exportChunkedPackageToPptx(store)).bytes);
      try { const slide = again.kernel.getSlide(again.kernel.loadedChunkIds[0]!)!; expect(slide.nodes.get(slide.objects.find(o => o.kind === "text")!.nodeId)!.text).toBe("新增" + before); }
      finally { await again.kernel.dispose(); }
      await kernel.undo();
      expect(kernel.getSlide(view.chunkId)!.nodes.get(object.nodeId)!.text).toBe(before);
      expect(kernel.canUndo).toBe(false);
      await expect(importPptxToChunkedPackage(bytes, empty(), { documentId: "mac-ppt", limits: { maxCssNodes: 6000 } })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    } finally { await kernel.dispose(); }
  });
});

it("retains PowerPoint's chart preset and rounded frame on strict reopen after native editing", async () => {
  const parts = unzipSync(new Uint8Array(await readFile(new URL("../../../examples/pptx/09-charts.pptx", import.meta.url))));
  const path = "ppt/charts/chart1.xml";
  parts[path] = strToU8(strFromU8(parts[path]!).replace("<c:chart>", '<c:roundedCorners val="1"/><c:style val="2"/><c:chart>'));
  const first = await session(zipSync(parts));
  try {
    const output = await exportChunkedPackageToPptx(first.store);
    const native = strFromU8(unzipSync(output.bytes)[path]!);
    expect(native).toContain('<c:roundedCorners val="1"/>');
    expect(native).toContain('<c:style val="2"/>');
    const second = await session(output.bytes);
    try {
      const charts = second.kernel.getSlide(second.kernel.loadedChunkIds[0]!)!.records.charts ?? [];
      expect(charts).toContainEqual(expect.objectContaining({ nativeStyle: 2, roundedCorners: true }));
    } finally { await second.kernel.dispose(); }
  } finally { await first.kernel.dispose(); }
});

it("removes the former native EMF on image replacement and restores it on undo", async () => {
  const parts = unzipSync(await readFile(new URL("../../../examples/pptx/07-images.pptx", import.meta.url)));
  const png = parts["ppt/media/sample.png"]!;
  delete parts["ppt/media/sample.png"];
  // EMR_HEADER + one opaque 1 x 1 SRCCOPY stretch DIB + EMR_EOF.
  const emf = new Uint8Array(88 + 124 + 20), data = new DataView(emf.buffer);
  const set = (offset: number, ...values: number[]) => values.forEach((n, i) => data.setUint32(offset + 4 * i, n, true));
  set(0, 1, 88, 0, 0, 1, 1);
  set(40, 0x464d4520, 0x10000, emf.length, 3, 1);
  set(88, 81, 124, 0, 0, 1, 1);
  set(88 + 40, 1, 1, 80, 40, 120, 4, 0, 0xcc0020, 1, 1);
  set(88 + 80, 40, 1, 1, 0x200001, 0, 4);
  set(88 + 120, 0x00ff0000, 14, 20, 0, 16, 20);
  parts["ppt/media/sample.emf"] = emf;
  for (const name of ["[Content_Types].xml", "ppt/slides/_rels/slide1.xml.rels"])
    parts[name] = strToU8(strFromU8(parts[name]!).replace("sample.png", "sample.emf").replace("image/png", "image/x-emf"));
  const store = empty();
  await importPptxToChunkedPackage(zipSync(parts), store, { documentId: "mac-ppt", mode: "compatible" });
  const kernel = createPresentationKernelSession({ store, actorId: "picture", clientOptions: { inlineFallback: true } });
  const save = async () => {
    await kernel.flush();
    return unzipSync((await exportChunkedPackageToPptx(store, { verifyReopen: true })).bytes);
  };
  await kernel.open();
  try {
    const chunkId = kernel.loadedChunkIds[0]!, view = kernel.getSlide(chunkId)!;
    const nodeId = view.objects.find(object => object.kind === "image")!.nodeId;
    await kernel.replaceImage({ chunkId, nodeId }, png, "image/png");
    const changed = await save();
    expect(Object.keys(changed).some(path => path.endsWith(".emf"))).toBe(false);
    expect(Object.values(changed)).toContainEqual(png);
    await kernel.undo();
    const restored = await save();
    expect(Object.values(restored)).toContainEqual(emf);
    await kernel.redo();
    const redone = await save();
    expect(Object.keys(redone).some(path => path.endsWith(".emf"))).toBe(false);
    expect(Object.values(redone)).toContainEqual(png);
  } finally { await kernel.dispose(); }
});
