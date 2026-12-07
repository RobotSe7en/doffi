import { afterAll, beforeAll, expect, it } from "vitest";
import { build } from "vite";
import { resolve } from "node:path";
import { createWordV3Browser } from "../../../scripts/word-v3-browser-harness.mjs";
let harness: Awaited<ReturnType<typeof createWordV3Browser>>;
beforeAll(async () => {
  harness = await createWordV3Browser();
  const bundle = await build({ configFile: false, logLevel: "error", build: { write: false, target: "es2019", minify: false, lib: { entry: resolve("packages/render/src/word-v3/toc-labels.ts"), name: "TocLabels", formats: ["iife"] } } });
  const built = Array.isArray(bundle) ? bundle[0]! : bundle;
  if (!("output" in built)) throw new Error("Unexpected watcher in TOC test build.");
  const output = built.output.find(item => item.type === "chunk");
  if (!output || output.type !== "chunk") throw new Error("Missing TOC label test bundle.");
  await harness.page.addScriptTag({ content: output.code });
});
afterAll(async () => { await harness?.close(); });
it("reuses row geometry only after actual DOM shaping proves unchanged heights and rebases clipped UTF-16 ranges", async () => {
  const result = await harness.page.evaluate(() => {
    const w = window as unknown as Record<string, any>, root = document.createElement("div"), shadow = root.attachShadow({ mode: "open" }); document.body.append(root);
    const css = document.createElement("style"); css.textContent = `*{box-sizing:border-box}.flow{font:16px/20px Arial;width:420px}.sdk-field-lines{display:block;width:100%}.sdk-field-line{display:flex;align-items:baseline;width:100%;min-height:1em}.sdk-field-line-label{min-width:0}.sdk-field-line-leader{flex:1;min-width:16px;margin:0 5px;border-bottom:1px dotted;font-size:0;line-height:0;overflow:hidden}.sdk-field-line-page{white-space:nowrap}`; shadow.append(css);
    const flow = document.createElement("div"); flow.className = "flow";
    flow.innerHTML = '<p><span data-word-source-node="p" data-word-from="0" data-word-to="1"><span data-node-id="toc" class="sdk-field-lines">' + Array.from({ length: 20 }, (_, index) => '<span class="sdk-field-line" data-word-toc-target="h' + index + '"><span class="sdk-field-line-label">章节标题 ' + index + '</span><span class="sdk-field-line-leader">\t</span><span class="sdk-field-line-page"><span style="font-family:Arial">' + (index + 1) + '</span></span></span>').join("") + '</span></span></p>'; shadow.append(flow);
    const proof = w.TocLabels.captureWordTocLabels(flow, "toc"); if (!proof) throw new Error("Synthetic directory was not eligible.");
    const source = flow.querySelector("[data-word-source-node]") as HTMLElement, rect = source.getBoundingClientRect();
    const make = (source: HTMLElement): any => ({ chunkId: "c", metrics: { estimated: false, heightPx: 400, pageCount: 2, blocks: [] }, fragments: [0, 1].map(page => ({ page, blockId: "p", topPx: 0, leftPx: 0, widthPx: 420, data: w.wordV3.fragmentData(source, rect.top + page * 200, rect.top + (page + 1) * 200, document) })) });
    const before = make(source), suffix = { tag: "span", attrs: { "data-word-source-node": "p", "data-word-from": "10000", "data-word-to": "10006" }, children: ["suffix"] };
    // Independent source runs in the same paragraph retain atomic coordinates.
    before.fragments[0].data.children.push(suffix);
    const otherField = flow.querySelector(".sdk-field-lines")!.cloneNode(true) as HTMLElement; otherField.dataset.nodeId = "other-toc";
    const otherFragment = { ...before.fragments[0], page: 2, data: w.wordV3.wordDomData(otherField) }; before.fragments.push(otherFragment);
    const preserved = JSON.stringify(before), labels = new Map<string, string>(proof.rows.map((row: any, index: number) => [row.target, String(index + 11)]));
    const patched = w.TocLabels.patchWordTocLabels(before, proof, labels, flow);
    const beforeGeometry = [...flow.querySelectorAll(".sdk-field-line")].map(row => row.getBoundingClientRect().toJSON());
    for (const row of flow.querySelectorAll<HTMLElement>(".sdk-field-line")) row.querySelector(".sdk-field-line-page")!.firstElementChild!.textContent = labels.get(row.dataset.wordTocTarget!)!;
    const fresh = make(source), afterGeometry = [...flow.querySelectorAll(".sdk-field-line")].map(row => row.getBoundingClientRect().toJSON()); fresh.fragments[0].data.children.push(suffix); fresh.fragments.push(otherFragment);
    const safe = patched && JSON.stringify(patched) === JSON.stringify(fresh), immutable = JSON.stringify(before) === preserved;
    // Unsupported inheritance/layout and insufficient leader reserve must use
    // the normal second pass, with no probes leaked on either path.
    root.style.setProperty("zoom", "2"); const rejectedHostZoom = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined && w.TocLabels.patchWordTocLabels(before, proof, labels, flow) === undefined; root.style.removeProperty("zoom");
    const leader = flow.querySelector(".sdk-field-line-leader") as HTMLElement;
    leader.style.boxSizing = "content-box"; leader.style.paddingLeft = "20px";
    const rejectedLeaderPadding = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined; leader.style.paddingLeft = ""; leader.style.boxSizing = "";
    leader.style.minWidth = "10%"; const rejectedLeaderPercent = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined; leader.style.minWidth = "";
    const title = flow.querySelector(".sdk-field-line-label") as HTMLElement;
    title.style.flexGrow = "1"; const rejectedTitleGrow = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined; title.style.flexGrow = "";
    title.style.width = "360px";
    const nextProof = w.TocLabels.captureWordTocLabels(flow, "toc");
    const invalidLabels = new Map(labels); invalidLabels.set("h0", "99999999");
    const rejectedWidth = w.TocLabels.patchWordTocLabels(fresh, nextProof, invalidLabels, flow) === undefined;
    flow.style.direction = "rtl"; const rejectedRtl = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined; flow.style.direction = "";
    (flow.querySelector(".sdk-field-line-page span") as HTMLElement).style.verticalAlign = "super";
    const rejectedSuper = w.TocLabels.captureWordTocLabels(flow, "toc") === undefined;
    const probes = flow.querySelectorAll('[style*="contain: layout style"]').length;
    root.remove(); return { eligible: !!proof, patched: !!patched, safe, immutable, sameGeometry: JSON.stringify(beforeGeometry) === JSON.stringify(afterGeometry), rejectedHostZoom, rejectedLeaderPadding, rejectedLeaderPercent, rejectedTitleGrow, rejectedWidth, rejectedRtl, rejectedSuper, probes, before, patchedData: patched, fresh };
  });
  expect(result.eligible).toBe(true); expect(result.patched, JSON.stringify(result)).toBe(true);
  expect(result.safe, JSON.stringify(result)).toBe(true); expect(result.immutable).toBe(true); expect(result.sameGeometry).toBe(true);
  expect(result.rejectedHostZoom).toBe(true); expect(result.rejectedLeaderPadding).toBe(true); expect(result.rejectedLeaderPercent).toBe(true);
  expect(result.rejectedTitleGrow).toBe(true); expect(result.rejectedWidth).toBe(true); expect(result.rejectedRtl).toBe(true); expect(result.rejectedSuper).toBe(true); expect(result.probes).toBe(0);
});
