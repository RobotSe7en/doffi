import { describe, expect, it, vi } from "vitest";
import { createWorkbook, openDocument } from "@doffi/core";
import type { WorkbookDocumentMetadata, WorkbookManifest, WorkbookObject } from "@doffi/core";
import { AxisDimensions } from "../src/workbook/dimensions.js";
import { workbookViewport } from "../src/workbook/viewport.js";
import { FontProbeCache } from "../src/font-probe-cache.js";
import { modelAssetSource } from "../src/workbook/assets.js";
import { modelChartSource } from "../src/workbook/chart-source.js";

const textBatchSpy = vi.fn();

vi.mock("../src/workbook/drawing-text.js", () => ({
  createWorkbookDrawingText(source: HTMLElement) {
    return {
      element: source.ownerDocument.createElement("div"),
      projections: [],
      nodes: 10,
    };
  },
}));

vi.mock("../src/workbook/drawing-text-layout.js", () => ({
  layoutWorkbookDrawingTexts(_scope: HTMLElement, inputs: { widthPt: number; heightPt: number }[]) {
    textBatchSpy(inputs.length);
    return {
      objects: inputs.map((input) => ({
        element: (_scope as unknown as { ownerDocument: Document }).ownerDocument.createElement("div"),
        text: { element: (_scope as unknown as { ownerDocument: Document }).ownerDocument.createElement("div"), projections: [], nodes: 10 },
        widthPt: input.widthPt,
        heightPt: input.heightPt,
        geometry: { paths: [], handles: [], connections: [], textRect: { x: 0, y: 0, width: input.widthPt, height: input.heightPt } },
        scale: 1,
        overflow: false,
        paintBounds: { x: 0, y: 0, width: input.widthPt, height: input.heightPt },
        nodes: 10,
      })),
      fonts: [],
      usedFallbackLineMetrics: false,
    };
  },
}));

vi.mock("../src/drawing-geometry.js", () => ({
  createDrawingGeometryView(document: Document) {
    return document.createElement("svg");
  },
}));

vi.mock("../src/drawing/appearance.js", () => ({
  strokeAttributes() {
    return { stroke: "none", "stroke-width": "0", "stroke-miterlimit": "8" };
  },
}));

vi.mock("../src/workbook/drawing-shadow.js", () => ({
  workbookDrawingShadow() {
    return { filter: "none", localOffsetPt: { x: 0, y: 0 }, outsetPt: 0, rasterPixels: 0, approximateBlur: false };
  },
}));

vi.mock("../src/workbook/drawing-view.js", () => ({
  workbookDrawingOrientation: () => ({ hidden: false, rotationDegrees: 0, flipH: false, flipV: false }),
  createWorkbookDrawingFragment: (document: Document) => document.createElement("div"),
}));

describe("layoutWorkbookDrawings chunked off-screen budget", () => {
  it("discards off-screen text layouts per chunk instead of charging limits.maxNodes", async () => {
    const { layoutWorkbookDrawings } = await import("../src/workbook/drawing-layout.js");

    const files = new Map(createWorkbook({ documentId: "wb-drawing-budget" }));
    const manifest = JSON.parse(new TextDecoder().decode(files.get("manifest.json")!)) as WorkbookManifest;
    const metadata = JSON.parse(new TextDecoder().decode(files.get(manifest.metadata)!)) as WorkbookDocumentMetadata;

    const objects: WorkbookObject[] = [];
    // 25 off-screen geometry shapes (each reporting 10 nodes -> 250 cumulative off-screen nodes)
    for (let i = 0; i < 25; i++) {
      objects.push({
        nodeId: `off-${i}`,
        sheetId: "sheet-1",
        kind: "geometry",
        preset: "rect",
        name: `Off ${i}`,
        locked: false,
        printable: true,
        anchor: { kind: "absolute", xPt: 2000 + i * 20, yPt: 0, widthPt: 40, heightPt: 20 },
      });
    }
    // 1 visible shape on screen (xPt=10)
    objects.push({
      nodeId: "vis-0",
      sheetId: "sheet-1",
      kind: "geometry",
      preset: "rect",
      name: "Visible",
      locked: false,
      printable: true,
      anchor: { kind: "absolute", xPt: 10, yPt: 10, widthPt: 40, heightPt: 20 },
    });
    metadata.workbook.objects = objects;
    const contentPath = manifest.content ?? "content.html";
    manifest.content = contentPath;
    const styleLinks = manifest.styles.map((href) => `<link rel="stylesheet" href="${href}">`).join("");
    const contentHtml =
      `<!doctype html><html><head><meta charset="utf-8">${styleLinks}</head><body><div data-office-kind="workbook-content" data-node-id="content-root">` +
      objects.map((o) => `<div data-node-id="${o.nodeId}" data-office-kind="geometry"><p data-node-id="${o.nodeId}-p">text</p></div>`).join("") +
      `</div></body></html>`;
    files.set("manifest.json", new TextEncoder().encode(JSON.stringify(manifest)));
    files.set(contentPath, new TextEncoder().encode(contentHtml));
    files.set(manifest.metadata, new TextEncoder().encode(JSON.stringify(metadata)));

    const model = openDocument(files, { kind: "workbook" });
    const snapshot = model.snapshot();
    const dimensions = { rows: new AxisDimensions(100, 10, []), columns: new AxisDimensions(100, 20, []) };
    const layout = workbookViewport(dimensions, { rows: 0, columns: 0 }, { widthPt: 100, heightPt: 80, scrollLeftPt: 0, scrollTopPt: 0 }, 40);

    const makeEl = (tag: string, nodeId?: string, kind?: string): Record<string, unknown> => {
      const children: Record<string, unknown>[] = [];
      const attrs = new Map<string, string>();
      if (nodeId) attrs.set("data-node-id", nodeId);
      if (kind) attrs.set("data-office-kind", kind);
      const el: Record<string, unknown> = {
        nodeType: 1,
        localName: tag,
        tagName: tag.toUpperCase(),
        isConnected: true,
        textContent: "",
        style: {
          cssText: "",
          backgroundColor: "transparent",
          overflow: "",
          pointerEvents: "",
          getPropertyValue: () => "",
        },
        children,
        childNodes: children,
        dataset: new Proxy({} as Record<string, string | undefined>, {
          get: (_t, p: string) => attrs.get("data-" + p.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase())),
          set: (_t, p: string, v: string | undefined) => {
            const k = "data-" + p.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase());
            if (v === undefined) attrs.delete(k);
            else attrs.set(k, String(v));
            return true;
          },
        }),
        append(...nodes: Record<string, unknown>[]) {
          children.push(...nodes);
        },
        remove() {},
        replaceChildren() {
          children.length = 0;
        },
        setAttribute(k: string, v: string) {
          attrs.set(k.toLowerCase(), v);
        },
        getAttribute(k: string) {
          return attrs.get(k.toLowerCase()) ?? null;
        },
        removeAttribute(k: string) {
          attrs.delete(k.toLowerCase());
        },
        compareDocumentPosition(other: Record<string, unknown>) {
          return objects.findIndex((o) => o.nodeId === nodeId) <
            objects.findIndex((o) => o.nodeId === (other.dataset as Record<string, string>).nodeId)
            ? 4
            : 2;
        },
      };
      return el;
    };

    const doc: Record<string, unknown> = {
      defaultView: {
        Node: { DOCUMENT_POSITION_FOLLOWING: 4 },
        getComputedStyle: () => ({
          backgroundColor: "transparent",
          getPropertyValue: () => "",
        }),
      },
      createElement: (tag: string) => {
        const el = makeEl(tag);
        el.ownerDocument = doc;
        return el;
      },
      createTreeWalker: () => ({ nextNode: () => null }),
    };

    const makeConnected = (tag: string, nodeId?: string, kind?: string) => {
      const el = makeEl(tag, nodeId, kind);
      el.ownerDocument = doc;
      return el as unknown as HTMLElement;
    };

    const projected = new Map<string, HTMLElement>(
      objects.map((o) => [o.nodeId, makeConnected("div", o.nodeId, o.kind)]),
    );

    textBatchSpy.mockClear();
    const result = await layoutWorkbookDrawings(
      {
        source: makeConnected("div"),
        view: makeConnected("div"),
        fontProbes: new FontProbeCache(),
      },
      snapshot,
      {
        documentId: snapshot.manifest.documentId,
        revision: snapshot.manifest.revision,
        sheetId: "sheet-1",
        layout,
        rows: [],
        columns: [],
        frozen: { rows: 0, columns: 0 },
      } as unknown as Parameters<typeof layoutWorkbookDrawings>[2],
      dimensions,
      {
        identity: { documentId: snapshot.manifest.documentId, revision: snapshot.manifest.revision },
        project: () => ({
          nodes: 26,
          assets: [],
          get: (id: string) => projected.get(id),
          dispose() {},
        }),
      } as unknown as Parameters<typeof layoutWorkbookDrawings>[4],
      modelAssetSource(model),
      modelChartSource(model),
      (() => "") as unknown as Parameters<typeof layoutWorkbookDrawings>[7],
      new AbortController().signal,
      { maxNodes: 150 },
    );

    expect(result.objects).toHaveLength(1);
    expect(result.objects[0]!.nodeId).toBe("vis-0");
    // Bounded chunks batched multiple shapes while keeping retained node budget below 150
    expect(textBatchSpy.mock.calls.length).toBeGreaterThanOrEqual(2);
    expect(textBatchSpy.mock.calls.every(([size]) => (size as number) <= 16)).toBe(true);
    result.dispose();
  });
});
