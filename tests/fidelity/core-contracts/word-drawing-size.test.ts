import { expect, test } from "vitest";
import { wordDrawingDimensions, wordDrawingTransforms } from "@doffi/core";
import { createWordDocumentSource, openDocument } from "@doffi/core/internal";
import type { WordDrawing, PageSetup, DocumentSection } from "@doffi/core";
const geometry = { x: 10, y: 12, width: 160, height: 100, rotation: 0, flipH: false, flipV: false };
const setup: PageSetup = {
  unit: "pt",
  width: 420,
  height: 500,
  margins: { left: 36, right: 48, top: 24, bottom: 60 } };
const drawing: WordDrawing = {
  kind: "shape",
  nodeId: "shape",
  preset: "rect",
  geometry,
  layout: { mode: "floating" } };
test("all native relative reference regions use physical page dimensions, independently per axis", () => {
  const widths = {
      page: 420,
      margin: 336,
      leftMargin: 36,
      rightMargin: 48,
      insideMargin: 36,
      outsideMargin: 48 },
    heights = {
      page: 500,
      margin: 416,
      topMargin: 24,
      bottomMargin: 60,
      insideMargin: 500,
      outsideMargin: 500 };
  for (const [relativeFrom, value] of Object.entries(widths)) {
    const measured = wordDrawingDimensions(
      {
        ...drawing,
        layout: {
          mode: "floating",
          relativeWidth: {
            relativeFrom: relativeFrom as NonNullable<
              WordDrawing["layout"]["relativeWidth"]
            >["relativeFrom"],
            percent: 50 } } },
      { index: 0, setup },
    );
    expect(measured.width).toBe(value / 2);
    expect(measured.height).toBe(100);
  }
  for (const [relativeFrom, value] of Object.entries(heights)) {
    const measured = wordDrawingDimensions(
      {
        ...drawing,
        layout: {
          mode: "floating",
          relativeHeight: {
            relativeFrom: relativeFrom as NonNullable<
              WordDrawing["layout"]["relativeHeight"]
            >["relativeFrom"],
            percent: 125 } } },
      { index: 0, setup },
    );
    expect(measured.height).toBe(value * 1.25);
    expect(measured.width).toBe(160);
  }
  expect(
    wordDrawingDimensions(
      {
        ...drawing,
        layout: {
          mode: "floating",
          relativeWidth: { relativeFrom: "insideMargin", percent: 100 },
          relativeHeight: { relativeFrom: "outsideMargin", percent: 50 } } },
      { index: 1, setup },
      {
        sectionId: "section",
        rootNodeId: "section-root",
        gutterPosition: "top" } as DocumentSection,
    ),
  ).toMatchObject({ width: 48, height: 30 });
  expect(
    wordDrawingDimensions(
      {
        ...drawing,
        layout: { mode: "floating", relativeWidth: { relativeFrom: "page", percent: 0 } } },
      { index: 0, setup },
    ),
  ).toEqual(geometry);
});
test("bound connector projection follows relative target dimensions without changing source", () => {
  const objects: WordDrawing[] = [
    drawing,
    { ...drawing, nodeId: "target", geometry: { ...geometry, x: 300 } },
    {
      kind: "connector",
      nodeId: "connector",
      geometry: { ...geometry, x: 170, y: 62, width: 130, height: 0 },
      layout: { mode: "floating" },
      connector: {
        routing: "straight",
        startNodeId: "shape",
        endNodeId: "target",
        startSite: 3,
        endSite: 1 } },
  ];
  const source = {
    getNode: (id: string) => ({
      parentNodeId: id === "p" ? null : "p",
      tagName: id === "p" ? "p" : "span" }) };
  const word = openDocument(createWordDocumentSource({ documentId: "connector-sizes" }), {
    kind: "document" }).snapshot().metadata.word!;
  const transforms = wordDrawingTransforms({ ...word, drawings: objects }, source);
  const base = transforms.connectorGeometry("connector");
  const projected = wordDrawingTransforms(
    {
      ...word,
      drawings: objects.map((d) =>
        d.nodeId === "shape" ? { ...d, geometry: { ...d.geometry, width: 210 } } : d,
      ) },
    source,
  ).connectorGeometry("connector");
  expect(projected.x - base.x).toBeCloseTo(50);
  expect(projected.width).toBeCloseTo(base.width - 50);
  expect(objects[0]!.geometry.width).toBe(160);
});
