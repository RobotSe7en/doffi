import { DocumentError } from "../errors.js";
import { DrawingGeometrySchema } from "../contracts/drawing.js";
import { local, multiply, point } from "../presentation-v3/geometry-transforms.js";
import type { WordDrawing } from "../contracts/word-drawing.js";
import type { WordSourceElement } from "./types.js";

type Group = Extract<WordDrawing, { kind: "group" }>;

/** Unscaled points from the renderer, relative to the native positioning box. */
export interface WordDrawingMeasurements {
  readonly boxes: ReadonlyMap<string, Pick<WordDrawing["geometry"], "x" | "y" | "width" | "height">>;
  readonly expectedVersionVector: Readonly<Record<string, number>>;
}

export function fixedDrawing(drawing: WordDrawing, measurements?: WordDrawingMeasurements): WordDrawing {
  if (!measurements) {
    if (drawing.layout.relativeWidth || drawing.layout.relativeHeight || drawing.layout.alignH || drawing.layout.alignV)
      throw new DocumentError("InvalidOperation", "请先测量相对尺寸或对齐对象的显示范围。");
    return drawing;
  }
  const box = measurements.boxes.get(drawing.nodeId);
  if (!box) throw new DocumentError("InvalidOperation", "缺少所选绘图对象的显示范围。");
  const { x, y, width, height } = box;
  const geometry = DrawingGeometrySchema.parse({ ...drawing.geometry, x, y, width, height });
  const { alignH, alignV, relativeWidth, relativeHeight, ...layout } = drawing.layout;
  return { ...drawing, geometry, layout };
}

export function groupSource(nodeId: string, children: readonly WordSourceElement[]): WordSourceElement {
  return { kind: "element", tagName: "span", attributes: { "data-node-id": nodeId, "data-word-drawing": "group" }, children };
}

export function drawingGroup(nodeId: string, drawings: readonly WordDrawing[]): Group {
  const layout = drawings[0]!.layout;
  if (drawings.some(({ layout: item }) => item.mode !== "floating" ||
      item.horizontal !== layout.horizontal || item.vertical !== layout.vertical)) {
    throw new DocumentError("InvalidOperation", "请选择同一坐标系内的浮动对象。");
  }
  const x = Math.min(...drawings.map(d => d.geometry.x)), y = Math.min(...drawings.map(d => d.geometry.y));
  const width = Math.max(.01, ...drawings.map(d => d.geometry.x + d.geometry.width - x));
  const height = Math.max(.01, ...drawings.map(d => d.geometry.y + d.geometry.height - y));
  return { nodeId, kind: "group", layout, coordinateSpace: { x: 0, y: 0, width, height },
    geometry: { x, y, width, height, rotation: 0, flipH: false, flipV: false } };
}

/** Bake the parent transform into a leaf. A sheared leaf needs a one-child
 * group to preserve its transform because DrawingML has no leaf shear. */
export function ungroupedGeometry(group: Group, child: WordDrawing): WordDrawing["geometry"] | undefined {
  const g = group.geometry, frame = group.coordinateSpace, cg = child.geometry;
  const sx = g.width / frame.width, sy = g.height / frame.height;
  const matrix = multiply(multiply(local(g), [sx, 0, 0, sy, -frame.x * sx, -frame.y * sy]), local(cg));
  const scaleX = Math.hypot(matrix[0], matrix[1]), scaleY = Math.hypot(matrix[2], matrix[3]);
  if (Math.abs(matrix[0] * matrix[2] + matrix[1] * matrix[3]) > 1e-9 * Math.max(1, scaleX * scaleY)) return;
  const width = cg.width * scaleX, height = cg.height * scaleY;
  const center = point(matrix, { x: cg.width / 2, y: cg.height / 2 });
  const flipH = g.flipH !== cg.flipH, sign = flipH ? -1 : 1;
  const det = matrix[0] * matrix[3] - matrix[1] * matrix[2];
  return { x: center.x - width / 2, y: center.y - height / 2, width, height,
    rotation: Math.atan2(matrix[1] * sign, matrix[0] * sign) * 180 / Math.PI, flipH, flipV: (det < 0) !== flipH };
}
