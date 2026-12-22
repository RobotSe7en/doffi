import { DocumentError } from "@doffi/core";
import type { WorkbookDrawingAnchor, WorkbookMetadata, Annotation, DeepReadonly, DocumentReadLimits } from "@doffi/core";
import { nativeXmlParser } from "./native-xml.js";
import { address } from "../../xlsx-export/xml.js";
const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", VML = "urn:schemas-microsoft-com:vml", X = "urn:schemas-microsoft-com:office:excel";
interface Slot { name: string; marker?: "from" | "to"; start: number; end: number }
interface Frame {
  name: string; uri: string; start: number; openEnd: number; text: string;
  marker?: "from" | "to"; record?: RecordFrame;
}
interface RecordFrame { kind: "drawing" | "vml" | "comment"; id?: string; ref?: string; row?: number; column?: number; slots: Slot[] }

/** Replace only native anchor scalars. Geometry comes from the same current
 * projection as preview; rich object XML and unrelated bytes remain intact. */
export function patchNativeDrawingAnchors(source: string, sheetId: string, workbook: DeepReadonly<WorkbookMetadata>, annotations: readonly DeepReadonly<Annotation>[], limits: DocumentReadLimits): string {
  const objects = new Map((workbook.objects ?? []).filter(object => object.sheetId === sheetId && object.nativeId).map(object => [object.nativeId!, object.anchor]));
  const comments = new Map((workbook.comments ?? []).filter(comment => comment.format === "classic").map(comment => [comment.annotationId, comment]));
  const notes = new Map(annotations.flatMap(annotation => {
    if (annotation.anchor.kind !== "cells" || annotation.anchor.sheetId !== sheetId || !annotation.anchor.ranges.length) return [];
    const comment = comments.get(annotation.annotationId); return comment ? [[address(annotation.anchor.ranges[0]!.from), comment] as const] : [];
  }));
  if (!objects.size && !notes.size) return source;
  const patches: { start: number; end: number; text: string }[] = [], stack: Frame[] = [];
  const stream = nativeXmlParser(source, limits); let nodes = 0;
  stream.on("opentag", tag => {
    if (++nodes > limits.maxNodes || stack.length >= limits.maxDepth) throw new DocumentError("ResourceLimitExceeded", "Native drawing XML exceeds its node or depth budget.");
    const parent = stack.at(-1), attrs = Object.fromEntries(Object.values(tag.attributes).map(value => [value.local, value.value]));
    let record = parent?.record;
    if (tag.uri === XDR && ["absoluteAnchor", "oneCellAnchor", "twoCellAnchor"].includes(tag.local)) record = { kind: "drawing", slots: [] };
    else if (tag.uri === VML && tag.local === "shape") record = { kind: "vml", slots: [] };
    else if (tag.local === "comment" && attrs.ref) record = { kind: "comment", ref: attrs.ref, slots: [] };
    if (record?.kind === "drawing" && tag.local === "cNvPr" && attrs.id) record.id = attrs.id;
    const marker = ["from", "to"].includes(tag.local) && tag.uri === XDR ? tag.local as "from" | "to" : parent?.marker;
    stack.push({ name: tag.local, uri: tag.uri, start: source.lastIndexOf("<", stream.position - 1), openEnd: stream.position, text: "", ...(record ? { record } : {}), ...(marker ? { marker } : {}) });
  });
  stream.on("text", value => { const frame = stack.at(-1); if (frame) frame.text += value; });
  stream.on("closetag", () => {
    const frame = stack.pop()!, record = frame.record;
    if (!record) return;
    if (frame.uri === X && frame.name === "Row") record.row = Number(frame.text);
    if (frame.uri === X && frame.name === "Column") record.column = Number(frame.text);
    if (frame.marker && frame.uri === XDR && ["row", "col", "rowOff", "colOff"].includes(frame.name) || record.kind === "vml" && frame.uri === X && frame.name === "Anchor") record.slots.push({ name: frame.name, ...(frame.marker ? { marker: frame.marker } : {}), start: frame.openEnd, end: source.lastIndexOf("</", stream.position - 1) });
    if (stack.at(-1)?.record === record) return;
    let anchor: DeepReadonly<WorkbookDrawingAnchor> | undefined;
    if (record.kind === "drawing") anchor = objects.get(record.id!);
    else {
      const comment = notes.get(record.ref ?? address({ row: record.row!, column: record.column! }));
      if (comment?.format === "classic") anchor = record.kind === "vml" ? comment.boxSource === "vml" ? comment.box?.anchor : undefined : comment.commentPrBox?.anchor ?? (comment.boxSource === "commentPr" ? comment.box?.anchor : undefined);
    }
    if (!anchor || anchor.kind === "absolute") return;
    for (const slot of record.slots) {
      if (slot.name === "Anchor" && anchor.kind === "two-cell") {
        const values = [anchor.from.column, Math.round(anchor.from.offsetXPt / .75), anchor.from.row, Math.round(anchor.from.offsetYPt / .75), anchor.to.column, Math.round(anchor.to.offsetXPt / .75), anchor.to.row, Math.round(anchor.to.offsetYPt / .75)];
        patches.push({ start: slot.start, end: slot.end, text: values.join(", ") });
      } else if (slot.marker) {
        const marker = slot.marker === "from" ? anchor.from : anchor.kind === "two-cell" ? anchor.to : undefined;
        if (!marker) continue;
        const value = slot.name === "row" ? marker.row : slot.name === "col" ? marker.column : Math.round((slot.name === "rowOff" ? marker.offsetYPt : marker.offsetXPt) * 12700);
        patches.push({ start: slot.start, end: slot.end, text: String(value) });
      }
    }
  });
  stream.write(source).close();
  for (const patch of patches.sort((a, b) => b.start - a.start)) source = source.slice(0, patch.start) + patch.text + source.slice(patch.end);
  return source;
}
