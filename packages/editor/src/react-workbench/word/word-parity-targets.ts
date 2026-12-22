import { DocumentError } from "@doffi/core";
import type { DeepReadonly, DocumentSection } from "@doffi/core";
import type { WordV3Point } from "../../editors/word/selection.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

/** Current source targets are captured before a dialog takes browser focus. */
export function wordParityPoint(r: WordWorkbenchRuntime): WordV3Point {
  const point = r.editor.selection.range?.focus;
  if (!point) throw new DocumentError("InvalidOperation", "请先选择文档中的文字。");
  return point;
}
export function wordParitySection(r: WordWorkbenchRuntime): DeepReadonly<DocumentSection> {
  const shared = r.editor.session.getStyles().word, point = r.editor.selection.range?.focus;
  const active = r.activeStorySectionId && shared.metadata.sections.find(section=>section.sectionId===r.activeStorySectionId);
  if (active) return active;
  return point ? r.editor.session.sectionAt(point.chunkId,point.nodeId) : shared.metadata.sections[0]!;
}
