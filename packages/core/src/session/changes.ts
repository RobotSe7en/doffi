import type {
  ChangeMapping,
  DocumentNodeChange,
  TextOffsetMapping,
  TextRangeTransfer,
} from "../runtime.js";
import type { DocumentState } from "../document/state.js";
import { freeze } from "../document/validation.js";
import { affectedPresentationSlides } from "./presentation.js";
import { wordSemanticChanges } from "./word-impact.js";
import { changedTextRuns } from "../document/text-revision.js";

import { readonlyMap, samePlainValue } from "../internal/plain.js";
export { readonlyMap } from "../internal/plain.js";

export function compareStates(
  before: DocumentState,
  after: DocumentState,
  textEdits: readonly TextOffsetMapping[] = [],
  textTransfers: readonly TextRangeTransfer[] = [],
) {
  const presentation = before.snapshot.metadata.presentation;
  if (before === after && !textEdits.length && !textTransfers.length) {
    return freeze({
      changes: [] as DocumentNodeChange[],
      affectedNodeIds: [] as string[],
      changedAnnotationIds: [] as string[],
      mapping: Object.freeze({
        nodes: readonlyMap(new Map<string, string | null>()),
        textEdits: freeze([] as TextOffsetMapping[]),
      }),
      ...(presentation ? { affectedSlideIds: [] as string[] } : {}),
    });
  }
  const changes: DocumentNodeChange[] = [];
  const nodes = new Map<string, string | null>();
  const affected = new Set<string>();
  const textOnly = changedTextRuns(before.html, after.html);
  const sameHtml = before.html === after.html;
  const semantic =
    before.snapshot.metadata === after.snapshot.metadata || before.snapshot.metadata.presentation
      ? new Set<string>()
      : wordSemanticChanges(
          before.snapshot.metadata,
          after.snapshot.metadata,
          after.html.nodeIds().find((id) => after.html.peekNode(id)!.parentNodeId === null)!,
        );
  const ids =
    sameHtml && !semantic.size
      ? ([] as string[])
      : sameHtml
        ? semantic
        : (textOnly ?? new Set([...before.html.nodeIds(), ...after.html.nodeIds()]));
  for (const nodeId of ids) {
    const previous = sameHtml
      ? ""
      : textOnly
        ? before.html.directText(nodeId)
        : before.html.signature(nodeId);
    const next = sameHtml
      ? ""
      : textOnly
        ? after.html.directText(nodeId)
        : after.html.signature(nodeId);
    if (previous === next && !semantic.has(nodeId)) continue;
    changes.push({
      nodeId,
      kind: previous === undefined ? "added" : next === undefined ? "removed" : "modified",
    });
    if (previous !== undefined) nodes.set(nodeId, next === undefined ? null : nodeId);
    for (const state of [before, after]) {
      for (
        let id: string | null = nodeId;
        id !== null;
        id = state.html.peekNode(id)?.parentNodeId ?? null
      )
        affected.add(id);
    }
  }
  let changedAnnotationIds: string[];
  if (before.snapshot.annotations === after.snapshot.annotations) {
    changedAnnotationIds = [];
  } else {
    const previousAnnotations = new Map(
      before.snapshot.annotations.map((item) => [item.annotationId, item]),
    );
    const nextAnnotations = new Map(
      after.snapshot.annotations.map((item) => [item.annotationId, item]),
    );
    changedAnnotationIds = [];
    for (const [id, prev] of previousAnnotations) {
      const nextItem = nextAnnotations.get(id);
      if (!nextItem || !samePlainValue(prev, nextItem)) changedAnnotationIds.push(id);
    }
    for (const id of nextAnnotations.keys()) {
      if (!previousAnnotations.has(id)) changedAnnotationIds.push(id);
    }
  }
  const mapping: ChangeMapping = Object.freeze({
    nodes: readonlyMap(nodes),
    textEdits: freeze(textEdits.map((edit) => ({ ...edit }))),
    ...(textTransfers.length
      ? { textTransfers: freeze(textTransfers.map((item) => ({ ...item }))) }
      : {}),
  });
  const affectedSlideIds =
    presentation &&
    (sameHtml &&
    before.snapshot.metadata === after.snapshot.metadata &&
    before.snapshot.styles === after.snapshot.styles
      ? []
      : textOnly &&
          before.snapshot.metadata === after.snapshot.metadata &&
          before.snapshot.styles === after.snapshot.styles
        ? presentation.slides
            .filter((slide) => affected.has(slide.rootNodeId))
            .map((slide) => slide.slideId)
        : affectedPresentationSlides(before, after));
  if (affectedSlideIds)
    for (const slide of [
      ...(before.snapshot.metadata.presentation?.slides ?? []),
      ...(after.snapshot.metadata.presentation?.slides ?? []),
    ])
      if (affectedSlideIds.includes(slide.slideId)) affected.add(slide.rootNodeId);
  return freeze({
    changes,
    affectedNodeIds: [...affected],
    changedAnnotationIds,
    mapping,
    ...(affectedSlideIds ? { affectedSlideIds } : {}),
  });
}

/** Retained serialized bytes, counting shared immutable buffers only once. */
export function retainedBytes(states: Iterable<DocumentState>): number {
  const buffers = new Set<Uint8Array>();
  let total = 0;
  for (const state of states)
    for (const bytes of [
      ...state.files.values(),
      ...(state.textEntry?.patches ?? []),
      ...(state.htmlDelta ? [state.htmlDelta.base, state.htmlDelta.middle] : []),
    ]) {
      if (!buffers.has(bytes)) {
        buffers.add(bytes);
        total += bytes.byteLength;
      }
    }
  return total;
}
