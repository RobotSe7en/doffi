import { pruneWordNativeRanges } from "./session/word-native-ranges.js";
import { refreshWordResetStyles } from "./session/word-reset-text.js";
import {
  inheritWordEmptyParagraphText,
  inheritWordSplitParagraphMarks,
} from "./session/word-paragraph-mark.js";
import { refreshWordTableStyles, wordTableStyleTargets } from "./session/word-table-styles.js";
import { trackWordText } from "./session/word-revisions.js";
import {
  pruneWordNativeResources,
  pruneRemovedWordImages,
  pruneRemovedWordChartResources,
} from "./session/word-native-resources.js";
import type { Anchor, Annotation } from "./contracts/annotations.js";
import { isPresentationCommentPoint } from "./document/presentation.js";
import type { ContentDocumentMetadata } from "./contracts/document.js";
import type { AnnotationOperation, DocumentTransaction } from "./contracts/operations.js";
import type {
  CandidateChange,
  DocumentSession,
  ContentDocumentModel,
  DocumentModel,
  DocumentSessionOptions,
  WorkbookModel,
  WorkbookSession,
} from "./runtime.js";
import { DocumentError } from "./errors.js";
import { parseContract } from "./schema-registry.js";
import { DocumentEdit } from "./document/edit.js";
import { parseHtml } from "./document/html.js";
import type { ParsedHtml } from "./document/html.js";
import { copyPackage, encode } from "./document/package.js";
import { buildDocumentState, materializeDocumentFiles, snapshotWithText } from "./document/state.js";
import type { DocumentState } from "./document/state.js";
import { applyByteDelta, computeByteDelta } from "./document/history-delta.js";
import { baseHtmlStructure, changedTextRuns, hasStyleChanges, replaceTextLeaf, setStyleLeaf } from "./document/text-revision.js";
import { checkLimit, freeze, readLimits } from "./document/validation.js";
import { clonePlain, readonlyMap, samePlainValue } from "./internal/plain.js";
import { compareStates, retainedBytes } from "./session/changes.js";
import { checkTransactionSize, sessionLimits } from "./session/limits.js";
import { annotationNodes, mapAnnotations } from "./session/anchors.js";
import { buildInteractionRequest, validateProposal } from "./session/interaction.js";
import type { DocumentInteractionRequest, EditProposal } from "./contracts/interaction.js";
import type { InteractionRequestInput, PresentationInteractionRequestInput } from "./runtime.js";
import type {
  PresentationInteractionRequest,
  PresentationEditProposal,
} from "./contracts/presentation-interaction.js";
import {
  buildPresentationRequest,
  validatePresentationProposal,
  validatePresentationCandidate,
} from "./session/presentation-interaction.js";
import type { TransactionPrepareOptions } from "./runtime.js";
import { checkResourceUse, stageResources } from "./session/resources.js";
import {
  affectedPresentationSlides,
  guardPresentationContent,
  removeDeletedCommentBodies,
  updatePresentationMetadata,
  updatePresentationRecovery,
} from "./session/presentation.js";
import { updatePresentationConnectors } from "./session/presentation-geometry.js";
import {
  applyPresentationOperation,
  isPresentationOperation,
  validatePresentationTargets,
} from "./session/presentation-edit.js";
import { applyWordOperation, isWordOperation } from "./session/word-edit.js";
import { pruneWordComments } from "./session/word-comments.js";
import { mergeWordMovedClipboardComments } from "./session/word-content-comments.js";
import { validateWordCandidate } from "./session/word-interaction.js";
import { updateWordDrawingConnectors } from "./word-drawing.js";
import { copyContentAsset } from "./document/assets.js";
import { contentModel, contentSource, registerContentSource } from "./document/model-source.js";
import { PresentationStyleEdit } from "./session/presentation-styles.js";
export { DEFAULT_INTERACTION_LIMITS } from "./session/interaction.js";

export { DEFAULT_DOCUMENT_SESSION_LIMITS } from "./session/limits.js";

import { createSessionLifecycle } from "./session/lifecycle.js";
import { createWorkbookSession, isWorkbookOperation } from "./session/workbook.js";
function invalid(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

const EMPTY_TEXT_EDIT_JOURNAL = Object.freeze({
  textEdits: Object.freeze([] as const),
  textTransfers: Object.freeze([] as const),
  replacedTextNodes: new Set<string>(),
  structuralTextNodes: new Set<string>(),
});

/** Remove definitions only when their complete source object was deleted. Partial damage fails validation. */
function updateWordMetadata(
  metadata: ContentDocumentMetadata,
  before: DocumentState,
  after: ParsedHtml,
): void {
  const word = metadata.word;
  if (!word || before.html === after) return;
  if (word.nativeContent) {
    word.nativeContent.fragments = word.nativeContent.fragments.filter(
      (item) => !item.nodeId || after.hasNode(item.nodeId),
    );
    if (word.nativeContent.identities)
      word.nativeContent.identities = word.nativeContent.identities.filter((item) =>
        after.hasNode(item.nodeId),
      );
  }
  word.hyperlinks = word.hyperlinks.filter((item) => after.hasNode(item.nodeId));
  word.revisions = word.revisions.filter((item) => after.hasNode(item.nodeId));
  if (word.moves)
    word.moves = word.moves.filter(
      (move) => after.hasNode(move.startNodeId) || after.hasNode(move.endNodeId),
    );
  word.tables = word.tables.filter((item) => after.hasNode(item.nodeId));
  if (word.conditionalFormats)
    word.conditionalFormats = word.conditionalFormats.filter((item) => after.hasNode(item.nodeId));
  if (word.drawings) word.drawings = word.drawings.filter((item) => after.hasNode(item.nodeId));
  if (word.equations) word.equations = word.equations.filter((item) => after.hasNode(item.nodeId));
  if (word.controls) word.controls = word.controls.filter((item) => after.hasNode(item.nodeId));
  word.tabs = word.tabs.filter((item) => after.hasNode(item.paragraphNodeId));
  word.bookmarks = word.bookmarks.filter(
    (item) => after.hasNode(item.startNodeId) || after.hasNode(item.endNodeId),
  );
  word.fields = word.fields.filter((item) =>
    [item.nodeId, ...(item.endNodeId ? [item.endNodeId] : []), ...(item.resultNodeIds ?? [])].some(
      (id) => after.hasNode(id),
    ),
  );
  for (const field of word.fields) {
    const ids = [field.nodeId, ...(field.resultNodeIds ?? [])];
    if (ids.some((id) => before.html.getNode(id)?.text !== after.getNode(id)?.text))
      field.dirty = true;
  }
}

function rebase(
  state: DocumentState,
  revision: number,
  limits: ReturnType<typeof readLimits>,
): DocumentState {
  const files = new Map(state.files);
  const manifest = { ...state.snapshot.manifest, revision };
  const annotations = state.snapshot.annotations.map((annotation) =>
    annotation.status === "needs_reanchor" ? annotation : { ...annotation, baseRevision: revision },
  );
  // History and commit already own this fully validated source. Advancing its
  // revision changes only the manifest and the bindings of live annotations.
  files.set("manifest.json", encode(JSON.stringify(manifest, null, 2) + "\n"));
  if (annotations.some((annotation, index) => annotation !== state.snapshot.annotations[index]))
    files.set(manifest.annotations, encode(JSON.stringify(annotations, null, 2) + "\n"));
  let total = 0;
  for (const [path, bytes] of files) {
    const size = path === manifest.entrypoint
      ? state.textEntry?.byteLength ?? state.htmlDelta?.byteLength ?? bytes.byteLength
      : bytes.byteLength;
    checkLimit(size, limits.maxFileBytes, "maxFileBytes", `normalized ${path}`);
    total += size;
  }
  checkLimit(total, limits.maxPackageBytes, "maxPackageBytes", "the normalized package");
  const snapshot = { manifest: freeze(manifest), annotations: freeze(annotations),
    styles: state.snapshot.styles, metadata: state.snapshot.metadata };
  return { ...state, files, snapshot: snapshotWithText(snapshot, state.html) };
}

/** Create an isolated session using the shared transaction/history boundary. */
export function createDocumentSession(
  document: WorkbookModel,
  options?: DocumentSessionOptions,
): WorkbookSession;
export function createDocumentSession(
  document: ContentDocumentModel,
  options?: DocumentSessionOptions,
): DocumentSession;
export function createDocumentSession(
  document: DocumentModel,
  options?: DocumentSessionOptions,
): DocumentSession | WorkbookSession;
export function createDocumentSession(
  document: DocumentModel,
  options: DocumentSessionOptions = {},
): DocumentSession | WorkbookSession {
  if (document.kind === "workbook") return createWorkbookSession(document, options);
  const limits = readLimits(options.limits),
    budgets = sessionLimits(options.sessionLimits);
  const existing = contentSource(document);
  const initial =
    existing &&
    existing.snapshot.manifest.kind === document.kind &&
    (Object.keys(limits) as (keyof typeof limits)[]).every(
      (key) => existing.limits[key] <= limits[key],
    )
      ? existing
      : buildDocumentState(copyPackage(document.serialize(), limits), limits);
  function compactHistory(source: DocumentState, keyframe: DocumentState): DocumentState {
    const entrypoint = source.snapshot.manifest.entrypoint;
    const keyframeBytes = keyframe.files.get(entrypoint)!;
    if (source.textEntry || source.htmlDelta?.base === keyframeBytes) return source;
    const sourceBytes = source.htmlDelta
      ? applyByteDelta(source.htmlDelta)
      : source.files.get(entrypoint)!;
    if (sourceBytes === keyframeBytes) return source;
    const delta = computeByteDelta(keyframeBytes, sourceBytes);
    if (!delta) return source;
    return { ...source, files: new Map(source.files).set(entrypoint, delta.base), htmlDelta: delta };
  }
  const boundary = createSessionLifecycle(
    initial,
    {
      model: contentModel,
      prepare: prepareContent,
      rebase: (source, revision) => rebase(source, revision, limits),
      ...(document.kind === "document" ? { compactHistory } : {}),
      compare: (before, after, mapping) =>
        compareStates(before, after, mapping?.textEdits, mapping?.textTransfers),
      same: (before, after) => {
        if (before === after) return true;
        const a = before.snapshot, b = after.snapshot;
        if (before.html !== after.html) {
          if (hasStyleChanges(before.html, after.html)) return false;
          const runs = changedTextRuns(before.html, after.html);
          if (runs !== undefined) {
            if (runs.length > 0) return false;
            if (a.html !== b.html) return false;
          } else if (a.html !== b.html) {
            return false;
          }
        }
        return (
          samePlainValue(a.manifest, b.manifest) &&
          samePlainValue(a.styles, b.styles) &&
          samePlainValue(a.metadata, b.metadata) &&
          samePlainValue(a.annotations, b.annotations)
        );
      },
      retained: retainedBytes,
      identities: (source) => source.html.nodeIds(),
    },
    options,
  );
  const { state, execute, prepareTransaction } = boundary;
  const WARM_HISTORY_TREES = 24;
  const WARM_HISTORY_HTML_BUDGET = 4 * 1024 * 1024;
  const MIN_WARM_HISTORY_TREES = 4;
  const initialBase = baseHtmlStructure(initial.html);
  const warmTrees = new Map<ParsedHtml, number>([[initialBase, initialBase.html.length]]);
  let warmHtmlChars = initialBase.html.length;
  boundary.lifecycle.subscribe((event) => {
    if (event.type !== "documentChanged") return;
    const currentBase = baseHtmlStructure(state().html);
    const existingLength = warmTrees.get(currentBase);
    if (existingLength !== undefined) {
      warmTrees.delete(currentBase);
      warmTrees.set(currentBase, existingLength);
    } else {
      const length = currentBase.html.length;
      warmTrees.set(currentBase, length);
      warmHtmlChars += length;
    }
    // Keep four recent trees warm even for large documents; retain up to 24
    // for small documents within the total HTML budget.
    while (
      warmTrees.size > WARM_HISTORY_TREES ||
      (warmTrees.size > MIN_WARM_HISTORY_TREES &&
        document.kind === "document" && warmHtmlChars > WARM_HISTORY_HTML_BUDGET)
    ) {
      const nextEvicted = warmTrees.entries().next().value;
      if (!nextEvicted) break;
      const [evicted, evictedLength] = nextEvicted;
      warmTrees.delete(evicted);
      warmHtmlChars -= evictedLength;
      evicted.releaseTree?.();
    }
  });
  function applyAnnotation(
    operation: AnnotationOperation,
    annotations: Annotation[],
    explicit: Set<string>,
  ): void {
    const base = state().snapshot.manifest;
    if (operation.op === "addAnnotation") {
      const annotation = operation.annotation;
      if (
        annotations.some((item) => item.annotationId === annotation.annotationId) ||
        annotation.documentId !== base.documentId ||
        annotation.baseRevision !== base.revision
      )
        invalid("The new annotation identity or revision is invalid.");
      if (
        annotation.status !== "needs_reanchor" &&
        annotationNodes(annotation).some((id) => !state().html.hasNode(id))
      )
        invalid("Annotation targets must belong to the base snapshot.");
      annotations.push(annotation);
      explicit.add(annotation.annotationId);
    } else {
      const index = annotations.findIndex((item) => item.annotationId === operation.annotationId);
      if (index < 0) invalid("The annotation operation targets a missing annotation.");
      if (operation.op === "removeAnnotation") annotations.splice(index, 1);
      else {
        const annotation = parseContract("annotation", {
          ...annotations[index],
          ...operation.changes,
        });
        if (operation.changes.anchor) {
          if (
            annotation.status !== "needs_reanchor" &&
            annotationNodes(annotation).some((id) => !state().html.hasNode(id))
          )
            invalid("Annotation targets must belong to the base snapshot.");
          explicit.add(operation.annotationId);
        }
        annotations[index] = annotation;
      }
    }
  }

  function prepareContent(
    base: DocumentState,
    transaction: DocumentTransaction,
    allocate: () => string,
    resolvedIds?: readonly string[],
    options?: TransactionPrepareOptions,
  ) {
    const [operation] = transaction.operations;
    if (!resolvedIds && !options && transaction.operations.length === 1 &&
      (operation?.op === "replaceText" || operation?.op === "setStyle")) {
      const patched = operation.op === "replaceText" ? replaceTextLeaf(base, operation) : undefined;
      const overlay = patched?.state ?? (operation.op === "setStyle" ? setStyleLeaf(base, operation) : undefined);
      if (overlay) {
        const annotations = clonePlain(base.snapshot.annotations) as Annotation[];
        mapAnnotations(annotations, base.html, overlay.html,
          { ...EMPTY_TEXT_EDIT_JOURNAL, textEdits: patched?.textEdits ?? [] }, new Set());
        const requiresStructuralEdit = annotations.some((annotation, index) => {
          const before = base.snapshot.annotations[index]!;
          return (annotation.status === "needs_reanchor" && before.status !== annotation.status) ||
            (annotation.anchor.kind === "text-set" && before.anchor.kind === "text-set" &&
              !samePlainValue(annotation.anchor.ranges, before.anchor.ranges));
        });
        if (!requiresStructuralEdit) {
          const next = samePlainValue(annotations, base.snapshot.annotations) ? overlay : {
            ...overlay,
            files: new Map(overlay.files).set(base.snapshot.manifest.annotations, encode(JSON.stringify(annotations))),
            snapshot: snapshotWithText({ ...overlay.snapshot, annotations: freeze(annotations) }, overlay.html),
          };
          if (next !== overlay) {
            let packageBytes = 0;
            for (const [path, bytes] of next.files) {
              const size = path === base.snapshot.manifest.entrypoint ? next.textEntry!.byteLength : bytes.byteLength;
              checkLimit(size, limits.maxFileBytes, "maxFileBytes", path);
              packageBytes += size;
            }
            checkLimit(packageBytes, limits.maxPackageBytes, "maxPackageBytes", "the edited package");
          }
          if (operation.op === "setStyle" && next !== base) {
            const affectedNodeIds: string[] = [];
            for (let id: string | null = operation.nodeId; id !== null; id = next.html.peekNode(id)!.parentNodeId)
              affectedNodeIds.push(id);
            return { state: next, diff: freeze({
              changes: [{ nodeId: operation.nodeId, kind: "modified" as const }],
              affectedNodeIds,
              changedAnnotationIds: [] as string[],
              mapping: { nodes: readonlyMap(new Map([[operation.nodeId, operation.nodeId]])), textEdits: [] },
            }) };
          }
          return { state: next, diff: compareStates(base, next, patched?.textEdits) };
        }
      }
    }
    // Validate every target against the base before applying any operation.
    for (const operation of transaction.operations) {
      if (isWorkbookOperation(operation))
        invalid("Workbook operations require a workbook session.");
      if ("nodeId" in operation && !base.html.hasNode(operation.nodeId))
        invalid("An operation targets a node outside the base snapshot.");
      if (isPresentationOperation(operation)) validatePresentationTargets(base, operation);
    }
    const resourceBase = base.htmlDelta && options?.assets?.length
      ? { ...base, files: materializeDocumentFiles(base), htmlDelta: undefined }
      : base;
    const resources = stageResources(resourceBase, options, limits);
    let editInstance: DocumentEdit | undefined;
    const getEdit = (): DocumentEdit =>
      (editInstance ??= new DocumentEdit(resources.state, limits, allocate));
    let annotations: Annotation[] = base.snapshot.annotations.length
      ? (clonePlain(base.snapshot.annotations) as Annotation[])
      : [];
    const parsedMetadata = clonePlain(base.snapshot.metadata) as ContentDocumentMetadata;
    if ("workbook" in parsedMetadata) invalid("Content operations require Word or PPT metadata.");
    const metadata: ContentDocumentMetadata = parsedMetadata;
    const files = materializeDocumentFiles(resources.state);
    const styles = new PresentationStyleEdit(
      files,
      base.snapshot.manifest.styles,
      limits,
      base.snapshot.styles,
    );
    let parsedSource: string | undefined;
    let parsedEdit = resources.state.html;
    let parsedCssNodes = resources.state.inlineCssNodes;
    let parsedFromVerified = false;
    const parseEdited = (): ParsedHtml => {
      if (!editInstance) return resources.state.html;
      const source = editInstance.html();
      if (parsedSource === undefined) parsedSource = resources.state.snapshot.html;
      if (source !== parsedSource) {
        const hit = editInstance.verifiedHtml(source);
        if (hit && !options?.assets?.length && files.size === resources.state.files.size && files.get("manifest.json") === resources.state.files.get("manifest.json")) {
          parsedEdit = hit.parsed;
          parsedCssNodes = hit.cssNodes;
          parsedFromVerified = true;
        } else if (files.get("manifest.json") === resources.state.files.get("manifest.json")) {
          const current = editInstance.parseCurrent(files);
          parsedEdit = current.parsed;
          parsedCssNodes = current.cssNodes;
          parsedFromVerified = true;
        } else {
          const budget = { nodes: 0 };
          parsedEdit = parseHtml(source, resources.state.snapshot.manifest, files, limits, budget);
          parsedCssNodes = budget.nodes;
          parsedFromVerified = true;
        }
        parsedSource = source;
      }
      return parsedEdit;
    };
    const explicit = new Set<string>();
    const copiedComments = new Map<string, { source: ParsedHtml; at: number; transfers: number }>();
    const copiedCommentSources = new Map<string, string>();
    const unresolved = new Set(
      base.snapshot.annotations
        .filter((item) => item.status === "needs_reanchor")
        .map((item) => item.annotationId),
    );
    for (const operation of transaction.operations) {
      const priorComments =
        operation.op === "pasteWordInlineContent" || operation.op === "pasteWordBlockContent"
          ? new Set(annotations.map((a) => a.annotationId))
          : undefined;
      const markBase =
        metadata.word &&
        [
          "replaceText",
          "trackWordText",
          "trackWordInlineContent",
          "pasteWordInlineContent",
          "reconcileFragment",
          "reconcileWordTracked",
        ].includes(operation.op)
          ? parseEdited()
          : undefined;
      if (isWorkbookOperation(operation))
        invalid("Workbook operations require a workbook session.");
      else if (isPresentationOperation(operation)) {
        if (!metadata.presentation)
          invalid("Presentation operations cannot target a Word document.");
        applyPresentationOperation(
          {
            base,
            p: metadata.presentation,
            edit: getEdit(),
            parse: parseEdited,
            allocate,
            limits,
            styles,
            annotations,
            explicit,
          },
          operation,
        );
      } else if (isWordOperation(operation)) {
        if (metadata.presentation) invalid("Word operations require a Word document.");
        // A legacy article can be both the main story and its section. Earlier
        // operations may have split these containers; targets still name the
        // base section, whose semantic identity survives that normalization.
        const sectionOperation = [
          "setWordSection",
          "insertWordStory",
          "cloneWordStory",
          "setWordWatermark",
        ].includes(operation.op);
        const original = sectionOperation
          ? base.snapshot.metadata.sections?.find(
              (section) => section.rootNodeId === operation.nodeId,
            )
          : undefined;
        const current = original
          ? metadata.sections.find((section) => section.sectionId === original.sectionId)
          : undefined;
        applyWordOperation(
          metadata,
          getEdit(),
          parseEdited,
          styles,
          current && current.rootNodeId !== operation.nodeId
            ? { ...operation, nodeId: current.rootNodeId }
            : operation,
          limits,
          annotations,
          {
            annotations,
            documentId: base.snapshot.manifest.documentId,
            baseRevision: base.snapshot.manifest.revision,
            copies: copiedCommentSources,
          },
        );
      } else if ("nodeId" in operation) {
        guardPresentationContent(base, operation);
        if (operation.op === "replaceText" && metadata.word?.trackChanges)
          trackWordText(metadata.word, getEdit(), parseEdited, operation, styles);
        else if (
          operation.op === "removeNode" &&
          !metadata.presentation &&
          metadata.word?.trackChanges &&
          parseEdited().peekNode(operation.nodeId)?.tagName === "table"
        )
          applyWordOperation(
            metadata,
            getEdit(),
            parseEdited,
            styles,
            { op: "deleteWordTable", nodeId: operation.nodeId },
            limits,
            annotations,
          );
        else getEdit().apply(operation);
      } else {
        applyAnnotation(operation, annotations, explicit);
        if (operation.op === "updateAnnotation" && operation.changes.anchor) {
          const binding = metadata.word?.comments?.find(
            (binding) => binding.annotationId === operation.annotationId,
          );
          if (binding) delete binding.referenceNodeId;
        }
      }
      if (markBase && metadata.word) {
        if (operation.op === "reconcileFragment" || operation.op === "reconcileWordTracked")
          inheritWordSplitParagraphMarks(metadata.word, markBase, getEdit(), parseEdited, styles);
        inheritWordEmptyParagraphText(metadata.word, markBase, getEdit(), parseEdited, styles);
      }
      if (priorComments) {
        const added = annotations.filter((a) => !priorComments.has(a.annotationId));
        if (added.length) {
          const checkpoint = {
            source: parseEdited(),
            at: editInstance?.textEdits.length ?? 0,
            transfers: editInstance?.textTransfers.length ?? 0,
          };
          for (const annotation of added) copiedComments.set(annotation.annotationId, checkpoint);
        }
      }
    }
    if (metadata.word) {
      const tableTargets = wordTableStyleTargets(
        metadata.word,
        parseEdited(),
        base.html,
        transaction.operations,
        base.snapshot.metadata.word,
      );
      if (tableTargets.size)
        refreshWordTableStyles(metadata.word, getEdit(), parseEdited, styles, tableTargets);
    }
    if (metadata.word && (!parseEdited().stats || parseEdited().stats!.resetTextIds.length > 0))
      refreshWordResetStyles(metadata.word, getEdit(), parseEdited, styles, limits);
    for (const annotation of annotations) {
      if (
        annotation.status !== "needs_reanchor" &&
        unresolved.has(annotation.annotationId) &&
        !explicit.has(annotation.annotationId)
      ) {
        invalid("Reactivating an unresolved annotation requires an explicit anchor.");
      }
      if (
        explicit.has(annotation.annotationId) &&
        annotation.status !== "needs_reanchor" &&
        annotationNodes(annotation).some((id) => !base.html.hasNode(id))
      )
        invalid("Annotation targets must belong to the base snapshot.");
    }
    removeDeletedCommentBodies(base, annotations, getEdit, metadata);
    if (metadata.word) pruneWordComments(metadata.word, annotations, getEdit, parseEdited);
    let parsed = parseEdited();
    for (const control of base.snapshot.metadata.word?.controls ?? []) {
      const current = metadata.word?.controls?.find((item) => item.nodeId === control.nodeId),
        unlocked = transaction.operations.some(
          (operation) =>
            operation.op === "setWordControl" &&
            operation.nodeId === control.nodeId &&
            operation.changes.lock === "unlocked",
        );
      const before = base.html.getNode(control.nodeId),
        after = parsed.getNode(control.nodeId),
        changed = before?.html !== after?.html;
      if (!unlocked) {
        if ((control.lock === "sdtLocked" || control.lock === "sdtContentLocked") && !after)
          invalid("The content control container is locked.");
        if (
          (control.lock === "contentLocked" || control.lock === "sdtContentLocked") &&
          (changed ||
            (current &&
              ["checked", "value", "fullDate"].some(
                (key) => Reflect.get(control, key) !== Reflect.get(current, key),
              )))
        )
          invalid("The content control contents are locked.");
      }
      if (after && current && changed) {
        const typed = transaction.operations.some(
          (operation) =>
            "nodeId" in operation &&
            operation.nodeId === control.nodeId &&
            [
              "setWordControl",
              "setWordControlValue",
              "setWordControlPicture",
              "removeWordControl",
            ].includes(operation.op),
        );
        if (
          !typed &&
          ["checkBox", "dropDown", "date"].includes(control.kind) &&
          before?.text !== after.text
        )
          invalid("Use a typed content control value operation.");
        if (!typed && control.kind === "comboBox" && before?.text !== after.text) {
          current.value = after.text;
          current.showingPlaceholder = false;
        }
      }
    }
    for (const control of base.snapshot.metadata.word?.controls ?? [])
      if (
        control.temporary &&
        parsed.hasNode(control.nodeId) &&
        base.html.getNode(control.nodeId)?.text !== parsed.getNode(control.nodeId)?.text
      ) {
        getEdit().unwrapSource(control.nodeId);
        if (metadata.word?.controls)
          metadata.word.controls = metadata.word.controls.filter(
            (item) => item.nodeId !== control.nodeId,
          );
      }
    parsed = parseEdited();
    if (metadata.word) {
      if (metadata.word.noteReferences)
        metadata.word.noteReferences = metadata.word.noteReferences.filter((reference) =>
          parsed.hasNode(reference.nodeId),
        );
      const referencedNotes = new Set(
        (metadata.word.noteReferences ?? []).map((reference) => reference.noteId),
      );
      for (const note of metadata.word.notes ?? [])
        if (
          (note.type ?? "normal") === "normal" &&
          !referencedNotes.has(note.noteId) &&
          (base.snapshot.metadata.word?.noteReferences?.some(
            (reference) => reference.noteId === note.noteId,
          ) ||
            !base.snapshot.metadata.word?.notes?.some(
              (previous) => previous.noteId === note.noteId,
            ))
        ) {
          const story = metadata.word.stories.find((story) => story.storyId === note.storyId);
          if (story && parsed.hasNode(story.rootNodeId)) getEdit().removeSource(story.rootNodeId);
        }
      parsed = parseEdited();
      if (metadata.word.notes)
        metadata.word.notes = metadata.word.notes.filter((note) => {
          const story = metadata.word!.stories.find((story) => story.storyId === note.storyId);
          return !!story && parsed.hasNode(story.rootNodeId);
        });
      // Text stories belong to their objects. Remove the complete ownership
      // closure even when a generic paragraph deletion removed the object.
      let changed = true;
      while (changed) {
        changed = false;
        const owners = new Set(
          (metadata.word.drawings ?? [])
            .filter((item) => parsed.hasNode(item.nodeId))
            .flatMap((item) =>
              "textStoryId" in item && item.textStoryId ? [item.textStoryId] : [],
            ),
        );
        for (const story of metadata.word.stories)
          if (
            story.kind === "textBox" &&
            !owners.has(story.storyId) &&
            parsed.hasNode(story.rootNodeId)
          ) {
            getEdit().removeSource(story.rootNodeId);
            changed = true;
          }
        if (changed) parsed = parseEdited();
      }
      metadata.word.stories = metadata.word.stories.filter((story) =>
        parsed.hasNode(story.rootNodeId),
      );
      if (metadata.word.drawings)
        metadata.word.drawings = metadata.word.drawings.filter((item) =>
          parsed.hasNode(item.nodeId),
        );
      updateWordDrawingConnectors(metadata.word, { getNode: (id) => parsed.getNode(id) });
    }
    updatePresentationMetadata(metadata, base, parsed, annotations);
    if (metadata.presentation) {
      updatePresentationConnectors(
        metadata.presentation,
        base.snapshot.metadata.presentation!,
        base.html,
        parsed,
        getEdit,
      );
      parsed = parseEdited();
    }
    if (metadata.word) {
      pruneWordNativeRanges(metadata.word, getEdit, parseEdited);
      parsed = parseEdited();
    }
    if (parsed !== resources.state.html)
      files.set(base.snapshot.manifest.entrypoint, encode(parsed.html));
    checkResourceUse(resources.added, parsed, base.snapshot.manifest.entrypoint, metadata);
    let presentationImpact:
      | {
          readonly impacted: ReadonlySet<string>;
          readonly affectedSurfaces: ReadonlySet<string>;
          readonly slideSurfaces: ReadonlySet<string>;
        }
      | undefined;
    const regionChanged = metadata.presentation
      ? (surfaceId: string, anchor: Extract<Anchor, { kind: "region" }>): boolean => {
          if (isPresentationCommentPoint(anchor)) return false;
          if (!presentationImpact) {
            const impacted = new Set(
              affectedPresentationSlides(
                base,
                {
                  html: parsed,
                  snapshot: { ...resources.state.snapshot, metadata, styles: styles.snapshot() },
                },
                true,
              ),
            );
            const affectedSurfaces = new Set(
              [
                ...(base.snapshot.metadata.presentation?.slides ?? []),
                ...(metadata.presentation?.slides ?? []),
              ]
                .filter((s) => impacted.has(s.slideId))
                .map((s) => s.rootNodeId),
            );
            const slideSurfaces = new Set(metadata.presentation?.slides.map((s) => s.rootNodeId));
            presentationImpact = { impacted, affectedSurfaces, slideSurfaces };
          }
          for (
            let id: string | null = surfaceId;
            id !== null;
            id = parsed.peekNode(id)?.parentNodeId ?? null
          )
            if (presentationImpact.slideSurfaces.has(id))
              return presentationImpact.affectedSurfaces.has(id);
          // Old generic regions outside slide surfaces retain the conservative layout rule.
          return (
            (parsed !== base.html && base.snapshot.html !== parsed.html) ||
            presentationImpact.impacted.size > 0
          );
        }
      : () =>
          (parsed !== base.html && base.snapshot.html !== parsed.html) ||
          !samePlainValue(base.snapshot.metadata, metadata) ||
          !samePlainValue(base.snapshot.styles, styles.snapshot());
    const workflows = new Map(
      annotations.map((annotation) => [annotation.annotationId, annotation.status]),
    );
    const editJournal = editInstance ?? EMPTY_TEXT_EDIT_JOURNAL;
    mapAnnotations(
      annotations.filter((a) => !copiedComments.has(a.annotationId)),
      base.html,
      parsed,
      editJournal,
      explicit,
      regionChanged,
    );
    for (const annotation of annotations) {
      const checkpoint = copiedComments.get(annotation.annotationId);
      if (!checkpoint) continue;
      mapAnnotations(
        [annotation],
        checkpoint.source,
        parsed,
        {
          textEdits: editJournal.textEdits.slice(checkpoint.at),
          textTransfers: editJournal.textTransfers
            .slice(checkpoint.transfers)
            .map((transfer) => ({ ...transfer, at: transfer.at - checkpoint.at })),
          replacedTextNodes: editJournal.replacedTextNodes,
          structuralTextNodes: editJournal.structuralTextNodes,
        },
        explicit,
        regionChanged,
      );
    }
    if (
      metadata.word &&
      (metadata.word.moves?.length ?? 0) > (base.snapshot.metadata.word?.moves?.length ?? 0)
    ) {
      mergeWordMovedClipboardComments(
        metadata.word,
        annotations,
        copiedCommentSources,
        base.html,
        parsed,
        getEdit(),
        base.snapshot.annotations,
      );
      pruneWordComments(metadata.word, annotations, getEdit, parseEdited);
      parsed = parseEdited();
    }
    updatePresentationRecovery(metadata, base, annotations, workflows);
    updateWordMetadata(metadata, base, parsed);
    if (metadata.word)
      pruneWordNativeResources(
        metadata.word,
        base.snapshot.metadata.word?.nativeContent,
        files,
        parsed,
        base.snapshot.manifest.entrypoint,
        limits,
      );
    if (metadata.word)
      pruneRemovedWordImages(
        metadata.word,
        files,
        base.html,
        parsed,
        base.snapshot.manifest.entrypoint,
      );
    if (metadata.word)
      pruneRemovedWordChartResources(
        metadata.word,
        base.snapshot.metadata.word,
        files,
        parsed,
        base.snapshot.manifest.entrypoint,
      );
    if (resolvedIds) {
      const resolved = new Set(resolvedIds);
      const contentChanged =
        (parsed !== base.html && parsed.html !== base.snapshot.html) ||
        !samePlainValue(metadata, base.snapshot.metadata) ||
        !samePlainValue(annotations, base.snapshot.annotations);
      if (!contentChanged) annotations = parseContract("annotations", base.snapshot.annotations);
      else
        for (const annotation of annotations) {
          if (resolved.has(annotation.annotationId) && annotation.status === "open")
            annotation.status = "resolved";
        }
    }
    if (!samePlainValue(metadata, resources.state.snapshot.metadata))
      files.set(base.snapshot.manifest.metadata, encode(JSON.stringify(metadata)));
    if (!samePlainValue(annotations, resources.state.snapshot.annotations))
      files.set(base.snapshot.manifest.annotations, encode(JSON.stringify(annotations)));
    const preParsed =
      parsed === resources.state.html
        ? { html: parsed, cssNodes: resources.state.inlineCssNodes }
        : parsedFromVerified && parsed === parsedEdit
          ? { html: parsed, cssNodes: parsedCssNodes }
          : undefined;
    const next = buildDocumentState(files, limits, resources.state, preParsed);
    return {
      state: next,
      diff: compareStates(
        base,
        next,
        editInstance?.textEdits ?? [],
        editInstance?.textTransfers ?? [],
      ),
    };
  }

  function buildRequest(input: PresentationInteractionRequestInput): PresentationInteractionRequest;
  function buildRequest(input: InteractionRequestInput): DocumentInteractionRequest;
  function buildRequest(
    input: InteractionRequestInput | PresentationInteractionRequestInput,
  ): DocumentInteractionRequest | PresentationInteractionRequest {
    return execute(() => {
      checkTransactionSize(input, budgets.maxTransactionBytes, limits.maxDepth);
      if (state().snapshot.metadata.presentation) {
        if (!input || !("kind" in input) || input.kind !== "presentation")
          throw new DocumentError(
            "UnsupportedFeature",
            "PPT requests require explicit kind: presentation.",
          );
        const request = buildPresentationRequest(state(), input);
        checkLimit(encode(JSON.stringify(request)).byteLength, limits.maxPackageBytes);
        return request;
      }
      const request = buildInteractionRequest(state(), input as InteractionRequestInput);
      checkLimit(encode(JSON.stringify(request)).byteLength, limits.maxPackageBytes);
      return request;
    });
  }
  function prepareProposalRequest(
    request: PresentationInteractionRequest,
    proposal: PresentationEditProposal,
    options?: TransactionPrepareOptions,
  ): CandidateChange;
  function prepareProposalRequest(
    request: DocumentInteractionRequest,
    proposal: EditProposal,
  ): CandidateChange;
  function prepareProposalRequest(
    requestInput: DocumentInteractionRequest | PresentationInteractionRequest,
    proposalInput: EditProposal | PresentationEditProposal,
    options?: TransactionPrepareOptions,
  ): CandidateChange {
    return execute(() => {
      checkTransactionSize(requestInput, limits.maxPackageBytes * 8, limits.maxDepth + 16);
      checkLimit(encode(JSON.stringify(requestInput)).byteLength, limits.maxPackageBytes);
      checkTransactionSize(proposalInput, budgets.maxTransactionBytes, limits.maxDepth);
      if (state().snapshot.metadata.presentation) {
        if (requestInput?.context?.kind !== "presentation")
          throw new DocumentError(
            "UnsupportedFeature",
            "PPT proposals require their explicit presentation request contract.",
          );
        const request = parseContract("presentation-interaction-request", requestInput),
          proposal = parseContract("presentation-edit-proposal", proposalInput);
        validatePresentationProposal(state(), request, proposal, options);
        const candidate = prepareTransaction(
          {
            protocolVersion: 1,
            documentId: proposal.documentId,
            baseRevision: proposal.baseRevision,
            operations: proposal.operations,
          },
          proposal.annotationIds,
          options,
        );
        try {
          validatePresentationCandidate(state(), request, candidate);
        } catch (error) {
          boundary.lifecycle.discard(candidate);
          throw error;
        }
        return candidate;
      }
      if (options !== undefined)
        invalid("PPT proposal resource options require a presentation session.");
      const request = parseContract("interaction-request", requestInput),
        proposal = parseContract("edit-proposal", proposalInput);
      validateProposal(state(), request, proposal);
      const candidate = prepareTransaction(
        {
          protocolVersion: 1,
          documentId: proposal.documentId,
          baseRevision: proposal.baseRevision,
          operations: proposal.operations,
        },
        proposal.annotationIds,
      );
      try {
        validateWordCandidate(state(), request, candidate.model);
      } catch (error) {
        boundary.lifecycle.discard(candidate);
        throw error;
      }
      return candidate;
    });
  }

  const session = Object.freeze({
    kind: initial.snapshot.manifest.kind,
    snapshot: () => state().snapshot,
    getNode: (id: string) => state().html.getNode(id),
    getAsset: (path: string, maxBytes = limits.maxFileBytes) =>
      copyContentAsset(state().files, state().snapshot.manifest.assets, path, maxBytes),
    serialize: () => contentModel(state()).serialize(),
    ...boundary.lifecycle,
    clearHistory: () => {
      boundary.lifecycle.clearHistory();
      const activeBase = baseHtmlStructure(state().html);
      for (const tree of warmTrees.keys()) {
        if (tree !== activeBase) tree.releaseTree?.();
      }
      warmTrees.clear();
      const length = activeBase.html.length;
      warmTrees.set(activeBase, length);
      warmHtmlChars = length;
    },
    dispose: () => {
      boundary.lifecycle.dispose();
      warmTrees.clear();
      warmHtmlChars = 0;
    },
    buildInteractionRequest: buildRequest,
    prepareProposal: prepareProposalRequest,
  });
  registerContentSource(session, state);
  return session;
}
