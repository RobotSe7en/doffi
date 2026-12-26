import { AnnotationsSchema, type Annotation } from "../../contracts/annotations.js";
import { WorkbookErrorValueSchema } from "../../contracts/workbook.js";
import type { WorkbookMetadata, WorkbookChartVector, WorkbookObject, WorkbookCommentAuthor, WorkbookCommentMention } from "../../contracts/workbook.js";
import { checkLimit, invalid, unsupported } from "../../document/validation.js";
import { parseFormula, type FormulaExpression } from "../formula.js";
import { validateWorkbookHyperlink } from "../hyperlinks.js";
import { checkNonOverlappingRanges } from "./range-admission.js";

/** Native records keep their original sheet identities, including sources
 * of copied drawings and comments on subsequently deleted sheets. */
export function admitNativeBindings(workbook: WorkbookMetadata, raw: unknown, documentId: string,
  sheets: ReadonlySet<string>, classes: ReadonlySet<string>, maxItems: number, priorItems: number): void {
  const result = AnnotationsSchema.safeParse(raw);
  if (!result.success) invalid("Invalid workbook annotations.");
  const annotations = result.data;
  const objects = new Map<string, WorkbookObject>(), native = new Map<string, Set<string>>();
  for (const object of workbook.objects ?? []) {
    if (!sheets.has(object.sheetId) || objects.has(object.nodeId)) invalid("Invalid workbook drawing owner.");
    if (object.nativeId !== undefined) {
      const ids = native.get(object.sheetId) ?? new Set<string>();
      if (ids.has(object.nativeId)) invalid("Native drawing identities must be unique within a worksheet.");
      ids.add(object.nativeId); native.set(object.sheetId, ids);
    }
    objects.set(object.nodeId, object);
  }
  for (const link of workbook.objectHyperlinks ?? []) validateWorkbookHyperlink(link);
  let items = priorItems + objects.size + (workbook.objectHyperlinks?.length ?? 0) + validateWorkbookCharts(workbook, objects, sheets, classes, maxItems);
  const stories = new Map<string, string>(), storyIds = new Set<string>();
  for (const story of workbook.stories ?? []) {
    if (storyIds.has(story.storyId) || stories.has(story.rootNodeId) || objects.has(story.rootNodeId)) invalid("Workbook stories require unique identities.");
    storyIds.add(story.storyId); stories.set(story.rootNodeId, story.sheetId); items++;
  }
  const ids = new Set<string>(), usedBodies = new Set<string>();
  const identity = (id: string): void => { if (ids.has(id)) invalid("Workbook annotation and reply identities must be unique."); ids.add(id); };
  const body = (id: string | undefined, sheetId: string): void => {
    if (id === undefined) return;
    if (stories.get(id) !== sheetId || usedBodies.has(id)) invalid("An annotation body must refer to its own comment story on the anchored worksheet.");
    usedBodies.add(id);
  };
  for (const annotation of annotations) {
    identity(annotation.annotationId);
    if (annotation.documentId !== documentId || annotation.baseRevision > 0) invalid("A workbook annotation belongs to a different document or future revision.");
    const anchor = annotation.anchor;
    if (anchor.kind !== "cells") unsupported("This workbook annotation anchor kind is not implemented yet.");
    if (annotation.status !== "needs_reanchor" && !sheets.has(anchor.sheetId)) invalid("An active workbook annotation must target an existing worksheet.");
    checkNonOverlappingRanges(anchor.ranges); items += anchor.ranges.length + 1;
    body(annotation.bodyNodeId, anchor.sheetId);
    for (const reply of annotation.replies ?? []) { identity(reply.replyId); body(reply.bodyNodeId, anchor.sheetId); items++; }
    checkLimit(items, maxItems);
  }
  for (const id of stories.keys()) if (!usedBodies.has(id)) invalid("A workbook comment story is not owned by an annotation or reply.");
  checkLimit(items + validateWorkbookComments(workbook, annotations, maxItems, classes), maxItems);
}

function chartReferenceExpression(expression: string): FormulaExpression {
  const result = parseFormula(expression, { row: 0, column: 0 });
  const reference = (node: FormulaExpression): boolean => ["cell", "range", "axisRange", "name", "structured"].includes(node.kind)
    || node.kind === "error" && node.value === "#REF!"
    || node.kind === "binary" && [",", " ", ":"].includes(node.operator) && reference(node.left) && reference(node.right)
    || node.kind === "call" && ["INDEX", "OFFSET", "INDIRECT"].includes(node.name);
  if (!reference(result)) invalid("A workbook chart formula must produce a cell or named reference.");
  return result;
}
function validateWorkbookCharts(workbook: WorkbookMetadata, objects: ReadonlyMap<string, WorkbookObject>, sheets: ReadonlySet<string>, classes: ReadonlySet<string>, maxItems: number): number {
  const charts = new Map<string, string>(); let items = 0;
  const vector = (source: WorkbookChartVector): void => {
    if ("expression" in source) {
      chartReferenceExpression(source.expression);
      if (source.originSheetId !== undefined && !sheets.has(source.originSheetId)) invalid("A chart expression origin requires an existing worksheet.");
    }
    checkLimit(++items, maxItems);
    const cache = "expression" in source ? source.cache : source; if (!cache) return;
    items += cache.count; checkLimit(items, maxItems);
    if (cache.points.length > cache.count || source.valueType === "text" && cache.numberFormat !== undefined) invalid("A chart vector has an inconsistent point count or number format.");
    let previous = -1;
    for (const point of cache.points) {
      if (point.index <= previous || point.index >= cache.count) invalid("Chart vector indexes must be unique, increasing and within their declared vector."); previous = point.index;
      if (source.valueType === "text" && (typeof point.value !== "string" || point.numberFormat !== undefined) || source.valueType === "number" && typeof point.value === "string" && !WorkbookErrorValueSchema.safeParse(point.value).success) invalid("A chart vector point does not match its declared value type.");
    }
  };
  const style = (name: string | undefined): void => { if (name !== undefined && !classes.has(name)) invalid("A chart style refers to an undefined CSS class."); };
  for (const chart of workbook.charts ?? []) {
    const object = objects.get(chart.nodeId);
    if (charts.has(chart.chartId) || object?.kind !== "chart" || object.chartId !== chart.chartId) invalid("A workbook chart must uniquely match its drawing object.");
    charts.set(chart.chartId, chart.nodeId); items++;
    if (chart.kind === "pie" && chart.series.length !== 1 || chart.kind !== "pie" && chart.firstSliceAngle !== undefined || chart.kind !== "column" && (chart.gapWidth !== undefined || chart.overlap !== undefined)) invalid("Chart options do not match the selected basic chart kind.");
    if (chart.minimum !== undefined && chart.maximum !== undefined && chart.minimum >= chart.maximum) invalid("Chart axis bounds must be increasing.");
    const series = new Set<string>(), native = new Set<number>();
    if (chart.categories) vector(chart.categories);
    for (const item of chart.series) {
      if (series.has(item.seriesId) || item.nativeIndex !== undefined && native.has(item.nativeIndex)) invalid("Chart series identities must be unique."); series.add(item.seriesId); if (item.nativeIndex !== undefined) native.add(item.nativeIndex);
      if (item.values.valueType !== "number") invalid("A chart series requires numeric source values.");
      vector(item.values); if (item.name?.kind === "reference") vector(item.name.reference);
    }
    const titleIds = new Set<string>();
    const titles = [{ nodeId: chart.titleNodeId, reference: chart.titleReference, cssClass: chart.titleCssClass, text: chart.titleText }, chart.categoryAxisTitle, chart.valueAxisTitle];
    if (chart.kind === "pie" && (chart.categoryAxisTitle || chart.valueAxisTitle)) invalid("A pie chart has no axis titles.");
    for (const title of titles) {
      if (!title) continue;
      if (title.reference) vector(title.reference);
      if (title.reference && title.nodeId) invalid("A chart title cannot have competing rich-text and cell-reference sources.");
      if (title.text && !title.nodeId) invalid("Chart title text-body properties require a rich source title.");
      if (title !== titles[0] && !title.reference && !title.nodeId) invalid("An axis title requires a text or reference source.");
      style(title.cssClass);
      if (title.nodeId) {
        if (titleIds.has(title.nodeId)) invalid("A chart title must have its own source.");
        titleIds.add(title.nodeId);
      }
    }
    for (const key of ["plotCssClass", "legendCssClass", "textCssClass", "labelCssClass", "categoryAxisCssClass", "valueAxisCssClass", "gridCssClass", "categoryGridCssClass", "titleCssClass"] as const) style(chart[key]);
    const seriesStyles = new Set<string>(), points = new Map<string, Set<number>>();
    for (const entry of chart.seriesStyles ?? []) {
      if (!series.has(entry.seriesId) || seriesStyles.has(entry.seriesId)) invalid("Chart series styles require unique existing series."); seriesStyles.add(entry.seriesId); style(entry.cssClass); style(entry.labelCssClass); items++;
    }
    for (const entry of chart.pointStyles ?? []) {
      const indexes = points.get(entry.seriesId) ?? new Set<number>();
      if (!series.has(entry.seriesId) || indexes.has(entry.index) || entry.index > 0xffff_ffff) invalid("Chart point styles require unique points in existing series."); indexes.add(entry.index); points.set(entry.seriesId, indexes); style(entry.cssClass); style(entry.labelCssClass); items++;
    }
    if (chart.labelContents && (new Set(chart.labelContents).size !== chart.labelContents.length || chart.showLabels !== !!chart.labelContents.length || chart.kind !== "pie" && chart.labelContents.includes("percent"))) invalid("Chart label contents are inconsistent with its kind or visibility.");
    checkLimit(items, maxItems);
  }
  for (const object of objects.values()) if (object.kind === "chart" && charts.get(object.chartId) !== object.nodeId) invalid("A chart object has no unique chart definition.");
  return items;
}

/** Validate the optional native comment bindings without requiring every host
 * annotation to adopt an Office author or export format. */
function validateWorkbookComments(workbook: WorkbookMetadata, annotations: readonly Annotation[], maxItems: number, classes: ReadonlySet<string>): number {
  const authors = new Map<string, WorkbookCommentAuthor>(), nativeAuthors = { classic: new Set<string>(), modern: new Set<string>() }, bindings = new Set<string>();
  let items = 0;
  for (const author of workbook.commentAuthors ?? []) {
    const native = nativeAuthors[author.format];
    if (authors.has(author.authorId) || author.nativeId !== undefined && native.has(author.nativeId)) invalid("Workbook comment author identities must be unique.");
    if (author.format === "classic" && (author.userId !== undefined || author.providerId !== undefined)) invalid("Classic note authors do not have provider identities.");
    authors.set(author.authorId, author); if (author.nativeId !== undefined) native.add(author.nativeId); checkLimit(++items, maxItems);
  }
  const annotationMap = new Map(annotations.map(annotation => [annotation.annotationId, annotation]));
  const author = (authorId: string | undefined, format: "classic" | "modern", display: Annotation["author"]): void => {
    if (authorId === undefined) return;
    const source = authors.get(authorId);
    if (!source || source.format !== format || source.name !== display?.name) invalid("A workbook comment author binding disagrees with its displayed author.");
  };
  const nativeComments = new Set<string>();
  const revisionUid = (uid: string): void => {
    checkLimit(++items, maxItems);
    if (!/^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/i.test(uid)) invalid("Native comment revision identities must be GUIDs.");
  };
  const mentionIds = new Set<string>();
  const mentions = (values: readonly WorkbookCommentMention[] | undefined): void => {
    for (const mention of values ?? []) {
      checkLimit(++items, maxItems);
      const id = mention.mentionId.toUpperCase();
      if (mentionIds.has(id) || authors.get(mention.authorId)?.format !== "modern") invalid("Comment mentions require unique identities and an existing modern person.");
      mentionIds.add(id);
    }
  };
  const nativeIdentity = (id: string | undefined): void => {
    if (id === undefined) return;
    const key = id.toUpperCase();
    if (nativeComments.has(key)) invalid("Native threaded comment and reply identities must be unique.");
    nativeComments.add(key);
  };
  for (const comment of workbook.comments ?? []) {
    const annotation = annotationMap.get(comment.annotationId);
    if (!annotation || bindings.has(comment.annotationId)) invalid("A workbook native comment must bind a unique existing annotation.");
    bindings.add(comment.annotationId); author(comment.authorId, comment.format, annotation.author); items++;
    if (comment.recoveryStatus !== undefined && annotation.status !== "needs_reanchor") invalid("Only an invalidated comment may retain a recovery status.");
    if (comment.recoveryReasons && (annotation.status !== "needs_reanchor" || comment.recoveryStatus === undefined || new Set(comment.recoveryReasons).size !== comment.recoveryReasons.length)) invalid("Comment recovery reasons require an invalidated annotation, its original status and unique reasons.");
    if (comment.format === "classic") {
      if (comment.nativeUid !== undefined) revisionUid(comment.nativeUid);
      if (comment.compatibilityThreadId !== undefined && (!/^\{[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}\}$/i.test(comment.compatibilityThreadId) || !comment.recoveryReasons?.includes("orphan-placeholder"))) invalid("An orphan compatibility note must retain its missing thread identity and recovery reason.");
      if (comment.recoveryReasons && (comment.recoveryReasons.length !== 1 || comment.recoveryReasons[0] !== "orphan-placeholder" || comment.compatibilityThreadId === undefined)) invalid("Classic comment recovery reasons describe an orphaned compatibility placeholder.");
      for (const box of [comment.box, comment.commentPrBox]) if (box) {
        if (box.cssClass !== undefined && (!classes.has(box.cssClass) || /\s/.test(box.cssClass))) invalid("A classic note box has an undefined appearance class.");
        items++;
      }
      if (comment.boxSource !== undefined && !comment.box) invalid("A native note box source requires its selected box.");
      if (comment.commentPrBox && (!comment.box || comment.boxSource !== "vml")) invalid("An alternate commentPr box requires the selected VML source.");
      if (comment.boxDifferences && (!comment.commentPrBox || new Set(comment.boxDifferences).size !== comment.boxDifferences.length)) invalid("Native note box differences require two sources and unique property names.");
      items += comment.boxDifferences?.length ?? 0;
      if (annotation.replies?.length) invalid("Classic notes cannot contain modern replies.");
      continue;
    }
    if (comment.recoveryReasons?.includes("orphan-placeholder")) invalid("An existing modern thread is not an orphaned compatibility placeholder.");
    if (comment.recoveryReasons?.includes("missing-location") && (annotation.anchor.kind !== "cells" || annotation.anchor.ranges.length)) invalid("A missing native location must not invent a cell range.");
    nativeIdentity(annotation.sourceId);
    for (const uid of comment.compatibilityUids ?? []) revisionUid(uid);
    mentions(comment.mentions);
    const replies = new Map(annotation.replies?.map(reply => [reply.replyId, reply]) ?? []), links = new Map<string, string | undefined>();
    for (const binding of comment.replies) {
      const reply = replies.get(binding.replyId);
      if (!reply || links.has(binding.replyId)) invalid("A threaded comment reply binding is missing or duplicate.");
      nativeIdentity(reply.sourceId); author(binding.authorId, "modern", reply.author); links.set(binding.replyId, binding.parentReplyId); items++;
      mentions(binding.mentions);
    }
    if (links.size !== replies.size) invalid("Every threaded comment reply requires a native binding.");
    const visited = new Set<string>();
    for (const id of links.keys()) {
      let cursor: string | undefined = id; const path = new Set<string>();
      while (cursor !== undefined && !visited.has(cursor)) {
        if (!links.has(cursor) || path.has(cursor)) invalid("Threaded reply parents must form an acyclic graph within one annotation.");
        path.add(cursor); cursor = links.get(cursor);
      }
      for (const node of path) visited.add(node);
    }
    checkLimit(items, maxItems);
  }
  checkLimit(items, maxItems); return items;
}
