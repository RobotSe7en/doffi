import { escapeHtmlLines } from "../../internal/html-utils.js";
import type { Annotation } from "../../contracts/annotations.js";
import type { WorkbookComment, WorkbookMetadata } from "../../contracts/workbook.js";
import type { WorkbookSharedData } from "./types.js";
import { workbookCommentThreads } from "./comments.js";
import type { WorkbookV3CommentThread } from "./comments.js";

/** Reconcile edited V3 threads at the read-only print/preview boundary. Native
 * shapes and untouched rich bodies keep their original markup and identities. */
export function projectCommentStories(
  shared: WorkbookSharedData, documentId: string, revision: number,
  source: readonly Annotation[], comments: readonly WorkbookComment[], metadata: Partial<WorkbookMetadata>,
) {
  const sheets = new Set(shared.sheets.map(s => s.sheetId));
  const changed = new Set(shared.sheets.filter(s => s.commentsChanged).map(s => s.sheetId));
  for (const a of source) if (a.anchor.kind === "cells" && !sheets.has(a.anchor.sheetId)) changed.add(a.anchor.sheetId);
  if (!changed.size) return;
  const original = new Map(source.map(a => [a.annotationId, a]));
  const removed = new Set(source.flatMap(a => a.anchor.kind === "cells" && changed.has(a.anchor.sheetId) ? [a.annotationId] : []));
  const provenance = new Map(comments.map(c => [c.annotationId, c]));
  const annotations = source.filter(a => !removed.has(a.annotationId));
  const bindings = comments.filter(c => !removed.has(c.annotationId));
  const stories = (metadata.stories ?? []).filter(s => !changed.has(s.sheetId));
  const discard = new Set((metadata.stories ?? []).filter(s => changed.has(s.sheetId)).map(s => s.rootNodeId));
  const authors = [...(metadata.commentAuthors ?? [])];
  const byPerson = new Map(authors.map(a => [a.nativeId, a.authorId]));
  const byName = new Map(authors.filter(a => a.format === "classic").map(a => [a.name, a.authorId]));
  const fragments: string[] = [];
  type Message = WorkbookV3CommentThread["root"];
  function author(m: Message, format: WorkbookComment["format"]) {
    const known = format === "classic" ? byName.get(m.author) : m.personId && byPerson.get(m.personId);
    if (known) return known;
    const id = "v3-author-" + m.id;
    authors.push({ authorId: id, format, name: m.author, ...(m.personId ? { nativeId: m.personId } : {}) });
    if (m.personId) byPerson.set(m.personId, id);
    if (format === "classic") byName.set(m.author, id);
    return id;
  }
  function body(sheetId: string, m: Message, originalId?: string) {
    const reuse = !m.edited && originalId;
    const id = reuse || "v3-body-" + m.id;
    if (reuse) discard.delete(reuse);
    else fragments.push('<section data-node-id="' + id + '" data-office-kind="comment" data-office-story="comment">' +
      '<p data-node-id="v3-para-' + m.id + '" style="margin:0;white-space:pre-wrap">' + escapeHtmlLines(m.text) + '</p></section>');
    stories.push({ storyId: "story-" + id, rootNodeId: id, sheetId, kind: "comment" });
    return id;
  }
  for (const sheet of shared.sheets) if (changed.has(sheet.sheetId)) {
    const sheetId = sheet.sheetId;
    for (const t of workbookCommentThreads(sheet, shared.axisEdits)) {
      const annotationId = t.id, old = original.get(annotationId), native = provenance.get(annotationId);
      const previous = new Map(old?.replies?.map(r => [r.sourceId, r]));
      const replies = t.replies.map(m => ({
        replyId: "xlsx-reply-" + m.id, author: { name: m.author }, sourceId: m.id,
        bodyNodeId: body(sheetId, m, previous.get(m.id)?.bodyNodeId),
        status: m.resolved ? "resolved" as const : "open" as const, ...(m.date ? { date: m.date } : {}),
      }));
      const root = t.root, authorId = author(root, t.format);
      const base = { annotationId, documentId, baseRevision: revision, sourceId: root.id,
        bodyNodeId: body(sheetId, root, old?.bodyNodeId), author: { name: root.author },
        ...(root.date ? { date: root.date } : {}), ...(replies.length ? { replies } : {}) };
      if (!t.range || t.status === "needs_reanchor") {
        annotations.push({ ...base, status: "needs_reanchor", anchor: { kind: "cells", sheetId, ranges: t.range ? [t.range] : [] } });
      } else annotations.push({ ...base, status: t.status, anchor: { kind: "cells", sheetId, ranges: [t.range] } });
      const recovery = t.status === "needs_reanchor" ? { recoveryStatus: t.previousStatus ?? "open",
        recoveryReasons: native?.recoveryReasons ?? ["missing-location" as const] } : {};
      if (t.format === "classic") {
        const { recoveryStatus, recoveryReasons, ...prior } = native?.format === "classic" ? native : { recoveryStatus: undefined, recoveryReasons: undefined };
        bindings.push({ ...prior, format: "classic", annotationId, authorId, ...recovery });
      } else {
        const modern = native?.format === "modern" ? native : undefined;
        const oldReplies = new Map(modern?.replies.map(r => [r.replyId, r]));
        bindings.push({ format: "modern", annotationId, authorId, ...recovery,
          ...(modern?.compatibilityUids ? { compatibilityUids: modern.compatibilityUids } : {}),
          ...(!root.edited && modern?.mentions ? { mentions: modern.mentions } : {}),
          replies: t.replies.map(m => {
            const replyId = "xlsx-reply-" + m.id, mentions = oldReplies.get(replyId)?.mentions;
            return { replyId, authorId: author(m, "modern"), ...(!m.edited && mentions ? { mentions } : {}),
              ...(t.range ? { nativeCell: t.range.from } : {}),
              ...(m.parentId && m.parentId !== root.id ? { parentReplyId: "xlsx-reply-" + m.parentId } : {}) };
          }),
        });
      }
    }
  }
  // The XLSX adapter emits these flat sibling sections. Do not reparse or
  // reserialize the adjacent shapes, whose native text runs remain unchanged.
  const prefix = '<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="styles.css"></head><body><section data-node-id="workbook-content" data-office-kind="workbook-content">';
  const suffix = "</section></body></html>";
  const sourceHtml = shared.auxiliaryContent ?? prefix + suffix;
  const clean = sourceHtml.replace(/<section data-node-id="([^"]+)" data-office-kind="comment" data-office-story="comment">[\s\S]*?<\/section>/g,
    (match, id: string) => discard.has(id) ? "" : match);
  const html = fragments.length ? clean.replace(/<\/section><\/body><\/html>$/, () => fragments.join("") + suffix) : clean;
  return { annotations, comments: bindings, commentAuthors: authors, stories, html };
}
