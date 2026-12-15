import { wordNodeChunk } from "@doffi/core";
import {
  cleanWordClipboardText,
  portableWordField,
  wordCssProperties,
  type WordAnnotationView,
  type WordChunkView,
  type WordClipboardComment,
  type WordClipboardRun,
  type WordDrawing,
  type WordEmbed,
  type WordKernelSession,
  type WordNodeView,
  type WordSourceNode,
} from "@doffi/core";
import type { WordV3TextPart } from "./selection.js";

function sourceText(source: WordSourceNode): string {
  if (source.kind === "text") return cleanWordClipboardText(source.text);
  if (source.kind === "chunks") return "";
  if (source.tagName === "br") return "\n";
  return source.children.map(sourceText).join("");
}
function storyText(node: WordNodeView): string {
  if (node.runs) return node.runs.map((run) => (run.embed ? sourceText(run.embed.source) : run.text)).join("");
  return node.children.map(storyText).join("\n");
}
function storyOwner(session: WordKernelSession, rootId: string): string | undefined {
  const shared = session.getStyles().word;
  const existing = wordNodeChunk(shared, rootId);
  if (existing) return existing;
  const story = shared.metadata.word?.stories.find((item) => item.rootNodeId === rootId);
  return story && shared.chunks.find((c) => c.storyIds.includes(story.storyId))?.chunkId;
}
function storyRoot(session: WordKernelSession, storyId: string): string | undefined {
  return session.getStyles().word.metadata.word?.stories.find((story) => story.storyId === storyId)?.rootNodeId;
}

/** Explicit rich copy may read selected note, shape and comment bodies only.
 * Synchronous ClipboardEvents only consume projections already in memory. */
export async function prepareWordClipboardStories(
  session: WordKernelSession,
  parts: readonly WordV3TextPart[],
): Promise<void> {
  if (!parts.length || parts.length > 500) return;
  const selected = new Map<string, Set<string>>();
  for (const { chunkId, node, from, to } of parts) {
    const ids = selected.get(chunkId) ?? new Set<string>();
    ids.add(node.nodeId);
    for (const run of node.runs ?? []) {
      const id = run.embed?.source.attributes["data-node-id"];
      if (id && from < run.to && to > run.from) ids.add(id);
    }
    selected.set(chunkId, ids);
    if (selected.size > 4) return;
  }
  const roots = new Set<string>();
  for (const [id, nodes] of selected) {
    const view = session.getChunk(id);
    if (!view) continue;
    for (const record of view.records) {
      if (record.field !== "noteReferences" && record.field !== "drawings") continue;
      const value = record.value as { nodeId: string; noteId?: string; textStoryId?: string };
      if (!nodes.has(value.nodeId)) continue;
      const storyId =
        value.textStoryId ??
        (value.noteId &&
          session.getStyles().word.metadata.word?.notes?.find((n) => n.noteId === value.noteId)?.storyId);
      const root = storyId && storyRoot(session, storyId);
      if (root) roots.add(root);
    }
    for (const comment of view.annotations) {
      if (!comment.range || !nodes.has(comment.range.nodeId)) continue;
      if (comment.original?.bodyNodeId) roots.add(comment.original.bodyNodeId);
      for (const reply of comment.original?.replies ?? []) if (reply.bodyNodeId) roots.add(reply.bodyNodeId);
    }
  }
  const owners = new Set<string>();
  for (const root of roots) {
    const owner = storyOwner(session, root);
    if (owner && !session.getChunk(owner)) owners.add(owner);
  }
  if (owners.size > 64) throw new Error("所选批注、注释或图形文字过多，请分段复制。");
  if (owners.size) await session.ensureChunksLoaded([...owners]);
}

/** References become portable values. No permanent source identifiers, URLs,
 * cached markup or asset bytes are used to reconstruct these objects. */
export class ClipboardSemantics {
  private readonly fields = new Map<string, string>();
  private readonly notes = new Map<string, { noteId: string; customMark?: string }>();
  private readonly drawings = new Map<string, WordDrawing>();
  private readonly roots = new Map<string, WordAnnotationView[]>();
  private readonly replies = new Map<string, string[]>();
  constructor(
    private readonly session: WordKernelSession,
    view: WordChunkView,
  ) {
    for (const record of view.records) {
      if (record.field === "fields") {
        const value = record.value as { nodeId: string; instruction: string };
        this.fields.set(value.nodeId, value.instruction);
      } else if (record.field === "noteReferences") {
        const value = record.value as { nodeId: string; noteId: string; customMark?: string };
        this.notes.set(value.nodeId, value);
      } else if (record.field === "drawings") {
        const drawing = record.value as unknown as WordDrawing;
        this.drawings.set(drawing.nodeId, drawing);
      }
    }
    for (const annotation of view.annotations) {
      if (annotation.status === "closed" || annotation.status === "needs_reanchor") continue;
      if (annotation.replyTo) {
        const replies = this.replies.get(annotation.replyTo) ?? [];
        replies.push(annotation.body);
        this.replies.set(annotation.replyTo, replies);
      } else if (annotation.range) {
        const roots = this.roots.get(annotation.range.nodeId) ?? [];
        roots.push(annotation);
        this.roots.set(annotation.range.nodeId, roots);
      }
    }
  }
  private body(rootId?: string): string {
    const owner = rootId && storyOwner(this.session, rootId);
    const node = owner && this.session.getChunk(owner)?.nodes.get(rootId!);
    return node ? storyText(node) : "";
  }
  project(embed: WordEmbed): WordClipboardRun | undefined {
    const source = embed.source,
      id = source.attributes["data-node-id"];
    if (!id) return;
    if (embed.kind === "field") {
      const result = sourceText(source);
      const instruction = this.fields.get(id);
      return instruction && portableWordField(instruction) ? { field: { instruction, result } } : { text: result };
    }
    if (embed.kind === "note-ref") {
      const target = this.notes.get(id),
        note =
          target && this.session.getStyles().word.metadata.word?.notes?.find((item) => item.noteId === target.noteId);
      if (note)
        return {
          note: {
            kind: note.kind,
            text: this.body(storyRoot(this.session, note.storyId)),
            ...(target?.customMark ? { customMark: target.customMark } : {}),
          },
        };
    }
    const shape = this.drawings.get(id);
    if (!shape) return;
    const { layout, geometry } = shape;
    if (shape.kind === "image")
      return layout.mode === "floating" || shape.crop
        ? { imagePlacement: { layout, geometry, ...(shape.crop ? { crop: shape.crop } : {}) } }
        : undefined;
    if (shape.kind === "shape" || shape.kind === "textBox") {
      const text = shape.textStoryId && this.body(storyRoot(this.session, shape.textStoryId));
      const object =
        shape.kind === "shape"
          ? { kind: shape.kind, preset: shape.preset, ...(text !== undefined ? { text } : {}) }
          : { kind: shape.kind, text: text ?? "" };
      return {
        drawing: {
          layout,
          geometry,
          object,
          ...(source.attributes.style ? { properties: wordCssProperties(source.attributes.style) } : {}),
        },
      };
    }
    return;
  }
  comments(nodeId: string, from: number, to: number, span: number): readonly WordClipboardComment[] {
    if (to - from !== span) return [];
    const comments: WordClipboardComment[] = [];
    for (const root of this.roots.get(nodeId) ?? []) {
      const range = root.range!;
      const start = Math.max(range.from, from),
        end = Math.min(range.to, to);
      if (start >= end) continue;
      const body = root.body || root.original?.instruction || this.body(root.original?.bodyNodeId);
      if (!body.trim()) continue;
      const replies = [
        ...(root.original?.replies ?? [])
          .map((reply) => reply.instruction ?? this.body(reply.bodyNodeId))
          .filter(Boolean),
        ...(this.replies.get(root.annotationId) ?? []),
      ];
      comments.push({
        from: start - from,
        to: end - from,
        body,
        ...(root.status === "resolved" ? { resolved: true } : {}),
        ...(replies.length ? { replies } : {}),
      });
    }
    return comments;
  }
}
