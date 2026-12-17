import { DocumentError } from "@doffi/core";
import type { Annotation, AnnotationReply, WordMetadata, DeepReadonly } from "@doffi/core";
import type { SourceElement, SourceNode, SourceText, SourceTree } from "./source.js";
import { element } from "./source.js";
import { empty } from "./xml.js";
import type { NativeCommentBinding } from "../docx-native-comments.js";

export interface UnexportedAnnotation {
  readonly annotationId: string;
  readonly reason: "region" | "needs_reanchor" | "disjoint" | "cross_story" | "unrepresentable";
}
export interface ExportComment {
  readonly id: string;
  readonly annotation: DeepReadonly<Annotation>;
  readonly paragraphId: string;
  readonly durableId: string;
  readonly reply?: DeepReadonly<AnnotationReply>;
  parentParagraphId?: string;
  readonly followUp?: boolean;
}
interface Endpoint {
  node: SourceNode;
  offset: number;
}
interface Range {
  start: Endpoint;
  end: Endpoint;
  story: SourceElement;
  first: number;
  last: number;
}
/** Ranges bind to concrete source leaves. Equal paragraph-end/start offsets do
 * not accidentally move a comment onto the neighbouring paragraph. */
export type ChunkAnnotationEvents = Map<number,Map<number,{starts:string[];ends:string[];references:string[]}>>;
export class ExportAnnotations {
  readonly comments: ExportComment[] = [];
  readonly messages: ExportComment[] = [];
  readonly omitted: UnexportedAnnotation[] = [];
  readonly nativeBindings: NativeCommentBinding[] = [];
  private readonly events = new WeakMap<
    SourceNode,
    Map<number, { starts: string[]; ends: string[]; references: string[] }>
  >();
  private readonly native: boolean;
  constructor(
    tree: SourceTree,
    annotations: readonly DeepReadonly<Annotation>[],
    stories: readonly SourceElement[],
    maximumWork: number,
    emitted: (node: SourceText) => boolean,
    word?: DeepReadonly<WordMetadata>,
  ) {
    this.native = !!word?.nativeContent;
    if (annotations.length === 0) return;
    const bindingsByAnnotationId = new Map<
      string,
      DeepReadonly<NonNullable<WordMetadata["comments"]>[number]>
    >();
    const durableIds = new Set<string>();
    for (const binding of word?.comments ?? []) {
      bindingsByAnnotationId.set(binding.annotationId, binding);
      if (binding.durableId) durableIds.add(binding.durableId.toUpperCase());
      for (const reply of binding.replies) {
        if (reply.durableId) durableIds.add(reply.durableId.toUpperCase());
      }
    }
    let nextDurable = 1;
    const durable = (original?: string): string => {
      if (original) return original.toUpperCase();
      while (durableIds.has(nextDurable.toString(16).padStart(8, "0").toUpperCase())) nextDurable++;
      const id = (nextDurable++).toString(16).padStart(8, "0").toUpperCase();
      durableIds.add(id);
      return id;
    };
    const storyLeaves = new Map<SourceElement, SourceNode[]>();
    const storyByRoot = new Set(stories);
    let work = 0;
    const step = (): void => {
      if (++work > maximumWork)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "DOCX annotation mapping exceeds its work budget.",
        );
    };
    const contains = (parent: SourceElement, child: SourceNode): boolean => {
      for (let current: SourceNode | undefined = child; current; current = current.parent) {
        step();
        if (current === parent) return true;
      }
      return false;
    };
    const storyOf = (node: SourceNode): SourceElement | undefined => {
      for (let current: SourceNode | undefined = node; current; current = current.parent) {
        step();
        if (element(current) && storyByRoot.has(current)) return current;
      }
      return undefined;
    };
    let currentLeaves: SourceNode[] = [];
    const visit = (node: SourceNode): void => {
      if (!element(node)) {
        if (emitted(node)) currentLeaves.push(node);
      } else if (
        node.tag === "img" ||
        node.tag === "br" ||
        node.attrs["data-word-drawing"] ||
        node.attrs["data-word-native-object"] ||
        node.attrs["data-word-note-reference"] ||
        node.attrs["data-word-equation"]
      )
        currentLeaves.push(node);
      else for (let i = 0; i < node.children.length; i++) visit(node.children[i]!);
    };
    for (let i = 0; i < stories.length; i++) {
      const story = stories[i]!;
      if (storyLeaves.has(story)) continue;
      currentLeaves = [];
      visit(story);
      storyLeaves.set(story, currentLeaves);
    }
    // Binary search first leaf index whose `to >= target` within a single story's pre-order sequence.
    const lowerBoundTo = (leaves: readonly SourceNode[], target: number): number => {
      let lo = 0,
        hi = leaves.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (leaves[mid]!.to < target) lo = mid + 1;
        else hi = mid;
      }
      return lo;
    };
    const range = (id: string, from?: number, to?: number): Range | undefined => {
      const node = tree.byId.get(id);
      if (!node) return;
      const story = storyOf(node);
      if (!story || story.attrs["data-office-story"] === "comment") return;
      const leaves = storyLeaves.get(story) ?? [];
      const begin = node.from + (from ?? 0),
        end = node.from + (to ?? node.to - node.from);
      const candidates: SourceNode[] = [];
      for (let i = lowerBoundTo(leaves, begin); i < leaves.length; i++) {
        const leaf = leaves[i]!;
        if (leaf.from >= end) break;
        step();
        if (leaf.to > begin && leaf.from < end && contains(node, leaf)) candidates.push(leaf);
      }
      if (!candidates.length) {
        if (begin !== end) return;
        let point: SourceNode | undefined;
        for (let i = lowerBoundTo(leaves, begin); i < leaves.length; i++) {
          const leaf = leaves[i]!;
          if (leaf.from > begin) break;
          step();
          if (leaf.from <= begin && leaf.to >= begin && contains(node, leaf)) {
            point = leaf;
            break;
          }
        }
        if (point)
          return {
            start: { node: point, offset: begin - point.from },
            end: { node: point, offset: begin - point.from },
            story,
            first: begin,
            last: end,
          };
        // Empty markers/paragraphs have an explicit emission site.
        if (
          node.to !== node.from ||
          ![
            "p",
            "h1",
            "h2",
            "h3",
            "h4",
            "h5",
            "h6",
            "span",
            "strong",
            "em",
            "u",
            "s",
            "sub",
            "sup",
            "ins",
            "del",
          ].includes(node.tag)
        )
          return;
        let paragraph: SourceElement | undefined = node;
        while (paragraph && !/^p$|^h[1-6]$/.test(paragraph.tag)) paragraph = paragraph.parent;
        if (!paragraph) return;
        return {
          start: { node, offset: 0 },
          end: { node, offset: 0 },
          story,
          first: begin,
          last: end,
        };
      }
      const first = candidates[0]!,
        last = candidates.at(-1)!;
      return {
        start: { node: first, offset: Math.max(begin, first.from) - first.from },
        end: { node: last, offset: Math.min(end, last.to) - last.from },
        story,
        first: begin,
        last: end,
      };
    };
    for (const annotation of annotations) {
      let reason: UnexportedAnnotation["reason"] | undefined;
      const anchor = annotation.anchor;
      if (annotation.status === "needs_reanchor") reason = "needs_reanchor";
      else if (anchor.kind === "region") reason = "region";
      const ranges: (Range | undefined)[] = reason
        ? []
        : anchor.kind === "text"
          ? [range(anchor.nodeId, anchor.from, anchor.to)]
          : anchor.kind === "text-set"
            ? anchor.ranges.map((item) => range(item.nodeId, item.from, item.to))
            : anchor.kind === "node"
              ? [range(anchor.nodeId)]
              : anchor.kind === "node-set"
                ? anchor.nodeIds.map((id) => range(id))
                : [];
      if (!reason && (!ranges.length || ranges.some((item) => !item))) reason = "unrepresentable";
      const sorted = ranges
        .filter((item): item is Range => Boolean(item))
        .sort((left, right) => left.first - right.first);
      if (!reason && sorted.some((item) => item.story !== sorted[0]!.story)) reason = "cross_story";
      let last = sorted[0]?.last ?? 0;
      if (!reason)
        for (const item of sorted.slice(1)) {
          if (item.first > last) {
            const storyLeavesList = storyLeaves.get(item.story) ?? [];
            let disjoint = false;
            for (let i = lowerBoundTo(storyLeavesList, last); i < storyLeavesList.length; i++) {
              const leaf = storyLeavesList[i]!;
              if (leaf.from >= item.first) break;
              step();
              if (leaf.from < item.first && leaf.to > last) {
                disjoint = true;
                break;
              }
            }
            if (disjoint) {
              reason = "disjoint";
              break;
            }
          }
          last = Math.max(last, item.last);
        }
      if (reason) {
        this.omitted.push({ annotationId: annotation.annotationId, reason });
        continue;
      }
      const id = String(this.messages.length),
        paragraphId = (this.messages.length + 1).toString(16).padStart(8, "0").toUpperCase(),
        binding = bindingsByAnnotationId.get(annotation.annotationId);
      const root: ExportComment = {
        id,
        annotation,
        paragraphId,
        durableId: durable(binding?.durableId),
        ...(binding?.followUp !== undefined ? { followUp: binding.followUp } : {}),
      };
      this.comments.push(root);
      this.messages.push(root);
      const replies = new Map<string, ExportComment>();
      for (const reply of annotation.replies ?? []) {
        const message: ExportComment = {
          id: String(this.messages.length),
          paragraphId: (this.messages.length + 1).toString(16).padStart(8, "0").toUpperCase(),
          annotation,
          reply,
          durableId: durable(
            binding?.replies.find((item) => item.replyId === reply.replyId)?.durableId,
          ),
        };
        this.messages.push(message);
        replies.set(reply.replyId, message);
      }
      for (const [replyId, message] of replies) {
        const parent = binding?.replies.find((reply) => reply.replyId === replyId)?.parentReplyId;
        message.parentParagraphId = parent ? replies.get(parent)!.paragraphId : paragraphId;
      }
      const first = sorted[0]!,
        end = sorted.reduce((left, right) => (left.last >= right.last ? left : right)).end;
      const reference = binding?.referenceNodeId ? range(binding.referenceNodeId, 0, 0) : undefined,
        point = reference?.story === first.story ? reference.start : end;
      this.add(first.start, id, "starts");
      this.add(end, id, "ends");
      this.add(point, id, "references");
      // Native Word discards unreferenced comment messages before attaching
      // their parent metadata. Replies share the thread's point reference;
      // only its root owns the selected text range.
      for (const message of replies.values()) this.add(point, message.id, "references");
      if (annotation.sourceId !== undefined)
        this.nativeBindings.push({
          sourceId: annotation.sourceId,
          id,
          ...(element(first.start.node) && first.start.node.attrs["data-word-native-object"]
            ? { startNodeId: first.start.node.attrs["data-node-id"] }
            : {}),
          ...(element(end.node) && end.node.attrs["data-word-native-object"]
            ? { endNodeId: end.node.attrs["data-node-id"] }
            : {}),
          ...(element(point.node) && point.node.attrs["data-word-native-object"]
            ? { referenceNodeId: point.node.attrs["data-node-id"] }
            : {}),
        });
    }
  }
  suppressMarkers: boolean = false;
  /** Once finalized, no candidate leaf or ancestor needs to stay resident. */
  capture(sites: readonly (readonly [number, SourceNode])[]): ChunkAnnotationEvents {
    const result: ChunkAnnotationEvents = new Map();
    for (const [index, node] of sites) {
      const events = this.events.get(node);
      if (events) result.set(index,events);
    }
    return result;
  }
  bind(events: ChunkAnnotationEvents, order: readonly SourceNode[]): void {
    for (const [index, offsets] of events) {
      const node = order[index];
      if (!node) throw new DocumentError("InvalidDocument","A Word comment endpoint changed during export.");
      this.events.set(node,offsets);
    }
  }
  private add(endpoint: Endpoint, id: string, kind: "starts" | "ends" | "references"): void {
    let offsets = this.events.get(endpoint.node);
    if (!offsets) {
      offsets = new Map();
      this.events.set(endpoint.node, offsets);
    }
    let event = offsets.get(endpoint.offset);
    if (!event) {
      event = { starts: [], ends: [], references: [] };
      offsets.set(endpoint.offset, event);
    }
    event[kind].push(id);
  }
  offsets(node: SourceNode): number[] {
    return [...(this.events.get(node)?.keys() ?? [])].sort((a, b) => a - b);
  }
  at(node: SourceNode, offset: number, block = false): string {
    const event = this.events.get(node)?.get(offset);
    if (!event) return "";
    this.events.get(node)!.delete(offset);
    const marker = this.native && !this.suppressMarkers
        ? ' xmlns:dn="urn:doffi:transient:native" dn:comment-reference="1"'
        : "",
      references = event.references
        .map((id) => "<w:r" + marker + ">" + empty("w:commentReference", { "w:id": id }) + "</w:r>")
        .join("");
    return (
      event.starts.map((id) => empty("w:commentRangeStart", { "w:id": id })).join("") +
      event.ends.map((id) => empty("w:commentRangeEnd", { "w:id": id })).join("") +
      (block && references ? "<w:p" + marker + ">" + references + "</w:p>" : references)
    );
  }
}
