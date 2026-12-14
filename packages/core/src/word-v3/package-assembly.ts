import { sectionShell } from "./section-runs.js";
import { overlayWordDefinitions, wordDefinitionRecord } from "./definition-overlay.js";
import { DocumentError } from "../errors.js";
import { encode } from "../document/package.js";
import type { DocumentPackage } from "../runtime.js";
import type { Annotation } from "../contracts/annotations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { WordMetadata } from "../contracts/word.js";
import type { WordRevision } from "../contracts/word-revision.js";
import { nativeReview } from "./native-review.js";
import { wordNodeHtml, wordSourceHtml, wordNativeText, wordNativeOffset } from "./block-projection.js";
import type { WordChunkView, WordNodeView, WordSourceNode, WordSourceElement, WordStyles } from "./types.js";
/** Resolve forward paragraph fragments only at the explicit whole-document boundary. */
function joinWordViews(views: readonly WordChunkView[]): readonly WordChunkView[] {
  if (!views.some(view => {
    for (const node of view.nodes.values()) if (node.properties.continuationNext || node.properties.continuationOf) return true;
    return false;
  })) return views;
  const all = new Map(views.flatMap(view => [...view.nodes].map(([id, node]) => [id, { chunkId: view.chunkId, node }] as const))), heads = new Map<string, {
    nodeId: string;
    offset: number;
  }>(), composed = new Map<string, WordNodeView>();
  for (const view of views)
    for (const node of view.nodes.values())
      if (node.textRange && node.properties.continuationNext && !node.properties.continuationOf) {
        const parts: WordNodeView[] = [node], visited = new Set([node.nodeId]);
        let current = node;
        while (current.properties.continuationNext) {
          const ref = current.properties.continuationNext as unknown as {
            chunkId: string;
            nodeId: string;
          }, next = all.get(ref.nodeId);
          if (!next || next.chunkId !== ref.chunkId || visited.has(ref.nodeId))
            throw new DocumentError("InvalidDocument", "A Word paragraph continuation is missing or cyclic.");
          visited.add(ref.nodeId);
          parts.push(next.node);
          current = next.node;
        }
        let offset = 0;
        const runs = parts.flatMap(part => {
          heads.set(part.nodeId, { nodeId: node.nodeId, offset });
          const result = (part.runs ?? []).map(run => ({ ...run, from: run.from + offset, to: run.to + offset }));
          offset += part.text?.length ?? 0;
          return result;
        });
        composed.set(node.nodeId, { ...node, text: parts.map(p => p.text ?? "").join(""), runs });
      }
  const rewrite = (node: WordNodeView): WordNodeView => {
    const current = composed.get(node.nodeId) ?? node;
    return node.children.length ? { ...current, children: node.children.filter(child => !child.properties.continuationOf).map(rewrite) } : current;
  };
  return views.map(view => {
    const blocks = view.blocks.filter(node => !node.properties.continuationOf).map(rewrite), nodes = new Map<string, WordNodeView>(), add = (node: WordNodeView): void => {
      nodes.set(node.nodeId, node);
      for (const child of node.children)
        add(child);
    };
    for (const block of blocks)
      add(block);
    for (const node of view.nodes.values()) if (node.kind === "story") add(rewrite(node));
    const range = (value: {
      nodeId: string;
      from: number;
      to: number;
    }): typeof value => {
      const head = heads.get(value.nodeId);
      return head ? { nodeId: head.nodeId, from: value.from + head.offset, to: value.to + head.offset } : value;
    };
    return { ...view, blocks, nodes, annotations: view.annotations.map(annotation => ({ ...annotation, ...(annotation.range ? { range: range(annotation.range) } : {}), ...(annotation.ranges ? { ranges: annotation.ranges.map(range) } : {}) })) };
  });
}
/** Keep the public in-memory entry point for editing callers. Native codecs
 * provide one projection at a time and release the kernel before the next read. */
export function assembleWordPackage(documentId: string, styles: WordStyles, views: AsyncIterable<WordChunkView>, assets: ReadonlyMap<string, Uint8Array>): Promise<DocumentPackage>;
export function assembleWordPackage(documentId: string, styles: WordStyles, views: readonly WordChunkView[], assets: ReadonlyMap<string, Uint8Array>): DocumentPackage;
export function assembleWordPackage(documentId: string, styles: WordStyles, views: readonly WordChunkView[] | AsyncIterable<WordChunkView>, assets: ReadonlyMap<string, Uint8Array>): DocumentPackage | Promise<DocumentPackage> {
  if (Symbol.asyncIterator in views) return assembleStream(documentId, styles, views, assets);
  return finishWordPackage(documentId, styles, views, assets, new Map(), new Set());
}

async function assembleStream(documentId: string, styles: WordStyles, source: AsyncIterable<WordChunkView>, assets: ReadonlyMap<string, Uint8Array>): Promise<DocumentPackage> {
  const views: WordChunkView[] = [], rendered = new Map<WordNodeView, string>(), live = new Set<string>();
  for await (const view of source) {
    const nodes = new Map<string, WordNodeView>();
    const collect = (node: WordNodeView, direct = false): WordNodeView => {
      // The native serializer needs neither origins, clocks, mark profiles nor
      // the original embeds after projection. Keep only fields read at finish.
      const properties: Record<string, import("../kernel/types.js").KernelValue> = {};
      for (const key of ["sourceIdentity", "opaque", "continuationOf", "continuationNext", "grid", "lookMask", "rowBandSize", "columnBandSize"])
        if (node.properties[key] !== undefined) properties[key] = node.properties[key]!;
      let part: WordNodeView = { ...node, properties, children: node.children.map(child => collect(child)) };
      // Only direct blocks are rendered by resolve(). Nested paragraphs are
      // emitted recursively by wordNodeHtml and must retain their runs. Postpone links,
      // generated identities, comments, stories and cross-chunk continuations
      // until the complete set of live IDs and definition records is known.
      if (direct && node.runs && !node.children.length && !view.annotations.length && !properties.continuationOf && !properties.continuationNext &&
          !properties.opaque && node.attributes["data-word-link"] === undefined &&
          node.runs.every(run => !run.embed && !run.sourceHyperlinkNodeId && run.marks.hyperlink === undefined &&
            run.sourceMarks?.hyperlink === undefined && run.path.every(path => Object.keys(path.attributes).every(key => key === "data-node-id" || key === "class" || key === "style")))) {
        const allocated = new Set<string>();
        const html = wordNodeHtml(part, undefined, allocated);
        if (!allocated.size) {
          for (const run of node.runs)
            for (const path of run.path) if (path.attributes["data-node-id"]) live.add(path.attributes["data-node-id"]);
          part = { nodeId: node.nodeId, kind: node.kind, tagName: node.tagName, attributes: node.attributes, properties, children: [] };
          rendered.set(part, html);
        }
      }
      nodes.set(node.nodeId, part);
      return part;
    };
    const blocks = view.blocks.map(node => collect(node, true));
    for (const node of view.nodes.values()) if (node.kind === "story" && !nodes.has(node.nodeId)) collect(node);
    views.push({ chunkId: view.chunkId, blocks, nodes, records: view.records, annotations: view.annotations, headings: [], suggestions: [] });
  }
  return finishWordPackage(documentId, styles, views, assets, rendered, live);
}

function finishWordPackage(documentId: string, styles: WordStyles, views: readonly WordChunkView[], assets: ReadonlyMap<string, Uint8Array>, rendered: Map<WordNodeView, string>, live: Set<string>): DocumentPackage {
  styles = overlayWordDefinitions(styles, styles, views);
  views = joinWordViews(views);
  const logicalNodes = new Map(views.flatMap(view => [...view.nodes]));
  const chunks = new Map(views.map(view => [view.chunkId, view]));
  const nodeIds = (node: WordNodeView): void => {
    if (node.properties.sourceIdentity !== false)
      live.add(node.nodeId);
    for (const run of node.runs ?? []) {
      for (const p of run.path)
        if (p.attributes["data-node-id"])
          live.add(p.attributes["data-node-id"]);
      if (run.embed) {
        const source = (value: import("./types.js").WordSourceNode): void => {
          if (value.kind === "element") {
            if (value.attributes["data-node-id"])
              live.add(value.attributes["data-node-id"]);
            for (const child of value.children)
              source(child);
          }
        };
        source(run.embed.source);
      }
    }
    for (const child of node.children)
      nodeIds(child);
  };
  for (const view of views)
    for (const node of view.blocks)
      nodeIds(node);
  for (const view of views) for (const node of view.nodes.values()) if (node.kind === "story") nodeIds(node);
  const reservedIds = new Set(live);
  const reserveSource = (source: import("./types.js").WordSourceNode): void => { if (source.kind !== "element") return; if (source.attributes["data-node-id"]) reservedIds.add(source.attributes["data-node-id"]); for (const child of source.children) reserveSource(child); };
  const shell = sectionShell(styles.word, chunks);
  reserveSource(shell);
  for (const view of views) for (const node of view.nodes.values()) if (node.properties.opaque) reserveSource(node.properties.opaque as unknown as import("./types.js").WordSourceElement);
  const projectedOwners = new Set<string>();
  for (const node of logicalNodes.values()) for (const run of node.runs ?? [])
    if (run.sourceHyperlinkNodeId) projectedOwners.add(run.sourceHyperlinkNodeId);
  const originalLinks = [...styles.word.metadata.word?.hyperlinks ?? [], ...views.flatMap(view => view.records.filter(record => record.field === "hyperlinks").map(record => record.value as unknown as WordMetadata["hyperlinks"][number]))];
  const clearedMarkers = new Set(originalLinks.filter(original => projectedOwners.has(original.nodeId)).flatMap(original => [original.nodeId, ...original.endNodeId ? [original.endNodeId] : []]));
  const attributes = (value: Readonly<Record<string, string>>): Readonly<Record<string, string>> => {
    if (!clearedMarkers.has(value["data-node-id"] ?? "") || value["data-word-link"] === undefined) return value;
    const copy = { ...value }; delete copy["data-word-link"]; return copy;
  };
  const source = (value: WordSourceNode): WordSourceNode => value.kind !== "element" ? value : { ...value, attributes: attributes(value.attributes), children: value.children.map(source) };
  const serializeNode = (node: WordNodeView): WordNodeView => !clearedMarkers.size ? node : {
    ...node, attributes: attributes(node.attributes), children: node.children.map(serializeNode),
    ...(node.properties.opaque ? { properties: { ...node.properties, opaque: source(node.properties.opaque as unknown as WordSourceElement) as unknown as import("../kernel/types.js").KernelValue } } : {}),
    ...(node.runs ? { runs: node.runs.map(run => ({ ...run, path: run.path.map(value => source(value) as WordSourceElement), ...(run.embed ? { embed: { ...run.embed, source: source(run.embed.source) as WordSourceElement } } : {}) })) } : {}),
  };
  const revisionAliases = new Map<string,string>();
  const alias = (original:string,id:string):void=>{revisionAliases.set(id,original);};
  const compiledLinks: WordMetadata["hyperlinks"] = [];
  const link = (nodeId: string, target: string): void => { compiledLinks.push({ nodeId, target }); };
  const resolve = (ids: readonly string[], nodeId?: string): string => ids.map(id => {
    const view = chunks.get(id);
    if (!view)
      throw new DocumentError("InvalidDocument", "A native export requires each referenced Word chunk.");
    const render = (node: WordNodeView): string => rendered.get(node) ?? wordNodeHtml(serializeNode(node), resolve, reservedIds, link, alias);
    return nodeId && view.nodes.has(nodeId) ? render(view.nodes.get(nodeId)!) : view.blocks.map(render).join("");
  }).join("");
  // Copy mutable containers, retaining immutable style, numbering and native
  // records. Reviews replace fragment entries and comment replies by value.
  const shared = styles.word.metadata, metadata = { ...shared, sections: [...shared.sections] } as WordDocumentMetadata;
  if (shared.word) {
    const original = shared.word;
    metadata.word = { ...original } as WordMetadata;
    const target = metadata.word as unknown as Record<string, unknown[]>;
    for (const [key, value] of Object.entries(original))
      if (Array.isArray(value)) target[key] = [...value];
    if (original.nativeContent)
      metadata.word.nativeContent = { ...original.nativeContent, fragments: [...original.nativeContent.fragments] } as NonNullable<WordMetadata["nativeContent"]>;
  }
  const annotations: Annotation[] = [], styleDefinitions: string[] = [];
  if (metadata.word) {
    const word = metadata.word as unknown as Record<string, unknown[]>;
    const records = views.flatMap(view => view.records).sort((a, b) => a.index - b.index);
    const fields = new Map(metadata.word.fields.map(field => [field.nodeId, field])), removedFields = new Set<string>();
    for (const record of records) if (record.field === "fieldRemovals") {
      if (!Array.isArray(record.value) || record.value.some(id => typeof id !== "string")) throw new DocumentError("InvalidDocument", "Invalid field removal record.");
      for (const id of record.value) removedFields.add(id as string);
    }
    for (const record of records) {
      const value = record.value as Record<string, unknown>;
      if (record.field === "review" || record.field === "section-review" || record.field === "fieldRemovals")
        continue;
      if (wordDefinitionRecord(record)) continue;
      if (typeof value.nodeId === "string" && !live.has(value.nodeId))
        continue;
      if (record.field === "nativeFragments") {
        metadata.word.nativeContent?.fragments.push(value as unknown as NonNullable<typeof metadata.word.nativeContent>["fragments"][number]);
        continue;
      }
      const copy = { ...value };
      if (["bookmarks", "moves"].includes(record.field) && ["startNodeId", "endNodeId"].some(key => typeof value[key] === "string" && !live.has(value[key] as string)))
        continue;
      if (typeof value.paragraphNodeId === "string" && !live.has(value.paragraphNodeId))
        continue;
      if (record.field === "comments" && typeof value.referenceNodeId === "string" && !live.has(value.referenceNodeId))
        delete copy.referenceNodeId;
      if (record.field === "fields") {
        if (typeof value.endNodeId === "string" && !live.has(value.endNodeId))
          continue;
        if (Array.isArray(value.resultNodeIds))
          copy.resultNodeIds = value.resultNodeIds.filter(id => live.has(String(id)));
      }
      if (record.field === "tables" && Array.isArray(value.styleContexts))
        copy.styleContexts = value.styleContexts.filter(context => live.has((context as {
          nodeId: string;
        }).nodeId));
      if (record.field === "tables" && typeof value.nodeId === "string") {
        const node = views.find(v => v.nodes.has(value.nodeId as string))?.nodes.get(value.nodeId);
        if (node)
          for (const key of ["grid", "lookMask", "rowBandSize", "columnBandSize"])
            if (node.properties[key] !== undefined)
              copy[key] = node.properties[key];
      }
      if (record.field === "fields") fields.set(String(copy.nodeId), copy as unknown as WordMetadata["fields"][number]);
      else (word[record.field] ??= []).push(copy);
    }
    metadata.word.fields = [...fields.values()].filter(field => !removedFields.has(field.nodeId) && live.has(field.nodeId) && (!field.endNodeId || live.has(field.endNodeId)));
    // Tables created in the session need the same native grid record as imported ones.
    const tables = word.tables as {
      nodeId: string;
      grid: number[];
    }[];
    for (const view of views)
      for (const node of view.nodes.values())
        if (node.kind === "table" && !tables.some(t => t.nodeId === node.nodeId))
          tables.push({ nodeId: node.nodeId, grid: [...(node.properties.grid as number[] ?? [])], ...Object.fromEntries(["lookMask","rowBandSize","columnBandSize"].flatMap(key=>node.properties[key]===undefined?[]:[[key,node.properties[key]]])) });
    const native = metadata.word.nativeContent;
    if (native?.identities)
      native.identities = native.identities.filter(identity => live.has(identity.nodeId));
    if (native)
      native.fragments = native.fragments.filter(fragment => !fragment.nodeId || live.has(fragment.nodeId) || metadata.sections.some(s => s.rootNodeId === fragment.nodeId) || metadata.word!.stories.some(s => s.rootNodeId === fragment.nodeId));
    for (const record of records) {
      const value = record.value as Record<string, unknown>;
      if (record.field === "review")
        nativeReview(metadata.word, value.revision as WordRevision, value.decision as "accept" | "reject");
      if (record.field === "section-review") {
        const section = metadata.sections[value.sectionIndex as number];
        if (section)
          metadata.sections[value.sectionIndex as number] = { ...value.before as typeof section, sectionId: section.sectionId, rootNodeId: section.rootNodeId };
      }
    }
  }
  const annotationGroups = new Map<string, import("./types.js").WordAnnotationView[]>();
  for (const view of views)
    for (const annotation of view.annotations) {
      const parts = annotationGroups.get(annotation.annotationId) ?? [];
      parts.push(annotation);
      annotationGroups.set(annotation.annotationId, parts);
    }
  for (const parts of annotationGroups.values()) {
    if (parts[0]!.replyTo) continue;
    const annotation = parts[0]!, original = annotation.original, alive = parts.filter(part => part.status !== "needs_reanchor"), ranges = alive.flatMap(part => part.range ? [part.range] : part.ranges ?? []), nativeRange = (range: {
      nodeId: string;
      from: number;
      to: number;
    }): {
      nodeId: string;
      from: number;
      to: number;
      quote: string;
    } => {
      const node = logicalNodes.get(range.nodeId)!, from = wordNativeOffset(node, range.from), to = wordNativeOffset(node, range.to);
      return { nodeId: range.nodeId, from, to, quote: wordNativeText(node).slice(from, to) };
    };
    const anchor = annotation.region ?? (ranges.length === 1 ? { kind: "text" as const, ...nativeRange(ranges[0]!) } : ranges.length ? { kind: "text-set" as const, ranges: ranges.map(nativeRange) } : annotation.anchor.kind==="node-item" && (original?.anchor.kind!=="node-set"||!original.anchor.nodeIds.includes(annotation.anchor.nodeId)) && live.has(annotation.anchor.nodeId) ? {kind:"node" as const,nodeId:annotation.anchor.nodeId} : original?.anchor ?? { kind: "node" as const, nodeId: annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : styles.word.chunks[0]!.ownerNodeId });
    const replies = [...original?.replies ?? [], ...[...annotationGroups.values()].map(parts => parts[0]!).filter(reply => reply.replyTo === annotation.annotationId).map(reply => ({ replyId: reply.annotationId, instruction: reply.body, ...(reply.status === "needs_reanchor" ? {} : { status: reply.status }) }))];
    annotations.push({ ...(original ?? { documentId, baseRevision: 0 }), annotationId: annotation.annotationId, documentId, baseRevision: 0, status: alive[0]?.status ?? "needs_reanchor", anchor, ...(replies.length ? { replies } : {}), ...(original && "bodyNodeId" in original ? {} : { instruction: annotation.body || "Comment" }) } as Annotation);
  }
  if (metadata.word?.comments) {
    const ids = new Set(annotations.map(a => a.annotationId));
    metadata.word.comments = metadata.word.comments.filter(c => ids.has(c.annotationId));
    for (const annotation of annotations) if (annotation.replies?.length) {
      const existing = metadata.word.comments.find(comment => comment.annotationId === annotation.annotationId), prior = new Set(existing?.replies.map(reply => reply.replyId));
      const replies = [...existing?.replies ?? [], ...annotation.replies.filter(reply => !prior.has(reply.replyId)).map(reply => ({ replyId: reply.replyId }))];
      if (existing) metadata.word.comments[metadata.word.comments.indexOf(existing)] = { ...existing, replies };
      else metadata.word.comments.push({ annotationId: annotation.annotationId, replies });
    }
  }
  const required = new Set<string>();
  const reference = (value: unknown): void => {
    if (typeof value === "string") {
      if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value))
        throw new DocumentError("InvalidDocument", "Native Word strings must be well-formed XML text.");
      if (Object.prototype.hasOwnProperty.call(styles.word.assets, value))
        required.add(value);
    }
    else if (value && typeof value === "object") {
      for (const child of Object.values(value))
        reference(child);
    }
  };
  const sourceReferences = (source: import("./types.js").WordSourceNode): void => {
    if (source.kind !== "element")
      return;
    reference(source.attributes);
    for (const child of source.children)
      sourceReferences(child);
  };
  reference(metadata);
  reference(annotations);
  sourceReferences(shell);
  for (const node of logicalNodes.values()) {
    reference(node.attributes);
    if (node.properties.opaque)
      sourceReferences(node.properties.opaque as unknown as import("./types.js").WordSourceElement);
    for (const run of node.runs ?? []) {
      for (const path of run.path)
        reference(path.attributes);
      if (run.embed)
        sourceReferences(run.embed.source);
    }
  }
  const files = new Map<string, Uint8Array>([...assets].filter(([path]) => required.has(path))), styleParts = styles.themeCss.split(/\/\*doffi-style:\d+\*\/\n/).slice(1);
  const paths = styles.word.stylePaths.length ? styles.word.stylePaths : ["styles.css"];
  for (const [path, index] of paths.map((path, index) => [path, index] as const))
    files.set(path, encode((styleParts[index] ?? (index === 0 ? styles.themeCss : "")) + (index === paths.length - 1 ? "\n" + styleDefinitions.join("\n") : "")));
  const html = "<!doctype html>" + wordSourceHtml(shell, resolve, undefined, reservedIds);
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(html))
    throw new DocumentError("InvalidDocument", "Native Word text cannot contain incomplete UTF-16 or control separators.");
  if(metadata.word && revisionAliases.size){const revisions=new Map(metadata.word.revisions.map(revision=>[revision.nodeId,revision]));for(const[id,original]of revisionAliases){const revision=revisions.get(original);if(revision)metadata.word.revisions.push({...revision,nodeId:id,revisionId:id,groupId:revision.groupId??revision.revisionId??original});}}
  if (metadata.word) {
    // Rebuild projected external links from effective run marks. This also
    // removes/changes imported links without retaining nested stale ranges.
    // Opaque native links and internal bookmarks retain their source records.
    const changedOwners = new Set<string>();
    for (const node of logicalNodes.values()) for (const run of node.runs ?? []) {
      if (Object.prototype.hasOwnProperty.call(run.marks, "hyperlink"))
        for (const path of run.path) if (path.attributes["data-node-id"]) changedOwners.add(path.attributes["data-node-id"]);
    }
    metadata.word.hyperlinks = [...metadata.word.hyperlinks.filter(original => !projectedOwners.has(original.nodeId) && !changedOwners.has(original.nodeId)), ...compiledLinks];
  }
  files.set("content.html", encode(html));
  files.set("metadata.json", encode(JSON.stringify(metadata)));
  files.set("annotations.json", encode(JSON.stringify(annotations)));
  files.set("manifest.json", encode(JSON.stringify({ format: "doffi", formatVersion: 1, documentId, revision: 0, kind: "document", entrypoint: "content.html", styles: paths, metadata: "metadata.json", annotations: "annotations.json", assets: Object.values(styles.word.assets).filter(asset => required.has(asset.path)).map(({ path, mimeType, sha256 }) => ({ path, mimeType, sha256 })) })));
  return files;
}
