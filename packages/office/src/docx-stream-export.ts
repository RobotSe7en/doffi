import {
  applyWordRecords,
  assembleWordAnnotations,
  byteSize,
  copyWordMetadata,
  createDocumentKernel,
  DocumentError,
  joinWordViews,
  nativeReview,
  normalizeJsonSizes,
  overlayWordDefinitions,
  parseContract,
  projectWordChunk,
  resolveReference,
  readIndexedChunk,
  readLimits,
  sectionShell,
  validateAnnotations,
  validateAssetFormat,
  validateManifest,
  validateWord,
  validateWordNodeChunkIndex,
  walkWordNode,
  wordChunkAssetReferences,
  wordChunkNodeBucket,
  wordDefinitionRecord,
  wordNativeOffset,
  wordNativeText,
  wordNodeChunk,
  WordMetadataSchema,
  WordNativeContentSchema,
} from "@doffi/core";
import type {
  ChunkManifest,
  ContentDocumentSnapshot,
  DocumentReadLimits,
  WordAnnotationView,
  WordCasReference,
  WordChunkNodeBucket,
  WordChunkView,
  WordLocalRecords,
  WordMetadata,
  WordNodeView,
  WordPackageStore,
  WordProjectionOptions,
  WordRecord,
  WordSourceNode,
  WordStreamValidation,
  WordStyles,
} from "@doffi/core";
import { blockTags, Exporter, WordFlow, type DocxExportResult } from "./docx-export.js";
import type { DocxChunkExportOptions } from "./docx-chunk-codec.js";
import { ImportControl } from "./import-control.js";
import { openOpcZipWriter } from "./document-zip.js";
import { ExportAnnotations, type ChunkAnnotationEvents } from "./export/annotations.js";
import { ExportCss } from "./export/css.js";
import { element, type SourceElement, type SourceNode } from "./export/source.js";
import { declaration, empty, measureXmlChunk, namespaces } from "./export/xml.js";
import { encodeUtf8 } from "./ooxml/codecs.js";
import { MC, W, validatingXmlStream } from "./ooxml/xml.js";
import { restoreDocxNative } from "./docx-native-export.js";
import { drawingIdentityKind } from "./docx-native-identities.js";
import { wordIdentityFamily } from "./docx-native-word-identities.js";
import {
  buildChunkSource,
  buildShell,
  checkStrings,
  invalid,
  limit,
  probeChunk,
  SourceBudget,
  validationIndex,
  type Probe,
} from "./docx-stream-source.js";
import {
  RestartWordExport,
  NativeProperties,
  eligibleProperty,
  type Fragment,
} from "./docx-stream-properties.js";

type IdLookup = Pick<ReadonlySet<string>, "has">;
type Range = { nodeId: string; from: number; to: number };
type Segment = {
  chunkId: string;
  startBlock: number;
  endBlock: number;
  hasSignificant: boolean;
  section: SourceElement;
  start?: number;
  events?: ChunkAnnotationEvents;
};
type Summary = {
  chunkId: string;
  blocks: { nodeId: string }[];
  significant: boolean[];
  active: boolean;
  probe: Probe;
  aliases: Map<string, string>;
};
const mainPath = "word/document.xml";
const voidTags = new Set([
  "area",
  "base",
  "br",
  "col",
  "embed",
  "hr",
  "img",
  "input",
  "link",
  "meta",
  "param",
  "source",
  "track",
  "wbr",
]);
const localFields = [
  "tabs",
  "tables",
  "conditionalFormats",
  "controls",
  "equations",
  "noteReferences",
] as const;
const localNames = new Set<string>(localFields);
const byIndex = (a: WordRecord, b: WordRecord) => a.index - b.index;
const recordValue = (r: WordRecord) => r.value as Record<string, unknown>;
const targetId = (r: WordRecord) => {
  const value = recordValue(r);
  return String((r.field === "tabs" ? value.paragraphNodeId : (value.nodeId ?? value.paragraphNodeId)) ?? "");
};
function byDefinitionVersion(a: WordRecord, b: WordRecord): number {
  const left = a.versionActor ?? "",
    right = b.versionActor ?? "";
  return (
    (a.versionClock ?? 0) - (b.versionClock ?? 0) || (left < right ? -1 : left > right ? 1 : byIndex(a, b))
  );
}
function stylesheets(styles: WordStyles) {
  const parts = styles.themeCss.split(/\/\*doffi-style:\d+\*\/\n/).slice(1);
  const paths = styles.word.stylePaths.length ? styles.word.stylePaths : ["styles.css"];
  return paths.map((path, i) => ({
    path,
    css: (parts[i] ?? (i ? "" : styles.themeCss)) + (i === paths.length - 1 ? "\n" : ""),
  }));
}

function reserveSource(source: WordSourceNode, ids: Set<string>): void {
  if (source.kind !== "element") return;
  const id = source.attributes["data-node-id"];
  if (id) ids.add(id);
  for (const child of source.children) reserveSource(child, ids);
}
function reserveNode(n: WordNodeView, ids: Set<string>, opaque?: Set<string>): void {
  if (n.properties.sourceIdentity !== false && !n.properties.continuationOf) ids.add(n.nodeId);
  if (opaque && n.properties.opaque) {
    const source = n.properties.opaque as unknown as WordSourceNode;
    if (source.kind === "element") for (const child of source.children) reserveSource(child, opaque);
  }
  for (const run of n.runs ?? []) {
    for (const p of run.path) if (p.attributes["data-node-id"]) ids.add(p.attributes["data-node-id"]);
    if (run.embed) reserveSource(run.embed.source, ids);
  }
  for (const child of n.children) reserveNode(child, ids, opaque);
}
function lookup(buckets: Record<string, WordChunkNodeBucket>) {
  if (!validateWordNodeChunkIndex(buckets, new Set(Object.keys(buckets))))
    invalid("Duplicate Word node across chunks.");
  const index = { nodeChunkIndex: buckets };
  return { has: (id: string) => !!wordNodeChunk(index, id), owner: (id: string) => wordNodeChunk(index, id) };
}
function references(value: unknown, add: (id: string) => void): void {
  if (!value || typeof value !== "object") return;
  for (const [key, item] of Object.entries(value)) {
    if (
      typeof item === "string" &&
      /^(?:nodeId|(?:start|end|reference|root|field|body)NodeId|surfaceId)$/.test(key)
    )
      add(item);
    else if (Array.isArray(item) && /NodeIds$|^nodeIds$/.test(key)) for (const id of item) add(id);
    else if (item && typeof item === "object") references(item, add);
  }
}
function sourceTargets(a: WordAnnotationView, add: (id: string) => void) {
  if (a.range) add(a.range.nodeId);
  for (const r of a.ranges ?? []) add(r.nodeId);
  if (a.anchor.kind === "node-item") add(a.anchor.nodeId);
  if (a.original) references(a.original.anchor, add);
  if (a.region) references(a.region, add);
}
function reachable(nodes: readonly WordNodeView[]): Map<string, WordNodeView> {
  const result = new Map<string, WordNodeView>();
  const add = (node: WordNodeView) => {
    result.set(node.nodeId, node);
    node.children.forEach(add);
  };
  nodes.forEach(add);
  return result;
}
function localRecords(
  records: readonly WordRecord[],
  nodes: ReadonlyMap<string, WordNodeView>,
  live: IdLookup,
): WordLocalRecords {
  const local: WordLocalRecords = { tables: [], tabs: [] };
  const tables = new Set<string>();
  const tabRecords: WordRecord[] = [];
  for (const r of records) {
    if (!localNames.has(r.field)) continue;
    const id = targetId(r);
    if (id && !live.has(id)) continue;
    const raw = recordValue(r);
    if (r.field === "tabs") {
      tabRecords.push(r);
    } else if (r.field === "tables") {
      if (tables.has(id)) invalid("Duplicate table record.");
      tables.add(id);
      const table = { ...raw },
        node = nodes.get(id);
      if (Array.isArray(table.styleContexts))
        table.styleContexts = table.styleContexts.filter((item) => live.has(item.nodeId));
      if (node)
        for (const key of ["grid", "lookMask", "rowBandSize", "columnBandSize"])
          if (node.properties[key] !== undefined) table[key] = node.properties[key];
      local.tables.push(table as WordMetadata["tables"][number]);
    } else {
      const lists = local as unknown as Record<string, unknown[]>;
      (lists[r.field] ??= []).push(raw);
    }
  }
  if (tabRecords.length) {
    const tabs = new Map<string, WordMetadata["tabs"][number]>();
    for (const r of tabRecords.sort(byDefinitionVersion))
      tabs.set(targetId(r), r.value as unknown as WordMetadata["tabs"][number]);
    local.tabs = [...tabs.values()];
  }
  for (const n of nodes.values())
    if (n.kind === "table" && !tables.has(n.nodeId)) {
      local.tables.push({
        nodeId: n.nodeId,
        grid: (n.properties.grid ?? []) as number[],
        ...Object.fromEntries(
          ["lookMask", "rowBandSize", "columnBandSize"].flatMap((key) =>
            n.properties[key] === undefined ? [] : [[key, n.properties[key]]],
          ),
        ),
      });
    }
  return local;
}

/** A continuation is an explicit, bidirectional chain, not a general graph. */
class Continuations {
  private readonly parts = new Map<
    string,
    {
      chunkId: string;
      nodeId: string;
      length: number;
      before?: { chunkId: string; nodeId: string };
      after?: { chunkId: string; nodeId: string };
    }
  >();
  readonly tails = new Map<string, Set<string>>();
  readonly moved = new Map<string, string>();
  readonly heads = new Map<string, { nodeId: string; offset: number }>();
  collect(view: WordChunkView): void {
    for (const node of view.nodes.values())
      if (node.properties.continuationNext || node.properties.continuationOf) {
        if (this.parts.has(node.nodeId) || !node.textRange) invalid("Invalid Word continuation.");
        if (node.properties.continuationOf) {
          const ids = new Set<string>();
          reserveNode(node, ids);
          for (const id of ids) this.moved.set(id, view.chunkId);
        }
        type Ref = { chunkId: string; nodeId: string };
        this.parts.set(node.nodeId, {
          chunkId: view.chunkId,
          nodeId: node.nodeId,
          length: node.text?.length ?? 0,
          ...(node.properties.continuationOf && { before: node.properties.continuationOf as unknown as Ref }),
          ...(node.properties.continuationNext && {
            after: node.properties.continuationNext as unknown as Ref,
          }),
        });
      }
  }
  finish(): void {
    for (const part of this.parts.values())
      if (!part.before) {
        let current = part,
          offset = 0;
        const ids = this.tails.get(part.chunkId) ?? new Set<string>();
        this.tails.set(part.chunkId, ids);
        while (true) {
          const { nodeId, chunkId, after } = current;
          if (this.heads.has(nodeId)) invalid("Cyclic Word continuation.");
          this.heads.set(nodeId, { nodeId: part.nodeId, offset });
          offset += current.length;
          if (chunkId !== part.chunkId) ids.add(chunkId);
          if (!after) break;
          const next = this.parts.get(after.nodeId);
          const back = next?.before;
          if (!next || after.chunkId !== next.chunkId || back?.chunkId !== chunkId || back.nodeId !== nodeId)
            invalid("A Word paragraph continuation is missing or cyclic.");
          current = next;
        }
      }
    if (this.heads.size !== this.parts.size) invalid("Missing Word continuation head.");
    this.parts.clear();
  }
}

function projection(
  baseReservedIds: IdLookup,
  clearedMarkers: ReadonlySet<string>,
  allocated = new Set<string>(),
) {
  const aliases = new Map<string, string>(),
    links: WordMetadata["hyperlinks"] = [];
  const options: WordProjectionOptions = {
    baseReservedIds,
    allocated,
    clearedMarkers,
    aliases: (original, id) => aliases.set(id, original),
    links: (nodeId, target) => links.push({ nodeId, target }),
  };
  return { options, aliases, links };
}

function reviewedFragments(
  word: WordMetadata,
  fragments: Fragment[],
  reviews: readonly WordRecord[],
): Fragment[] {
  if (!reviews.length) return fragments;
  const current = { ...word, nativeContent: { ...word.nativeContent!, fragments } };
  for (const r of reviews)
    nativeReview(
      current,
      recordValue(r).revision as WordMetadata["revisions"][number],
      recordValue(r).decision as "reject" | "accept",
    );
  return current.nativeContent.fragments;
}

async function plan(
  store: WordPackageStore,
  manifest: ChunkManifest,
  base: WordStyles,
  limits: DocumentReadLimits,
  control: ImportControl,
) {
  const descriptors = base.word.chunks,
    assets = { ...base.word.assets };
  const global: WordRecord[] = [],
    definitions: Pick<WordChunkView, "chunkId" | "records">[] = [];
  const groups = new Map<string, WordAnnotationView[]>(),
    ranges = new Map<Range, Range & { quote: string }>();
  const summaries = new Map<string, Summary>(),
    auxiliary = new Map<string, WordChunkView>();
  const buckets: Record<string, WordChunkNodeBucket> = Object.create(null),
    opaque = new Set<string>();
  const projected = new Set<string>(),
    changed = new Set<string>(),
    targets = new Set<string>(),
    textTargets = new Set<string>();
  const continuations = new Continuations(),
    intervals = new Set<number>(),
    markers = new Set<string>();
  const nativeOrder: [number, string][] = [],
    nativeIds = new Set<string>(),
    tableOwners = new Set<string>();
  const auxRecords: WordRecord[] = [],
    shared = base.word.metadata.word;
  if (!shared) throw new RestartWordExport();
  const hasNative = !!shared.nativeContent;
  const baseSheets = stylesheets(base);
  const css = new ExportCss(
    baseSheets.map((x) => x.css),
    limits,
    new Set(shared.revisions.map((x) => x.nodeId)),
  );
  const shells = buildShell(base.word.shell, { allocated: new Set() }, () => {});
  const main =
    shells.byId.get(shared.stories.find((x) => x.kind === "main")?.rootNodeId ?? "") ??
    invalid("Missing main story.");
  let slow = !!base.word.sectionStarts,
    completed = 0,
    offset = 0;
  const noteTarget = (id: string) => targets.add(id);
  const noteText = (id: string) => {
    targets.add(id);
    textTargets.add(id);
  };
  for (const f of shared.nativeContent?.fragments ?? []) if (f.nodeId) noteTarget(f.nodeId);
  for (const list of [
    shared.revisions,
    shared.bookmarks,
    shared.moves,
    shared.drawings,
    shared.fields,
    shared.hyperlinks,
    shared.comments,
  ])
    references(list, noteTarget);
  for (const item of [...shared.bookmarks, ...(shared.moves ?? [])]) {
    markers.add(item.startNodeId);
    markers.add(item.endNodeId);
  }
  async function read(chunkId: string) {
    const snapshot = await readIndexedChunk(store, manifest, chunkId);
    const kernel = createDocumentKernel({ actorId: "word-native-export", allowDirectCommit: true });
    kernel.loadDecodedChunk(snapshot);
    return projectWordChunk(kernel.projectChunkBorrowed(chunkId), base);
  }
  const mainNativeAssets = new Set<string>(),
    uncertainNative = new Set<string>();
  const auxiliaryOwners = new Map<string, string>();
  const provisional = new Set<string>(),
    prefixes = new Set<string>(),
    images = new Set<string>();
  type Attributes = Readonly<Record<string, string>>;
  function noteElement(tag: string, attrs: Attributes): void {
    if (tag === "img" && attrs.src) images.add(resolveReference(attrs.src, "content.html"));
    if (hasNative) {
      if (attrs["data-word-link"] === "start") prefixes.add("r");
      if (attrs["data-word-drawing"] || tag === "img") {
        prefixes.add("wp");
        prefixes.add("a");
        if (tag === "img") {
          prefixes.add("pic");
          prefixes.add("r");
        }
      }
    }
    const id = attrs["data-node-id"];
    if (
      id &&
      (attrs["data-word-field-end"] ||
        attrs["data-word-link"] ||
        attrs["data-word-move-range"] ||
        attrs["data-word-bookmark"] ||
        attrs["data-word-drawing"])
    )
      noteText(id);
  }
  function canSkipElement(attrs: Attributes): boolean {
    const id = attrs["data-node-id"];
    return (
      !(id && (targets.has(id) || markers.has(id))) &&
      attrs["data-word-revision"] === undefined &&
      attrs["data-word-field-end"] === undefined &&
      attrs["data-word-link"] === undefined &&
      attrs["data-word-move-range"] === undefined &&
      attrs["data-word-bookmark"] === undefined &&
      attrs["data-word-drawing"] === undefined &&
      attrs["data-word-native-boundary"] === undefined
    );
  }
  // Mirror walkWordNode/walkWordSource without constructing a source tree.
  // A negative length requests the full probe. Continuations only collect
  // dependencies here, since their offsets are computed with the joined head.
  function scanNode(node: WordNodeView | WordSourceNode, fast: boolean): number {
    if ("properties" in node) {
      if (node.properties.opaque)
        return fast ? -1 : scanNode(node.properties.opaque as unknown as WordSourceNode, false);
    } else {
      if (node.kind === "text") return node.text.length;
      if (node.kind === "chunks") return -1;
      if (fast && node.attributes.class?.includes("sdk-field-line")) return -1;
    }
    const { tagName, attributes } = node;
    if (fast && !canSkipElement(attributes)) return -1;
    if (!fast || tagName === "img") noteElement(tagName, attributes);
    let length = tagName === "br" || tagName === "img" ? 1 : 0;
    if ("runs" in node && node.runs) {
      for (const run of node.runs) {
        for (const path of run.path) {
          if (fast) {
            if (path.tagName === "br" || path.tagName === "img" || !canSkipElement(path.attributes))
              return -1;
          } else noteElement(path.tagName, path.attributes);
        }
        const { embed } = run;
        if (embed?.kind === "paragraph-mark") {
          if (fast && embed.source.children.length) return -1;
        } else if (
          hasNative &&
          typeof (run.marks.hyperlink !== undefined ? run.marks.hyperlink : run.sourceMarks?.hyperlink) ===
            "string"
        )
          prefixes.add("r");
        const size = embed ? scanNode(embed.source, fast) : run.text.length;
        if (fast && size < 0) return -1;
        length += size;
      }
    } else if (!voidTags.has(tagName)) {
      for (const child of node.children) {
        const size = scanNode(child, fast);
        if (fast && size < 0) return -1;
        length += size;
      }
    }
    return length;
  }
  type BlockProbe = Pick<Summary, "probe" | "significant" | "aliases">;
  function tryFastProbe(blocks: readonly WordNodeView[], parent: SourceElement): BlockProbe | undefined {
    let end = offset;
    for (const block of blocks) {
      if (!blockTags.has(block.tagName)) return;
      const length = scanNode(block, true);
      if (length < 0) return;
      end += length;
    }
    const nodes = end > offset ? [{ text: "", from: offset, to: end, parent }] : [];
    return {
      probe: { nodes, sites: [], emitted: new WeakSet<SourceNode>(nodes), start: offset, end },
      significant: blocks.map(() => true),
      aliases: new Map(),
    };
  }
  function fullProbe(
    blocks: readonly WordNodeView[],
    parent: SourceElement,
    ids: Set<string>,
    active: boolean,
  ): BlockProbe {
    const p = projection({ has: (id) => ids.has(id) || opaque.has(id) }, new Set(), provisional);
    const source = buildChunkSource(blocks, parent, offset, p.options);
    const links = hasNative && p.links.length ? new Set(p.links.map((link) => link.nodeId)) : undefined;
    for (const item of source.elements) {
      if (links?.has(item.attrs["data-node-id"]!)) prefixes.add("r");
      noteElement(item.tag, item.attrs);
    }
    const significant = source.nodes.map((n) => {
      if (
        !element(n) ||
        (!blockTags.has(n.tag) &&
          !markers.has(n.attrs["data-node-id"]!) &&
          !n.attrs["data-word-native-boundary"])
      )
        throw new RestartWordExport();
      return true;
    });
    for (const [id, original] of p.aliases) {
      noteTarget(id);
      noteTarget(original);
      slow = true;
    }
    for (const [id, n] of source.byId) if (markers.has(id) && n.from !== n.to) slow = true;
    const probe = probeChunk(source, targets, textTargets, css, (id) => markers.has(id), active);
    return { probe, significant, aliases: p.aliases };
  }
  for (const desc of descriptors) {
    const { chunkId } = desc,
      view = await read(chunkId),
      body = desc.sectionIndex !== undefined;
    const ids = new Set<string>(),
      stories = body ? [...view.nodes.values()].filter((n) => n.kind === "story") : view.blocks;
    const auxNodes = reachable(stories);
    if (stories.length)
      auxiliary.set(chunkId, {
        ...view,
        blocks: stories,
        nodes: auxNodes,
        records: [],
        annotations: [],
        headings: [],
        suggestions: [],
      });
    for (const ref of wordChunkAssetReferences(view)) assets[ref.path] = ref;
    const defs = view.records.filter((r) => r.field !== "tabs" && wordDefinitionRecord(r));
    definitions.push({ chunkId, records: defs });
    if (
      defs.some((r) =>
        [
          "styleDefinitions",
          "documentOptions",
          "numberingDefinitions",
          "sectionStarts",
          "storyRemovals",
        ].includes(r.field),
      )
    )
      slow = true;
    continuations.collect(view);
    if (body) for (const n of view.blocks) reserveNode(n, ids, opaque);
    const auxIds = new Set<string>();
    for (const story of stories) reserveNode(story, auxIds, opaque);
    for (const id of auxIds) auxiliaryOwners.set(id, chunkId);
    for (const node of view.nodes.values())
      for (const run of node.runs ?? []) {
        if (run.sourceHyperlinkNodeId) projected.add(run.sourceHyperlinkNodeId);
        if (Object.hasOwn(run.marks, "hyperlink"))
          for (const path of run.path) {
            const id = path.attributes["data-node-id"];
            if (id) changed.add(id);
          }
      }
    let active = !!view.annotations.length;
    for (const r of view.records) {
      const value = recordValue(r),
        id = targetId(r);
      if (r.field === "tabs") {
        if (
          (r.versionClock !== undefined && (!Number.isSafeInteger(r.versionClock) || r.versionClock < 0)) ||
          (r.versionActor !== undefined && typeof r.versionActor !== "string")
        )
          invalid("Invalid Word definition version.");
        if (!body || auxIds.has(id)) auxRecords.push(r);
        continue;
      }
      if (wordDefinitionRecord(r)) continue;
      if (localNames.has(r.field) || r.field === "nativeFragments") {
        if (!body || auxIds.has(id) || (r.field === "nativeFragments" && (!id || !ids.has(id))))
          auxRecords.push(r);
        if (r.field === "tables" && ids.has(id)) {
          if (tableOwners.has(id)) invalid("Repeated table identity.");
          tableOwners.add(id);
        }
        if (r.field === "nativeFragments") nativeOrder.push([r.index, String(value.nativeId)]);
        if (r.field === "nativeFragments" && ids.has(id)) {
          const f = r.value as unknown as Fragment;
          if (nativeIds.has(f.nativeId)) invalid("Repeated native identity.");
          nativeIds.add(f.nativeId);
          // Reviews can retire residuals. Remember only suspect chunk IDs
          // until all review decisions are known.
          if (!eligibleProperty(f, shared.nativeContent?.mainPart)) uncertainNative.add(chunkId);
          else mainNativeAssets.add(f.assetPath);
        }
        continue;
      }
      global.push(r);
      references(value, noteTarget);
      if (r.field === "revisions") css.addRevisionId(id);
      if (r.field === "comments" && value.referenceNodeId) {
        active = true;
        noteText(String(value.referenceNodeId));
      }
      if (r.field === "review" && (value.revision as { kind: string }).kind !== "format") slow = true;
      if (r.field === "bookmarks" || r.field === "moves") {
        markers.add(String(value.startNodeId));
        markers.add(String(value.endNodeId));
      }
    }
    for (const a of view.annotations) {
      const group = groups.get(a.annotationId) ?? [];
      group.push(a);
      groups.set(a.annotationId, group);
      sourceTargets(a, noteText);
      for (const r of a.range ? [a.range] : (a.ranges ?? [])) {
        const node = view.nodes.get(r.nodeId);
        if (!node) invalid("Missing Word annotation node.");
        const from = wordNativeOffset(node, r.from),
          to = wordNativeOffset(node, r.to);
        ranges.set(r, { nodeId: r.nodeId, from, to, quote: wordNativeText(node).slice(from, to) });
      }
    }
    if (body) {
      const blocks = view.blocks.filter((n) => {
        if (!n.properties.continuationOf) return true;
        scanNode(n, false);
        return false;
      });
      const parent = shells.byId.get(base.word.metadata.sections[desc.sectionIndex!]!.rootNodeId) ?? main;
      const fast = !active && tryFastProbe(blocks, parent);
      const { probe, significant, aliases } = fast || fullProbe(blocks, parent, ids, active);
      summaries.set(chunkId, {
        chunkId,
        blocks: blocks.map((n) => ({ nodeId: n.nodeId })),
        significant,
        active,
        probe,
        aliases,
      });
      buckets[chunkId] = wordChunkNodeBucket(ids);
      offset = probe.end;
    }
    await control.checkpoint({ phase: "metadata", completed: ++completed, total: descriptors.length });
  }
  continuations.finish();
  async function joined(id: string): Promise<WordChunkView> {
    const view = await read(id);
    const tails = continuations.tails.get(id);
    if (!tails) return { ...view, blocks: view.blocks.filter((n) => !n.properties.continuationOf) };
    const views = [view];
    for (const tail of tails) {
      const next = await read(tail);
      // A tail without siblings has no separate emission unit. Check its
      // records before flattening the views loses the originating chunk.
      for (const r of next.records)
        if (localNames.has(r.field) && live.owner(targetId(r)) === id)
          invalid("A Word record targets another chunk.");
      // A tail chunk can also start an unrelated chain. Only follow the
      // paragraphs belonging to this head and their scoped records here.
      const nodes = new Map(
        [...next.nodes].filter(([nodeId]) => {
          const head = continuations.heads.get(nodeId);
          return head && view.nodes.has(head.nodeId);
        }),
      );
      views.push({ ...next, nodes, blocks: [] });
    }
    const [head] = joinWordViews(views);
    return { ...head!, records: views.flatMap((v) => v.records) };
  }
  const styles = overlayWordDefinitions(base, base, definitions);
  if (styles.word.assets !== base.word.assets) Object.assign(assets, styles.word.assets);
  const shell = sectionShell(styles.word, summaries);
  const shellIds = new Set<string>(),
    auxLive = new Set<string>(),
    auxBlocks: WordNodeView[] = [];
  reserveSource(shell, shellIds);
  const resolve = (ids: readonly string[], id?: string) =>
    ids.flatMap((chunkId) => {
      const view = auxiliary.get(chunkId) ?? invalid("Missing auxiliary story.");
      return id && view.nodes.has(id) ? [view.nodes.get(id)!] : view.blocks;
    });
  function collect(n: WordSourceNode): void {
    if (n.kind === "element") n.children.forEach(collect);
    if (
      n.kind === "chunks" &&
      (!summaries.has(n.chunkIds[0]!) || (n.nodeId && auxiliary.get(n.chunkIds[0]!)?.nodes.has(n.nodeId)))
    )
      for (const block of resolve(n.chunkIds, n.nodeId)) {
        reserveNode(block, auxLive, opaque);
        auxBlocks.push(block);
      }
  }
  collect(shell);
  const live = lookup({
    ...buckets,
    $shell: wordChunkNodeBucket(shellIds),
    $aux: wordChunkNodeBucket(auxLive),
  });
  const reserved = { has: (id: string) => live.has(id) || opaque.has(id) };
  const metadata = copyWordMetadata(styles),
    word = metadata.word!;
  const allowed = new Set([
    "fields",
    "bookmarks",
    "hyperlinks",
    "drawings",
    "notes",
    "comments",
    "moves",
    "revisions",
    "fieldRemovals",
    "review",
    "section-review",
  ]);
  for (const record of global) if (!allowed.has(record.field)) invalid("Unknown Word record.");
  const bodyIds = new Set<string>();
  for (const desc of descriptors) if (desc.sectionIndex !== undefined) bodyIds.add(desc.chunkId);
  const originals = [
    ...word.hyperlinks,
    ...global
      .filter((r) => r.field === "hyperlinks")
      .map((r) => r.value as unknown as WordMetadata["hyperlinks"][number]),
  ];
  const cleared = new Set(
    originals
      .filter((x) => projected.has(x.nodeId))
      .flatMap((x) => [x.nodeId, ...(x.endNodeId ? [x.endNodeId] : [])]),
  );
  const reviews = global.filter((r) => r.field === "review").sort(byIndex);
  for (const r of auxRecords) if (r.field === "nativeFragments") global.push(r);
  applyWordRecords(metadata, global.sort(byIndex), new Map(), live);
  const activeMarkers = new Set<string>();
  for (const item of [...word.bookmarks, ...(word.moves ?? [])]) {
    activeMarkers.add(item.startNodeId);
    activeMarkers.add(item.endNodeId);
  }
  word.hyperlinks = word.hyperlinks.filter((x) => !projected.has(x.nodeId) && !changed.has(x.nodeId));
  // A saved session may already have materialized tab registers in shared
  // styles. A current per-paragraph register overrides the checkpoint.
  const savedTabs = new Map(word.tabs.map((tab) => [tab.paragraphNodeId, tab]));
  word.tabs = [];
  for (const r of auxRecords) {
    const id = targetId(r);
    if (localNames.has(r.field) && live.has(id) && !auxLive.has(id))
      invalid("An auxiliary record targets a main story block.");
  }
  const auxLocal = localRecords(auxRecords, reachable(auxBlocks), live);
  for (const tab of auxLocal.tabs) savedTabs.delete(tab.paragraphNodeId);
  for (const [id, tab] of savedTabs) if (auxLive.has(id)) auxLocal.tabs.push(tab);
  for (const key of localFields)
    if (auxLocal[key]?.length) {
      const list = word as unknown as Record<string, unknown[]>;
      (list[key] ??= []).push(...auxLocal[key]!);
    }
  const annotations = assembleWordAnnotations(manifest.documentId, styles, metadata, groups, live, (r) => {
    const range = ranges.get(r) ?? invalid("Missing annotation range.");
    const head = continuations.heads.get(r.nodeId);
    return head
      ? { ...range, nodeId: head.nodeId, from: range.from + head.offset, to: range.to + head.offset }
      : range;
  });
  const native = word.nativeContent;
  if (
    native?.identities?.length ||
    native?.fragments.some((f) => !eligibleProperty(f, native.mainPart)) ||
    word.revisions.some((r) => r.before?.inheritNativeProperties && !auxLive.has(r.nodeId))
  )
    throw new RestartWordExport();
  // Non-property objects need the full descriptor index even for marker
  // validation. Decide before exposing a sparse index to validateWord.
  for (const id of uncertainNative) {
    if (!native || !reviews.length) throw new RestartWordExport();
    const view = await read(id);
    const local = view.records
      .filter((r) => r.field === "nativeFragments" && live.owner(targetId(r)) === id)
      .map((r) => r.value as unknown as Fragment);
    for (const fragment of reviewedFragments(word, local, reviews)) {
      if (!eligibleProperty(fragment, native.mainPart)) throw new RestartWordExport();
      mainNativeAssets.add(fragment.assetPath);
    }
    control.check();
  }
  const budget = new SourceBudget(limits),
    projectedAux = projection(reserved, cleared);
  const segments: Segment[][] = metadata.sections.map(() => []);
  const sectionIndex = new Map(metadata.sections.map((s, i) => [s.rootNodeId, i]));
  const tree = buildShell(
    shell,
    projectedAux.options,
    (ids, id, parent, source) => {
      const index = sectionIndex.get(parent.attrs["data-node-id"]!);
      if (index === undefined) {
        if (parent.attrs["data-office-story"] === "main") throw new RestartWordExport();
        for (const n of resolve(ids, id)) walkWordNode(n, source, projectedAux.options);
        return;
      }
      const list = segments[index]!;
      for (const chunkId of ids) {
        const summary = summaries.get(chunkId) ?? invalid("Unknown Word chunk.");
        bodyIds.delete(chunkId);
        const prev = list.at(-1);
        const startBlock = id ? summary.blocks.findIndex((n) => n.nodeId === id) : 0;
        if (startBlock < 0) invalid("Missing Word section block.");
        const endBlock = id ? startBlock + 1 : summary.blocks.length;
        const hasSignificant = summary.significant.slice(startBlock, endBlock).some(Boolean);
        if (prev?.chunkId === chunkId && prev.endBlock === startBlock) {
          prev.endBlock = endBlock;
          prev.hasSignificant ||= hasSignificant;
        } else list.push({ chunkId, startBlock, endBlock, hasSignificant, section: parent });
      }
    },
    budget,
  );
  if (bodyIds.size && !styles.word.sectionStarts) invalid("Unreferenced Word body chunk.");
  const body = tree.byId.get(word.stories.find((story) => story.kind === "main")!.rootNodeId)!;
  if (
    !body ||
    body.children.some((n) => !element(n) || !sectionIndex.has(n.attrs["data-node-id"]!) || n.children.length)
  )
    throw new RestartWordExport();
  word.hyperlinks.push(...projectedAux.links);
  const resident = new Map(tree.byId),
    pending = new Set<string>();
  references(annotations, noteText);
  references(word.comments, noteText);
  const lateReferences = new Set<string>();
  for (const r of word.comments ?? [])
    if (r.referenceNodeId && !auxLive.has(r.referenceNodeId)) {
      noteText(r.referenceNodeId);
      lateReferences.add(r.referenceNodeId);
    }
  for (const list of [
    word.moves,
    word.bookmarks,
    word.revisions,
    word.fields,
    word.drawings,
    word.hyperlinks,
  ])
    references(list, noteTarget);
  for (const summary of summaries.values())
    for (const [, n] of summary.probe.sites) if (element(n)) pending.add(n.attrs["data-node-id"]!);
  const rescan = new Set<string>();
  const mainAnchor =
    textTargets.has(body.attrs["data-node-id"]!) || textTargets.has(tree.root.attrs["data-node-id"]!);
  const chunks = [...summaries.keys()];
  const position = new Map(chunks.map((id, i) => [id, i]));
  for (const a of annotations) {
    if (a.status === "needs_reanchor") continue;
    const anchor = a.anchor;
    if (anchor.kind !== "text-set" && anchor.kind !== "node-set") continue;
    const indices = (
      anchor.kind === "node-set" ? anchor.nodeIds : anchor.ranges.map((r) => r.nodeId)
    ).flatMap((id) => position.get(live.owner(id)!) ?? []);
    if (indices.length < 2) continue;
    const first = indices.reduce((a, b) => Math.min(a, b)),
      last = indices.reduce((a, b) => Math.max(a, b));
    for (let i = first; i <= last; i++) {
      const id = chunks[i]!,
        summary = summaries.get(id)!;
      if (
        !summary.active ||
        (i > first &&
          summary.probe.sites.some(
            ([, n]) => element(n) && (n.tag === "br" || n.tag === "img") && n.from === summary.probe.start,
          ))
      )
        rescan.add(id);
    }
  }
  for (const id of targets) {
    const owner = live.owner(id);
    if (
      owner &&
      summaries.has(owner) &&
      (!pending.has(id) || (lateReferences.has(id) && !summaries.get(owner)!.active))
    )
      rescan.add(owner);
  }
  slow ||= !!cleared.size || !!continuations.heads.size || activeMarkers.size !== markers.size;
  const aliases = new Map<string, string>(),
    planned = new Set(projectedAux.options.allocated);
  const probes = new Map<Segment, Probe>();
  const stylesList =
    styles === base || (styles.themeCss === base.themeCss && styles.word.stylePaths === base.word.stylePaths)
      ? baseSheets
      : stylesheets(styles);
  const revisionIds = new Set(word.revisions.map((x) => x.nodeId));
  const finalCss =
    stylesList === baseSheets
      ? css.fork(revisionIds)
      : new ExportCss(
          stylesList.map((x) => x.css),
          limits,
          revisionIds,
        );
  offset = 0;
  const emitted = new WeakSet<SourceNode>();

  for (const list of segments)
    for (const segment of list) {
      const { chunkId, startBlock, endBlock, section } = segment,
        summary = summaries.get(chunkId)!;
      let probe = summary.probe,
        currentAliases = summary.aliases;
      const shellAnchor = mainAnchor || textTargets.has(section.attrs["data-node-id"]!);
      if (
        shellAnchor ||
        rescan.has(chunkId) ||
        startBlock ||
        endBlock !== summary.blocks.length ||
        continuations.tails.has(chunkId) ||
        (slow && (summary.active || summary.aliases.size))
      ) {
        const view = await joined(chunkId),
          p = projection(reserved, cleared, planned);
        const source = buildChunkSource(view.blocks.slice(startBlock, endBlock), section, offset, p.options);
        for (const id of p.aliases.keys()) {
          targets.add(id);
          finalCss.addRevisionId(id);
        }
        probe = probeChunk(
          source,
          targets,
          textTargets,
          finalCss,
          (id) => activeMarkers.has(id),
          true,
          shellAnchor,
        );
        currentAliases = p.aliases;
        control.check();
      }
      for (const [id, original] of currentAliases) aliases.set(id, original);
      const delta = offset - probe.start;
      segment.start = offset;
      // Preserve absolute story offsets when section edits move a probe.
      const attach = (node: SourceNode, parent: SourceElement): void => {
        Object.assign(node, { parent, from: node.from + delta, to: node.to + delta });
        if (probe.emitted.has(node)) emitted.add(node);
        if (element(node)) {
          for (const child of node.children) attach(child, node);
        }
      };
      if (!section.children.length) Object.assign(section, { from: offset });
      for (const n of probe.nodes) {
        attach(n, section);
        section.children.push(n);
      }
      section.to = offset = probe.end + delta;
      probes.set(segment, probe);
    }
  body.to = offset;
  for (const [id, original] of projectedAux.aliases) {
    aliases.set(id, original);
    finalCss.addRevisionId(id);
  }
  const revisions = new Map(word.revisions.map((r) => [r.nodeId, r]));
  for (const [id, original] of aliases) {
    const revision = revisions.get(original);
    if (revision)
      word.revisions.push({
        ...revision,
        nodeId: id,
        revisionId: id,
        groupId: revision.groupId ?? revision.revisionId ?? original,
      });
  }
  const ordered = new Map<string, SourceElement>();
  const visit = (n: SourceNode): void => {
    if (!element(n)) return;
    if (n.attrs["data-node-id"]) ordered.set(n.attrs["data-node-id"], n);
    for (const child of n.children) visit(child);
  };
  visit(tree.root);
  const validation: WordStreamValidation = { residentIds: [...resident.keys()] };
  const index = validationIndex(ordered);
  const paths = new Set([...budget.assets, ...mainNativeAssets]);
  const linkedStyles = tree.elements.filter((n) => n.tag === "link");
  if (
    tree.elements.filter((n) => n.tag === "meta").length !== 1 ||
    tree.elements.filter((n) => n.tag === "title").length > 1 ||
    linkedStyles.length !== stylesList.length ||
    linkedStyles.some((n, i) => resolveReference(n.attrs.href!, "content.html") !== stylesList[i]!.path)
  )
    invalid("Invalid Word document head or stylesheet order.");
  function assetPaths(value: unknown): void {
    if (typeof value === "string" && Object.hasOwn(assets, value)) paths.add(value);
    else if (value && typeof value === "object") for (const child of Object.values(value)) assetPaths(child);
  }
  assetPaths(metadata);
  for (const path of images) paths.add(path);
  for (const path of paths) {
    const ref = Object.hasOwn(assets, path) ? assets[path] : undefined;
    if (!ref || ref.path !== path || !Number.isSafeInteger(ref.byteLength) || ref.byteLength < 0)
      invalid("Invalid CAS asset reference.");
    limit(ref.byteLength, limits.maxFileBytes);
  }
  const checked = validateManifest({
    format: "doffi",
    formatVersion: 1,
    documentId: manifest.documentId,
    revision: 0,
    kind: "document",
    entrypoint: "content.html",
    styles: stylesList.map((x) => x.path),
    metadata: "metadata.json",
    annotations: "annotations.json",
    assets: [...paths].map((path) => {
      const { mimeType, sha256 } = assets[path] ?? invalid("Missing asset.");
      return { path, mimeType, sha256 };
    }),
  });
  if (checked.kind !== "document") invalid("Invalid Word manifest.");
  checkStrings(metadata);
  checkStrings(annotations);
  const parsed = parseContract("document-metadata", metadata),
    comments = parseContract("annotations", annotations);
  if ("workbook" in parsed || "presentation" in parsed || !parsed.word) invalid("Invalid Word metadata.");
  if (
    sectionIndex.size !== metadata.sections.length ||
    new Set(metadata.sections.map((s) => s.sectionId)).size !== metadata.sections.length ||
    metadata.sections.some((s) => !index.isContainer(s.rootNodeId))
  )
    invalid("Invalid Word sections.");
  validateWord(parsed, comments, index, checked.assets, validation);
  validateAnnotations(comments, checked, index);
  const stories = word.stories.filter((x) => x.kind !== "comment").map((x) => resident.get(x.rootNodeId)!);
  const flow = new WordFlow(finalCss, (id) => activeMarkers.has(id));
  flow.markText(tree.elements.filter((n) => n !== body && !sectionIndex.has(n.attrs["data-node-id"]!)));
  const events = new ExportAnnotations(
    { ...tree, byId: ordered },
    comments,
    stories,
    limits.maxNodes * 128,
    (n) => emitted.has(n) || flow.emittedText.has(n),
    word,
  );
  for (const [segment, probe] of probes) segment.events = events.capture(probe.sites);
  for (const section of metadata.sections) resident.get(section.rootNodeId)!.children.length = 0;
  ordered.clear();
  probes.clear();
  summaries.clear();
  const snapshot: ContentDocumentSnapshot = {
    manifest: checked,
    html: "",
    metadata: parsed,
    styles: stylesList,
    annotations: comments,
  };
  return {
    snapshot,
    finalCss,
    metadata: parsed,
    word: parsed.word,
    events,
    tree: { ...tree, byId: resident },
    resident,
    segments,
    validation,
    budget,
    assets,
    continuations,
    joined,
    live,
    reserved,
    cleared,
    intervals,
    nativeOrder,
    reviews,
    auxLive,
    auxiliaryOwners,
    prefixes: [...prefixes],
    savedTabs,
    allocated: projectedAux.options.allocated,
  };
}

/** One UTF-16 buffer feeds the strict shared XML validator and ZIP entry.
 * add() receives only complete pieces of generated markup, never byte slices. */
class StreamingXmlBuffer {
  readonly budget = { bytes: 0, files: 0, nodes: 0 };
  readonly validation = { nodes: 0 };
  readonly ids = { drawing: new Set<string>(), word: new Map<string, Set<string>>() };
  private readonly parser;
  private chunks: string[] = [];
  private length = 0;
  private mini: string[] | undefined;
  bytes = 0;
  constructor(
    private readonly limits: DocumentReadLimits,
    private readonly entry: { push(bytes: Uint8Array): void; end(): void },
    private readonly native: boolean,
  ) {
    this.parser = validatingXmlStream(
      mainPath,
      limits,
      this.validation,
      limits.maxNodes,
      native
        ? (tag, parent) => {
            const name = { uri: tag.uri, name: tag.local };
            if (drawingIdentityKind(name) && tag.attributes.id) this.ids.drawing.add(tag.attributes.id.value);
            const kind = wordIdentityFamily(name, parent ? { uri: W, name: parent } : undefined);
            const id = tag.attributes[kind === "control" ? "w:val" : "w:id"]?.value;
            if (kind && id !== undefined) {
              const set = this.ids.word.get(kind) ?? new Set();
              set.add(id);
              this.ids.word.set(kind, set);
            }
          }
        : undefined,
    );
  }
  add(value: string): void {
    if (this.mini) {
      this.mini.push(value);
      return;
    }
    // Reattached parts use the canonical explicit end-tag spelling of serializeXml.
    if (this.native && value.includes("/>")) value = value.replace(/<([\w:.-]+)([^<>]*?)\/>/g, "<$1$2></$1>");
    this.write(value);
  }
  write(value: string): void {
    if (!value) return;
    // Flush complete strings. A single large paragraph may itself exceed the
    // watermark, so slice that string only on valid Unicode boundaries.
    for (let i = 0; i < value.length;) {
      let end = Math.min(value.length, i + 65536 - this.length);
      if (end < value.length && (value.charCodeAt(end - 1) & 0xfc00) === 0xd800) end--;
      if (end < value.length && value[end - 1] === "<") end--;
      if (end > i) {
        this.chunks.push(value.slice(i, end));
        this.length += end - i;
        i = end;
      }
      if (this.length >= 65536 || i < value.length) this.flush();
    }
  }
  flush(): void {
    if (!this.length) return;
    const value = this.chunks.join("");
    this.chunks = [];
    this.length = 0;
    const { bytes, nodes } = measureXmlChunk(value);
    limit((this.bytes += bytes), this.limits.maxFileBytes);
    limit((this.budget.bytes += bytes), this.limits.maxPackageBytes);
    limit((this.budget.nodes += nodes), this.limits.maxNodes);
    this.parser.write(value);
    this.entry.push(encodeUtf8(value));
  }
  beginMini(): void {
    this.mini = [];
  }
  takeMini(): string {
    const result = this.mini!.join("");
    this.mini = undefined;
    return result;
  }
  finish(): void {
    this.flush();
    this.parser.close();
    this.entry.end();
  }
}

function validateLocal(
  local: WordLocalRecords,
  byId: ReadonlyMap<string, SourceElement>,
  validation: WordStreamValidation,
) {
  checkStrings(local);
  const schema = WordMetadataSchema.shape;
  for (const field of localFields) {
    const records = local[field];
    if (!records?.length) continue;
    if (!schema[field].safeParse(records).success) invalid("Invalid Word " + field + " record.");
    for (const item of records)
      if (!byId.has("paragraphNodeId" in item ? item.paragraphNodeId : item.nodeId))
        invalid("A Word block record targets a different chunk.");
  }
  validation.validateBlock!(local, validationIndex(byId), [...byId.keys()]);
}

async function emit(
  planData: Awaited<ReturnType<typeof plan>>,
  store: WordPackageStore,
  options: DocxChunkExportOptions,
  control: ImportControl,
  limits: DocumentReadLimits,
): Promise<DocxExportResult> {
  const {
    snapshot,
    metadata,
    tree,
    word,
    events,
    resident,
    reserved,
    live,
    cleared,
    allocated,
    segments,
    budget,
    assets,
    validation,
    joined,
  } = planData;
  const native = word.nativeContent;
  const files = new Map<string, Uint8Array>(),
    media = new Map<string, WordCasReference>();
  const read = async (path: string): Promise<Uint8Array> => {
    const ref = Object.hasOwn(assets, path) ? assets[path] : undefined;
    if (!ref || !Number.isSafeInteger(ref.byteLength) || ref.byteLength < 0)
      throw new DocumentError("AssetUnavailable", "Missing Word asset.");
    limit(ref.byteLength, limits.maxFileBytes);
    const raw = await store.readRange(ref.sha256, 0, ref.byteLength);
    if (raw.length !== ref.byteLength) throw new DocumentError("AssetUnavailable", "Truncated Word asset.");
    const bytes = new Uint8Array(raw);
    validateAssetFormat(ref, bytes);
    return bytes;
  };
  const charts = new Map(
    (word.drawings ?? []).flatMap((d) =>
      d.kind === "chart" && d.chart.native ? [[d.nodeId, d.chart.native] as const] : [],
    ),
  );
  async function prefetch(nodes: ReadonlyMap<string, SourceElement>) {
    for (const [id, chart] of charts)
      if (nodes.has(id))
        for (const part of chart.parts)
          if (!files.has(part.assetPath)) files.set(part.assetPath, await read(part.assetPath));
  }
  await prefetch(resident);
  const auxFiles = new Set(files.keys());
  let completed = 0,
    total = 0;
  const zipProgress = () => control.checkpoint({ phase: "zip", completed, total });
  const writer = openOpcZipWriter(options, zipProgress);
  const output = new StreamingXmlBuffer(limits, writer.openStream(mainPath), !!native);
  const compiler = new Exporter(
    {
      snapshot,
      css: planData.finalCss.fork(new Set(word.revisions.map((x) => x.nodeId))),
      tree,
      annotations: events,
      budget: output.budget,
      output,
      defer(path, src) {
        const ref = assets[src] ?? invalid("An image refers to an undeclared resource.");
        media.set(path, ref);
        return ref;
      },
    },
    limits,
    files,
  );
  compiler.beginDocument();
  const opening = "<w:document" + namespaces + ' xmlns:mc="' + MC + '" mc:Ignorable="w14">';
  const properties = native && new NativeProperties(snapshot, metadata, limits, read, opening);
  const roots: Fragment[] = [],
    sectionFragments = new Map<string, Fragment[]>(),
    small: Fragment[] = [];
  const sharedByOwner = new Map<string, Fragment[]>();
  const knownIds = new Set(native?.fragments.map((f) => f.nativeId));
  const byRecord = new Set(planData.nativeOrder.map((pair) => pair[1]));
  const reportIds = [...knownIds].filter((id) => !byRecord.has(id));
  for (const f of native?.fragments ?? []) {
    if (f.sourcePart !== native!.mainPart) small.push(f);
    else if (!f.nodeId || f.nodeId === tree.root.attrs["data-node-id"]) roots.push(f);
    else if (!resident.has(f.nodeId)) {
      const list = sharedByOwner.get(f.nodeId) ?? [];
      list.push(f);
      sharedByOwner.set(f.nodeId, list);
    } else {
      const list = sectionFragments.get(f.nodeId) ?? [];
      list.push(f);
      sectionFragments.set(f.nodeId, list);
    }
  }
  const bg = word.pageBackground?.color;
  output.write(declaration + (properties ? await properties.root(roots, planData.prefixes) : opening));
  if (bg) output.add(empty("w:background", { "w:color": bg.toUpperCase() }));
  output.add("<w:body>");
  const emitted: Record<string, WordChunkNodeBucket> = Object.create(null);
  emitted["$shell"] = wordChunkNodeBucket(resident.keys());
  const fragmentIds = new Set<string>();
  const originalLinks = new Map(word.hyperlinks.map((link) => [link.nodeId, link]));
  const linkEnds = new Set(word.hyperlinks.flatMap((link) => (link.endNodeId ? [link.endNodeId] : [])));
  let linkOpen = false;
  let cached: WordChunkView | undefined,
    blockBytes = 0;
  const done = new Set<string>();
  total = segments.reduce((sum, list) => sum + Math.max(1, list.length), 0);
  async function unit(index: number, segment: Segment | undefined, following: boolean): Promise<void> {
    const section = metadata.sections[index]!,
      final = index === segments.length - 1;
    const endSection = !following && !final;
    let fragments: Fragment[] = [],
      release: (() => void) | undefined;
    let elements: SourceElement[] = [],
      nodes: SourceNode[] = [];
    const ids: string[] = [];
    if (segment) {
      const { chunkId, section: parent, startBlock, endBlock } = segment;
      if (cached?.chunkId !== chunkId) {
        cached = undefined;
        cached = await joined(chunkId);
      }
      const view = cached;
      const blocks = view.blocks.slice(startBlock, endBlock);
      const p = projection(reserved, cleared, allocated);
      const source = buildChunkSource(blocks, parent, segment.start!, p.options, budget);
      elements = source.elements;
      nodes = source.nodes;
      events.bind(segment.events!, source.order);
      for (const [id, node] of source.byId) {
        if (resident.has(id)) invalid("Duplicate Word node.");
        ids.push(id);
        resident.set(id, node);
      }
      emitted["block" + completed] = wordChunkNodeBucket(ids);
      if (charts.size) await prefetch(source.byId);
      const records: WordRecord[] = [];
      for (const r of view.records) {
        if (!localNames.has(r.field) && r.field !== "nativeFragments") continue;
        const id = targetId(r);
        if (!id && r.field !== "nativeFragments") invalid("Missing Word block record target.");
        if (!id || !live.has(id)) continue;
        if (planData.auxLive.has(id) || live.owner(id) === "$shell") {
          const auxOwner = planData.auxiliaryOwners.get(id);
          if (
            r.field !== "nativeFragments" &&
            auxOwner !== chunkId &&
            !planData.continuations.tails.get(chunkId)?.has(auxOwner ?? "")
          )
            invalid("Invalid Word block record owner.");
          continue;
        }
        if (!source.byId.has(id)) {
          const owner = live.owner(id)!;
          if (
            (owner === chunkId && (startBlock || endBlock !== view.blocks.length)) ||
            planData.continuations.tails.get(chunkId)?.has(owner) ||
            (owner === chunkId && planData.continuations.moved.get(id) === chunkId)
          )
            continue;
          invalid("A Word record targets another chunk.");
        }
        if (r.field === "nativeFragments") {
          const parsed = WordNativeContentSchema.shape.fragments.element.safeParse(r.value);
          if (!parsed.success) invalid("Invalid native property.");
          fragments.push(parsed.data);
        } else records.push(r);
      }
      const local = localRecords(records.sort(byIndex), reachable(blocks), live);
      if (planData.savedTabs.size) {
        const overrides = new Set(local.tabs.map((t) => t.paragraphNodeId));
        for (const id of ids) {
          const tab = planData.savedTabs.get(id);
          if (tab && !overrides.has(id)) local.tabs.push(tab);
        }
      }
      validateLocal(local, source.byId, validation);
      for (const tab of local.tabs) planData.intervals.add(tab.defaultInterval);
      if (p.links.length || originalLinks.size) {
        const links = new Set(p.links.map((link) => link.nodeId));
        for (const n of elements) {
          const id = n.attrs["data-node-id"]!;
          if (links.has(id) || originalLinks.has(id)) {
            if (linkOpen) invalid("Overlapping Word hyperlinks.");
            for (let ancestor = n.parent; ancestor; ancestor = ancestor.parent) {
              const owner = ancestor.attrs["data-node-id"]!;
              if (links.has(owner) || originalLinks.has(owner)) invalid("Nested Word hyperlinks.");
            }
            if (originalLinks.get(id)?.endNodeId) linkOpen = true;
          }
          if (linkEnds.has(id)) linkOpen = false;
        }
      }
      for (const link of p.links)
        if (
          !link.target ||
          !/^(https?:|mailto:)/i.test(link.target) ||
          /[\u0000-\u001f\u007f]/.test(link.target)
        )
          invalid("A hyperlink has an unsupported or executable target.");
      if (fragments.length && !native) invalid("Missing native content definition.");
      if (fragments.length && native) {
        fragments = reviewedFragments(word, fragments, planData.reviews);
        for (const f of fragments) {
          if (
            !Object.hasOwn(assets, f.assetPath) ||
            (f.fragmentFormat === "json" &&
              (!f.fragmentKey || assets[f.assetPath]!.mimeType !== "application/json"))
          )
            invalid("Invalid native property asset.");
          if (!eligibleProperty(f, native.mainPart) || f.sourcePart !== native.mainPart)
            throw new RestartWordExport();
          if (knownIds.has(f.nativeId) || fragmentIds.has(f.nativeId)) invalid("Duplicate native fragment.");
          fragmentIds.add(f.nativeId);
        }
      }
      for (const list of [...Object.values(local), fragments, p.links])
        for (const item of list ?? []) {
          const depth = list === fragments ? 4 : 3;
          blockBytes += normalizeJsonSizes(item, depth)[1] + 2 * depth + 1;
        }
      if (sharedByOwner.size) {
        const shared: Fragment[] = [];
        for (const id of ids) {
          const list = sharedByOwner.get(id);
          if (list) {
            shared.push(...list);
            sharedByOwner.delete(id);
          }
        }
        fragments = [...shared, ...fragments];
      }
      release = compiler.bindChunk(local, p.links, fragments);
      if (endBlock === view.blocks.length) {
        if (done.has(chunkId)) invalid("Duplicated Word source chunk.");
        done.add(chunkId);
        cached = undefined;
      }
    }
    if (endSection) {
      fragments.push(...(sectionFragments.get(section.rootNodeId) ?? []));
      sectionFragments.delete(section.rootNodeId);
    }
    if (fragments.length) output.beginMini();
    compiler.writeSegment(elements, nodes, section, endSection, following, !!fragments.length);
    if (fragments.length) output.write(await properties!.block(output.takeMini(), fragments));
    output.flush();
    release?.();
    for (const id of ids) resident.delete(id);
    for (const key of files.keys()) if (!auxFiles.has(key)) files.delete(key);
  }
  for (const [i, list] of segments.entries()) {
    const last = list.reduce((j, s, k) => (s.hasSignificant ? k : j), -1);
    for (let k = 0; k < Math.max(1, list.length); k++) {
      const segment = list[k];
      if (!segment || segment.hasSignificant || (last === -1 && k === list.length - 1))
        await unit(i, segment, k < last);
      await control.checkpoint({ phase: "content", completed: ++completed, total });
    }
  }
  lookup(emitted);
  const final = metadata.sections.at(-1)!,
    tail = sectionFragments.get(final.rootNodeId) ?? [];
  sectionFragments.delete(final.rootNodeId);
  if (sectionFragments.size || sharedByOwner.size) throw new RestartWordExport();
  const end = compiler.finalSection(final, tail.length > 0);
  if (tail.length) output.write(await properties!.block(end, tail));
  else output.add(end);
  output.write("</w:body></w:document>");
  output.finish();
  for (const path of budget.assets)
    if (!assets[path] || !/^image\/(png|jpeg|webp)$/.test(assets[path]!.mimeType))
      invalid("An image requires a declared raster asset.");
  const metaBytes = normalizeJsonSizes(metadata)[1] + blockBytes;
  limit(metaBytes, limits.maxFileBytes);
  const sourceSizes = [
    ...snapshot.styles.map((style) => byteSize(style.css)),
    normalizeJsonSizes(snapshot.manifest)[1],
    normalizeJsonSizes(snapshot.annotations)[1],
    metaBytes,
    budget.bytes,
  ];
  for (const n of sourceSizes) limit(n, limits.maxFileBytes);
  limit(sourceSizes.length + snapshot.manifest.assets.length, limits.maxFiles);
  limit(
    sourceSizes.reduce((a, b) => a + b, 0) +
      snapshot.manifest.assets.reduce((n, a) => n + assets[a.path]!.byteLength, 0),
    limits.maxPackageBytes,
  );
  const docNodes = output.validation.nodes;
  if (native) {
    for (const path of new Set([...small.map((f) => f.assetPath), ...native.parts.map((p) => p.assetPath)]))
      if (!files.has(path)) files.set(path, await read(path));
  }
  const result = compiler.finishDocument(output.validation, planData.intervals);
  const parts = native
    ? restoreDocxNative(
        {
          snapshot: () => ({
            ...snapshot,
            metadata: { ...metadata, word: { ...word, nativeContent: { ...native, fragments: small } } },
          }),
        },
        result.files,
        limits,
        result.nativeComments,
        [],
        files,
        result.parsedXml,
        {
          reserved: output.ids,
          occupied: {
            nodes: docNodes,
            files: 1 + media.size,
            bytes: output.bytes + [...media.values()].reduce((n, r) => n + r.byteLength, 0),
          },
        },
      )
    : result.files;
  const paths = [...parts.keys(), ...media.keys()].sort();
  completed = 0;
  total = paths.length;
  await zipProgress();
  for (const path of paths) {
    const ref = media.get(path);
    await writer.addPart(path, ref ? await read(ref.path) : parts.get(path)!);
    completed++;
    await zipProgress();
  }
  for (const [, id] of planData.nativeOrder.sort((a, b) => a[0] - b[0]))
    if (fragmentIds.has(id) || knownIds.has(id)) reportIds.push(id);
  return Object.freeze({
    bytes: writer.finish(),
    report: Object.freeze({ ...result.report, preservedNativeIds: Object.freeze(reportIds) }),
  });
}

export async function streamWordExport(
  store: WordPackageStore,
  manifest: ChunkManifest,
  styles: WordStyles,
  options: DocxChunkExportOptions,
  control: ImportControl,
): Promise<DocxExportResult> {
  const limits = readLimits(options.limits);
  if (manifest.kind !== "document" || styles.word.metadata.presentation !== undefined)
    invalid("Expected a Word document.");
  const data = await plan(store, manifest, styles, limits, control);
  return emit(data, store, options, control, limits);
}
