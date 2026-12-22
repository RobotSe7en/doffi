import { RestartXmlStream } from "./ooxml/xml-stream.js";
import { NativeRangeIndex, nativeRangeControl, visitNativeRanges } from "./docx-native-ranges.js";
import { wordCompatibilityKey, wordCompatibilityNames } from "./ooxml/word-compatibility.js";
import { wordTypographySettings } from "./ooxml/word-typography.js";
import { createAssetDescriptor, DocumentError } from "@doffi/core";
import { createTreeAssetDescriptor } from "@doffi/core/internal";
import type { ContentDocumentManifest, WordMetadata } from "@doffi/core";
import { encodeUtf8 } from "./ooxml/codecs.js";
import type { OpcPackage } from "./ooxml/package.js";
import { W, R, MC, WP, deleteXmlAttr, unsupportedSource, xml } from "./ooxml/xml.js";
import type { XmlNode, UnsupportedXmlSource } from "./ooxml/xml.js";
import { serializeXml } from "./ooxml/serialize.js";
import {
  indexNativeCustomXml,
  nativeDataBindings,
  nativeSemanticReferences,
} from "./docx-native-custom-xml.js";
import { nativeBlockInsertion } from "./docx-native-revisions.js";

type Native = NonNullable<WordMetadata["nativeContent"]>;
interface Pending {
  styleRegion?: string;
  indices?: number[];
  propertyIndex?: number;
  revisionSourceId?: string;
  revisionPrevious?: boolean;
  owner?: XmlNode;
  original: XmlNode;
  kind: "inline" | "block" | "property";
  runChild?: boolean;
  rangeBoundary?: boolean;
  path: string[];
  label: string;
  id: string;
}
const owners = new Set([
  "p",
  "r",
  "sdt",
  "tbl",
  "tr",
  "tc",
  "sectPr",
  "style",
  "settings",
  "numbering",
  "fonts",
  "document",
  "commentEx",
  "commentsEx",
  "commentsExtensible",
  "commentsIds",
  "commentId",
  "commentExtensible",
  "people",
  "person",
  "footnotes",
  "endnotes",
  "footnote",
  "endnote",
]);
const propertyRoots = new Set([
  "sdtPr",
  "sdtEndPr",
  "fldChar",
  "pPr",
  "rPr",
  "tblPr",
  "tblPrEx",
  "trPr",
  "tcPr",
  "sectPr",
  "settings",
  "style",
  "numbering",
  "fonts",
  "commentEx",
  "commentsEx",
  "commentsExtensible",
  "commentsIds",
  "commentId",
  "commentExtensible",
  "people",
  "person",
  "footnotes",
  "endnotes",
  "footnote",
  "endnote",
]);
const generatedRelationships = new Set([
  "styles",
  "numbering",
  "settings",
  "comments",
  "commentsExtended",
  "commentsIds",
  "commentsExtensible",
  "people",
  "header",
  "footer",
  "footnotes",
  "endnotes",
  "image",
  "chart",
  "hyperlink",
]);
const supported = new Set([
  W,
  R,
  WP,
  "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://schemas.openxmlformats.org/drawingml/2006/picture",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
]);
const unknownAlternative = (node: XmlNode): boolean =>
  node.uri === MC &&
  node.name === "AlternateContent" &&
  node.content.some(
    (child) =>
      typeof child !== "string" &&
      child.uri === MC &&
      child.name === "Choice" &&
      (child.attrs.get(" Requires") ?? "")
        .split(/\s+/)
        .filter(Boolean)
        .some((prefix) => !supported.has(child.namespaces[prefix] ?? "")),
  );

export class RestartWordImport extends RestartXmlStream {}

interface RecoveryRule {
  key: string;
  group: number;
  collect(node: XmlNode, parent: XmlNode | undefined, result: UnsupportedXmlSource[]): void;
}

export class DocxNativeImport {
  private readonly learnedRules = new Map<string, RecoveryRule>();
  private readonly order = new Map<Pending, number>();
  private readonly markerAttributes = new Map<Pending, Record<string, string>>();
  private nextGroup = 1;
  private blockStart = 0;
  private localNodes: XmlNode[] | undefined;
  private readonly retained = new WeakSet<XmlNode>();
  private readonly bodyOrdinals = new Map<string, number>();
  private writes: (() => void)[] | undefined;
  private readonly pending: Pending[] = [];
  private bindings = new WeakMap<XmlNode, string>();
  private readonly placeholders = new WeakMap<XmlNode, Pending>();
  private readonly parents = new WeakMap<XmlNode, XmlNode>();
  private readonly roots = new Map<string, XmlNode>();
  private readonly suppressed = new Set<string>();
  private readonly recovered = new WeakMap<XmlNode, Set<string>>();
  private serial = 0;
  private readonly sourcePositions = new WeakMap<XmlNode, number>();
  private sourcePosition = 0;
  private readonly rangeIndex = new NativeRangeIndex(
    (node) => this.parents.get(node),
    (node) => this.sourcePositions.get(node)!,
  );
  private preservedMoves = new WeakSet<XmlNode>();
  private readonly detached = new WeakSet<XmlNode>();
  private readonly batched = new Map<string, WeakSet<XmlNode>>();
  private readonly identities = new Map<string, NonNullable<Native["identities"]>[number]>();
  private readonly ordinals = new WeakMap<XmlNode, number>();
  constructor(
    readonly original: OpcPackage,
    readonly main: string,
    readonly local = true,
  ) {}
  initialize(): OpcPackage {
    const view: OpcPackage = {
      ...this.original,
      read: (part) => {
        const root = this.original.read(part);
        if (!this.roots.has(part)) {
          this.roots.set(part, root);
          this.index(root);
        }
        return root;
      },
      related: (part, type) =>
        this.suppressed.has(part + "\n" + type) ? undefined : this.original.related(part, type),
    };
    return view;
  }
  private body(node: XmlNode): boolean {
    return this.local && node.part === this.main && node.uri === W && node.name === "body";
  }
  private index(root: XmlNode): void {
    if (this.localNodes) this.localNodes.push(root);
    if (!this.local || /(?:Start|End)$/.test(root.name)) {
      if (!this.sourcePositions.has(root)) this.sourcePositions.set(root, this.sourcePosition++);
    }
    if (this.body(root) || !root.content.length) return;
    const counts = new Map<string, number>();
    for (const item of root.content)
      if (typeof item !== "string") {
        const key = item.uri + " " + item.name,
          ordinal = counts.get(key) ?? 0;
        this.ordinals.set(item, ordinal);
        counts.set(key, ordinal + 1);
        this.parents.set(item, root);
        this.index(item);
      }
  }
  bind(source: XmlNode, attrs: Record<string, string>): void {
    this.record(this.bindings, source, attrs["data-node-id"]!);
    const placeholder = this.placeholders.get(source);
    if (placeholder) {
      this.markerAttributes.set(placeholder, attrs);
      attrs["data-word-native-object"] = placeholder.id;
      attrs.title = placeholder.label;
    }
  }
  identity(source: XmlNode, nodeId: string, sourceId: string): void {
    const kind = source.uri === WP ? "frame" : "object";
    this.record(this.identities, nodeId + "\n" + kind, { nodeId, sourcePart: source.part, sourceId, kind });
  }
  rangeMarker(source: XmlNode, attrs: Record<string, string>): boolean {
    if (!this.rangeIndex.preserves(source)) return false;
    const item: Pending = {
      original: source,
      owner: source,
      kind: "inline",
      path: [],
      rangeBoundary: true,
      label: "原生范围边界：" + source.name,
      id: "native-" + ++this.serial,
    };
    this.pending.push(item);
    this.markerAttributes.set(item, attrs);
    attrs["data-word-native-object"] = item.id;
    attrs["data-word-native-boundary"] = "true";
    this.record(this.bindings, source, attrs["data-node-id"]!);
    return true;
  }
  preservedMove(source: XmlNode): boolean {
    return this.preservedMoves.has(source);
  }
  beginAttempt(): void {
    this.writes = undefined;
    this.localNodes = undefined;
    this.blockStart = 0;
    this.bodyOrdinals.clear();
    for (let at = this.pending.length - 1; at >= 0; at--)
      if (this.pending[at]!.rangeBoundary) this.pending.splice(at, 1);
    this.rangeIndex.begin(this.pending.filter((p) => p.kind !== "property").map((p) => p.original));
    this.preservedMoves = new WeakSet();
    for (const root of this.roots.values()) this.scanMoves(root);
    this.bindings = new WeakMap();
    this.identities.clear();
    this.markerAttributes.clear();
  }
  private scanMoves(root: XmlNode): void {
    // Reconstruct source traversal across placeholders before finding move content.
    const active = new Map<string, XmlNode[]>();
    const scan = (source: XmlNode): void => {
      const node = this.placeholders.get(source)?.original ?? source,
        control = nativeRangeControl(node);
      if (control && ["moveFrom", "moveTo"].includes(control.family)) {
        const stack = active.get(control.family) ?? [];
        if (control.side === "start") stack.push(node);
        else {
          const at = stack.findIndex((n) => nativeRangeControl(n)!.sourceId === control.sourceId);
          if (at >= 0) stack.splice(at, 1);
        }
        active.set(control.family, stack);
      }
      if (
        node.uri === W &&
        ["moveFrom", "moveTo"].includes(node.name) &&
        active.get(node.name)?.some((start) => this.rangeIndex.preserves(start))
      )
        this.preservedMoves.add(node);
      if (!this.body(node)) for (const item of node.content) if (typeof item !== "string") scan(item);
    };
    scan(root);
  }
  originalPlaceholder(node: XmlNode): XmlNode | undefined {
    return this.placeholders.get(node)?.original;
  }
  isPlaceholder(node: XmlNode): boolean {
    return this.placeholders.has(node);
  }
  private record<K, V>(map: { set(k: K, v: V): unknown; get(k: K): V | undefined; delete(k: K): boolean }, key: K, value: V): void {
    if (this.writes) {
      const previous = map.get(key);
      this.writes.push(() => previous === undefined ? map.delete(key) : map.set(key, previous));
    }
    map.set(key, value);
  }

  checkpoint(): () => void {
    const start = this.pending.length, serial = this.serial;
    const writes: (() => void)[] = this.writes = [];
    return () => {
      for (let i = writes.length - 1; i >= 0; --i) writes[i]!();
      this.writes = undefined;
      // Recovery only runs after rollback. Mapping can append range boundaries only.
      for (const marker of this.pending.splice(start)) this.markerAttributes.delete(marker);
      this.serial = serial;
    };
  }

  startBlock(body: XmlNode, item: XmlNode): void {
    this.blockStart = this.pending.length;
    this.localNodes = [];
    if (item.uri === W && item.name === "tbl") this.bodyOrdinals.delete(W + " tr");
    const key = item.uri + " " + item.name;
    const ordinal = this.bodyOrdinals.get(key) ?? 0;
    this.bodyOrdinals.set(key, ordinal + 1);
    this.ordinals.set(item, ordinal);
    this.parents.set(item, body);
    this.index(item);
    for (const rule of this.learnedRules.values()) {
      if (this.detached.has(item)) break;
      this.apply(rule, [item], undefined);
    }
    this.checkRanges(item, this.blockStart);
  }

  endBlock(): void {
    this.writes = undefined;
    const retain = (node: XmlNode | undefined) => {
      for (; node && !this.retained.has(node); node = this.parents.get(node)) this.retained.add(node);
    };
    for (let i = this.blockStart; i < this.pending.length; i++) {
      const pending = this.pending[i]!;
      retain(pending.owner);
      if (pending.kind !== "property")
        visitNativeRanges(pending.original, node => { if (nativeRangeControl(node)) retain(node); });
    }
    // Attribute capture in finish needs original sibling ordinals, including
    // those of unbound ancestors. Drop all other block-local index entries.
    for (let i = this.localNodes!.length - 1; i >= 0; --i) {
      const node = this.localNodes![i]!;
      if (node.uri === W && node.attrs.size) {
        for (const key of node.attrs.keys()) {
          if (key.startsWith(W + " ")) {
            if (this.bindings.has(node)) this.retained.add(node);
          } else if (!key.startsWith(R + " ") && !key.startsWith("http://www.w3.org/2000/xmlns/ ") &&
              !key.startsWith("http://www.w3.org/XML/1998/namespace ")) {
            retain(node);
            break;
          }
        }
      }
      if (!this.retained.has(node)) {
        this.parents.delete(node);
        this.ordinals.delete(node);
      }
    }
    this.localNodes = undefined;
  }

  private checkRanges(item: XmlNode, start: number): void {
    const keys = new Set<string>();
    for (let i = start; i < this.pending.length; i++) {
      const pending = this.pending[i]!;
      if (pending.kind === "property" || pending.rangeBoundary) continue;
      visitNativeRanges(pending.original, node => {
        const key = this.rangeIndex.preserve(node);
        if (key) keys.add(key);
      });
    }
    if (!keys.size) return;
    const pairs = new Map<string, Set<string>>();
    const scan = (source: XmlNode): void => {
      const node = this.placeholders.get(source)?.original ?? source;
      const control = nativeRangeControl(node);
      if (control) {
        const key = this.rangeIndex.key(node)!;
        const sides = pairs.get(key) ?? new Set<string>();
        sides.add(control.side);
        pairs.set(key, sides);
      }
      for (const child of node.content) if (typeof child !== "string") scan(child);
    };
    scan(item);
    for (const key of keys) if (pairs.get(key)?.size !== 2) throw new RestartWordImport("range");
    this.scanMoves(item);
  }

  recoverBlock(item: XmlNode, error: unknown): boolean {
    const info = unsupportedSource(error);
    if (!info) return false;
    const suppressed = this.suppressed.size;
    const rule = info.node.part === this.main ? this.rule(info) : undefined;
    const batch = rule && this.apply(rule, [item], error);
    if (!batch) {
      if (!this.recoverSource(info, error)) return false;
      if (this.suppressed.size !== suppressed) throw new RestartWordImport("part");
      this.order.set(this.pending.at(-1)!, ++this.nextGroup);
    } else this.learnedRules.set(rule.key, rule);
    this.checkRanges(item, this.blockStart);
    return true;
  }

  recover(error: unknown): boolean {
    // Retries here are exclusively metadata preflight or the legacy fallback.
    if (this.local && this.bodyOrdinals.size) return false;
    const info = unsupportedSource(error);
    if (!info) return false;
    const rule = this.rule(info);
    if (rule) {
      const seen = this.batched.get(rule.key) ?? new WeakSet<XmlNode>();
      this.batched.set(rule.key, seen);
      const roots = [...this.roots.values()].filter(root => !seen.has(root));
      for (const root of roots) seen.add(root);
      if (this.apply(rule, roots, error)) return true;
    }
    return this.recoverSource(info, error);
  }

  private apply(rule: RecoveryRule, roots: XmlNode[], error: unknown): boolean {
    const targets: UnsupportedXmlSource[] = [];
    const scan = (node: XmlNode): void => {
      rule.collect(node, this.parents.get(node), targets);
      if (!this.body(node)) for (const child of node.content) if (typeof child !== "string") scan(child);
    };
    for (const root of roots) scan(root);
    if (!targets.length) return false;
    for (const target of targets) {
      if (this.isDetached(target.node)) continue;
      if (!this.recoverSource(target, error)) return false;
      if (this.localNodes) this.order.set(this.pending.at(-1)!, rule.group);
    }
    return true;
  }

  private rule(info: UnsupportedXmlSource): RecoveryRule | undefined {
    const owner = info.collection?.owner ?? info.node;
    if (info.collection && (owner.uri !== W || !propertyRoots.has(owner.name))) return;
    const collection = info.collection && {
      uri: info.collection.uri, names: info.collection.names, extra: info.collection.extra,
    };
    const { uri, name } = owner, parent = this.parents.get(owner);
    const parentUri = parent?.uri, parentName = parent?.name, attribute = info.attribute;
    const alternate = uri === MC && name === "AlternateContent";
    if (!attribute && !collection && !info.elementType && !unknownAlternative(info.node)) return;
    const key = [uri, name, parentUri, parentName, attribute, collection?.uri, ...(collection?.names ?? []),
      ...(collection?.extra?.flatMap(group => [group.uri, ...group.names]) ?? [])].join("\n");
    return {
      // Whole-body compatibility expansion used to precede any paragraph errors.
      key, group: alternate && parentName === "body" ? 1 : ++this.nextGroup,
      collect(node, owner, result) {
        if (node.uri !== uri || node.name !== name || owner?.uri !== parentUri || owner?.name !== parentName) return;
        if (collection) {
          for (const child of node.content)
            if (typeof child !== "string" && (child.uri !== collection.uri || !collection.names.includes(child.name)) &&
                !collection.extra?.some(group => child.uri === group.uri && group.names.includes(child.name)))
              result.push({ node: child });
        } else if (attribute) {
          if (node.attrs.has(attribute)) result.push({ node, attribute });
        } else if (!alternate || unknownAlternative(node)) result.push({ node });
      },
    };
  }
  private isDetached(node: XmlNode): boolean {
    for (let current: XmlNode | undefined = node; current; current = this.parents.get(current))
      if (this.detached.has(current)) return true;
    return false;
  }
  private recoverSource(info: UnsupportedXmlSource, error: unknown): boolean {
    const key = info.attribute ?? "#node";
    const recovered = this.recovered.get(info.node) ?? new Set<string>();
    if (recovered.has(key))
      throw new DocumentError(
        "UnsupportedFeature",
        "A native feature could not be isolated without changing its surrounding content.",
        [
          {
            code: "NativeRecoveryStalled",
            path: [info.node.part, info.node.name],
            message: "Native compatibility recovery made no progress.",
          },
        ],
      );
    recovered.add(key);
    this.recovered.set(info.node, recovered);
    let target = info.node;
    const chain: XmlNode[] = [target];
    for (let parent = this.parents.get(target); parent; parent = this.parents.get(parent))
      chain.push(parent);
    const change = chain.find(
        (node) =>
          node.uri === W && /^(?:rPr|pPr|tblPr|trPr|tcPr|sectPr|tblGrid)Change$/.test(node.name),
      ),
      revisionInfo = change?.attrs.get(W + " id")
        ? {
            revisionSourceId: change.attrs.get(W + " id")!,
            revisionPrevious: chain.indexOf(change) > 0,
          }
        : {};
    const mergeContinuation =
      error instanceof Error && /vertical merge continuation/i.test(error.message);
    const root = chain.at(-1)!;
    if (
      root.uri !== W &&
      !["commentsEx", "commentsExtensible", "commentsIds", "people"].includes(root.name)
    ) {
      const relation = [...this.original.relationships(this.main).values()].find(
        (rel) => !rel.external && rel.target === root.part,
      );
      if (relation) {
        const key = this.main + "\n" + relation.type.slice(relation.type.lastIndexOf("/") + 1);
        if (!this.suppressed.has(key)) {
          this.suppressed.add(key);
          return true;
        }
      }
    }
    const alternate = chain.find((node) => node.uri === MC && node.name === "AlternateContent");
    const propertyIndex = mergeContinuation
      ? -1
      : chain.findIndex(
          (n, index) =>
            (n.uri === W &&
              (propertyRoots.has(n.name) || (index === 1 && n.name === "document"))) ||
            [
              "commentEx",
              "commentsEx",
              "commentsExtensible",
              "commentsIds",
              "commentId",
              "commentExtensible",
              "people",
              "person",
            ].includes(n.name),
        );
    // A drawing is indivisible until it has an editable geometry implementation.
    const atomicIndex = chain.findIndex(
      (n) =>
        (n.uri === W && ["drawing", "pict", "object", "sdt"].includes(n.name)) ||
        (n.uri === "http://schemas.openxmlformats.org/officeDocument/2006/math" &&
          ["oMath", "oMathPara"].includes(n.name)),
    );
    const drawing = atomicIndex < 0 ? undefined : chain[atomicIndex];
    if (
      propertyIndex >= 0 &&
      (!alternate || propertyIndex > chain.indexOf(alternate)) &&
      (!drawing || (drawing.name === "sdt" && propertyIndex < atomicIndex))
    ) {
      const paragraphMark = chain.find(
        (node, index) =>
          index >= propertyIndex &&
          node.uri === W &&
          node.name === "rPr" &&
          this.parents.get(node)?.uri === W &&
          this.parents.get(node)?.name === "pPr",
      );
      const owner =
        paragraphMark ??
        chain
          .slice(propertyIndex)
          .find(
            (n) =>
              (n.uri === W ||
                [
                  "commentEx",
                  "commentsEx",
                  "commentsExtensible",
                  "commentsIds",
                  "commentId",
                  "commentExtensible",
                  "people",
                  "person",
                ].includes(n.name)) &&
              owners.has(n.name),
          ) ??
        chain.at(-1)!;
      const styleRegion = chain
        .find((node) => node.uri === W && node.name === "tblStylePr")
        ?.attrs.get(W + " type");
      const path: string[] = [],
        indices: number[] = [];
      for (
        let current = target === owner ? undefined : this.parents.get(target);
        current && current !== owner;
        current = this.parents.get(current)
      ) {
        path.unshift(current.uri + " " + current.name);
        indices.unshift(this.ordinals.get(current) ?? 0);
      }
      if (info.attribute) {
        const attrs = new Map<string, string>([
          [info.attribute, target.attrs.get(info.attribute)!],
        ]);
        this.pending.push({
          ...revisionInfo,
          ...(styleRegion ? { styleRegion } : {}),
          owner,
          original: { ...target, attrs, content: [] },
          kind: "property",
          path,
          indices,
          propertyIndex: this.ordinals.get(target) ?? 0,
          label: "原生属性 " + target.name,
          id: "native-" + ++this.serial,
        });
        deleteXmlAttr(target, info.attribute);
      } else {
        const parent = this.parents.get(target);
        if (!parent || parent.content.indexOf(target) < 0) return false;
        this.pending.push({
          ...revisionInfo,
          ...(styleRegion ? { styleRegion } : {}),
          owner,
          original: target,
          kind: "property",
          path,
          indices,
          propertyIndex: this.ordinals.get(target) ?? 0,
          label: "原生属性 " + target.name,
          id: "native-" + ++this.serial,
        });
        this.detached.add(target);
        parent.content.splice(parent.content.indexOf(target), 1);
      }
      return true;
    }
    if (alternate) target = alternate;
    else if (mergeContinuation)
      target = chain.find((n) => n.uri === W && n.name === "tbl") ?? target;
    else if (drawing) target = drawing;
    else if (chain.some((n) => n.uri === W && n.name === "r")) target = info.node;
    else if (
      chain.some((n) => n.uri === W && n.name === "tbl") &&
      !["p", "r"].includes(target.name)
    )
      target = chain.find((n) => n.uri === W && n.name === "tbl")!;
    const parent = this.parents.get(target);
    if (!parent || parent.content.indexOf(target) < 0 || this.placeholders.has(target))
      return false;
    const inline =
      parent.uri === W &&
      !["body", "tc", "sdtContent", "hdr", "ftr", "comment"].includes(parent.name);
    // A larger indivisible object absorbs properties already recovered inside it.
    for (let index = this.pending.length - 1; index >= (this.localNodes ? this.blockStart : 0); index--) {
      const previous = this.pending[index]!;
      let inside = false;
      for (let current = previous.owner; current; current = this.parents.get(current))
        if (current === target) inside = true;
      if (!inside || previous.kind !== "property" || !previous.owner) continue;
      let owner = previous.owner;
      for (const path of previous.path) {
        const found = owner.content.find(
          (n): n is XmlNode => typeof n !== "string" && n.uri + " " + n.name === path,
        );
        if (found) owner = found;
      }
      owner.content.push(previous.original);
      this.pending.splice(index, 1);
    }
    const pending: Pending = {
      original: target,
      kind: inline ? "inline" : "block",
      ...(parent.uri === W && parent.name === "r" ? { runChild: true } : {}),
      path: [],
      label: "原生内容：" + target.name,
      id: "native-" + ++this.serial,
    };
    const leaf: XmlNode = {
      name: "t",
      uri: W,
      attrs: new Map(),
      namespaces: {},
      content: ["\ufffc"],
      part: target.part,
    };
    const run: XmlNode = { ...leaf, name: "r", content: [leaf] };
    const replacement: XmlNode = inline ? run : { ...leaf, name: "p", content: [run] };
    pending.owner = replacement;
    this.pending.push(pending);
    this.placeholders.set(replacement, pending);
    this.detached.add(target);
    parent.content.splice(parent.content.indexOf(target), 1, replacement);
    this.parents.set(replacement, parent);
    this.index(replacement);
    return true;
  }
  registerMain(root: XmlNode): void {
    this.roots.set(this.main, root);
    this.index(root);
  }

  finish(
    files: Map<string, Uint8Array>,
    manifest: ContentDocumentManifest,
    word: WordMetadata,
  ): void {
    if (this.order.size) {
      // Batch order is observable in native IDs. Keep equivalent rules together,
      // then emit range markers in their final source order.
      const rank = (item: Pending) => item.rangeBoundary ? Infinity : this.order.get(item) ?? 0;
      this.pending.sort((a, b) => rank(a) - rank(b));
      this.serial = 0;
      for (const item of this.pending) {
        item.id = "native-" + ++this.serial;
        const attrs = this.markerAttributes.get(item);
        if (attrs) attrs["data-word-native-object"] = item.id;
      }
    }
    this.fragmentWriter(files, manifest, word).finish();
  }

  captureSubtree(source: XmlNode): void {
    // Settings outside the editable model still belong to the native package.
    // Capture them directly once, rather than requiring one recovery pass per
    // harmless producer preference or compatibility flag.
    // Unmapped extension attributes on supported Word nodes remain native data.
    const XMLNS = "http://www.w3.org/2000/xmlns/",
      XML = "http://www.w3.org/XML/1998/namespace",
      W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
    const capture = (node: XmlNode): void => {
      if (node.uri === W) {
        const attrs = new Map(
          [...node.attrs].filter(([key]) => {
            const split = key.lastIndexOf(" "),
              uri = key.slice(0, split),
              name = key.slice(split + 1);
            if (
              uri === MC &&
              name === "Ignorable" &&
              (node.attrs.get(key) ?? "")
                .split(/\s+/)
                .filter(Boolean)
                .every((prefix) =>
                  [
                    W,
                    R,
                    WP,
                    MC,
                    W14,
                    "http://schemas.openxmlformats.org/drawingml/2006/main",
                    "http://schemas.openxmlformats.org/drawingml/2006/picture",
                    "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
                    "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
                  ].includes(node.namespaces[prefix] ?? ""),
                )
            )
              return false;
            return (
              (uri &&
                ![W, R, XMLNS, XML].includes(uri) &&
                !(uri === W14 && ["paraId", "textId"].includes(name))) ||
              (uri === W &&
                this.bindings.has(node) &&
                ["p", "r", "tbl", "tr", "tc", "sectPr", "sdt"].includes(node.name))
            );
          }),
        );
        if (attrs.size) {
          let owner: XmlNode | undefined = node;
          while (
            owner &&
            !this.bindings.has(owner) &&
            ![
              "style",
              "styles",
              "settings",
              "numbering",
              "fonts",
              "document",
              "comments",
              "footnotes",
              "endnotes",
            ].includes(owner.name)
          )
            owner = this.parents.get(owner);
          if (owner) {
            const path: string[] = [],
              indices: number[] = [];
            for (
              let current = node === owner ? undefined : this.parents.get(node);
              current && current !== owner;
              current = this.parents.get(current)
            ) {
              path.unshift(current.uri + " " + current.name);
              indices.unshift(this.ordinals.get(current) ?? 0);
            }
            let change: XmlNode | undefined, styleRegion: string | undefined;
            for (
              let current: XmlNode | undefined = node;
              current && current !== owner;
              current = this.parents.get(current)
            ) {
              if (current.uri === W && current.name.endsWith("PrChange") && !change)
                change = current;
              if (current.uri === W && current.name === "tblStylePr")
                styleRegion = current.attrs.get(W + " type");
            }
            this.pending.push({
              ...(styleRegion ? { styleRegion } : {}),
              owner,
              original: { ...node, attrs, content: [] },
              kind: "property",
              path,
              indices,
              propertyIndex: this.ordinals.get(node) ?? 0,
              label: "原生扩展属性 " + node.name,
              id: "native-" + ++this.serial,
              ...(change?.attrs.get(W + " id")
                ? {
                    revisionSourceId: change.attrs.get(W + " id")!,
                    revisionPrevious: change !== node,
                  }
                : {}),
            });
          }
        }
      }
      for (const child of node.content) if (typeof child !== "string") capture(child);
    };
    capture(source);
  }

  private captureGlobals(word: WordMetadata): void {
    for (const root of this.roots.values()) this.captureSubtree(root);
    const writtenSettings = new Set([
      "bordersDoNotSurroundHeader",
      "bordersDoNotSurroundFooter",
      "mirrorMargins",
      "evenAndOddHeaders",
      "defaultTabStop",
      "autoHyphenation",
      "gutterAtTop",
      "trackRevisions",
      "footnotePr",
      "endnotePr",
      ...wordTypographySettings,
    ]);
    for (const root of this.roots.values())
      if (root.uri === W && root.name === "settings")
        for (const item of root.content) {
          if (
            typeof item === "string" ||
            (item.uri === W &&
              (writtenSettings.has(item.name) ||
                (item.name === "updateFields" &&
                  ["0", "false", "off"].includes(item.attrs.get(W + " val") ?? ""))))
          )
            continue;
          const original =
            item.uri === W && item.name === "compat"
              ? {
                  ...item,
                  content: item.content.filter(
                    (child) =>
                      typeof child === "string" ||
                      child.uri !== W ||
                      (!wordCompatibilityNames.some((name) => name === child.name) &&
                        (word.compatibilityMode === undefined ||
                          wordCompatibilityKey(child) !== "compatibilityMode")),
                  ),
                }
              : item;
          if (
            item.name === "compat" &&
            !original.attrs.size &&
            !original.content.some((child) => typeof child !== "string" || child.trim())
          )
            continue;
          this.pending.push({
            owner: root,
            original,
            kind: "property",
            path: [],
            label: "原生设置 " + item.name,
            id: "native-" + ++this.serial,
          });
        }

  }

  /** Streaming IDs are immutable once a source node has been encoded. The
   * relationship/numbering graph is shared across all fragment shards. */
  fragmentWriter(files: Map<string, Uint8Array>, manifest: ContentDocumentManifest, word: WordMetadata,
    stage?: (path: string, bytes: Uint8Array) => void): { capture(item: XmlNode): void; flush(): void; finish(): void } {
    const native: Native = { mainPart: this.main, fragments: [], parts: [], relationships: [] },
      customXml = indexNativeCustomXml(this.original, this.main);
    const customXmlByPart = new Map<string, { storeItemId: string; propertiesPart: string }>();
    for (const item of customXml.values()) customXmlByPart.set(item.sourcePart, item);
    const parts = new Set<string>();
    const seenRelationships = new Set<string>();
    const addRelationship = (
      sourcePart: string,
      rel: { id: string; type: string; target: string; external: boolean },
      root?: true,
    ): void => {
      const key = sourcePart + "\n" + rel.id;
      if (seenRelationships.has(key)) return;
      seenRelationships.add(key);
      native.relationships.push({ sourcePart, ...rel, ...(root ? { root: true } : {}) });
    };
    const add = (bytes: Uint8Array, mime: string): string => {
      const path =
        "assets/native-" +
        (manifest.assets.length + 1) +
        (/(?:\/|\+)xml(?:;|$)/i.test(mime) ? ".xml" : ".bin");
      files.set(path, bytes);
      manifest.assets.push(createTreeAssetDescriptor(path, mime, bytes));
      return path;
    };
    const relationships = (sourcePart: string): void => {
      for (const rel of this.original.relationships(sourcePart).values()) {
        addRelationship(sourcePart, rel);
        if (!rel.external) part(rel.target);
      }
    };
    const part = (sourcePart: string): void => {
      const root = this.roots.get(sourcePart),
        generated =
          (root?.uri === W &&
            [
              "document",
              "styles",
              "settings",
              "numbering",
              "comments",
              "hdr",
              "ftr",
              "footnotes",
              "endnotes",
            ].includes(root.name)) ||
          ["commentsEx", "commentsExtensible", "commentsIds", "people"].includes(root?.name ?? "");
      if (parts.has(sourcePart) || sourcePart === this.main || generated) return;
      parts.add(sourcePart);
      const bytes = this.original.files.get(sourcePart);
      if (!bytes)
        throw new DocumentError("InvalidDocument", "A preserved native dependency is missing.");
      const type = this.original.contentType(sourcePart) ?? "application/octet-stream";
      if (/(?:\/|\+)xml(?:;|$)/i.test(type) || sourcePart.endsWith(".xml"))
        this.original.read(sourcePart);
      const binding = customXmlByPart.get(sourcePart);
      native.parts.push({
        sourcePart,
        assetPath: add(bytes, type),
        contentType: type,
        ...(binding
          ? {
              customXml: {
                storeItemId: binding.storeItemId,
                propertiesPart: binding.propertiesPart,
              },
            }
          : {}),
      });
      relationships(sourcePart);
    };
    const previews = new Map<string, string>();
    const preview = (root: XmlNode): Native["fragments"][number]["preview"] => {
      const fallback =
        root.uri === MC && root.name === "AlternateContent"
          ? root.content.find(
              (node): node is XmlNode =>
                typeof node !== "string" && node.uri === MC && node.name === "Fallback",
            )
          : undefined;
      const nodes: XmlNode[] = [],
        scan = (node: XmlNode): void => {
          nodes.push(node);
          for (const child of node.content) if (typeof child !== "string") scan(child);
        };
      scan(fallback ?? root);
      for (const node of nodes) {
        const id =
          node.attrs.get(R + " embed") ??
          (node.name === "imagedata" ? node.attrs.get(R + " id") : undefined);
        if (!id) continue;
        const relation = this.original.relationships(node.part).get(id);
        if (!relation || relation.external) continue;
        const mime = this.original.contentType(relation.target),
          bytes = this.original.files.get(relation.target);
        if (!mime || !bytes || !["image/png", "image/jpeg", "image/webp"].includes(mime)) continue;
        let assetPath = previews.get(relation.target);
        if (!assetPath) {
          assetPath = add(bytes, mime);
          previews.set(relation.target, assetPath);
        }
        const extent = nodes.find((item) => item.uri === WP && item.name === "extent"),
          width = Number(extent?.attrs.get(" cx")) / 12700,
          height = Number(extent?.attrs.get(" cy")) / 12700;
        return {
          assetPath,
          ...(Number.isFinite(width) && width > 0 ? { width } : {}),
          ...(Number.isFinite(height) && height > 0 ? { height } : {}),
        };
      }
      return undefined;
    };
    const fragmentXml: [string, string][] = [];
    let shard = 0, size = 0;
    const path = () => stage ? `assets/native-fragments-${shard}.json` : "assets/native-fragments.json";
    const rawNumbering = new Map<string, string>();
    let numberingRoot: XmlNode | undefined;
    const preserveNumbering = (
      kind: "num" | "abstractNum" | "numPicBullet",
      id: string,
    ): string | undefined => {
      const key = kind + "\n" + id,
        existing = rawNumbering.get(key);
      if (existing) return existing;
      const path = this.original.related(this.main, "numbering");
      if (!path) return;
      numberingRoot ??= xml(
        this.original.files.get(path)!,
        path,
        this.original.limits,
        this.original.xmlBudget,
      );
      const name =
          kind === "num" ? "numId" : kind === "abstractNum" ? "abstractNumId" : "numPicBulletId",
        source = numberingRoot.content.find(
          (n): n is XmlNode =>
            typeof n !== "string" &&
            n.uri === W &&
            n.name === kind &&
            n.attrs.get(W + " " + name) === id,
        );
      if (!source) return;
      const nativeId = "native-" + ++this.serial;
      rawNumbering.set(key, nativeId);
      this.pending.push({
        original: source,
        kind: "property",
        owner: numberingRoot,
        path: [],
        label: "原生编号定义 " + kind,
        id: nativeId,
      });
      return nativeId;
    };
    const globals = new Set([
      "style",
      "styles",
      "settings",
      "numbering",
      "fonts",
      "document",
      "comments",
      "footnotes",
      "endnotes",
      "commentsEx",
      "commentsExtensible",
      "commentsIds",
      "people",
    ]);
    const flush = () => {
      if (fragmentXml.length) {
        const bytes = encodeUtf8(
          JSON.stringify({
            format: "doffi-word-native-fragments",
            version: 1,
            fragments: Object.fromEntries(fragmentXml),
          }),
        );
        const fragmentAssetPath = path();
        if (stage) stage(fragmentAssetPath, bytes);
        else files.set(fragmentAssetPath, bytes);
        fragmentXml.length = 0;
        shard++;
        size = 0;
        manifest.assets.push((stage ? createAssetDescriptor : createTreeAssetDescriptor)(fragmentAssetPath, "application/json", bytes));
      }
    };
    const consume = (start: number) => {
      for (let index = start; index < this.pending.length; index++) {
        const item = this.pending[index]!;
        this.order.delete(item);
        this.markerAttributes.delete(item);
        // Previous sectPr owners are XML nodes without an independent HTML node.
        // Anchor their complete path at the current bound owner instead of
        // accidentally restoring their children at the document root.
        if (
          item.kind === "property" &&
          item.owner &&
          !this.bindings.has(item.owner) &&
          !globals.has(item.owner.name)
        ) {
          const path: XmlNode[] = [];
          let owner: XmlNode | undefined = item.owner;
          while (owner && !this.bindings.has(owner) && !globals.has(owner.name)) {
            path.unshift(owner);
            owner = this.parents.get(owner);
          }
          if (owner) {
            item.owner = owner;
            item.path = [...path.map((node) => node.uri + " " + node.name), ...item.path];
            item.indices = [
              ...path.map((node) => this.ordinals.get(node) ?? 0),
              ...(item.indices ?? []),
            ];
          }
        }
        const nodeId = item.owner ? this.bindings.get(item.owner) : undefined;
        if (!nodeId && item.kind !== "property")
          throw new DocumentError(
            "InvalidDocument",
            "A native content placeholder is not bound to the document.",
          );
        const assetPath = path(),
          cached = item.kind !== "property" ? preview(item.original) : undefined;
        fragmentXml.push([item.id, serializeXml(item.original, undefined, undefined, { pruneUnusedNamespaces: true })]);
        native.fragments.push({
          nativeId: item.id,
          ...(item.styleRegion ? { styleRegion: item.styleRegion } : {}),
          ...(cached ? { preview: cached } : {}),
          ...(nodeId ? { nodeId } : {}),
          kind: item.kind,
          ...(item.runChild ? { runChild: true } : {}),
          ...(item.rangeBoundary ? { rangeBoundary: true } : {}),
          ...(item.kind !== "property"
            ? { rangeBoundaries: this.rangeIndex.index(item.original) }
            : {}),
          sourcePart: item.original.part,
          assetPath,
          fragmentKey: item.id,
          propertyPath: item.path,
          ...(item.indices
            ? { propertyIndices: item.indices, propertyIndex: item.propertyIndex }
            : {}),
          ownerName: item.owner?.name ?? "document",
          ...(item.owner?.name === "style" && item.owner.attrs.get(W + " styleId")
            ? { styleId: item.owner.attrs.get(W + " styleId")! }
            : {}),
          label: item.label,
          propertyName: item.original.uri + " " + item.original.name,
          ...(item.revisionSourceId
            ? { revisionSourceId: item.revisionSourceId, revisionPrevious: item.revisionPrevious }
            : {}),
        });
        if (stage) {
          size += fragmentXml.at(-1)![1].length;
          if (size >= 1024 * 1024) flush();
        }
        const binding = native.fragments[native.fragments.length - 1]!;
        if (
          item.owner === numberingRoot &&
          ["num", "abstractNum", "numPicBullet"].includes(item.original.name)
        ) {
          binding.numberingKind = item.original.name as "num" | "abstractNum" | "numPicBullet";
          binding.numberingSourceId = item.original.attrs.get(
            W +
              " " +
              (item.original.name === "num"
                ? "numId"
                : item.original.name === "abstractNum"
                  ? "abstractNumId"
                  : "numPicBulletId"),
          )!;
        }
        if (item.kind === "block" && nodeId) {
          const insertion = nativeBlockInsertion(item.original);
          if (insertion) {
            binding.insertionSourceId = insertion.id;
            word.revisions.push({
              nodeId,
              sourceId: insertion.id,
              revisionId: nodeId + "-native-insert",
              kind: "nativeInsert",
              author: insertion.author,
              ...(insertion.date ? { date: insertion.date } : {}),
            });
          }
        }
        binding.fragmentFormat = "json";
        binding.relationshipIds = [];
        Object.assign(binding, nativeSemanticReferences(item.original));
        for (const id of Object.keys(binding.numberingReferences ?? {})) {
          const definition = preserveNumbering("num", id);
          if (definition) binding.numberingReferences![id] = definition;
        }
        if (binding.numberingKind) {
          const collect = (node: XmlNode): void => {
            const kind =
                node.uri === W && node.name === "abstractNumId"
                  ? "abstractNum"
                  : node.uri === W && node.name === "lvlPicBulletId"
                    ? "numPicBullet"
                    : undefined,
              id = node.attrs.get(W + " val");
            if (kind && id) {
              const definition = preserveNumbering(kind, id);
              if (definition) (binding.numberingReferences ??= {})[kind + ":" + id] = definition;
            }
            for (const child of node.content) if (typeof child !== "string") collect(child);
          };
          collect(item.original);
        }
        // Relationships are package-local data; preserving never follows external links.
        const visit = (node: XmlNode): void => {
          for (const [key, id] of node.attrs)
            if (key.startsWith(R + " ")) {
              const rel = this.original.relationships(node.part).get(id);
              if (!rel)
                throw new DocumentError(
                  "InvalidDocument",
                  "A native fragment refers to a missing relationship.",
                );
              if (!binding.relationshipIds!.includes(id)) binding.relationshipIds!.push(id);
              addRelationship(node.part, rel);
              if (!rel.external) part(rel.target);
            }
          for (const child of node.content) if (typeof child !== "string") visit(child);
        };
        visit(item.original);
        binding.dependencyParts = [];
        for (const id of nativeDataBindings(item.original)) {
          const item = customXml.get(id);
          if (!item) continue; // Preserve a genuinely unresolved native binding.
          binding.dependencyParts.push(item.sourcePart);
          part(item.sourcePart);
        }
      }
      this.pending.length = start;
      if (native.fragments.length) word.nativeContent = native;
    };
    const finish = () => {
      this.captureGlobals(word);
      consume(0);
      this.rangeIndex.validate();
      const pairs = new Map<string, string[]>();
      for (const fragment of native.fragments)
        for (const boundary of fragment.rangeBoundaries ?? []) {
          const sides = pairs.get(boundary.rangeId) ?? [];
          sides.push(boundary.side);
          pairs.set(boundary.rangeId, sides);
        }
      for (const sides of pairs.values())
        if (sides.length !== 2 || sides[0] === sides[1])
          throw new DocumentError(
            "InvalidDocument",
            "A preserved native range is unpaired or repeated.",
          );
      flush();
      for (const rel of this.original.relationships(this.main).values()) {
        const short = rel.type.slice(rel.type.lastIndexOf("/") + 1);
        if (!generatedRelationships.has(short)) {
          addRelationship(this.main, rel, true);
          if (!rel.external) part(rel.target);
        }
      }
      if (native.fragments.length || native.parts.length || native.relationships.length) {
        native.identities = [...this.identities.values()];
        word.nativeContent = native;
      }
    };
    return {
      capture: (item: XmlNode) => {
        this.captureSubtree(item);
        consume(this.blockStart);
      },
      flush, finish,
    };
  }
}
