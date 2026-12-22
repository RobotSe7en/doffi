import { sourceAssets } from "./export/source.js";
import { BIB, BIB_STORE_ITEM_ID } from "./docx-bibliography.js";
import { nativeRangeControl, visitNativeRanges } from "./docx-native-ranges.js";
import { NativeWordComments } from "./docx-native-comments.js";
import type { NativeCommentBinding } from "./docx-native-comments.js";
import { wordCompatibilityKey, wordCompatibilityNames } from "./ooxml/word-compatibility.js";
import { wordTypographySettings } from "./ooxml/word-typography.js";
import { sortWordProperties } from "./ooxml/word-property-order.js";
import { sortWordNoteProperties } from "./ooxml/word-note-order.js";
import { NativeDrawingIdentities } from "./docx-native-identities.js";
import { bindingKey, CUSTOM_XML, isolatedStoreItemId } from "./docx-native-custom-xml.js";
import { acceptNativeBlockInsertion, insertNativeBlock } from "./docx-native-revisions.js";
import { sortWordSettings } from "./ooxml/word-settings-order.js";
import { DocumentError, WordNativeFragmentCollectionSchema } from "@doffi/core";
import type { DocumentReadLimits, DeepReadonly, WordMetadata } from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core/internal";
import { decodeUtf8, encodeUtf8 } from "./ooxml/codecs.js";
import { relationshipPartPath } from "./ooxml/opc-paths.js";
import {
  W,
  R,
  MC,
  PKG,
  EMPTY_XML_NAMESPACES,
  deleteXmlAttr,
  mergeXmlNamespaces,
  setXmlAttr,
  xml,
} from "./ooxml/xml.js";
import type { XmlNode } from "./ooxml/xml.js";
import { serializeXml } from "./ooxml/serialize.js";
import { declaration, escapeXml } from "./export/xml.js";
export const NATIVE_MARKER = "urn:doffi:transient:native";
const CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const relPath = relationshipPartPath;
function name(node: XmlNode): string {
  return node.uri + " " + node.name;
}
function merge(target: XmlNode, source: XmlNode): void {
  mergeXmlNamespaces(target, source.namespaces);
  for (const [key, value] of source.attrs)
    setXmlAttr(
      target,
      key,
      key === MC + " Ignorable"
        ? [
            ...new Set(
              [...(target.attrs.get(key) ?? "").split(/\s+/), ...value.split(/\s+/)].filter(
                Boolean,
              ),
            ),
          ].join(" ")
        : value,
    );
  if (source.content.length) target.content.splice(0, target.content.length, ...source.content);
}
/** Reattach residual native data to the just-compiled current source. */
export function restoreDocxNative(
  model: Pick<ContentDocumentModel, "snapshot">,
  generated: ReadonlyMap<string, Uint8Array>,
  limits: DocumentReadLimits,
  commentBindings: readonly NativeCommentBinding[] = [],
  unexportedNativeRevisionIds: string[] = [],
  sourceFilesInput?: Pick<ReadonlyMap<string, Uint8Array>, "get">,
  preParsedXml?: ReadonlyMap<string, { readonly root: XmlNode; readonly nodes: number }>,
  stream?: {
    readonly occupied?: { files: number; bytes: number; nodes: number };
    readonly reserved?: { drawing: ReadonlySet<string>; word: ReadonlyMap<string, ReadonlySet<string>> };
    readonly mini?: (root: XmlNode) => void;
    readonly inspect?: (root: XmlNode) => void;
    readonly shards?: Map<string, Record<string, string>>;
  },
): ReadonlyMap<string, Uint8Array> {
  const snapshot = model.snapshot(),
    metadata = snapshot.metadata,
    word = metadata.word,
    native = word?.nativeContent,
    mappedTypography = word?.typography !== undefined,
    mappedCompatibility = new Set<string>(
      wordCompatibilityNames.filter((name) => word?.[name] !== undefined),
    );
  if (word?.compatibilityMode !== undefined) mappedCompatibility.add("compatibilityMode");
  if (!native) return generated;
  const files = new Map(generated),
    sourceFiles = sourceFilesInput ?? sourceAssets(model as ContentDocumentModel);
  const budget = { nodes: stream?.occupied?.nodes ?? 0 },
    parsed = new Map<string, XmlNode>(),
    dirtyParts = new Set<string>();
  const read = (bytes: Uint8Array, path: string): XmlNode => xml(bytes, path, limits, budget);
  const fragmentAssets = new Map<string, XmlNode>();
  const fragmentEntries = new Map<string, Map<string, XmlNode>>();
  const jsonFragments = stream?.shards ?? new Map<string, Record<string, string>>();
  const readFragment = (fragment: (typeof native.fragments)[number]): XmlNode => {
    if (fragment.fragmentFormat === "json") {
      let entries = jsonFragments.get(fragment.assetPath);
      if (!entries) {
        const bytes = sourceFiles.get(fragment.assetPath);
        if (!bytes)
          throw new DocumentError("AssetUnavailable", "A native fragment collection is missing.");
        let value: unknown;
        try {
          value = JSON.parse(decodeUtf8(bytes));
        } catch {
          throw new DocumentError(
            "InvalidDocument",
            "The native fragment collection is malformed.",
          );
        }
        const collection = WordNativeFragmentCollectionSchema.safeParse(value);
        if (!collection.success || Object.keys(collection.data.fragments).length > limits.maxNodes)
          throw new DocumentError("InvalidDocument", "The native fragment collection is invalid.");
        entries = collection.data.fragments;
        jsonFragments.set(fragment.assetPath, entries);
      }
      const source =
        fragment.fragmentKey && Object.hasOwn(entries, fragment.fragmentKey)
          ? entries[fragment.fragmentKey]
          : undefined;
      if (source === undefined)
        throw new DocumentError(
          "InvalidDocument",
          "The native fragment collection entry is missing.",
        );
      const key = fragment.assetPath + "\n" + fragment.fragmentKey;
      let root = fragmentAssets.get(key);
      if (!root) {
        root = read(encodeUtf8(source), fragment.assetPath);
        fragmentAssets.set(key, root);
      }
      return root;
    }
    let root = fragmentAssets.get(fragment.assetPath);
    if (!root) {
      const bytes = sourceFiles.get(fragment.assetPath);
      if (!bytes) throw new DocumentError("AssetUnavailable", "A native fragment is missing.");
      root = read(bytes, fragment.assetPath);
      fragmentAssets.set(fragment.assetPath, root);
    }
    if (!fragment.fragmentKey) return root;
    let entries = fragmentEntries.get(fragment.assetPath);
    if (!entries) {
      entries = new Map();
      for (const item of root.content)
        if (
          typeof item !== "string" &&
          item.uri === "urn:doffi:word:native-fragments" &&
          item.name === "item"
        ) {
          const key = item.attrs.get(" id"),
            child = item.content.find((node): node is XmlNode => typeof node !== "string");
          if (!key || !child || entries.has(key))
            throw new DocumentError(
              "InvalidDocument",
              "The native fragment collection is invalid.",
            );
          entries.set(key, child);
        }
      fragmentEntries.set(fragment.assetPath, entries);
    }
    const node = entries.get(fragment.fragmentKey);
    if (!node)
      throw new DocumentError("InvalidDocument", "A native fragment collection entry is missing.");
    return node;
  };
  const nodeParts = new Map<string, { path: string; name: string }[]>();
  const compiledNodeIds = new WeakMap<XmlNode, string>();
  const commentReferenceParts = new Set<string>();
  for (const [path, bytes] of files)
    if (path.endsWith(".xml") && path !== "[Content_Types].xml") {
      const preParsed = preParsedXml?.get(path);
      let root: XmlNode;
      if (preParsed) {
        budget.nodes += preParsed.nodes;
        if (budget.nodes > limits.maxNodes)
          throw new DocumentError(
            "ResourceLimitExceeded",
            "XML exceeds the configured node or depth budget.",
          );
        root = preParsed.root;
      } else {
        root = read(bytes, path);
      }
      parsed.set(path, root);
      for (const uri of Object.values(root.namespaces)) {
        if (uri === NATIVE_MARKER) {
          dirtyParts.add(path);
          break;
        }
      }
      const scan = (node: XmlNode): void => {
        if (node.attrs.size > 0) {
          if (node.attrs.has(NATIVE_MARKER + " comment-reference")) {
            commentReferenceParts.add(path);
          }
          const nodeAttr = node.attrs.get(NATIVE_MARKER + " node");
          if (nodeAttr) {
            let locations = nodeParts.get(nodeAttr);
            if (!locations) {
              locations = [];
              nodeParts.set(nodeAttr, locations);
            }
            locations.push({ path, name: node.name });
            compiledNodeIds.set(node, nodeAttr);
          }
          const containerAttr = node.attrs.get(NATIVE_MARKER + " container");
          if (containerAttr) {
            let locations = nodeParts.get(containerAttr);
            if (!locations) {
              locations = [];
              nodeParts.set(containerAttr, locations);
            }
            locations.push({ path, name: node.name });
            compiledNodeIds.set(node, containerAttr);
          }
        }
        const content = node.content;
        for (let i = 0, len = content.length; i < len; i++) {
          const item = content[i]!;
          if (typeof item !== "string") scan(item);
        }
      };
      scan(root);
    }
  const rawDefinitions = native.fragments.filter((f) => f.numberingKind),
    numberingIds = new Map<string, string>();
  let numberingPart = [...parsed].find(
    ([, root]) => root.uri === W && root.name === "numbering",
  )?.[0];
  if (rawDefinitions.length && !numberingPart) {
    numberingPart = "word/numbering.xml";
    parsed.set(numberingPart, {
      name: "numbering",
      uri: W,
      attrs: new Map(),
      namespaces: EMPTY_XML_NAMESPACES,
      content: [],
      part: numberingPart,
    });
    dirtyParts.add(numberingPart);
  }
  for (const kind of ["num", "abstractNum", "numPicBullet"] as const) {
    const attribute =
        W +
        " " +
        (kind === "num" ? "numId" : kind === "abstractNum" ? "abstractNumId" : "numPicBulletId"),
      root = numberingPart ? parsed.get(numberingPart)! : undefined,
      used = new Set(
        root?.content.flatMap((n) =>
          typeof n === "string" || n.name !== kind ? [] : [n.attrs.get(attribute)],
        ) ?? [],
      );
    let next = kind === "num" ? 1 : 0;
    for (const f of rawDefinitions.filter((f) => f.numberingKind === kind)) {
      while (used.has(String(next))) next++;
      numberingIds.set(f.nativeId, String(next));
      used.add(String(next++));
    }
  }
  const parsedByRootName = new Map<string, string>();
  for (const [path, root] of parsed) {
    if (!parsedByRootName.has(root.name)) parsedByRootName.set(root.name, path);
  }
  const rootNames: Readonly<Record<string, string>> = {
    comments: "comments",
    footnotes: "footnotes",
    endnotes: "endnotes",
    settings: "settings",
    style: "styles",
    styles: "styles",
    numbering: "numbering",
    fonts: "fonts",
    commentsEx: "commentsEx",
    commentsExtensible: "commentsExtensible",
    commentsIds: "commentsIds",
    people: "people",
  };
  const partMap = new Map<string, string>([[native.mainPart, "word/document.xml"]]);
  // The first-party bibliography compiler owns this datastore identity. Reuse
  // its current part instead of retaining a second stale copy on every reopen.
  const compiledBibliographyParts = new Set<string>();
  if (word?.bibliography) {
    const generatedItem = [...parsed].find(([,root])=>root.uri===BIB&&root.name==="Sources")?.[0];
    const generatedProps = [...parsed].find(([,root])=>root.uri===CUSTOM_XML&&root.name==="datastoreItem"&&bindingKey(root.attrs.get(CUSTOM_XML+" itemID")??"")===bindingKey(BIB_STORE_ITEM_ID))?.[0];
    if(generatedItem&&generatedProps) for(const part of native.parts){
      if(!part.customXml||bindingKey(part.customXml.storeItemId)!==bindingKey(BIB_STORE_ITEM_ID))continue;
      const bytes=sourceFiles.get(part.assetPath);if(!bytes)continue;const root=read(bytes,part.sourcePart);
      if(root.uri!==BIB||root.name!=="Sources")continue;
      partMap.set(part.sourcePart,generatedItem);compiledBibliographyParts.add(part.sourcePart);
      if(part.customXml.propertiesPart){partMap.set(part.customXml.propertiesPart,generatedProps);compiledBibliographyParts.add(part.customXml.propertiesPart);}
    }
  }

  for (const fragment of native.fragments) {
    const locations = fragment.nodeId ? nodeParts.get(fragment.nodeId) : undefined;
    const mapped =
      locations?.find((location) => location.name === fragment.ownerName)?.path ??
      locations?.[0]?.path;
    if (mapped) partMap.set(fragment.sourcePart, mapped);
    else if (fragment.kind === "property" && !fragment.nodeId) {
      const rootName = rootNames[fragment.ownerName];
      const targetPath = rootName ? parsedByRootName.get(rootName) : undefined;
      if (targetPath) partMap.set(fragment.sourcePart, targetPath);
    }
  }
  const relsBySourcePart = new Map<string, (typeof native.relationships)[number][]>();
  const relByKey = new Map<string, (typeof native.relationships)[number]>();
  for (const relation of native.relationships) {
    let list = relsBySourcePart.get(relation.sourcePart);
    if (!list) {
      list = [];
      relsBySourcePart.set(relation.sourcePart, list);
    }
    list.push(relation);
    const key = relation.sourcePart + "\n" + relation.id;
    if (!relByKey.has(key)) relByKey.set(key, relation);
  }
  const requiredParts = new Set<string>(),
    requiredRelations = new Set<string>();
  const requirePart = (part: string): void => {
    if (requiredParts.has(part)) return;
    requiredParts.add(part);
    for (const relation of relsBySourcePart.get(part) ?? []) requireRelation(part, relation.id);
  };
  const requireRelation = (part: string, id: string): void => {
    const key = part + "\n" + id;
    if (requiredRelations.has(key)) return;
    const relation = relByKey.get(key);
    if (!relation) return;
    requiredRelations.add(key);
    if (!relation.external) {
      requirePart(relation.target);
    }
  };
  for (const relation of native.relationships)
    if (relation.root && !compiledBibliographyParts.has(relation.target)) requireRelation(relation.sourcePart, relation.id);
  for (const fragment of native.fragments) {
    for (const part of fragment.dependencyParts ?? []) requirePart(part);
    const root = readFragment(fragment);
    const collect = (node: XmlNode): void => {
      for (const [key, value] of node.attrs)
        if (key.startsWith(R + " ")) requireRelation(fragment.sourcePart, value);
      for (const child of node.content) if (typeof child !== "string") collect(child);
    };
    collect(root);
  }
  const retained = native.parts.filter(
    (part) => requiredParts.has(part.sourcePart) && !partMap.has(part.sourcePart),
  );
  retained.forEach((part, index) =>
    partMap.set(
      part.sourcePart,
      "word/preserved/part-" + (index + 1) + (part.sourcePart.match(/\.[^.\/]+$/)?.[0] ?? ".bin"),
    ),
  );
  const relationMaps = new Map<string, Map<string, string>>();
  const relationRoots = new Map<string, XmlNode>();
  const relationshipRoot = (part: string): XmlNode => {
    let root = relationRoots.get(part);
    if (!root) {
      const bytes = files.get(relPath(part));
      root = bytes
        ? read(bytes, relPath(part))
        : {
            name: "Relationships",
            uri: PKG,
            attrs: new Map(),
            namespaces: {},
            content: [],
            part: relPath(part),
          };
      relationRoots.set(part, root);
    }
    return root;
  };
  for (const rel of native.relationships) {
    if (compiledBibliographyParts.has(rel.sourcePart) || compiledBibliographyParts.has(rel.target)) continue;
    if (!requiredRelations.has(rel.sourcePart + "\n" + rel.id)) continue;
    const outputPart = partMap.get(rel.sourcePart);
    if (!outputPart) continue;
    const target = rel.external ? rel.target : partMap.get(rel.target);
    if (!target) continue;
    const root = relationshipRoot(outputPart),
      relations = root.content.filter((n): n is XmlNode => typeof n !== "string");
    const resolved = rel.external ? target : "/" + target;
    const same = relations.find(
      (n) =>
        n.attrs.get(" Type") === rel.type &&
        n.attrs.get(" Target") === resolved &&
        (n.attrs.get(" TargetMode") === "External") === rel.external,
    );
    let id = same?.attrs.get(" Id");
    if (!id) {
      const used = new Set(relations.map((n) => n.attrs.get(" Id")));
      id = rel.id;
      for (let serial = 1; used.has(id); serial++) id = "nativeRel" + serial;
      root.content.push({
        name: "Relationship",
        uri: PKG,
        attrs: new Map([
          [" Id", id],
          [" Type", rel.type],
          [" Target", resolved],
          ...(rel.external ? ([[" TargetMode", "External"]] as [string, string][]) : []),
        ]),
        namespaces: {},
        content: [],
        part: relPath(outputPart),
      });
    }
    let mapping = relationMaps.get(rel.sourcePart);
    if (!mapping) {
      mapping = new Map();
      relationMaps.set(rel.sourcePart, mapping);
    }
    mapping.set(rel.id, id);
  }
  for (const part of retained) {
    if (!part.customXml) continue;
    const root = relationshipRoot("word/document.xml"),
      target = "/" + partMap.get(part.sourcePart)!,
      type = R + "/customXml";
    if (
      root.content.some(
        (n) =>
          typeof n !== "string" &&
          n.attrs.get(" Type") === type &&
          n.attrs.get(" Target") === target,
      )
    )
      continue;
    const ids = new Set(
      root.content.flatMap((n) => (typeof n === "string" ? [] : [n.attrs.get(" Id")])),
    );
    let id = "nativeCustomXml";
    for (let at = 1; ids.has(id); at++) id = "nativeCustomXml" + at;
    root.content.push({
      name: "Relationship",
      uri: PKG,
      attrs: new Map([
        [" Id", id],
        [" Type", type],
        [" Target", target],
      ]),
      namespaces: {},
      content: [],
      part: relPath("word/document.xml"),
    });
  }
  if (rawDefinitions.length && numberingPart) {
    const root = relationshipRoot("word/document.xml"),
      type = R + "/numbering";
    if (!root.content.some((n) => typeof n !== "string" && n.attrs.get(" Type") === type)) {
      const ids = new Set(
        root.content.flatMap((n) => (typeof n === "string" ? [] : [n.attrs.get(" Id")])),
      );
      let id = "nativeNumbering";
      for (let at = 1; ids.has(id); at++) id = "nativeNumbering" + at;
      root.content.push({
        name: "Relationship",
        uri: PKG,
        attrs: new Map([
          [" Id", id],
          [" Type", type],
          [" Target", "/" + numberingPart],
        ]),
        namespaces: {},
        content: [],
        part: relPath("word/document.xml"),
      });
    }
  }
  const nativeComments = new NativeWordComments(commentBindings);
  const drawingIdentities = new NativeDrawingIdentities(
    native,
    parsed.values(),
    word!.revisions.map((_, i) => String(i)), stream?.reserved,
  );
  const customXmlPartsByKey = new Map<string, (typeof native.parts)[number][]>();
  const customXmlPropsByPart = new Map<string, (typeof native.parts)[number]>();
  for (const part of native.parts) {
    if (part.customXml) {
      const k = bindingKey(part.customXml.storeItemId);
      let list = customXmlPartsByKey.get(k);
      if (!list) {
        list = [];
        customXmlPartsByKey.set(k, list);
      }
      list.push(part);
      if (part.customXml.propertiesPart && part.customXml.copiedStoreItemId) {
        customXmlPropsByPart.set(part.customXml.propertiesPart, part);
      }
    }
  }
  const numberingIndexById = new Map<string, number>();
  for (let i = 0; i < word!.numbering.length; i++) {
    numberingIndexById.set(word!.numbering[i]!.numberingId, i);
  }
  const nativeInsertRevisionByNodeId = new Map<
    string,
    { revision: NonNullable<typeof word>["revisions"][number]; index: number }
  >();
  for (let i = 0; i < word!.revisions.length; i++) {
    const rev = word!.revisions[i]!;
    if (rev.kind === "nativeInsert" && !nativeInsertRevisionByNodeId.has(rev.nodeId)) {
      nativeInsertRevisionByNodeId.set(rev.nodeId, { revision: rev, index: i });
    }
  }
  const sectionByRootId = new Map<string, NonNullable<typeof metadata.sections>[number]>();
  for (const section of metadata.sections ?? []) {
    sectionByRootId.set(section.rootNodeId, section);
  }
  const bindingId = (fragment: (typeof native.fragments)[number], id: string): string => {
    const candidates = customXmlPartsByKey.get(bindingKey(id));
    const item = candidates?.find((part) => fragment.dependencyParts?.includes(part.sourcePart));
    return (
      item?.customXml?.copiedStoreItemId ??
      item?.customXml?.storeItemId ??
      // Packages predating the indirect index retain their original binding.
      (fragment.dependencyParts === undefined ? id : isolatedStoreItemId(fragment.sourcePart, id))
    );
  };
  let hasNonPropertyFragment = false;
  const nativeRangeIds = new Map<string, string>();
  const fragmentXml = (
    fragment: DeepReadonly<NonNullable<WordMetadata["nativeContent"]>["fragments"][number]>,
  ): XmlNode => {
    const copy = (node: XmlNode): XmlNode => ({
      ...node,
      attrs: node.attrs.size > 0 ? new Map(node.attrs) : node.attrs,
      content: node.content.map((item) => (typeof item === "string" ? item : copy(item))),
    });
    let root = copy(readFragment(fragment));
    stream?.inspect?.(root);
    const mapping = relationMaps.get(fragment.sourcePart);
    if (fragment.rangeBoundaries) {
      let at = 0;
      const removed = new WeakSet<XmlNode>(),
        handled = new WeakSet<XmlNode>();
      visitNativeRanges(root, (node) => {
        const control = nativeRangeControl(node);
        if (!control) return;
        handled.add(node);
        const boundary = fragment.rangeBoundaries![at++];
        if (
          !boundary ||
          boundary.family !== control.family ||
          boundary.sourceId !== control.sourceId ||
          boundary.side !== control.side
        )
          throw new DocumentError(
            "InvalidDocument",
            "A native range index does not match its fragment.",
          );
        if (boundary.active === false) removed.add(node);
        else {
          let id = nativeRangeIds.get(boundary.rangeId);
          if (id === undefined) {
            id = String(nativeRangeIds.size);
            nativeRangeIds.set(boundary.rangeId, id);
          }
          setXmlAttr(node, W + " id", id);
        }
      });
      // Unselected compatibility branches can repeat the same logical control.
      // Keep their outside pairing consistent without counting them twice.
      visitNativeRanges(
        root,
        (node) => {
          if (handled.has(node)) return;
          const control = nativeRangeControl(node);
          if (!control) return;
          const boundary = fragment.rangeBoundaries!.find(
            (b) =>
              b.family === control.family &&
              b.sourceId === control.sourceId &&
              b.side === control.side,
          );
          if (!boundary) return;
          if (boundary.active === false) removed.add(node);
          else setXmlAttr(node, W + " id", nativeRangeIds.get(boundary.rangeId)!);
        },
        true,
      );
      if (at !== fragment.rangeBoundaries.length)
        throw new DocumentError("InvalidDocument", "A native range index is incomplete.");
      const prune = (node: XmlNode): void => {
        for (let i = node.content.length - 1; i >= 0; i--) {
          const child = node.content[i]!;
          if (typeof child === "string") continue;
          if (removed.has(child)) node.content.splice(i, 1);
          else prune(child);
        }
      };
      if (removed.has(root)) root = { ...root, uri: W, name: "r", attrs: new Map(), content: [] };
      else prune(root);
    }
    if (fragment.insertionSourceId) acceptNativeBlockInsertion(root, fragment.insertionSourceId);
    drawingIdentities.mark(root, fragment.sourcePart, fragment.nativeId);
    if (fragment.kind !== "property") {
      hasNonPropertyFragment = true;
      nativeComments.restore(root, fragment.nodeId);
    }
    if (fragment.currentRunPropertiesOnly && root.uri === W && root.name === "rPr")
      root.content.splice(
        0,
        root.content.length,
        ...root.content.filter(
          (child) =>
            typeof child === "string" ||
            child.uri !== W ||
            !["ins", "del", "moveFrom", "moveTo", "rPrChange"].includes(child.name),
        ),
      );
    const rewrite = (node: XmlNode): void => {
      if (fragment.numberingKind && node === root) {
        const attr =
          W +
          " " +
          (fragment.numberingKind === "num"
            ? "numId"
            : fragment.numberingKind === "abstractNum"
              ? "abstractNumId"
              : "numPicBulletId");
        setXmlAttr(node, attr, numberingIds.get(fragment.nativeId)!);
      }
      if (node.uri === W) {
        const value = node.attrs.get(W + " val");
        if (
          value &&
          (node.name === "pStyle" || node.name === "rStyle" || node.name === "tblStyle") &&
          fragment.styleReferences?.[value]
        )
          setXmlAttr(node, W + " val", fragment.styleReferences[value]!);
        const referenceKey =
            value &&
            (node.name === "abstractNumId"
              ? "abstractNum:" + value
              : node.name === "lvlPicBulletId"
                ? "numPicBullet:" + value
                : node.name === "numId"
                  ? value
                  : undefined),
          reference = referenceKey ? fragment.numberingReferences?.[referenceKey] : undefined;
        if (reference) {
          const rawId = numberingIds.get(reference);
          if (rawId !== undefined) setXmlAttr(node, W + " val", rawId);
          else {
            const index = numberingIndexById.get(reference);
            if (index === undefined)
              throw new DocumentError(
                "ExportFailed",
                "A preserved native numbering definition is missing.",
              );
            setXmlAttr(node, W + " val", String(index + 1));
          }
        }
      }
      if (node.uri === W && node.name === "dataBinding") {
        const id = node.attrs.get(W + " storeItemID");
        if (id) setXmlAttr(node, W + " storeItemID", bindingId(fragment, id));
      }
      if (node.attrs.size > 0 && mapping) {
        for (const [key, value] of node.attrs)
          if (key.startsWith(R + " ") && mapping.has(value))
            setXmlAttr(node, key, mapping.get(value)!);
      }
      const content = node.content;
      for (let i = 0, len = content.length; i < len; i++) {
        const item = content[i]!;
        if (typeof item !== "string") rewrite(item);
      }
    };
    rewrite(root);
    if (fragment.kind === "block" && fragment.nodeId) {
      const entry = nativeInsertRevisionByNodeId.get(fragment.nodeId);
      if (
        entry &&
        !insertNativeBlock(root, {
          id: String(entry.index),
          author: entry.revision.author ?? "",
          ...(entry.revision.date ? { date: entry.revision.date } : {}),
        })
      )
        unexportedNativeRevisionIds.push(entry.revision.revisionId ?? entry.revision.nodeId);
    }
    return root;
  };
  const restored = new Set<string>();
  const byNode = new Map<string, (typeof native.fragments)[number][]>();
  const objectByNativeId = new Map<string, (typeof native.fragments)[number]>();
  const unownedByOutputPart = new Map<string, (typeof native.fragments)[number][]>();
  for (const fragment of native.fragments) {
    if (fragment.kind !== "property" && !objectByNativeId.has(fragment.nativeId)) {
      objectByNativeId.set(fragment.nativeId, fragment);
    }
    if (fragment.nodeId) {
      let list = byNode.get(fragment.nodeId);
      if (!list) {
        list = [];
        byNode.set(fragment.nodeId, list);
      }
      list.push(fragment);
    } else if (fragment.kind === "property") {
      const outPath = partMap.get(fragment.sourcePart);
      if (outPath) {
        let list = unownedByOutputPart.get(outPath);
        if (!list) {
          list = [];
          unownedByOutputPart.set(outPath, list);
        }
        list.push(fragment);
      }
    }
  }
  const mergeProperty = (target: XmlNode, original: XmlNode): void => {
    if (
      target.uri === W &&
      (wordTypographySettings.some((name) => name === target.name) ||
        ["overflowPunct", "topLinePunct", "doNotWrapTextWithPunct"].includes(target.name))
    ) {
      // Older document packages may still carry the whole declaration as a
      // residual. Keep extension attributes, with the compiled value taking precedence.
      for (const key of [W + " val", W + " lang"])
        if (target.attrs.has(key)) deleteXmlAttr(original, key);
    }
    if (target.uri === W && target.name === "compat" && mappedCompatibility.size)
      original.content.splice(
        0,
        original.content.length,
        ...target.content.filter(
          (child) =>
            typeof child !== "string" &&
            child.uri === W &&
            mappedCompatibility.has(wordCompatibilityKey(child)),
        ),
        ...original.content.filter(
          (child) =>
            typeof child === "string" ||
            child.uri !== W ||
            !mappedCompatibility.has(wordCompatibilityKey(child)),
        ),
      );
    merge(target, original);
  };
  const currentNoteProperties = (
    original: XmlNode,
    compiled: XmlNode | undefined,
    fragment: (typeof native.fragments)[number],
  ): void => {
    const compiledId = compiled ? compiledNodeIds.get(compiled) : undefined;
    const section =
      (compiledId ? sectionByRootId.get(compiledId) : undefined) ??
      (fragment.nodeId ? sectionByRootId.get(fragment.nodeId) : undefined);
    const patch = (
      raw: XmlNode,
      current: XmlNode | undefined,
      kind: "footnote" | "endnote",
    ): void => {
      const options = fragment.nodeId
        ? section?.[kind === "footnote" ? "footnoteOptions" : "endnoteOptions"]
        : word?.[kind === "footnote" ? "footnoteOptions" : "endnoteOptions"];
      if (!options) return;
      const names = new Set(
        Object.entries({
          pos: options.position,
          numFmt: options.format,
          numStart: options.start,
          numRestart: options.restart,
        })
          .filter(([, value]) => value !== undefined)
          .map(([name]) => name),
      );
      if (!names.size) return;
      if (raw.name === kind + "Pr") {
        raw.content.splice(
          0,
          raw.content.length,
          ...(current?.content ?? []).filter(
            (node) => typeof node !== "string" && node.uri === W && names.has(node.name),
          ),
          ...raw.content.filter(
            (node) => typeof node === "string" || node.uri !== W || !names.has(node.name),
          ),
        );
      } else if (names.has(raw.name)) deleteXmlAttr(raw, W + " val");
    };
    if (original.uri !== W) return;
    if (original.name === "sectPr") {
      for (const kind of ["footnote", "endnote"] as const) {
        const raw = original.content.find(
            (node): node is XmlNode =>
              typeof node !== "string" && node.uri === W && node.name === kind + "Pr",
          ),
          current = compiled?.content.find(
            (node): node is XmlNode =>
              typeof node !== "string" && node.uri === W && node.name === kind + "Pr",
          );
        if (raw) patch(raw, current, kind);
        else if (section?.[kind === "footnote" ? "footnoteOptions" : "endnoteOptions"] && current) {
          const predecessors = [
            "headerReference",
            "footerReference",
            ...(kind === "endnote" ? ["footnotePr"] : []),
          ];
          let index = 0;
          for (const [slot, node] of original.content.entries())
            if (typeof node !== "string" && node.uri === W && predecessors.includes(node.name))
              index = slot + 1;
          original.content.splice(index, 0, current);
        }
      }
      if (section?.noEndnote !== undefined) {
        const current =
          compiled?.content.filter(
            (node) => typeof node !== "string" && node.uri === W && node.name === "noEndnote",
          ) ?? [];
        let replaced = false;
        for (let index = original.content.length - 1; index >= 0; index--) {
          const child = original.content[index]!;
          if (typeof child !== "string" && child.uri === W && child.name === "noEndnote") {
            original.content.splice(index, 1, ...current);
            replaced = true;
          }
        }
        if (!replaced) {
          const trailing = [
              "titlePg",
              "textDirection",
              "bidi",
              "rtlGutter",
              "docGrid",
              "printerSettings",
              "sectPrChange",
            ],
            index = original.content.findIndex(
              (node) => typeof node !== "string" && node.uri === W && trailing.includes(node.name),
            );
          original.content.splice(index < 0 ? original.content.length : index, 0, ...current);
        }
      }
      const history = compiled?.content.find(
        (node): node is XmlNode =>
          typeof node !== "string" && node.uri === W && node.name === "sectPrChange",
      );
      if (
        history &&
        !original.content.some(
          (node) => typeof node !== "string" && node.uri === W && node.name === "sectPrChange",
        )
      )
        original.content.push(history);
    } else
      for (const kind of ["footnote", "endnote"] as const)
        if (original.name === kind + "Pr" || fragment.propertyPath.includes(W + " " + kind + "Pr"))
          patch(original, compiled, kind);
  };
  const mappedRunProperties = new Set([
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "color",
    "spacing",
    "sz",
    "szCs",
    "highlight",
    "u",
    "bdr",
    "vertAlign",
    "lang",
    "shd",
    "kern",
    "snapToGrid",
    "vanish",
    "position",
    "em",
    "w",
  ]);
  const applyProperty = (
    root: XmlNode,
    fragment: (typeof native.fragments)[number],
    previous = false,
    resetRun = false,
  ): void => {
    restored.add(fragment.nativeId);
    let target = root;
    for (const [index, path] of fragment.propertyPath.entries()) {
      let next = target.content.filter(
        (n): n is XmlNode =>
          typeof n !== "string" &&
          name(n) === path &&
          (path === W + " tblStylePr" && fragment.styleRegion
            ? n.attrs.get(W + " type") === fragment.styleRegion
            : true),
      )[
        path === W + " tblStylePr" && fragment.styleRegion
          ? 0
          : (fragment.propertyIndices?.[index] ?? 0)
      ];
      if (!next) {
        const split = path.lastIndexOf(" ");
        next = {
          uri: path.slice(0, split),
          name: path.slice(split + 1),
          attrs: new Map(),
          namespaces: {},
          content: [],
          part: root.part,
        };
        if (path === W + " tblStylePr" && fragment.styleRegion)
          setXmlAttr(next, W + " type", fragment.styleRegion);
        target.content.unshift(next);
      }
      target = next;
    }
    const original = fragmentXml(fragment);
    if (
      resetRun &&
      !fragment.revisionPrevious &&
      fragment.propertyPath.length <= 1 &&
      original.uri === W
    ) {
      if (original.name === "rPr") {
        const compiled =
          target.name === "rPr"
            ? target
            : target.content.find(
                (child): child is XmlNode =>
                  typeof child !== "string" && child.uri === W && child.name === "rPr",
              );
        const current = compiled?.content ?? [],
          claims = new Set(
            current
              .filter(
                (child): child is XmlNode =>
                  typeof child !== "string" && child.name !== "rPrChange",
              )
              .map(name),
          );
        const unknown = original.content.filter(
          (child) =>
            typeof child === "string" ||
            ((child.uri !== W ||
              (!mappedRunProperties.has(child.name) && child.name !== "rPrChange")) &&
              !claims.has(name(child))),
        );
        const compiledHistory = current.filter(
            (child) => typeof child !== "string" && child.uri === W && child.name === "rPrChange",
          ),
          history = compiledHistory.length
            ? compiledHistory
            : original.content.filter(
                (child) =>
                  typeof child !== "string" && child.uri === W && child.name === "rPrChange",
              );
        original.content.splice(
          0,
          original.content.length,
          ...current.filter(
            (child) =>
              typeof child === "string" || !(child.uri === W && child.name === "rPrChange"),
          ),
          ...unknown,
          ...history,
        );
      } else if (fragment.propertyPath[0] === W + " rPr" && mappedRunProperties.has(original.name))
        return;
    }
    if (mappedCompatibility.size && original.uri === W) {
      if (original.name === "compat")
        original.content.splice(
          0,
          original.content.length,
          ...original.content.filter(
            (child) =>
              typeof child === "string" ||
              child.uri !== W ||
              !mappedCompatibility.has(wordCompatibilityKey(child)),
          ),
        );
      else if (
        mappedCompatibility.has(wordCompatibilityKey(original)) &&
        (original.name !== "doNotWrapTextWithPunct" || original.attrs.has(W + " val")) &&
        fragment.propertyPath.some((path) => path === W + " compat")
      )
        return;
    }
    if (original.name === "tblStylePr" && fragment.styleRegion && !original.attrs.has(W + " type"))
      setXmlAttr(original, W + " type", fragment.styleRegion);
    if (!previous && !fragment.revisionPrevious)
      currentNoteProperties(
        original,
        name(original) === name(target)
          ? target
          : target.content.find(
              (node): node is XmlNode => typeof node !== "string" && name(node) === name(original),
            ),
        fragment,
      );
    if (name(original) === name(target)) mergeProperty(target, original);
    else {
      const current = target.content.filter(
        (n): n is XmlNode =>
          typeof n !== "string" &&
          name(n) === name(original) &&
          (original.name === "tblStylePr" && fragment.styleRegion
            ? n.attrs.get(W + " type") === fragment.styleRegion
            : true),
      )[original.name === "tblStylePr" && fragment.styleRegion ? 0 : (fragment.propertyIndex ?? 0)];
      if (current) mergeProperty(current, original);
      else if (
        !(
          mappedTypography &&
          target.name === "settings" &&
          original.uri === W &&
          wordTypographySettings.some((name) => name === original.name)
        )
      )
        target.content.push(original);
    }
  };
  let currentPartDirty = false;
  const apply = (root: XmlNode): XmlNode => {
    let beforeSource: string | undefined;
    let beforeProperty: string | undefined;
    let beforeReset = false;
    let resetRun = false;
    let id: string | undefined;
    let object: string | undefined;
    let container: string | undefined;
    if (root.attrs.size > 0) {
      beforeSource = root.attrs.get(NATIVE_MARKER + " before-source");
      beforeProperty = root.attrs.get(NATIVE_MARKER + " before-property");
      beforeReset = root.attrs.get(NATIVE_MARKER + " before-reset") === "1";
      const d1 = deleteXmlAttr(root, NATIVE_MARKER + " before-reset");
      const d2 = deleteXmlAttr(root, NATIVE_MARKER + " before-source");
      const d3 = deleteXmlAttr(root, NATIVE_MARKER + " before-property");
      if (d1 || d2 || d3) currentPartDirty = true;
      resetRun = root.attrs.get(NATIVE_MARKER + " reset-run") === "1";
      if (deleteXmlAttr(root, NATIVE_MARKER + " reset-run")) currentPartDirty = true;
      id = root.attrs.get(NATIVE_MARKER + " node");
      object = root.attrs.get(NATIVE_MARKER + " object");
      container = root.attrs.get(NATIVE_MARKER + " container");
    }
    if (beforeSource && beforeProperty) {
      currentPartDirty = true;
      const target = root.content.find(
        (node): node is XmlNode =>
          typeof node !== "string" && node.uri === W && node.name === beforeProperty,
      );
      if (!target)
        throw new DocumentError("ExportFailed", "The previous native property owner is missing.");
      for (const fragment of byNode.get(beforeSource) ?? []) {
        if (
          fragment.kind !== "property" ||
          fragment.revisionPrevious ||
          fragment.propertyPath.some((path) => path.endsWith("Change"))
        )
          continue;
        if (fragment.ownerName === beforeProperty)
          applyProperty(target, fragment, true, beforeReset);
        else if (fragment.propertyPath[0] === W + " " + beforeProperty)
          applyProperty(
            target,
            {
              ...fragment,
              propertyPath: fragment.propertyPath.slice(1),
              ...(fragment.propertyIndices
                ? { propertyIndices: fragment.propertyIndices.slice(1) }
                : {}),
            },
            true,
            beforeReset,
          );
        else if (
          !fragment.propertyPath.length &&
          fragment.propertyName === W + " " + beforeProperty
        )
          applyProperty(target, fragment, true, beforeReset);
      }
    }
    if (object) {
      currentPartDirty = true;
      const fragment = objectByNativeId.get(object);
      if (!fragment)
        throw new DocumentError("InvalidDocument", "A native object descriptor is missing.");
      restored.add(fragment.nativeId);
      if (!fragment.runChild) return fragmentXml(fragment);
      deleteXmlAttr(root, NATIVE_MARKER + " node");
      deleteXmlAttr(root, NATIVE_MARKER + " object");
      deleteXmlAttr(root, NATIVE_MARKER + " container");
      root.content.push(fragmentXml(fragment));
      for (const residual of container ? (byNode.get(container) ?? []) : [])
        if (residual.kind === "property") applyProperty(root, residual);
      return root;
    }
    if (root.attrs.size > 0) {
      const strippedIdentity = deleteXmlAttr(root, NATIVE_MARKER + " identity");
      const strippedNode = deleteXmlAttr(root, NATIVE_MARKER + " node");
      const strippedContainer = deleteXmlAttr(root, NATIVE_MARKER + " container");
      if (strippedIdentity || strippedNode || strippedContainer) currentPartDirty = true;
    }
    const content = root.content;
    for (let index = 0, len = content.length; index < len; index++) {
      const child = content[index]!;
      if (typeof child !== "string") content[index] = apply(child);
    }
    if (id) {
      const idFragments = byNode.get(id);
      if (idFragments) {
        for (let i = 0; i < idFragments.length; i++) {
          const fragment = idFragments[i]!;
          if (fragment.kind === "property" && fragment.ownerName === root.name) {
            currentPartDirty = true;
            applyProperty(root, fragment, false, resetRun);
          }
        }
      }
    }
    if (container) {
      const containerFragments = byNode.get(container);
      if (containerFragments) {
        for (let i = 0; i < containerFragments.length; i++) {
          const fragment = containerFragments[i]!;
          if (fragment.kind === "property" && fragment.ownerName === root.name) {
            currentPartDirty = true;
            applyProperty(root, fragment, false, resetRun);
          }
        }
      }
    }
    return root;
  };
  for (const [path, root] of parsed) {
    currentPartDirty = dirtyParts.has(path);
    apply(root);
    const unowned = unownedByOutputPart.get(path);
    if (unowned?.length) {
      currentPartDirty = true;
      let stylesById: Map<string, XmlNode> | undefined;
      for (const fragment of unowned) {
        let target: XmlNode | undefined = root;
        if (fragment.styleId) {
          if (!stylesById) {
            stylesById = new Map<string, XmlNode>();
            for (const n of root.content) {
              if (typeof n !== "string" && n.name === "style") {
                const styleId = n.attrs.get(W + " styleId");
                if (styleId && !stylesById.has(styleId)) stylesById.set(styleId, n);
              }
            }
          }
          target = stylesById.get(fragment.styleId);
        }
        if (!target)
          throw new DocumentError("ExportFailed", "A preserved native style owner is missing.");
        if (fragment.numberingKind) {
          target.content.push(fragmentXml(fragment));
          restored.add(fragment.nativeId);
        } else applyProperty(target, fragment);
      }
    }
    if (currentPartDirty) {
      dirtyParts.add(path);
      sortWordSettings(root);
      sortWordProperties(root);
      sortWordNoteProperties(root);
      if (root.uri === W && root.name === "numbering") {
        const order = ["numPicBullet", "abstractNum", "num", "numIdMacAtCleanup"];
        root.content.sort(
          (a, b) =>
            (typeof a === "string" ? -1 : order.indexOf(a.name)) -
            (typeof b === "string" ? -1 : order.indexOf(b.name)),
        );
      }
    }
  }
  if (hasNonPropertyFragment || commentBindings.length > 0 || commentReferenceParts.size > 0) {
    nativeComments.removeDuplicates(parsed.values());
    if (hasNonPropertyFragment || commentBindings.length > 0) {
      for (const [path, root] of parsed) {
        if (
          root.uri === W &&
          (root.name === "document" ||
            root.name === "hdr" ||
            root.name === "ftr" ||
            root.name === "footnotes" ||
            root.name === "endnotes")
        ) {
          dirtyParts.add(path);
        }
      }
    }
    for (const path of commentReferenceParts) dirtyParts.add(path);
  }
  drawingIdentities.rewrite(parsed.values());
  for (const [path, root] of parsed) {
    if (stream?.mini) stream.mini(root);
    else if (dirtyParts.has(path)) {
      files.set(path, encodeUtf8(declaration + serializeXml(root)));
    }
  }
  for (const part of retained) {
    const bytes = sourceFiles.get(part.assetPath);
    if (!bytes) throw new DocumentError("AssetUnavailable", "A retained OPC part is missing.");
    const item = customXmlPropsByPart.get(part.sourcePart);
    if (item?.customXml) {
      const root = read(bytes, part.sourcePart);
      if (root.uri !== CUSTOM_XML || root.name !== "datastoreItem")
        throw new DocumentError("InvalidDocument", "A custom XML properties root is invalid.");
      setXmlAttr(root, CUSTOM_XML + " itemID", item.customXml.copiedStoreItemId!);
      files.set(partMap.get(part.sourcePart)!, encodeUtf8(declaration + serializeXml(root)));
    } else files.set(partMap.get(part.sourcePart)!, bytes);
  }
  for (const [part, root] of relationRoots)
    files.set(relPath(part), encodeUtf8(declaration + serializeXml(root, undefined, PKG)));
  const retainedSourceParts = new Set(retained.map((part) => part.sourcePart));
  for (const fragment of native.fragments)
    if (!restored.has(fragment.nativeId) && !retainedSourceParts.has(fragment.sourcePart))
      throw new DocumentError(
        "ExportFailed",
        "A preserved native fragment could not be attached to its current source owner.",
        [
          {
            code: "UnattachedNativeContent",
            path: [fragment.sourcePart, fragment.nativeId],
            message: fragment.label,
          },
        ],
      );
  if ((rawDefinitions.length && numberingPart) || retained.length > 0) {
    const types = read(files.get("[Content_Types].xml")!, "[Content_Types].xml");
    if (
      rawDefinitions.length &&
      numberingPart &&
      !types.content.some(
        (n) => typeof n !== "string" && n.attrs.get(" PartName") === "/" + numberingPart,
      )
    )
      types.content.push({
        name: "Override",
        uri: CT,
        attrs: new Map([
          [" PartName", "/" + numberingPart],
          [
            " ContentType",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
          ],
        ]),
        namespaces: EMPTY_XML_NAMESPACES,
        content: [],
        part: "[Content_Types].xml",
      });
    for (const part of retained)
      types.content.push({
        name: "Override",
        uri: CT,
        attrs: new Map([
          [" PartName", "/" + partMap.get(part.sourcePart)!],
          [" ContentType", part.contentType],
        ]),
        namespaces: EMPTY_XML_NAMESPACES,
        content: [],
        part: "[Content_Types].xml",
      });
    files.set("[Content_Types].xml", encodeUtf8(declaration + serializeXml(types, undefined, CT)));
  }
  let total = stream?.occupied?.bytes ?? 0;
  for (const bytes of files.values()) {
    total += bytes.length;
    if (bytes.length > limits.maxFileBytes)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "A preserved Office part exceeds its byte budget.",
      );
  }
  if (files.size + (stream?.occupied?.files ?? 0) > limits.maxFiles || total > limits.maxPackageBytes)
    throw new DocumentError(
      "ResourceLimitExceeded",
      "Preserved Office output exceeds its package budget.",
    );
  return files;
}
/** Markers exist only between compilation and native reattachment. */
export function nativeObjectMarker(
  id: string,
  block: boolean,
  nodeId?: string,
  containerId?: string,
): string {
  return (
    "<w:" +
    (block ? "p" : "r") +
    ' xmlns:w="' +
    W +
    '" xmlns:dn="' +
    NATIVE_MARKER +
    '" dn:object="' +
    escapeXml(id) +
    '"' +
    (nodeId ? ' dn:node="' + escapeXml(nodeId) + '"' : "") +
    (containerId ? ' dn:container="' + escapeXml(containerId) + '"' : "") +
    "/>"
  );
}
