import type { DocumentReadLimits, WordDocumentMetadata, WordMetadata } from "@doffi/core";
import type { ContentDocumentSnapshot } from "@doffi/core/internal";
import { NATIVE_MARKER, restoreDocxNative } from "./docx-native-export.js";
import { drawingIdentityKind } from "./docx-native-identities.js";
import { wordIdentityFamily } from "./docx-native-word-identities.js";
import { escapeXmlAttr } from "./export/xml.js";
import { encodeUtf8 } from "./ooxml/codecs.js";
import { serializeXml } from "./ooxml/serialize.js";
import { R, W, xml, type XmlNode } from "./ooxml/xml.js";

export class RestartWordExport extends Error {}
export type Fragment = NonNullable<WordMetadata["nativeContent"]>["fragments"][number];

export function eligibleProperty(f: Fragment, main?: string): boolean {
  if (f.kind !== "property") return false;
  if (f.sourcePart !== main) return true;
  if (
    !f.nodeId &&
    !f.styleId &&
    (f.ownerName !== "document" ||
      f.propertyPath.length ||
      (f.propertyName && f.propertyName !== W + " document"))
  )
    return false;
  return (
    !f.relationshipIds?.length &&
    !f.dependencyParts?.length &&
    !f.rangeBoundaries?.length &&
    !f.insertionSourceId &&
    !("customXml" in f) &&
    !Object.keys(f.styleReferences ?? {}).length &&
    !Object.keys(f.numberingReferences ?? {}).length &&
    !f.numberingKind &&
    !f.revisionSourceId &&
    !f.revisionPrevious &&
    !f.currentRunPropertiesOnly
  );
}

function inspect(root: XmlNode, parent?: XmlNode): void {
  if (
    drawingIdentityKind(root) ||
    wordIdentityFamily(root, parent) ||
    (root.uri === W &&
      ["dataBinding", "id", "commentReference", "commentRangeStart", "commentRangeEnd"].includes(
        root.name,
      )) ||
    root.uri === "urn:schemas-microsoft-com:vml" ||
    root.uri === R ||
    root.name === "stCxn" ||
    root.name === "endCxn" ||
    [...root.attrs.keys()].some((k) => k.startsWith(R + " ") || k.startsWith(NATIVE_MARKER + " "))
  )
    throw new RestartWordExport();
  for (const child of root.content) if (typeof child !== "string") inspect(child, root);
}

/** Run the native reattachment core on a bounded generated root. Only the
 * property owners in this unit participate. Global rewrites require assembly. */
export class NativeProperties {
  private readonly shards = new Map<string, Record<string, string>>();
  private inherited = new Map<string, string>();
  constructor(
    private readonly snapshot: ContentDocumentSnapshot,
    private readonly metadata: WordDocumentMetadata,
    private readonly limits: DocumentReadLimits,
    private readonly read: (path: string) => Promise<Uint8Array>,
    private readonly opening: string,
  ) {}

  private async restore(markup: string, fragments: Fragment[], document = false): Promise<XmlNode> {
    const word = this.metadata.word!,
      native = word.nativeContent!;
    const source = new Map<string, Uint8Array>();
    for (const f of fragments) {
      const path = f.assetPath;
      if (this.shards.has(path)) {
        const value = this.shards.get(path)!;
        this.shards.delete(path);
        this.shards.set(path, value);
      } else if (!source.has(path)) source.set(path, await this.read(path));
    }
    const owner = document && fragments.find((f) => f.nodeId)?.nodeId;
    const start =
      this.opening.slice(0, -1) +
      ' xmlns:dn="' +
      NATIVE_MARKER +
      '"' +
      (owner ? ' dn:node="' + escapeXmlAttr(owner) + '"' : "") +
      ">";
    const bytes = encodeUtf8(start + (document ? "" : "<w:body>" + markup + "</w:body>") + "</w:document>");
    const path = "word/document.xml";
    const model = {
      snapshot: () => ({
        ...this.snapshot,
        metadata: {
          ...this.metadata,
          word: {
            ...word,
            revisions: [],
            nativeContent: { ...native, fragments, relationships: [], parts: [] },
          },
        },
      }),
    };
    let restored: XmlNode | undefined;
    restoreDocxNative(model, new Map([[path, bytes]]), this.limits, [], [], source, undefined, {
      mini: (root) => {
        restored = root;
      },
      shards: this.shards,
      inspect: (root) => {
        if (document && (root.uri !== W || root.name !== "document" || root.content.length))
          throw new RestartWordExport();
        inspect(root);
      },
    });
    while (this.shards.size > 4) this.shards.delete(this.shards.keys().next().value!);
    return restored!;
  }

  async root(fragments: Fragment[], prefixes: readonly string[]): Promise<string> {
    const root = fragments.length
      ? await this.restore("", fragments, true)
      : xml(encodeUtf8(this.opening + "</w:document>"), "word/document.xml", this.limits, { nodes: 0 });
    if (root.content.length) throw new RestartWordExport();
    // serializeXml orders used expanded names before the remaining aliases.
    // Supply the first uses observed in the body without retaining its XML.
    const names = prefixes
      .filter((p) => root.namespaces[p])
      .map((p) => ({
        ...root,
        name: "use",
        uri: root.namespaces[p]!,
        attrs: new Map<string, string>(),
        content: [],
      }));
    const start = serializeXml({ ...root, content: names }).split(">")[0]! + ">";
    for (const [, prefix, uri] of start.matchAll(/ xmlns:([\w.-]+)="([^"]+)"/g))
      this.inherited.set(prefix!, uri!);
    return start;
  }
  async block(markup: string, fragments: Fragment[]): Promise<string> {
    const root = await this.restore(markup, fragments),
      body = root.content[0] as XmlNode;
    return body.content
      .map((child) => {
        if (typeof child === "string") throw new RestartWordExport();
        return serializeXml(child, undefined, undefined, { inheritedNamespaces: this.inherited });
      })
      .join("");
  }
}
