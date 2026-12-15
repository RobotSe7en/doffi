import { DocumentError, encodeChunkSnapshot, validateAssetFormat } from "@doffi/core";
import type { AssetDescriptor, KernelChunkSnapshot, WordCasReference } from "@doffi/core";
import { deflateSync, inflateSync } from "fflate/browser";
import { inflatePart, type DeferredZipPart } from "./document-zip.js";
import { RestartWordImport } from "./docx-native-import.js";
import { wordGridReader } from "./docx-table-grid.js";
import type { ImportControl } from "./import-control.js";
import type { OpcPackage } from "./ooxml/package.js";
import type { DocxStyles } from "./ooxml/styles.js";
import { streamXml } from "./ooxml/xml-stream.js";
import { W, MC, attr, child, elements, fail, unsupportedSource, type XmlNode } from "./ooxml/xml.js";

/** Private until the XML CRC, document contracts and all encodings succeed. */
export class WordImportScratch {
  readonly assets: Record<string, WordCasReference> = {};
  readonly lengths: Map<string, number> = new Map();
  private readonly shards = new Map<string, Uint8Array>();
  private readonly chunks = new Map<string, { bytes: Uint8Array; clock: number }>();
  private readonly ready: { id: string; bytes: Uint8Array; clock: number }[] = [];

  constructor(private readonly compressed = true) {}

  shard = (path: string, bytes: Uint8Array): void => {
    this.lengths.set(path, bytes.length);
    this.shards.set(path, deflateSync(bytes, { level: 1 }));
  };

  register(asset: AssetDescriptor, bytes: Uint8Array | undefined, validated = false): void {
    if (bytes) {
      if (!validated) validateAssetFormat(asset, bytes);
      this.lengths.set(asset.path, bytes.length);
    }
    const byteLength = this.lengths.get(asset.path);
    if (byteLength === undefined) throw new DocumentError("AssetUnavailable", "Missing DOCX resource.");
    this.assets[asset.path] = { ...asset, byteLength };
  }

  takeShard(path: string): Uint8Array {
    const compressed = this.shards.get(path);
    if (!compressed) throw new DocumentError("AssetUnavailable", "Missing DOCX fragment shard.");
    this.shards.delete(path);
    return inflateSync(compressed);
  }

  stage = (snapshot: KernelChunkSnapshot): void => {
    let clock = snapshot.stateCheckpoint?.clock ?? 0;
    for (const op of snapshot.operations) clock = Math.max(clock, op.clock);
    if (!this.compressed) {
      this.chunks.set(snapshot.chunkId, { bytes: encodeChunkSnapshot(snapshot), clock });
      return;
    }
    if (this.ready.length >= 8) this.compress();
    this.ready.push({ id: snapshot.chunkId, bytes: encodeChunkSnapshot(snapshot), clock });
  };
  drain = async (): Promise<void> => this.compress();
  private compress(): void {
    for (const { id, bytes, clock } of this.ready)
      this.chunks.set(id, { bytes: deflateSync(bytes, { level: 1 }), clock });
    this.ready.length = 0;
  }
  takeChunk(id: string): { bytes: Uint8Array; clock: number } {
    const item = this.chunks.get(id)!;
    this.chunks.delete(id);
    return this.compressed ? { bytes: inflateSync(item.bytes), clock: item.clock } : item;
  }
}

export function sectionProperties(item: XmlNode): XmlNode | undefined {
  if (item.uri !== W) return;
  return item.name === "sectPr"
    ? item
    : item.name === "p"
      ? child(child(item, "pPr"), "sectPr")
      : undefined;
}

interface TableSummary {
  rows: number;
  grid: ReturnType<typeof wordGridReader>;
}

const CONTINUATION_TC_PR = new Set([
  "vMerge", "gridSpan", "tcW", "cnfStyle", "tcBorders",
  "shd", "noWrap", "tcMar", "textDirection", "vAlign", "hideMark",
]);

function eligibleRow(row: XmlNode): boolean {
  const current = child(row, "trPr"),
    change = child(current, "trPrChange");
  if (
    change &&
    [current, child(change, "trPr")].some(
      (props) => child(props, "gridBefore") || child(props, "gridAfter"),
    )
  )
    return false;
  for (const cell of elements(row, "tc")) {
    const properties = child(cell, "tcPr"),
      merge = child(properties, "vMerge");
    const history = child(properties, "tcPrChange");
    if (history && (child(properties, "gridSpan") || child(child(history, "tcPr"), "gridSpan")))
      return false;
    if (!properties || !merge) continue;
    if (child(properties, "cellIns") || child(properties, "cellDel")) return false;
    if (
      (attr(merge, "val") ?? "continue") === "continue" &&
      (cell.attrs.size ||
        properties.content.some((item) =>
          typeof item !== "string" && (item.uri !== W || !CONTINUATION_TC_PR.has(item.name))))
    )
      return false;
  }
  return true;
}

function alternateSection(node: XmlNode): boolean {
  return node.uri === MC && node.name === "AlternateContent" &&
    elements(node, "Choice", MC).concat(elements(node, "Fallback", MC)).some((branch) =>
      branch.content.some((item) =>
        typeof item !== "string" && (!!sectionProperties(item) || alternateSection(item))));
}

export function documentPass(
  opc: OpcPackage,
  part: DeferredZipPart,
  control: ImportControl,
  phase: "metadata" | "content",
  callbacks: Pick<Parameters<typeof streamXml>[2], "open" | "complete" | "drain">,
): Promise<XmlNode> {
  const { limits } = opc;
  return streamXml(
    { byteLength: part.entry.size, chunks: () => inflatePart(part, limits) },
    part.entry.path,
    {
      ...callbacks,
      limits,
      budget: phase === "metadata" ? { nodes: 0 } : opc.xmlBudget,
      maxRetainedNodes: limits.maxNodes,
      maxTextCodeUnits: limits.maxFileBytes,
      control,
      progress: (completed, total) => ({ phase, completed, total }),
      countTextEvents: true,
      ignoreWhitespace: (node) => node.uri === W && ["body", "tbl", "tr"].includes(node.name),
    },
  );
}

export async function scanDocument(
  opc: OpcPackage,
  part: DeferredZipPart,
  control: ImportControl,
  styles: DocxStyles,
  rowLimit: number,
): Promise<{
  source: XmlNode;
  sections: { index: number; properties: XmlNode }[];
  tables: Map<number, TableSummary>;
  lastSeen: Map<string, number>;
}> {
  const sections: { index: number; properties: XmlNode }[] = [];
  const tables = new Map<number, TableSummary>(),
    lastSeen = new Map<string, number>();
  let root: XmlNode | undefined, body: XmlNode | undefined, table: XmlNode | undefined;
  let index = 0,
    rows = 0,
    eligible = false,
    grid: TableSummary["grid"] | undefined;
  const source = await documentPass(opc, part, control, "metadata", {
    open(node, parent) {
      if (!parent) root = node;
      else if (parent === root && node.uri === W && node.name === "body") {
        if (body) fail(node, "A Word document requires a single body.");
        body = node;
      } else if (parent === body && node.uri === W && node.name === "tbl") {
        table = node;
        grid = undefined;
        eligible = true;
        rows = 0;
      }
      if (
        node.uri === W &&
        ["commentRangeStart", "commentRangeEnd", "commentReference"].includes(node.name)
      ) {
        const id = attr(node, "id");
        if (id !== undefined) lastSeen.set(id, index);
      }
    },
    complete(node, parent) {
      if (table && parent === table) {
        if (node.uri !== W || !["tblPr", "tblGrid", "tr"].includes(node.name)) {
          eligible = false;
          return false;
        }
        if (node.name !== "tr") {
          if (rows || child(node, "tblGridChange")) eligible = false;
          return true;
        }
        rows++;
        if (!eligible || !eligibleRow(node)) {
          eligible = false;
          return false;
        }
        try {
          grid ??= wordGridReader(table, styles, opc.limits.maxNodes);
          grid.append(node);
        } catch (error) {
          if (!unsupportedSource(error)) throw error;
          eligible = false;
        }
        return false;
      }
      if (
        body &&
        parent !== body &&
        parent !== root &&
        node.uri === W &&
        (node.name === "tr" || (node.name === "p" && !sectionProperties(node)))
      )
        return false;
      if (!body || parent !== body) return true;
      if (node === table) {
        if (eligible && grid && rows > rowLimit) tables.set(index, { rows, grid });
        table = undefined;
      }
      if (alternateSection(node)) throw new RestartWordImport("alternate section");
      const properties = sectionProperties(node);
      if (properties) sections.push({ index, properties });
      index++;
      return false;
    },
  });
  if (!body) fail(source, "A Word body is missing.");
  if (body.content.some((item) => typeof item === "string" && item.trim()))
    fail(body, "Unexpected Word body text.");
  return { source, sections, tables, lastSeen };
}
