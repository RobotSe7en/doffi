import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits } from "@doffi/core";
import { encodeUtf8, encodeUtf8Into } from "../ooxml/codecs.js";
import { wordSettingsOrder } from "../ooxml/word-settings-order.js";
import { wordParagraphPropertyOrder } from "../ooxml/word-property-order.js";
import {
  attributes,
  countXmlElements,
  declaration,
  empty,
  escapeXml,
  escapeXmlAttr,
  measureXmlChunk,
  value,
} from "../ooxml/xml-escape.js";

export { attributes, declaration, empty, escapeXml, escapeXmlAttr, measureXmlChunk, value };

export const namespaces =
  ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';

const propertyOrder: Readonly<Record<string, readonly string[]>> = {
  settings: wordSettingsOrder.filter((name) => !name.includes(":")),
  rPr: [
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
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "w14:glow",
    "w14:shadow",
    "w14:reflection",
    "w14:textOutline",
    "w14:textFill",
    "w14:scene3d",
    "w14:props3d",
    "w14:ligatures",
    "w14:numForm",
    "w14:numSpacing",
    "w14:stylisticSets",
    "w14:cntxtAlts",
    "rPrChange",
  ],
  pPr: wordParagraphPropertyOrder,
  tblPrEx: [
    "tblW",
    "jc",
    "tblCellSpacing",
    "tblInd",
    "tblBorders",
    "shd",
    "tblLayout",
    "tblCellMar",
    "tblLook",
    "tblPrExChange",
  ],
  tblPr: [
    "tblStyle",
    "tblpPr",
    "tblOverlap",
    "bidiVisual",
    "tblStyleRowBandSize",
    "tblStyleColBandSize",
    "tblW",
    "jc",
    "tblCellSpacing",
    "tblInd",
    "tblBorders",
    "shd",
    "tblLayout",
    "tblCellMar",
    "tblLook",
    "tblPrChange",
  ],
  tcPr: [
    "cnfStyle",
    "tcW",
    "gridSpan",
    "vMerge",
    "tcBorders",
    "shd",
    "noWrap",
    "tcMar",
    "textDirection",
    "vAlign",
    "hideMark",
    "cellIns",
    "cellDel",
    "tcPrChange",
  ],
};

interface PropertyRank {
  name: string;
  rank: number;
}
// Index names by length so validation does not need to slice each generated tag.
const propertyRank: Readonly<Record<string, ReadonlyMap<number, readonly PropertyRank[]>>> =
  Object.fromEntries(
    Object.entries(propertyOrder).map(([kind, names]) => {
      const lengths = new Map<number, PropertyRank[]>();
      names.forEach((name, rank) => {
        const entries = lengths.get(name.length) ?? [];
        entries.push({ name, rank });
        lengths.set(name.length, entries);
      });
      return [kind, lengths];
    }),
  );

function extractPropertyRank(
  source: string,
  tagStart: number,
  tagEnd: number,
  ranks: ReadonlyMap<number, readonly PropertyRank[]>,
): number {
  // Expected: <w:NAME... or <w14:NAME...
  let start: number;
  if (
    source.charCodeAt(tagStart + 1) === 119 /* w */ &&
    source.charCodeAt(tagStart + 2) === 58 /* : */
  ) {
    start = tagStart + 3;
  } else if (
    source.charCodeAt(tagStart + 1) === 119 /* w */ &&
    source.charCodeAt(tagStart + 2) === 49 /* 1 */ &&
    source.charCodeAt(tagStart + 3) === 52 /* 4 */ &&
    source.charCodeAt(tagStart + 4) === 58 /* : */
  ) {
    start = tagStart + 1;
  } else return -1;
  let end = start;
  while (end < tagEnd) {
    const code = source.charCodeAt(end);
    if (code <= 32 || code === 47 /* / */) break;
    end++;
  }
  const candidates = ranks.get(end - start);
  if (candidates)
    for (let i = 0; i < candidates.length; i++) {
      const entry = candidates[i]!;
      if (source.startsWith(entry.name, start)) return entry.rank;
    }
  return -1;
}

/** Put generated property children in the schema sequence. Values have already
 * been escaped; this tokenizer sees only our generated markup, never raw HTML. */
export function orderedProperties(kind: string, source: string): string {
  const ranks = propertyRank[kind];
  if (!ranks || !source) return source;
  let fragments: { xml: string; rank: number }[] | undefined;
  let firstStart = 0;
  let firstEnd = 0;
  let depth = 0;
  let start = 0;
  let rank = -1;
  let sorted = true;
  let prevRank = -1;
  const len = source.length;
  let pos = 0;
  while (pos < len) {
    const open = source.indexOf("<", pos);
    if (open === -1) break;
    const close = source.indexOf(">", open + 1);
    if (close === -1)
      throw new DocumentError(
        "ExportFailed",
        "Generated native properties violate their supported sequence.",
      );
    pos = close + 1;
    const isClosing = source.charCodeAt(open + 1) === 47; /* / */
    const isSelfClosing = !isClosing && source.charCodeAt(close - 1) === 47; /* / */
    if (depth === 0) {
      start = open;
      rank = isClosing ? -1 : extractPropertyRank(source, open, close, ranks);
      if (rank === -1) {
        throw new DocumentError(
          "ExportFailed",
          "Generated native properties violate their supported sequence.",
        );
      }
    }
    if (isClosing) {
      if (depth === 1 && extractPropertyRank(source, open + 1, close, ranks) !== rank)
        throw new DocumentError(
          "ExportFailed",
          "Generated native properties violate their supported sequence.",
        );
      depth--;
    } else if (!isSelfClosing) depth++;
    if (depth === 0) {
      if (rank < prevRank) sorted = false;
      if (prevRank === -1) {
        firstStart = start;
        firstEnd = pos;
      } else {
        fragments ??= [{ xml: source.slice(firstStart, firstEnd), rank: prevRank }];
        fragments.push({ xml: source.slice(start, pos), rank });
      }
      prevRank = rank;
    }
  }
  if (depth !== 0) {
    throw new DocumentError(
      "ExportFailed",
      "Generated native properties violate their supported sequence.",
    );
  }
  if (sorted || !fragments) return source;
  fragments.sort((left, right) => left.rank - right.rank);
  let out = "";
  for (let i = 0; i < fragments.length; i++) out += fragments[i]!.xml;
  return out;
}

export interface XmlPartBudget {
  bytes: number;
  nodes: number;
  files: number;
}

export class XmlParts {
  readonly files: Map<string, Uint8Array> = new Map<string, Uint8Array>();
  constructor(
    readonly limits: DocumentReadLimits,
    private readonly budget: XmlPartBudget = { bytes: 0, nodes: 0, files: 0 },
  ) {}
  private readonly reserved = new Set<string>();
  reserve(path: string, byteLength: number): void {
    if (this.files.has(path) || this.reserved.has(path))
      throw new DocumentError("ExportFailed", "An OPC output part was repeated.");
    if (!Number.isSafeInteger(byteLength) || byteLength < 0 || byteLength > this.limits.maxFileBytes ||
        this.budget.bytes + byteLength > this.limits.maxPackageBytes || this.budget.files >= this.limits.maxFiles)
      throw new DocumentError("ResourceLimitExceeded", "Native Office output exceeds its package budget.");
    this.budget.bytes += byteLength;
    this.budget.files++;
    this.reserved.add(path);
  }
  buffer(path: string): { add(value: string): void; finish(): void } {
    const chunks: string[] = [];
    let length = 0;
    return {
      add: (value) => {
        if (!value) return;
        const measured = measureXmlChunk(value);
        length += measured.bytes;
        this.budget.bytes += measured.bytes;
        this.budget.nodes += measured.nodes;
        if (
          length > this.limits.maxFileBytes ||
          this.budget.bytes > this.limits.maxPackageBytes ||
          this.budget.nodes > this.limits.maxNodes
        ) {
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Native Office XML exceeds its output budget.",
          );
        }
        chunks.push(value);
      },
      finish: () => {
        if (this.files.has(path) || this.reserved.has(path) || this.budget.files >= this.limits.maxFiles) {
          throw new DocumentError(
            "ResourceLimitExceeded",
            "Native Office part count exceeds its budget.",
          );
        }
        this.budget.files++;
        if (chunks.length === 0) {
          this.files.set(path, new Uint8Array(0));
          return;
        }
        if (chunks.length === 1) {
          this.files.set(path, encodeUtf8(chunks[0]!));
          return;
        }
        const out = new Uint8Array(length);
        let offset = 0;
        for (let i = 0; i < chunks.length; i++) {
          offset += encodeUtf8Into(chunks[i]!, out.subarray(offset));
        }
        this.files.set(path, offset === length ? out : out.subarray(0, offset));
      },
    };
  }
  put(path: string, data: string | Uint8Array): void {
    if (this.files.has(path) || this.reserved.has(path)) {
      throw new DocumentError("ExportFailed", "An OPC output part was repeated.");
    }
    const bytes = typeof data === "string" ? encodeUtf8(data) : new Uint8Array(data);
    if (typeof data === "string") this.budget.nodes += countXmlElements(data);
    this.budget.bytes += bytes.length;
    if (
      bytes.length > this.limits.maxFileBytes ||
      this.budget.bytes > this.limits.maxPackageBytes ||
      this.budget.files + 1 > this.limits.maxFiles ||
      this.budget.nodes > this.limits.maxNodes
    ) {
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Native Office output exceeds its package budget.",
      );
    }
    this.budget.files++;
    this.files.set(path, bytes);
  }
}
