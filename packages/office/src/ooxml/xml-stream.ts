import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits } from "@doffi/core";
import { SaxesParser } from "saxes";
import { createXmlStreamDecoder } from "./codecs.js";
import { buildXmlAttrs, buildXmlNamespaces, fail, normalizeXmlNamespace } from "./xml.js";
import type { XmlBudget, XmlNode } from "./xml.js";
import { ImportControl } from "../import-control.js";
import type { OfficeImportProgress } from "../import-control.js";

/** A format adapter can restart on the same authorized bytes. */
export class RestartXmlStream extends Error {}

interface XmlStreamOptions {
  readonly countTextEvents?: boolean;
  readonly limits: DocumentReadLimits;
  readonly budget: XmlBudget;
  readonly maxRetainedNodes: number;
  readonly maxTextCodeUnits: number;
  readonly control: ImportControl;
  readonly progress: (bytesRead: number, totalBytes: number) => OfficeImportProgress;
  /** false releases a completed subtree; the parent is still available. */
  readonly complete: (node: XmlNode, parent: XmlNode | undefined, end: number) => boolean;
  readonly open?: (node: XmlNode, parent: XmlNode | undefined, end: number) => void;
  readonly observe?: (text: string) => void;
  readonly drain?: () => Promise<void>;
  /** A strict subset parser may consume whole sibling records only at a
   * verified SAX boundary. All other input still goes through the XML parser. */
  readonly records?: {
    readonly close: string;
    readonly consume: (source: string, start: number, end: number, parent: XmlNode, position: number, retained: number) => boolean;
  };
  /** The format adapter identifies structural containers with ignorable spaces. */
  readonly ignoreWhitespace?: (parent: XmlNode) => boolean;
}

function isAsciiWhitespace(value: string): boolean {
  for (let i = 0, len = value.length; i < len; i++) {
    const code = value.charCodeAt(i);
    if (code !== 32 && code !== 10 && code !== 13 && code !== 9) return false;
  }
  return true;
}

/** Stream UTF-8/16 XML into bounded records and an optional small header tree. */
export type XmlStreamBytes = Uint8Array | { readonly byteLength: number; readonly chunks: () => Iterable<Uint8Array> };

export function* decodeXmlWindows(bytes: XmlStreamBytes): Generator<{ text: string; read: number }> {
  const chunks = bytes instanceof Uint8Array ? [bytes] : bytes.chunks();
  let decoder: ReturnType<typeof createXmlStreamDecoder> | undefined, read = 0;
  let leading: number | undefined;
  for (const raw of chunks) {
    if (!raw.length) continue;
    let chunk = raw;
    if (!decoder) {
      if (leading !== undefined) {
        chunk = new Uint8Array(raw.length + 1);
        chunk[0] = leading;
        chunk.set(raw, 1);
        leading = undefined;
      } else if (raw.length === 1) { leading = raw[0]; continue; }
      decoder = createXmlStreamDecoder(chunk[0] === 0xff && chunk[1] === 0xfe ? "utf-16le"
        : chunk[0] === 0xfe && chunk[1] === 0xff ? "utf-16be" : "utf-8");
    }
    for (let cursor = 0; cursor < chunk.length; cursor += 65536) {
      const block = chunk.subarray(cursor, cursor + 65536);
      read += block.length;
      yield {text: decoder.decode(block, { stream: true }), read};
    }
  }
  if (read !== bytes.byteLength) throw new DocumentError("InvalidDocument", "Incomplete XML part.");
  const tail = decoder?.decode();
  if (tail) yield {text: tail, read};
}

export async function streamXml(
  bytes: XmlStreamBytes,
  part: string,
  options: XmlStreamOptions,
): Promise<XmlNode> {
  const { limits, budget, control } = options;
  if (bytes.byteLength > limits.maxFileBytes)
    throw new DocumentError("ResourceLimitExceeded", "An XML part exceeds its byte budget.");
  if (
    !Number.isSafeInteger(options.maxRetainedNodes) ||
    options.maxRetainedNodes <= 0 ||
    !Number.isSafeInteger(options.maxTextCodeUnits) ||
    options.maxTextCodeUnits <= 0
  )
    fail({ part, name: "XML" }, "Invalid streaming XML budgets.");
  const parser = new SaxesParser({ xmlns: true });
  const stack: { node: XmlNode; retained: number }[] = [];
  let root: XmlNode | undefined;
  let retained = 0, skipped = 0, boundary = -1;
  const allocate = (): void => {
    if (++budget.nodes > limits.maxNodes || ++retained > options.maxRetainedNodes)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "XML exceeds its cumulative or retained node budget.",
      );
  };
  parser.on("doctype", () =>
    fail({ part, name: "DOCTYPE" }, "DTD and external entities are not allowed."),
  );
  parser.on("processinginstruction", () =>
    fail(
      { part, name: "XML" },
      "XML processing instructions are not supported.",
      "UnsupportedFeature",
    ),
  );
  parser.on("error", () => fail({ part, name: "XML" }, "An XML part is malformed."));
  parser.on("opentag", (tag) => {
    allocate();
    if (stack.length + 1 > limits.maxDepth)
      throw new DocumentError("ResourceLimitExceeded", "XML exceeds the configured depth budget.");
    const parent = stack[stack.length - 1]?.node;
    const node: XmlNode = {
      name: tag.local,
      uri: normalizeXmlNamespace(tag.uri),
      attrs: buildXmlAttrs(tag.attributes),
      namespaces: buildXmlNamespaces(parent?.namespaces, tag.ns),
      content: [],
      part,
    };
    options.open?.(node, parent, parser.position + skipped);
    stack.push({ node, retained: 1 });
  });
  parser.on("closetag", () => {
    const frame = stack.pop()!;
    const parent = stack[stack.length - 1];
    boundary = parser.position;
    if (options.complete(frame.node, parent?.node, parser.position + skipped)) {
      if (parent) {
        parent.node.content.push(frame.node);
        parent.retained += frame.retained;
      } else {
        if (root) fail(frame.node, "An XML part has multiple roots.");
        root = frame.node;
      }
    } else {
      retained -= frame.retained;
      if (!parent) fail(frame.node, "The streaming XML root cannot be discarded.");
    }
  });
  const addText = (value: string): void => {
    const parent = stack[stack.length - 1];
    if (!parent || !value) return;
    if (options.countTextEvents && ++budget.nodes > limits.maxNodes)
      throw new DocumentError("ResourceLimitExceeded", "XML exceeds its cumulative node budget.");
    if (options.ignoreWhitespace && isAsciiWhitespace(value) && options.ignoreWhitespace(parent.node))
      return;
    const content = parent.node.content;
    const lastIndex = content.length - 1;
    const last = lastIndex >= 0 ? content[lastIndex] : undefined;
    const length = value.length + (typeof last === "string" ? last.length : 0);
    if (length > options.maxTextCodeUnits)
      throw new DocumentError("ResourceLimitExceeded", "An XML text record exceeds its budget.");
    if (typeof last === "string") content[lastIndex] = last + value;
    else {
      if (options.countTextEvents) {
        if (++retained > options.maxRetainedNodes)
          throw new DocumentError("ResourceLimitExceeded", "XML exceeds its retained node budget.");
      } else allocate();
      parent.retained++;
      content.push(value);
    }
  };
  parser.on("text", addText);
  parser.on("cdata", addText);
  control.check();
  try {
    const records = options.records;
    let pending = "", consumed = 0;
    for (const window of decodeXmlWindows(bytes)) {
      control.check();
      options.observe?.(window.text);
      if (!records) parser.write(window.text);
      else {
        const input = pending + window.text;
        let start = 0;
        while (start < input.length) {
          const match = input.indexOf(records.close, start);
          if (match < 0) break;
          const end = match + records.close.length;
          const parent = stack[stack.length - 1]?.node;
          if (parent && boundary + skipped === consumed && records.consume(input,start,end,parent,consumed + end - start,retained))
            skipped += end - start;
          else parser.write(input.slice(start,end));
          consumed += end - start;
          start = end;
        }
        pending = input.slice(start);
        if (pending.length >= 65536 || window.read === bytes.byteLength) {
          consumed += pending.length;
          parser.write(pending);
          pending = "";
        }
      }
      if (options.drain) await options.drain();
      await control.checkpoint(options.progress(window.read, bytes.byteLength));
    }
    if (pending) parser.write(pending);
    parser.close();
  } catch (error) {
    if (error instanceof DocumentError || error instanceof RestartXmlStream) throw error;
    return fail({ part, name: "XML" }, "An XML part could not be parsed.");
  }
  if (!root) return fail({ part, name: "XML" }, "An XML part has no root.");
  return root;
}
