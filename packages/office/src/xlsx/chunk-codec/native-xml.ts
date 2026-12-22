import { DocumentError } from "@doffi/core";
import type { DocumentReadLimits } from "@doffi/core";
import { SaxesParser } from "saxes";
import { utf8ByteLength } from "../../ooxml/codecs.js";

/** Shared structural/anchor parser; callers enforce node and depth budgets in their frames. */
export function nativeXmlParser(source: string, limits: DocumentReadLimits): SaxesParser<{ xmlns: true; position: true }> {
  if (source.length > limits.maxFileBytes || source.length * 3 > limits.maxFileBytes && utf8ByteLength(source) > limits.maxFileBytes) throw new DocumentError("ResourceLimitExceeded", "Native structural XML exceeds its byte budget.");
  const result = new SaxesParser({ xmlns: true, position: true });
  result.on("doctype", () => { throw new DocumentError("InvalidDocument", "DTD is forbidden in native structural XML."); });
  result.on("error", error => { throw error; });
  return result;
}
