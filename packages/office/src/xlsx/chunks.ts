import { utf8ByteLength } from "../ooxml/codecs.js";

/** UTF-8 accounting before concatenating or encoding generated source. Input is
 * already validated Unicode or generated ASCII markup. */
export function utf8Bytes(source: string): number {
  return utf8ByteLength(source);
}
