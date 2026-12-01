interface TextEncoderLike {
  encode(value: string): Uint8Array;
  encodeInto?(source: string, destination: Uint8Array): { read: number; written: number };
}

interface TextDecoderLike {
  decode(value?: Uint8Array, options?: { stream?: boolean }): string;
}

const globals = globalThis as unknown as {
  TextEncoder: new () => TextEncoderLike;
  TextDecoder: new (label?: string, options?: { fatal?: boolean; ignoreBOM?: boolean }) => TextDecoderLike;
};

export const utf8Encoder: TextEncoderLike = new globals.TextEncoder();
export const utf8Decoder: TextDecoderLike = new globals.TextDecoder("utf-8", { fatal: true });
export const utf8NoBomDecoder: TextDecoderLike = new globals.TextDecoder("utf-8", {
  fatal: true,
  ignoreBOM: true,
});
export const utf8LenientDecoder: TextDecoderLike = new globals.TextDecoder();

const decodersByEncoding = new Map<string, TextDecoderLike>([["utf-8", utf8Decoder]]);

export function encodeUtf8(value: string): Uint8Array {
  return utf8Encoder.encode(value);
}

export function encodeUtf8Into(value: string, destination: Uint8Array): number {
  if (utf8Encoder.encodeInto) {
    return utf8Encoder.encodeInto(value, destination).written;
  }
  const encoded = utf8Encoder.encode(value);
  destination.set(encoded);
  return encoded.byteLength;
}

export function decodeUtf8(
  bytes: Uint8Array,
  options?: { fatal?: boolean; ignoreBOM?: boolean },
): string {
  if (options?.fatal === false) return utf8LenientDecoder.decode(bytes);
  if (options?.ignoreBOM) return utf8NoBomDecoder.decode(bytes);
  return utf8Decoder.decode(bytes);
}

export function decodeXmlBytes(bytes: Uint8Array, encoding: string): string {
  let decoder = decodersByEncoding.get(encoding);
  if (!decoder) {
    decoder = new globals.TextDecoder(encoding, { fatal: true });
    decodersByEncoding.set(encoding, decoder);
  }
  return decoder.decode(bytes);
}

export function createXmlStreamDecoder(encoding: string): TextDecoderLike {
  return new globals.TextDecoder(encoding, { fatal: true });
}

/** Exact UTF-8 byte length matching TextEncoder.encode(value).byteLength without allocating. */
export function utf8ByteLength(value: string): number {
  let bytes = 0;
  for (let i = 0, len = value.length; i < len; i++) {
    const code = value.charCodeAt(i);
    if (code < 0x80) {
      bytes += 1;
    } else if (code < 0x800) {
      bytes += 2;
    } else if (code >= 0xd800 && code <= 0xdbff && i + 1 < len) {
      const next = value.charCodeAt(i + 1);
      if (next >= 0xdc00 && next <= 0xdfff) {
        bytes += 4;
        i++;
      } else {
        bytes += 3;
      }
    } else {
      bytes += 3;
    }
  }
  return bytes;
}
