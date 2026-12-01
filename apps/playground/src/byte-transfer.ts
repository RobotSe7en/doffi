/** Return an exact-length owned ArrayBuffer view for zero-copy Blob / Transferable use when safe, copying only when backed by a shared/subarray buffer or duplicate transfer buffer. */
export function toOwnedTransferBytes(
  bytes: Uint8Array,
  seen?: Set<ArrayBuffer>,
): Uint8Array<ArrayBuffer> {
  if (
    bytes.buffer instanceof ArrayBuffer &&
    bytes.byteOffset === 0 &&
    bytes.byteLength === bytes.buffer.byteLength &&
    (!seen || !seen.has(bytes.buffer))
  ) {
    seen?.add(bytes.buffer);
    return bytes as Uint8Array<ArrayBuffer>;
  }
  const copy = new Uint8Array(bytes);
  seen?.add(copy.buffer);
  return copy;
}
