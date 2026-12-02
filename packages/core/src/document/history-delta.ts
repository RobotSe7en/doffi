export interface EntrypointByteDelta {
  readonly base: Uint8Array;
  readonly prefix: number;
  readonly suffix: number;
  readonly middle: Uint8Array;
  readonly byteLength: number;
}

/** One immutable keyframe plus a copied replacement span; never a delta chain. */
export function computeByteDelta(base: Uint8Array, target: Uint8Array): EntrypointByteDelta | undefined {
  if (target.byteLength < 1024) return;
  const common = Math.min(base.byteLength, target.byteLength);
  let prefix = 0;
  while (prefix < common && base[prefix] === target[prefix]) prefix++;
  let suffix = 0;
  while (suffix < common - prefix &&
    base[base.byteLength - suffix - 1] === target[target.byteLength - suffix - 1]) suffix++;
  const middleLength = target.byteLength - prefix - suffix;
  if (middleLength * 2 >= target.byteLength) return;
  return {
    base, prefix, suffix,
    middle: target.slice(prefix, target.byteLength - suffix),
    byteLength: target.byteLength,
  };
}

export function applyByteDelta(delta: EntrypointByteDelta): Uint8Array {
  const bytes = new Uint8Array(delta.byteLength);
  bytes.set(delta.base.subarray(0, delta.prefix));
  bytes.set(delta.middle, delta.prefix);
  bytes.set(delta.base.subarray(delta.base.byteLength - delta.suffix), delta.prefix + delta.middle.byteLength);
  return bytes;
}
