export const FNV1A_OFFSET = 2166136261;

export function fnv1aStep(hash: number, value: number): number {
  return Math.imul(hash ^ value, 16777619);
}

export function fnv1aString(hash: number, text: string): number {
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 16777619);
  return hash;
}

export function fnv1aUint32(hash: number): number {
  return hash >>> 0;
}
