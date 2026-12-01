const contexts = new WeakMap<Document, CanvasRenderingContext2D | null>();

/** Reuse one offscreen 2D text-measurement context per Document instead of
 * allocating a fresh canvas on every layout pass or chart render. */
export function sharedMeasureContext(document: Document): CanvasRenderingContext2D | null {
  if (contexts.has(document)) return contexts.get(document) ?? null;
  const context = document.createElement("canvas").getContext("2d");
  contexts.set(document, context);
  return context;
}
