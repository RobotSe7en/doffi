import type { DeepReadonly } from "../runtime.js";
import type { DocumentSection } from "../contracts/word-page.js";
import type { WordNodeView, WordSharedData } from "./types.js";
import { DocumentError } from "../errors.js";

export type PageStory = "header" | "footer";
export type PageVariant = "default" | "first" | "even";
export const storyKey = (kind: PageStory): "headers" | "footers" => (kind === "header" ? "headers" : "footers");
export interface PageStoryOptions {
  readonly sectionId: string;
  readonly kind: PageStory;
  readonly variant: PageVariant;
}
export interface PageNumberOptions extends PageStoryOptions {
  readonly field: "PAGE" | "NUMPAGES" | "none";
  readonly start?: number | null;
  readonly headerDistance?: number;
  readonly footerDistance?: number;
  readonly format?: DocumentSection["pageNumberFormat"];
}
export function resolveSection(shared: WordSharedData, { sectionId, kind, variant }: PageStoryOptions) {
  const index = shared.metadata.sections.findIndex(
    (section) => section.sectionId === sectionId || section.rootNodeId === sectionId,
  );
  const section = shared.metadata.sections[index];
  if (!section || !["header", "footer"].includes(kind) || !["default", "first", "even"].includes(variant))
    throw new DocumentError("InvalidOperation", "Invalid Word header or footer target.");
  const key = storyKey(kind),
    previous = shared.metadata.sections[index - 1];
  return { section, index, key, previous, id: section[key]?.[variant], prior: previous?.[key]?.[variant] };
}
export function firstStoryParagraph(node: WordNodeView): WordNodeView | undefined {
  if (node.text !== undefined) return node;
  for (const child of node.children) {
    const paragraph = firstStoryParagraph(child);
    if (paragraph) return paragraph;
  }
  return undefined;
}
export function storyUsers(shared: WordSharedData, id: string): readonly DeepReadonly<DocumentSection>[] {
  return shared.metadata.sections.filter((section) =>
    [section.headers, section.footers].some((refs) => Object.values(refs ?? {}).includes(id)),
  );
}

type WatermarkSource =
  | { readonly kind: "text"; readonly text: string }
  | { readonly kind: "image"; readonly bytes: Uint8Array; readonly mimeType: string };
export type WordWatermark = WatermarkSource & {
  readonly rotation?: number;
  readonly width?: number;
  readonly height?: number;
};
export function watermarkFrame(mark: WordWatermark, aspect: number) {
  const width = mark.width ?? 320,
    height = mark.height ?? width / aspect,
    rotation = mark.rotation ?? (mark.kind === "text" ? 315 : 0);
  if (
    ![height, width].every((n) => Number.isFinite(n) && n > 0 && n <= 10000) ||
    !Number.isFinite(rotation) ||
    Math.abs(rotation) > 3600 ||
    (mark.kind === "text" &&
      (!mark.text.trim() || mark.text.length > 256 || /[\u0000-\u001f\ud800-\udfff]/u.test(mark.text)))
  ) {
    throw new DocumentError("InvalidOperation", "Invalid watermark dimensions, angle or text.");
  }
  return {
    geometry: { x: 0, y: 0, width, height, rotation: ((rotation % 360) + 360) % 360, flipH: false, flipV: false },
    layout: {
      mode: "floating",
      horizontal: "page",
      vertical: "page",
      alignH: "center",
      alignV: "center",
      behindText: true,
      wrap: "none",
    },
    watermark: true,
  } as const;
}
export function storyEmbeds(node: WordNodeView): readonly { node: WordNodeView; id: string }[] {
  if (node.runs)
    return node.runs.flatMap((r) => {
      const id = r.embed?.source.attributes["data-node-id"];
      return id ? [{ node, id }] : [];
    });
  return node.children.flatMap(storyEmbeds);
}
