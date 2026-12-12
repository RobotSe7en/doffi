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
