import { applyTemplate, templateSchema, placeholderSchema } from "./templates.js";
import { z } from "zod";
import { IdentifierSchema } from "../contracts/primitives.js";
import { PresentationSizeSchema } from "../contracts/presentation.js";
import { DocumentError } from "../errors.js";
import { compareOperations, itemKey } from "../kernel/fugue-text.js";
import type { OpEnvelope } from "../kernel/types.js";
import type { PresentationStyles, SlideChunkDescriptor, SlideNodeView } from "./types.js";

export const definitionPrefix = "presentation-definition:";
const font = z
  .string()
  .trim()
  .min(1)
  .max(96)
  .regex(/^[\p{Letter}\p{Number} ._-]+$/u);
const color = z.string().regex(/^#[\da-f]{6}$/i);
const scheme = z.enum([
  "lt1",
  "dk1",
  "lt2",
  "dk2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
]);
const background = z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("solid"), color }),
  z.strictObject({ kind: z.literal("theme"), role: scheme }),
  z.strictObject({ kind: z.literal("gradient"), from: color, to: color, angle: z.number().min(-360).max(360) }),
  z.strictObject({ kind: z.literal("image"), path: z.string().regex(/^assets\/[\da-f]{64}\.(?:png|jpg|webp)$/) }),
]);
export type PresentationBackground = z.infer<typeof background>;
const definitionSchema = z.discriminatedUnion("kind", [
  templateSchema,
  placeholderSchema,
  z.strictObject({ kind: z.literal("background"), chunkId: IdentifierSchema.optional(), background }),
  z.strictObject({
    kind: z.literal("size"),
    size: PresentationSizeSchema.extend({
      width: z.number().min(72).max(4032),
      height: z.number().min(72).max(4032),
    }),
  }),
  z.strictObject({
    kind: z.literal("theme"),
    themeId: IdentifierSchema,
    colors: z.partialRecord(scheme, color).optional(),
    fonts: z
      .partialRecord(z.enum(["major-ascii", "major-east-asia", "minor-ascii", "minor-east-asia"]), font)
      .optional(),
  }),
  z.strictObject({ kind: z.literal("masterTheme"), masterId: IdentifierSchema, themeId: IdentifierSchema }),
  z.strictObject({ kind: z.literal("notesTheme"), notesMasterId: IdentifierSchema, themeId: IdentifierSchema }),
  z.strictObject({ kind: z.literal("layoutMaster"), layoutId: IdentifierSchema, masterId: IdentifierSchema }),
]);
export type PresentationDefinitionEdit = z.infer<typeof definitionSchema>;
export function parseDefinition(value: unknown): PresentationDefinitionEdit {
  const result = definitionSchema.safeParse(value);
  if (!result.success) throw new DocumentError("InvalidOperation", "Invalid presentation definition.");
  return result.data;
}

export function definitionAffects(
  edit: PresentationDefinitionEdit,
  styles: PresentationStyles,
  slide: SlideChunkDescriptor,
): boolean {
  if (edit.kind === "background") return !edit.chunkId || slide.chunkId === edit.chunkId;
  if (edit.kind === "size") return true;
  if (edit.kind === "notesTheme") return slide.notesMasterId === edit.notesMasterId;
  if (edit.kind === "template" || edit.kind === "placeholder") {
    if (edit.surface === "layout") return slide.slide.layoutId === edit.id;
    if (edit.surface === "notes-master") return slide.notesMasterId === edit.id;
    return styles.presentation.metadata.presentation.layouts.some(
      (l) => l.layoutId === slide.slide.layoutId && l.masterId === edit.id,
    );
  }
  if (edit.kind === "layoutMaster") return slide.slide.layoutId === edit.layoutId;
  const p = styles.presentation.metadata.presentation;
  const masterId = p.layouts.find((l) => l.layoutId === slide.slide.layoutId)?.masterId;
  if (edit.kind === "masterTheme") return masterId === edit.masterId;
  return p.masters.find((m) => m.masterId === masterId)?.themeId === edit.themeId;
}

export function applyDefinition(
  styles: PresentationStyles,
  edit: PresentationDefinitionEdit,
  strict = true,
): PresentationStyles {
  const shared = styles.presentation,
    metadata = shared.metadata,
    p = metadata.presentation;
  const unknown = (): PresentationStyles => {
    if (!strict) return styles;
    throw new DocumentError("InvalidOperation", "Unknown or deleted presentation definition.");
  };
  let next = p,
    themeCss = styles.themeCss;
  switch (edit.kind) {
    case "background": {
      if (edit.chunkId && !shared.slides.some((s) => s.chunkId === edit.chunkId)) return unknown();
      if (edit.background.kind === "image" && !shared.assets[edit.background.path]) return unknown();
      const backgrounds = edit.chunkId ? new Map(styles.backgrounds) : new Map<string, PresentationBackground>();
      backgrounds.set(edit.chunkId ?? "*", edit.background);
      return { ...styles, backgrounds };
    }
    case "template":
    case "placeholder":
      return applyTemplate(styles, edit, unknown);
    case "size":
      next = { ...p, size: edit.size };
      break;
    case "masterTheme":
      if (
        !p.masters.some((m) => m.masterId === edit.masterId) ||
        !p.themes.some((t) => t.themeId === edit.themeId)
      )
        return unknown();
      next = {
        ...p,
        masters: p.masters.map((m) => (m.masterId === edit.masterId ? { ...m, themeId: edit.themeId } : m)),
      };
      break;
    case "notesTheme":
      if (
        !p.notesMasters.some((m) => m.notesMasterId === edit.notesMasterId) ||
        !p.themes.some((t) => t.themeId === edit.themeId)
      )
        return unknown();
      next = {
        ...p,
        notesMasters: p.notesMasters.map((m) =>
          m.notesMasterId === edit.notesMasterId ? { ...m, themeId: edit.themeId } : m,
        ),
      };
      break;
    case "layoutMaster":
      if (
        !p.layouts.some((l) => l.layoutId === edit.layoutId) ||
        !p.masters.some((m) => m.masterId === edit.masterId)
      )
        return unknown();
      next = {
        ...p,
        layouts: p.layouts.map((l) => (l.layoutId === edit.layoutId ? { ...l, masterId: edit.masterId } : l)),
      };
      break;
    case "theme": {
      const theme = p.themes.find((t) => t.themeId === edit.themeId);
      if (!theme || !/^[a-zA-Z_][\w-]*$/.test(theme.cssClass)) return unknown();
      const overrides = [
        ...Object.entries(edit.colors ?? {}).map(
          ([key, value]) => "--office-theme-" + key + ":" + value + ";--office-palette-" + key + ":" + value,
        ),
        ...Object.entries(edit.fonts ?? {}).map(([key, value]) => "--office-" + key + ':"' + value + '"'),
      ];
      if (!overrides.length) return unknown();
      themeCss += "\n." + theme.cssClass + "{" + overrides.join(";") + "}";
      break;
    }
  }
  return { ...styles, themeCss, presentation: { ...shared, metadata: { ...metadata, presentation: next } } };
}

// Each command has a stable, undoable root register in the initiating chunk.
// Replay in CRDT order, independent of which pages happen to be resident.
export function projectDefinitions(base: PresentationStyles): PresentationStyles {
  const active: OpEnvelope[] = [];
  for (const op of Object.values(base.presentation.catalogOperations ?? {})) {
    const p = op.payload;
    if (p.kind === "map-set" && p.key.startsWith(definitionPrefix)) active.push(op);
  }
  let result = base;
  for (const { payload } of active.sort(compareOperations)) {
    if (payload.kind === "map-set") result = applyDefinition(result, parseDefinition(payload.value), false);
  }
  return result;
}

/** Shared by scene construction and native serialization. Unedited slide
 * backgrounds retain their imported fills, references and image nodes. */
export function presentationSlideSurface(
  styles: PresentationStyles,
  chunkId: string,
  node: SlideNodeView,
): SlideNodeView {
  const paint = styles.backgrounds?.get(chunkId) ?? styles.backgrounds?.get("*");
  if (!paint || node.attributes["data-office-kind"] !== "slide") return node;
  const children = node.children.filter((n) => n.attributes["data-office-background-image"] !== "true");
  const css = (node.attributes.style ?? "")
    .split(";")
    .filter((s) => !/^\s*(--office-fill-|background(?:-color)?\s*:)/i.test(s));
  if (paint.kind === "image") {
    css.push("--office-fill-kind:image");
    const id = node.nodeId + "-background";
    children.unshift({
      tagName: "img",
      nodeId: id,
      parentId: node.nodeId,
      children: [],
      sourceIdentity: true,
      properties: {},
      attributes: { "data-office-background-image": "true", "data-node-id": id, src: paint.path, alt: "" },
    });
  } else if (paint.kind === "gradient") {
    css.push(
      "--office-fill-kind:linear",
      "--office-fill-angle:" + paint.angle,
      "--office-fill-stop-count:2",
      "--office-fill-stop-0-position:0",
      "--office-fill-stop-0-color:" + paint.from,
      "--office-fill-stop-1-position:1",
      "--office-fill-stop-1-color:" + paint.to,
    );
  } else {
    const color = paint.kind === "theme" ? "var(--office-theme-" + paint.role + ")" : paint.color;
    css.push("--office-fill-kind:solid", "--office-fill-color:" + color, "background-color:" + color);
  }
  return { ...node, children, attributes: { ...node.attributes, style: css.filter(Boolean).join(";") } };
}
// A transaction's target and observed version are attached to its immutable
// register name so compensating map-delete operations advance that target too.
export function presentationDefinitionScope(edit: PresentationDefinitionEdit): string {
  switch (edit.kind) {
    case "size":
      return "size";
    case "background":
      return "background:" + (edit.chunkId ?? "*");
    case "theme":
      return "theme:" + edit.themeId;
    case "layoutMaster":
      return "layout:" + edit.layoutId;
    case "masterTheme":
      return "master:" + edit.masterId;
    case "notesTheme":
      return "notes-master:" + edit.notesMasterId;
    case "placeholder":
    case "template":
      return edit.surface + ":" + edit.id;
  }
}
const versions = new WeakMap<PresentationStyles, Map<string, OpEnvelope>>();
function latest(a: OpEnvelope | undefined, b: OpEnvelope | undefined): OpEnvelope | undefined {
  return a && b ? (compareOperations(a, b) > 0 ? a : b) : (a ?? b);
}
export function presentationDefinitionVersion(
  styles: PresentationStyles,
  edit: string | PresentationDefinitionEdit,
): string | null {
  const scope = typeof edit === "string" ? edit : presentationDefinitionScope(edit);
  let index = versions.get(styles);
  if (!index) {
    index = new Map();
    for (const op of Object.values(styles.presentation.catalogOperations ?? {})) {
      const p = op.payload;
      if ((p.kind !== "map-set" && p.kind !== "map-delete") || !p.key.startsWith(definitionPrefix)) continue;
      const scope = p.key.slice(definitionPrefix.length).split("|", 1)[0]!;
      index.set(scope, latest(index.get(scope), op)!);
      if (scope.startsWith("background:")) index.set("all-backgrounds", latest(index.get("all-backgrounds"), op)!);
    }
    versions.set(styles, index);
  }
  const op = !scope.startsWith("background:")
    ? index.get(scope)
    : scope === "background:*"
      ? index.get("all-backgrounds")
      : latest(index.get(scope), index.get("background:*"));
  return op ? itemKey(op.opId) : null;
}
export function definitionKey(styles: PresentationStyles, edit: PresentationDefinitionEdit, id: string): string {
  const scope = presentationDefinitionScope(edit);
  if (scope.includes("|")) throw new DocumentError("InvalidOperation", "Invalid definition identifier.");
  return (
    definitionPrefix +
    scope +
    "|" +
    encodeURIComponent(presentationDefinitionVersion(styles, edit) ?? "") +
    "|" +
    id
  );
}
export function checkDefinitionVersion(
  styles: PresentationStyles,
  key: string,
  edit: PresentationDefinitionEdit,
): boolean {
  const expected = definitionKey(styles, edit, "");
  return key.startsWith(expected) && key.length > expected.length;
}
