import { z } from "zod";
import { IdentifierSchema } from "../contracts/primitives.js";
import { PresentationSizeSchema } from "../contracts/presentation.js";
import { DocumentError } from "../errors.js";
import { compareOperations } from "../kernel/fugue-text.js";
import type { OpEnvelope } from "../kernel/types.js";
import type { PresentationStyles, SlideChunkDescriptor } from "./types.js";

export const definitionPrefix = "presentation-definition:";
const font = z.string().trim().min(1).max(96).regex(/^[\p{Letter}\p{Number} ._-]+$/u);
const color = z.string().regex(/^#[\da-f]{6}$/i);
const scheme = z.enum(["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]);
const definitionSchema = z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.literal("size"), size: PresentationSizeSchema.extend({
        width: z.number().min(72).max(4032), height: z.number().min(72).max(4032),
    }) }),
    z.strictObject({ kind: z.literal("theme"), themeId: IdentifierSchema,
        colors: z.partialRecord(scheme, color).optional(),
        fonts: z.partialRecord(z.enum(["major-ascii", "major-east-asia", "minor-ascii", "minor-east-asia"]), font).optional(),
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

export function definitionAffects(edit: PresentationDefinitionEdit, styles: PresentationStyles, slide: SlideChunkDescriptor): boolean {
    if (edit.kind === "size" || edit.kind === "notesTheme") return true;
    if (edit.kind === "layoutMaster") return slide.slide.layoutId === edit.layoutId;
    const p = styles.presentation.metadata.presentation;
    const masterId = p.layouts.find(l => l.layoutId === slide.slide.layoutId)?.masterId;
    if (edit.kind === "masterTheme") return masterId === edit.masterId;
    return p.masters.find(m => m.masterId === masterId)?.themeId === edit.themeId;
}

export function applyDefinition(styles: PresentationStyles, edit: PresentationDefinitionEdit, strict = true): PresentationStyles {
    const shared = styles.presentation, metadata = shared.metadata, p = metadata.presentation;
    const unknown = (): PresentationStyles => {
        if (!strict) return styles;
        throw new DocumentError("InvalidOperation", "Unknown or deleted presentation definition.");
    };
    let next = p, themeCss = styles.themeCss;
    switch (edit.kind) {
        case "size": next = { ...p, size: edit.size }; break;
        case "masterTheme":
            if (!p.masters.some(m => m.masterId === edit.masterId) || !p.themes.some(t => t.themeId === edit.themeId)) return unknown();
            next = { ...p, masters: p.masters.map(m => m.masterId === edit.masterId ? { ...m, themeId: edit.themeId } : m) }; break;
        case "notesTheme":
            if (!p.notesMasters.some(m => m.notesMasterId === edit.notesMasterId) || !p.themes.some(t => t.themeId === edit.themeId)) return unknown();
            next = { ...p, notesMasters: p.notesMasters.map(m => m.notesMasterId === edit.notesMasterId ? { ...m, themeId: edit.themeId } : m) }; break;
        case "layoutMaster":
            if (!p.layouts.some(l => l.layoutId === edit.layoutId) || !p.masters.some(m => m.masterId === edit.masterId)) return unknown();
            next = { ...p, layouts: p.layouts.map(l => l.layoutId === edit.layoutId ? { ...l, masterId: edit.masterId } : l) }; break;
        case "theme": {
            const theme = p.themes.find(t => t.themeId === edit.themeId);
            if (!theme || !/^[a-zA-Z_][\w-]*$/.test(theme.cssClass)) return unknown();
            const overrides = [
                ...Object.entries(edit.colors ?? {}).map(([key, value]) => "--office-theme-" + key + ":" + value),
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
