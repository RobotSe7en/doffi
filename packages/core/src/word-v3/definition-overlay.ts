import { equalDefinition, overlayWordParity, wordParityRecord } from "./parity-overlay.js";
import { DocumentError } from "../errors.js";
import { SourceStyleResolver } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { applyWordStyleRun } from "../word-style-context.js";
import { setWordStyles } from "./storage.js";
import type { WordChunkView, WordRecord, WordStyles, WordSharedData } from "./types.js";
import type { WordMetadata } from "../contracts/word.js";
const nativeDefinitions = new WeakMap<object, WordMetadata["numbering"][number]>();
interface DefinitionOverlay {
    readonly themeCss: string;
    readonly styles: NonNullable<WordStyles["word"]["metadata"]["word"]>["styles"];
    readonly numbering: NonNullable<WordStyles["word"]["metadata"]["word"]>["numbering"];
    readonly tabs: NonNullable<WordStyles["word"]["metadata"]["word"]>["tabs"];
    readonly overlayAssets: WordStyles["word"]["assets"];
}
const overlays = new WeakMap<WordStyles, {
    records: readonly WordRecord[]; value: DefinitionOverlay; metadata: WordSharedData["metadata"]; ownerLoaded: boolean;
}>();
function persistedCss(themeCss: string): { baseline: string; styles: string; numbering: Map<string, string> } {
    const numbering = new Map<string, string>();
    let styles = "";
    let baseline = themeCss.replace(/\n?\/\*doffi-word-overlay:(styles|numbering:([^*]+))\*\/([\s\S]*?)\/\*doffi-word-overlay:\1:end\*\//g, (_all, domain: string, id: string | undefined, css: string) => {
        if (domain === "styles") styles = css.trim(); else if (id) numbering.set(id, css.trim());
        return "";
    });
    const legacy = baseline.indexOf("/*doffi-word-overlay*/");
    if (legacy >= 0) { styles = [styles, baseline.slice(legacy + "/*doffi-word-overlay*/".length).trim()].filter(Boolean).join("\n"); baseline = baseline.slice(0, legacy); }
    return { baseline: baseline.trimEnd(), styles, numbering };
}
function mergeOverlay(current: WordStyles, overlay: DefinitionOverlay): WordStyles {
    const old = current.word.metadata.word;
    if (!old) return current;
    let assets = current.word.assets;
    if (Object.entries(overlay.overlayAssets).some(([path, ref]) => !equalDefinition(assets[path], ref))) assets = { ...assets, ...overlay.overlayAssets };
    const same = (a: readonly unknown[], b: readonly unknown[]): boolean => a === b || a.length === b.length && a.every((value, index) => equalDefinition(value, b[index]));
    if (assets === current.word.assets && current.themeCss === overlay.themeCss && same(old.styles, overlay.styles) && same(old.numbering, overlay.numbering) && same(old.tabs, overlay.tabs)) return current;
    return setWordStyles(current.tokens, overlay.themeCss, { ...current.word, assets, metadata: { ...current.word.metadata, word: { ...old, styles: overlay.styles, numbering: overlay.numbering, tabs: overlay.tabs } } });
}
type ResolvedWord = NonNullable<WordSharedData["metadata"]["word"]>;
type Source = NonNullable<WordSharedData["themeSource"]>;
function styleClasses(names: Set<string>, style?: ResolvedWord["styles"][number]): void {
    if (style) for (const name of [style.cssClass, style.runCssClass, ...Object.values(style.components ?? {}),
        ...(style.conditions ?? []).flatMap(c => [c.cssClass, ...Object.values(c.components ?? {})])]) if (name) names.add(name);
}
const classRule = /([^{}]+)\{([^{}]*)\}/g;
const selected = (selector: string, names: Set<string>) => [...selector.matchAll(/\.([A-Za-z0-9_-]+)/g)].some(match => names.has(match[1]!));

/** Recover only declarations hidden by the theme. The materialized projection
 * remains authoritative when the definition chunk has not been loaded. */
function themeBase(word: ResolvedWord, css: ReturnType<typeof persistedCss>, source: Source): ResolvedWord {
    const styles = new Map(word.styles.map(style => [style.styleId, style])), names = new Set<string>();
    for (const id of source.created) { styleClasses(names, styles.get(id)); styles.delete(id); }
    for (const style of source.styles) { styleClasses(names, styles.get(style.styleId)); styles.set(style.styleId, style); }
    if (names.size) {
        let pos = 0, result = "";
        for (const { offset, css: rule } of source.rules) {
            result += css.baseline.slice(pos, offset) + rule;
            pos = offset;
        }
        css.baseline = result + css.baseline.slice(pos);
        css.styles = source.overlayRules === undefined ? "" :
            css.styles.replace(classRule, (rule, selector: string) => selected(selector, names) ? "" : rule) + source.overlayRules;
    }
    const restored = { ...word, styles: [...styles.values()] };
    if (source.theme) restored.theme = source.theme;
    else delete restored.theme;
    if (word.nativeContent && source.relationships.length) {
        const relationships = [...word.nativeContent.relationships];
        for (const { index, relation } of source.relationships) relationships.splice(index, 0, relation);
        restored.nativeContent = { ...word.nativeContent, relationships };
    }
    return restored;
}

export function overlayWordDefinitions(base: WordStyles, current: WordStyles, views: readonly Pick<WordChunkView, "chunkId" | "records">[]): WordStyles {
    const records = views.flatMap(view => view.records.filter(wordDefinitionRecord)).sort((a,b)=>(a.versionClock??0)-(b.versionClock??0)||((a.versionActor??"")<(b.versionActor??"")?-1:(a.versionActor??"")>(b.versionActor??"")?1:0)||a.index-b.index);
    const owner = base.word.chunks.find(chunk => chunk.sectionIndex !== undefined) ?? base.word.chunks[0];
    const ownerLoaded = views.some(view => view.chunkId === owner?.chunkId);
    const cached = overlays.get(base);
    if (cached && cached.ownerLoaded === ownerLoaded && cached.metadata === current.word.metadata && equalDefinition(records, cached.records)) {
        cached.records = records;
        return mergeOverlay(current, cached.value);
    }
    let assets: WordStyles["word"]["assets"] = {};
    const saved = base.word.metadata.word;
    if (!saved) return current;
    const theme = records.find(record => record.field === "documentOptions" && (record.value as { key: string }).key === "theme");
    const persisted = persistedCss(ownerLoaded ? base.themeCss.replace(/\n?\/\*doffi-word-parity-theme\*\/[\s\S]*?\/\*doffi-word-parity-theme:end\*\//g, "") : base.themeCss);
    const initial = ownerLoaded && base.word.themeSource ? themeBase(saved, persisted, base.word.themeSource) : saved;
    const styles = new Map(initial.styles.map(s => [s.styleId, s])), numbering = new Map(initial.numbering.map(n => [n.numberingId, n])), tabs = new Map(initial.tabs.map(t => [t.paragraphNodeId, t])), css = new Map<string, string>();
    const overwritten = new Set<string>(), themeClasses = new Set<string>();
    const themeIds = new Set((theme?.value as { styleIds?: string[] } | undefined)?.styleIds);
    for (const record of records) if (record.field === "styleDefinitions") {
        const value = record.value as unknown as { styleId?: string; style?: WordMetadata["styles"][number] };
        const id = value.style?.styleId ?? value.styleId!;
        styleClasses(overwritten, styles.get(id)); styleClasses(overwritten, value.style);
        if (themeIds.has(id)) { styleClasses(themeClasses, styles.get(id)); styleClasses(themeClasses, value.style); }
    }
    const rules: { offset: number; css: string }[] = [];
    let overlayRules = "", removed = 0;
    const hasOverlay = !!persisted.styles;
    if (overwritten.size) {
        persisted.baseline = persisted.baseline.replace(classRule, (rule, selector: string, _body, offset: number) => {
            if (!selected(selector, overwritten)) return rule;
            if (themeClasses.size && selected(selector, themeClasses)) rules.push({ offset: offset - removed, css: rule });
            removed += rule.length;
            return "";
        });
        persisted.styles = persisted.styles.replace(classRule, (rule, selector: string) => {
            if (!selected(selector, overwritten)) return rule;
            if (themeClasses.size && selected(selector, themeClasses)) overlayRules += rule;
            return "";
        });
    }
    const themeSource: Source | undefined = !ownerLoaded ? base.word.themeSource : theme ? {
        ...(initial.theme ? { theme: initial.theme } : {}),
        relationships: initial.nativeContent?.relationships.flatMap((relation, index) =>
            relation.root && relation.type.endsWith("/theme") ? [{ index, relation }] : []) ?? [],
        styles: initial.styles.filter(style => themeIds.has(style.styleId)),
        created: [...themeIds].filter(id => !styles.has(id)), rules, ...(hasOverlay ? { overlayRules } : {}),
    } : undefined;
    let stylesChanged = false;
    for (const record of records) {
            if(record.versionClock!==undefined&&(!Number.isSafeInteger(record.versionClock)||record.versionClock<0)||record.versionActor!==undefined&&typeof record.versionActor!=="string")throw new DocumentError("InvalidDocument","Invalid Word definition version.");
            if (record.field === "styleDefinitions") {
                stylesChanged = true;
                const definition = record.value as unknown as {
                    styleId?: string;
                    deleted?: boolean;
                    style?: WordMetadata["styles"][number];
                    css?: string;
                };
                const id = definition.style?.styleId ?? definition.styleId;
                if (!id)
                    continue;
                if (definition.deleted) {
                    styles.delete(id);
                    css.delete(id);
                }
                else if (definition.style) {
                    if (definition.style.default)
                        for (const [key, style] of styles)
                            if (style.kind === definition.style.kind && key !== id && style.default)
                                styles.set(key, { ...style, default: false });
                    styles.set(id, definition.style);
                    css.set(id, definition.css ?? "");
                }
            }
            else if (record.field === "numberingDefinitions") {
                const definition = record.value as unknown as WordMetadata["numbering"][number] & {
                    css?: string;
                };
                const { css: extra, assets: refs, ...native } = definition as typeof definition & {
                    assets?: typeof assets;
                };
                if (refs && Object.keys(refs).some(path => assets[path] !== refs[path]))
                    assets = { ...assets, ...refs };
                let clean = nativeDefinitions.get(definition);
                if (!clean) {
                    clean = native;
                    nativeDefinitions.set(definition, clean);
                }
                numbering.set(definition.numberingId, clean);
                if (extra !== undefined) persisted.numbering.set(definition.numberingId, extra);
            }
            else if (record.field === "tabs") {
                const definition = record.value as unknown as WordMetadata["tabs"][number];
                tabs.set(definition.paragraphNodeId, definition);
            }
        }
    const baseline = persisted.baseline;
    if (stylesChanged) {
        const resolver = new SourceStyleResolver([baseline, persisted.styles, ...css.values()], DEFAULT_DOCUMENT_READ_LIMITS), cache = new Map<string, {
            p: Record<string, string>;
            r: Record<string, string>;
            table: Record<string, string>; cell: Record<string, string>; row: Record<string, string>;
        }>(), active = new Set<string>();
        const resolve = (id: string): {
            p: Record<string, string>;
            r: Record<string, string>;
            table: Record<string, string>; cell: Record<string, string>; row: Record<string, string>;
        } => { const known = cache.get(id); if (known)
            return known; if (active.has(id))
            throw new DocumentError("InvalidDocument","Cyclic Word style definitions."); active.add(id); const style = styles.get(id)!; const parent = style.basedOn && styles.has(style.basedOn) ? resolve(style.basedOn) : { p: {}, r: {}, table: {}, cell: {}, row: {} }; const combined = { ...resolver.specifiedClass(style.cssClass), ...(style.runCssClass ? resolver.specifiedClass(style.runCssClass) : {}) }; const runKey = (key: string): boolean => /^(?:font-|color$|background-color$|text-(?:decoration|transform)|vertical-align$|letter-spacing$|word-spacing$|--word-(?:font|run|kerning|language|bold|italic|opentype|dstrike|underline)|--office-)/.test(key); const ownP = style.components?.p ? resolver.specifiedClass(style.components.p) : Object.fromEntries(Object.entries(combined).filter(([key]) => !runKey(key))), ownR = style.components?.r ? resolver.specifiedClass(style.components.r) : Object.fromEntries(Object.entries(combined).filter(([key]) => runKey(key))), ownTable = style.components?.table ? resolver.specifiedClass(style.components.table) : {}; const result = { p: { ...parent.p, ...ownP }, r: style.kind === "table" ? { ...parent.r, ...ownR } : applyWordStyleRun(parent.r, ownR), table: { ...parent.table, ...ownTable }, cell: { ...parent.cell, ...(style.components?.cell ? resolver.specifiedClass(style.components.cell) : {}) }, row: { ...parent.row, ...(style.components?.row ? resolver.specifiedClass(style.components.row) : {}) } }; active.delete(id); cache.set(id, result); return result; };
        const flattened: string[] = [];
        for (const style of styles.values()) {
            const result = resolve(style.styleId);
            flattened.push(`.${style.cssClass}{${Object.entries({ ...result.p, ...result.r, ...result.table, ...result.cell, ...result.row }).map(([key, value]) => key + ":" + value).join(";")}}`);
            if (style.runCssClass)
                flattened.push(`.${style.runCssClass}{${Object.entries(result.r).map(([key, value]) => key + ":" + value).join(";")}}`);
        }
        // Preserve each style's own component and conditional rules for future edits.
        const emitted = new Set<string>();
        for (const style of styles.values()) for (const name of [...Object.values(style.components ?? {}), ...(style.conditions ?? []).flatMap(condition => [condition.cssClass, ...Object.values(condition.components ?? {})])]) {
            if (!name || emitted.has(name)) continue;
            emitted.add(name);
            flattened.push(`.${name}{${Object.entries(resolver.specifiedClass(name)).map(([key, value]) => key + ":" + value).join(";")}}`);
        }
        persisted.styles = flattened.join("\n");
    }
    const previous = current.word.metadata.word;
    const priorStyles = new Map(previous?.styles.map(style => [style.styleId, style]));
    const priorNumbering = new Map(previous?.numbering.map(definition => [definition.numberingId, definition]));
    const priorTabs = new Map(previous?.tabs.map(tab => [tab.paragraphNodeId, tab]));
    for (const [id, value] of styles) {
        const prior = priorStyles.get(id);
        if (prior && equalDefinition(prior, value))
            styles.set(id, prior);
    }
    for (const [id, value] of numbering) {
        const prior = priorNumbering.get(id);
        if (prior && equalDefinition(prior, value))
            numbering.set(id, prior);
    }
    for (const [id, value] of tabs) {
        const prior = priorTabs.get(id);
        if (prior && equalDefinition(prior, value))
            tabs.set(id, prior);
    }
    const themeCss = baseline + (persisted.styles ? "\n/*doffi-word-overlay:styles*/\n" + persisted.styles + "\n/*doffi-word-overlay:styles:end*/" : "") + [...persisted.numbering].map(([id, css]) => `\n/*doffi-word-overlay:numbering:${id}*/\n${css}\n/*doffi-word-overlay:numbering:${id}:end*/`).join("");
    const reuse = <T>(values: readonly T[], original: readonly T[]): readonly T[] => values.length === original.length && values.every((value, i) => value === original[i]) ? original : values;
    const value: DefinitionOverlay = { themeCss, styles: reuse([...styles.values()], initial.styles), numbering: reuse([...numbering.values()], initial.numbering), tabs: reuse([...tabs.values()], initial.tabs), overlayAssets: assets };
    const result = overlayWordParity(base, mergeOverlay(current, value), records.filter(wordParityRecord), initial, themeSource);
    overlays.set(base, { records, value: { ...value, themeCss: result.themeCss }, ownerLoaded, metadata: result.word.metadata });
    return result;
}
export function wordDefinitionRecord(record: WordRecord): boolean { return wordParityRecord(record) || ["styleDefinitions", "numberingDefinitions", "tabs"].includes(record.field); }
