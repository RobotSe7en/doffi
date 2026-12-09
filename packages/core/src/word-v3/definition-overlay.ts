import { DocumentError } from "../errors.js";
import { SourceStyleResolver } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { applyWordStyleRun } from "../word-style-context.js";
import { setWordStyles } from "./storage.js";
import type { WordChunkView, WordRecord, WordStyles } from "./types.js";
import type { WordMetadata } from "../contracts/word.js";
const nativeDefinitions = new WeakMap<object, WordMetadata["numbering"][number]>();
const equalDefinition = (a: unknown, b: unknown): boolean => { if (a === b)
    return true; if (!a || !b || typeof a !== "object" || typeof b !== "object" || Array.isArray(a) !== Array.isArray(b))
    return false; const left = Object.entries(a), right = Object.keys(b); return left.length === right.length && left.every(([key, value]) => Object.prototype.hasOwnProperty.call(b, key) && equalDefinition(value, (b as Record<string, unknown>)[key])); };
/** Deterministic, idempotent definition overlays. Never appends to an earlier projection. */
export function overlayWordDefinitions(base: WordStyles, current: WordStyles, views: readonly WordChunkView[]): WordStyles {
    let assets = current.word.assets;
    const initial = base.word.metadata.word;
    if (!initial)
        return current;
    const styles = new Map(initial.styles.map(s => [s.styleId, s])), numbering = new Map(initial.numbering.map(n => [n.numberingId, n])), tabs = new Map(initial.tabs.map(t => [t.paragraphNodeId, t])), css = new Map<string, string>();
    for (const record of views.flatMap(view=>view.records).sort((a,b)=>(a.versionClock??0)-(b.versionClock??0)||((a.versionActor??"")<(b.versionActor??"")?-1:(a.versionActor??"")>(b.versionActor??"")?1:0)||a.index-b.index)) {
            if(record.versionClock!==undefined&&(!Number.isSafeInteger(record.versionClock)||record.versionClock<0)||record.versionActor!==undefined&&typeof record.versionActor!=="string")throw new DocumentError("InvalidDocument","Invalid Word definition version.");
            if (record.field === "styleDefinitions") {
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
                if (extra)
                    css.set("numbering:" + definition.numberingId, extra);
            }
            else if (record.field === "tabs") {
                const definition = record.value as unknown as WordMetadata["tabs"][number];
                tabs.set(definition.paragraphNodeId, definition);
            }
        }
    const baseline = base.themeCss.split("\n/*doffi-word-overlay*/")[0]!;
    if ([...css.keys()].some(key => !key.startsWith("numbering:"))) {
        const resolver = new SourceStyleResolver([baseline, ...css.values()], DEFAULT_DOCUMENT_READ_LIMITS), cache = new Map<string, {
            p: Record<string, string>;
            r: Record<string, string>;
            table: Record<string, string>;
        }>(), active = new Set<string>();
        const resolve = (id: string): {
            p: Record<string, string>;
            r: Record<string, string>;
            table: Record<string, string>;
        } => { const known = cache.get(id); if (known)
            return known; if (active.has(id))
            throw new DocumentError("InvalidDocument","Cyclic Word style definitions."); active.add(id); const style = styles.get(id)!; const parent = style.basedOn && styles.has(style.basedOn) ? resolve(style.basedOn) : { p: {}, r: {}, table: {} }; const combined = { ...resolver.specifiedClass(style.cssClass), ...(style.runCssClass ? resolver.specifiedClass(style.runCssClass) : {}) }; const runKey = (key: string): boolean => /^(?:font-|color$|background-color$|text-(?:decoration|transform)|vertical-align$|letter-spacing$|word-spacing$|--word-(?:font|run|kerning|language|bold|italic|opentype|dstrike|underline)|--office-)/.test(key); const ownP = style.components?.p ? resolver.specifiedClass(style.components.p) : Object.fromEntries(Object.entries(combined).filter(([key]) => !runKey(key))), ownR = style.components?.r ? resolver.specifiedClass(style.components.r) : Object.fromEntries(Object.entries(combined).filter(([key]) => runKey(key))), ownTable = style.components?.table ? resolver.specifiedClass(style.components.table) : {}; const result = { p: { ...parent.p, ...ownP }, r: style.kind === "table" ? { ...parent.r, ...ownR } : applyWordStyleRun(parent.r, ownR), table: { ...parent.table, ...ownTable } }; active.delete(id); cache.set(id, result); return result; };
        const flattened: string[] = [];
        for (const style of styles.values()) {
            const result = resolve(style.styleId);
            flattened.push(`.${style.cssClass}{${Object.entries({ ...result.p, ...result.r, ...result.table }).map(([key, value]) => key + ":" + value).join(";")}}`);
            if (style.runCssClass)
                flattened.push(`.${style.runCssClass}{${Object.entries(result.r).map(([key, value]) => key + ":" + value).join(";")}}`);
        }
        css.set("resolved", flattened.join("\n"));
    }
    const previous = current.word.metadata.word;
    for (const [id, value] of styles) {
        const prior = previous?.styles.find(style => style.styleId === id);
        if (prior && equalDefinition(prior, value))
            styles.set(id, prior);
    }
    for (const [id, value] of numbering) {
        const prior = previous?.numbering.find(definition => definition.numberingId === id);
        if (prior && equalDefinition(prior, value))
            numbering.set(id, prior);
    }
    for (const [id, value] of tabs) {
        const prior = previous?.tabs.find(tab => tab.paragraphNodeId === id);
        if (prior && equalDefinition(prior, value))
            tabs.set(id, prior);
    }
    const themeCss = base.themeCss.split("\n/*doffi-word-overlay*/")[0] + (css.size ? "\n/*doffi-word-overlay*/\n" + [...css.values()].join("\n") : ""), word = { ...current.word.metadata.word!, styles: [...styles.values()], numbering: [...numbering.values()], tabs: [...tabs.values()] };
    const old = current.word.metadata.word;
    if (assets === current.word.assets && themeCss === current.themeCss && old && word.styles.length === old.styles.length && word.numbering.length === old.numbering.length && word.tabs.length === old.tabs.length && word.styles.every((v, i) => v === old.styles[i]) && word.numbering.every((v, i) => v === old.numbering[i]) && word.tabs.every((v, i) => v === old.tabs[i]))
        return current;
    return setWordStyles(current.tokens, themeCss, { ...current.word, assets, metadata: { ...current.word.metadata, word } });
}
export function wordDefinitionRecord(record: WordRecord): boolean { return ["styleDefinitions", "numberingDefinitions", "tabs"].includes(record.field); }
