import { applyWordStyleRun } from "../word-style-context.js";
import { encodeThemeCss } from "../chunk-package/codec.js";
import { DocumentError } from "../errors.js";
import { SourceStyleResolver } from "../document/source-css.js";
import { isValidCssPropertyValue } from "../document/css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { WordNumberLevelSchema, WordStyleSchema } from "../contracts/word.js";
import { wordMarkCssEntries, wordStage3MarkKeys, wordUnderlineStyles } from "./mark-css.js";
import type { WordFormat, WordStyleInput, WordNumberingInput } from "./word-session.js";
import type { WordStyles } from "./types.js";
import type { WordMetadata } from "../contracts/word.js";
const fail = (text: string): never => { throw new DocumentError("InvalidOperation", text); };
export function validateWordProperties(properties: Readonly<Record<string, string | null>>): void {
    for (const [key, value] of Object.entries(properties))
        if (!/^(?:--[A-Za-z0-9-]+|[a-z][a-z-]*)$/.test(key) || key.length > 128 || value !== null && (typeof value !== "string" || value.length > 16384 || /[;{}!\u0000-\u001f]|url\s*\(|expression\s*\(/i.test(value) || (!key.startsWith("--word-") && key !== "--office-font-decoration-reset" && !isValidCssPropertyValue(key, value))))
            fail("Unsupported or unsafe Word formatting property: " + key);
    encodeThemeCss("p{" + Object.entries(properties).filter(([, value]) => value !== null).map(([key, value]) => key + ":" + value).join(";") + "}");
}
export function validateWordFormat(format: WordFormat): void {
    const bool = ["bold", "italic", "underline", "strike", "dstrike", "vanish", "snapToGrid", "csBold", "csItalic", "openTypeContextualAlternates"];
    for (const [key, value] of Object.entries(format)) {
        if (key === "revision")
            continue;
        if (!(wordStage3MarkKeys as readonly string[]).includes(key) || value !== null && !["boolean", "number", "string"].includes(typeof value))
            fail("Invalid Word character mark.");
        if (value === null || value === undefined)
            continue;
        if (bool.includes(key) && typeof value !== "boolean")
            fail("A character toggle must be boolean.");
        if (typeof value === "number" && !Number.isFinite(value))
            fail("A character number must be finite.");
        if (typeof value === "string" && /[;{}!\u0000-\u001f]|url\s*\(|expression\s*\(/i.test(value))
            fail("Unsafe Word character value.");
        if (["ascii", "hAnsi", "eastAsia", "cs"].includes(key) && (typeof value !== "string" || !isValidCssPropertyValue("font-family", value)))
            fail("A font role requires a valid source font family.");
        if (key === "runShading" && (typeof value !== "string" || !isValidCssPropertyValue("background-color", value) || /var\(/i.test(value)))
            fail("Character shading requires a valid color.");
        if (key === "charBorder" && (typeof value !== "string" || !isValidCssPropertyValue("border", value) || /var\(/i.test(value)))
            fail("A character border requires a valid line and color.");
        if (key === "charScale" && (!Number.isInteger(value) || Number(value) < 1 || Number(value) > 600))
            fail("Character scale must be an integer from 1 to 600.");
        if (key === "charPosition" && (!Number.isInteger(value) || Math.abs(Number(value)) > 3170))
            fail("Character position must use half points from -3170 to 3170.");
        if (key === "underlineStyle" && !(wordUnderlineStyles as readonly unknown[]).includes(value))
            fail("Unknown native underline style.");
        if (["fontSize", "csFontSize", "kerning", "letterSpacing"].includes(key)) {
            const match = typeof value === "string" ? /^(-?(?:\d+(?:\.\d+)?|\.\d+))(pt|px)$/.exec(value) : undefined;
            if (typeof value !== "number" && !match)
                fail("Character lengths require a finite number or an exact pt/px value.");
            const points = typeof value === "number" ? value : Number(match![1]) * (match![2] === "px" ? .75 : 1);
            const lower = key === "letterSpacing" ? -1584 : key === "kerning" ? 0 : 1;
            if (!Number.isFinite(points) || points < lower || points > 1638 || (key !== "letterSpacing" && Math.abs(points * 2 - Math.round(points * 2)) > 1e-8))
                fail("Character size/kerning must use valid half points; spacing must be in range.");
        }
        const enums: Record<string, readonly unknown[]> = { verticalAlign: ["baseline", "super", "sub"], fontVariant: ["normal", "small-caps"], textTransform: ["none", "uppercase"], emphasis: ["none", "dot", "comma", "circle", "underDot"], openTypeLigatures: ["none", "standard", "contextual", "historical", "discretional", "standardContextual", "standardHistorical", "contextualHistorical", "standardDiscretional", "contextualDiscretional", "historicalDiscretional", "standardContextualHistorical", "standardContextualDiscretional", "standardHistoricalDiscretional", "contextualHistoricalDiscretional", "all"], openTypeNumSpacing: ["default", "proportional", "tabular"], openTypeNumForm: ["default", "lining", "oldStyle"] };
        if (enums[key] && !enums[key]!.includes(value))
            fail("Unknown character option: " + key);
        if (key === "openTypeStylisticSet" && value !== "none" && value !== "0" && value !== 0 && !String(value).split(",").every(v => /^\d+$/.test(v) && Number(v) >= 1 && Number(v) <= 20))
            fail("Stylistic sets must be 1–20.");
        if (key.startsWith("lang") && (typeof value !== "string" || !/^[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*$/.test(value)))
            fail("Invalid language tag.");
        if (key === "hyperlink" && !/^(?:https?:|mailto:)/i.test(String(value)))
            fail("Unsafe hyperlink.");
    }
    validateWordProperties(Object.fromEntries(wordMarkCssEntries(format as Readonly<Record<string, import("../kernel/types.js").KernelValue>>).filter(([key]) => !["font-family"].includes(key))));
}
const cssText = (props: Readonly<Record<string, string>>): string => Object.entries(props).map(([k, v]) => k + ":" + v).join(";");
export function builtinWordStyle(id: string): WordStyleInput {
    const heading = /^Heading([1-6])$/.exec(id), common = { styleId: id, kind: "paragraph" as const, basedOn: "Normal", qFormat: true };
    if (heading) {
        const n = Number(heading[1]);
        return { ...common, name: "标题 " + n, outlineLevel: n - 1, nextStyleId: "Normal", font: { "font-weight": "bold", "font-size": [24, 18, 14, 12, 11, 10][n - 1] + "pt" }, paragraph: { "margin-top": "12pt", "margin-bottom": "6pt" } };
    }
    const presets: Record<string, WordStyleInput> = { Normal: { styleId: id, name: "正文", kind: "paragraph", default: true, qFormat: true, font: { "font-size": "12pt" } }, NoSpacing: { ...common, name: "无间隔", paragraph: { "margin-top": "0pt", "margin-bottom": "0pt", "line-height": "1" } }, Title: { ...common, name: "标题", font: { "font-size": "28pt" } }, Subtitle: { ...common, name: "副标题", font: { "font-size": "14pt", "color": "#595959" } }, Quote: { ...common, name: "引用", font: { "font-style": "italic" }, paragraph: { "margin-left": "24pt", "margin-right": "24pt" } }, IntenseQuote: { ...common, name: "明显引用", font: { "font-style": "italic", "color": "#2f5496" }, paragraph: { "margin-left": "36pt", "margin-right": "36pt" } }, Strong: { styleId: id, name: "要点", kind: "character", font: { "font-weight": "bold" }, qFormat: true }, Emphasis: { styleId: id, name: "强调", kind: "character", font: { "font-style": "italic" }, qFormat: true } };
    return presets[id] ?? fail("Unknown Word style.");
}
export function compileWordStyle(styles: WordStyles, input: WordStyleInput): {
    style: WordMetadata["styles"][number];
    css: string;
} {
    for(const value of [input.name,input.aliases])if(value!==undefined&&(value.length>512||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value)))fail("Invalid Word style name or aliases.");
    const word = styles.word.metadata.word!, old = word.styles.find(s => s.styleId === input.styleId), resolver = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS);
    if (old && old.kind !== input.kind)
        fail("A style cannot change its native kind.");
    const cssClass = old?.cssClass ?? "word-v3-style-" + input.styleId.replace(/[^A-Za-z0-9_-]/g, "_"), runCssClass = old?.runCssClass ?? cssClass + "-run";
    const style = { ...old, styleId: input.styleId, kind: input.kind, cssClass, runCssClass, components: { ...old?.components, p: cssClass + "-p", r: cssClass + "-r", ...(input.kind === "table" ? { table: cssClass + "-table" } : {}) }, ...Object.fromEntries(["name", "aliases", "basedOn", "nextStyleId", "linkedStyleId", "outlineLevel", "qFormat", "uiPriority", "default"].filter(k => (input as unknown as Record<string, unknown>)[k] !== undefined).map(k => [k, (input as unknown as Record<string, unknown>)[k]])) } as WordMetadata["styles"][number];
    for (const key of ["basedOn", "nextStyleId", "linkedStyleId", "outlineLevel"] as const)
        if ((style as unknown as Record<string, unknown>)[key] === null)
            delete (style as unknown as Record<string, unknown>)[key];
    const definitions = new Map(word.styles.map(s => [s.styleId, s]));
    definitions.set(style.styleId, style);
    const seen = new Set<string>();
    let cursor: typeof style | undefined = style;
    while (cursor?.basedOn) {
        if (seen.has(cursor.styleId))
            fail("Style inheritance contains a cycle.");
        seen.add(cursor.styleId);
        const parent = definitions.get(cursor.basedOn);
        if (!parent || parent.kind !== style.kind)
            fail("A base style must exist and have the same kind.");
        cursor = parent as typeof style;
    }
    for (const ref of [style.nextStyleId, style.linkedStyleId])
        if (ref && !definitions.has(ref))
            fail("A linked or next style must exist.");
    const current = old ? resolver.specifiedClass(old.cssClass) : {}, own = (role: "p" | "r" | "table", reset: boolean | undefined, changes: Readonly<Record<string, string | null>> | undefined): Record<string, string> => { const prior = reset ? {} : old?.components?.[role] ? { ...resolver.specifiedClass(old.components[role]!) } : Object.fromEntries(Object.entries(current).filter(([key]) => role === "r" ? /^(?:font-|color$|background-color$|text-decoration|text-transform|vertical-align|letter-spacing|--word-(?:font|run|kerning|language|bold|italic|opentype|dstrike|underline))/.test(key) : role === "table" ? /^(?:border|padding|width|table-|--word-table)/.test(key) : !/^(?:font-|color$|background-color$|text-decoration|text-transform|vertical-align|letter-spacing|--word-(?:font|run|kerning|language|bold|italic|opentype|dstrike|underline))/.test(key))); for (const [k, v] of Object.entries(changes ?? {}))
        v === null ? delete prior[k] : prior[k] = v; validateWordProperties(prior); return prior; };
    const fontChanges={...input.font};if(input.font?.["font-family"]!==undefined)for(const role of["ascii","hAnsi","eastAsia","cs"])if(fontChanges["--word-font-"+role]===undefined)fontChanges["--word-font-"+role]=input.font["font-family"]!;
    const p = own("p", input.resetParagraph, input.paragraph), r = own("r", input.resetFont, fontChanges), table = own("table", input.resetTable, input.table), base = style.basedOn ? definitions.get(style.basedOn) : undefined, baseP = base ? resolver.classStyle(base.cssClass) : {}, baseR = base ? resolver.classStyle(base.runCssClass ?? base.cssClass) : {}, flattened = { ...baseP, ...baseR, ...p, ...r, ...table };
    if (input.kind !== "table")
        for (const [key, active] of [["font-weight", "bold"], ["font-style", "italic"], ["font-variant", "small-caps"], ["text-transform", "uppercase"]]) {
            const requested = input.font?.[key!];
            if (requested === undefined || requested === null)
                continue;
            const enabled = key === "font-weight" ? /bold|^[6-9]00$/.test(requested) : requested === active, inherited = key === "font-weight" ? /bold|^[6-9]00$/.test(baseR[key!] ?? "") : baseR[key!] === active;
            if (enabled === inherited)
                delete r[key!];
            else
                r[key!] = active!;
        }
    const resolvedR = input.kind === "table" ? { ...baseR, ...r } : applyWordStyleRun(baseR, r);
    Object.assign(flattened, resolvedR);
    style.paragraphProperties = Object.keys(p);
    style.runProperties = Object.keys(r);
    let css = `.${style.components!.p}{${cssText(p)}}\n.${style.components!.r}{${cssText(r)}}\n.${style.cssClass}{${cssText(flattened)}}\n.${runCssClass}{${cssText(resolvedR)}}`;
    if (input.kind === "table")
        css += `\n.${style.components!.table}{${cssText(table)}}`;
    const conditions = new Map((old?.conditions ?? []).map(c => [c.region, c])), conditionCss = new Map((old?.conditions ?? []).map(c => [c.region, resolver.specifiedClass(c.cssClass)]));
    for (const condition of input.conditions ?? []) {
        if (condition.clear) {
            conditions.delete(condition.region);
            conditionCss.delete(condition.region);
            continue;
        }
        const name = cssClass + "-" + condition.region, prior = conditions.get(condition.region), props = { ...(prior ? resolver.specifiedClass(prior.cssClass) : {}), ...condition.properties };
        for (const key of Object.keys(props))
            if (props[key] === null)
                delete props[key];
        validateWordProperties(props as Record<string, string>);
        conditions.set(condition.region, { region: condition.region, cssClass: name });
        conditionCss.set(condition.region, props as Record<string, string>);
    }
    for (const [region, condition] of conditions)
        css += `\n.${condition.cssClass}{${cssText(conditionCss.get(region) ?? {})}}`;
    if (conditions.size)
        style.conditions = [...conditions.values()];
    else
        delete style.conditions;
    const parsed = WordStyleSchema.safeParse(style);
    if (!parsed.success)
        fail("Invalid Word style definition.");
    return { style: parsed.data!, css };
}
export function compileWordNumbering(input: WordNumberingInput, image?: {
    path: string;
    width: number;
    height: number;
    level?: number;
}): WordMetadata["numbering"][number] & {
    css: string;
} {
    if (!/^[A-Za-z0-9_-]+$/.test(input.numberingId))
        fail("Invalid numbering identifier.");
    const preset = input.preset ?? "decimal", bullet = ["disc", "circle", "square"].includes(preset), symbol = preset === "circle" ? "◦" : preset === "square" ? "▪" : "•";
    const definitions: NonNullable<WordNumberingInput["levels"]> = input.levels ?? Array.from({ length: 9 }, (_, level) => ({ level, start: 1, format: bullet ? "bullet" as const : preset as "decimal" | "lowerLetter" | "upperRoman", text: bullet ? symbol : `%${level + 1}.`, suffix: "tab" as const, indent: (level + 1) * 18, hanging: 18 }));
    if (!definitions.length || definitions.length > 9 || new Set(definitions.map(l => l.level)).size !== definitions.length)
        fail("A list needs 1–9 distinct levels.");
    const css: string[] = [];
    const levels = definitions.map(level => { if(level.text.length>4096||/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(level.text))fail("Invalid numbering text.");
        const { font, indent, hanging, pictureBullet, ...native } = level; const properties = { ...(font ? { "font-family": JSON.stringify(font) } : {}), ...(indent !== undefined ? { "margin-left": indent + "pt" } : {}), ...(hanging !== undefined ? { "text-indent": -hanging + "pt" } : {}) }; validateWordProperties(properties); const value = { ...native, cssClass: input.numberingId + "-" + level.level, ...(image && (pictureBullet || image.level === level.level) ? { pictureBulletAssetPath: image.path, pictureBulletWidthPt: image.width, pictureBulletHeightPt: image.height } : {}) }; const parsed = WordNumberLevelSchema.safeParse(value); if (!parsed.success)
        fail("Invalid list level."); css.push(`.${value.cssClass}{${cssText(properties)}}`); css.push(`[data-word-numbering="${input.numberingId}"][data-word-level="${level.level}"]{${cssText(Object.fromEntries(Object.entries(properties).filter(([key]) => key !== "font-family")))}}`); return parsed.data!; });
    return { numberingId: input.numberingId, multiLevelType: "multilevel", levels, css: css.join("\n") };
}
