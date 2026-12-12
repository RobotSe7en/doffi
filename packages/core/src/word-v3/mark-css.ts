import { wordScriptRole } from "../word-script.js";
import type { KernelValue } from "../kernel/types.js";
import type { WordSourceElement } from "./types.js";
/** The sole character-format projection shared by native assembly and live pages. */
export const wordStage3MarkKeys = ["bold", "italic", "underline", "strike", "background", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink", "dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"] as const;
export const wordUnderlineStyles = ["none", "single", "words", "double", "thick", "dotted", "dottedHeavy", "dash", "dashedHeavy", "dashLong", "dashLongHeavy", "dotDash", "dashDotHeavy", "dotDotDash", "dashDotDotHeavy", "wave", "wavyHeavy", "wavyDouble"] as const;
export const wordNativeMarkProperties: Readonly<Record<string, string>> = {
    textOutlineEffect:"--word-text-outline",textShadowEffect:"--word-text-shadow",textEmboss:"--word-run-native-emboss",textImprint:"--word-run-native-imprint",
    textOutline: "--word-run-native-outline", textShadow: "--word-run-native-shadow", textGlow: "--word-text-glow", textReflection: "--word-text-reflection", textFillGradient: "--word-text-fill-gradient", textBevel: "--word-text-bevel", text3d: "--word-text-3d", eastAsianCombine: "--word-ea-combine", eastAsianVertical: "--word-ea-vert", fitText: "--word-fit-text",
    dstrike: "--word-dstrike", underlineStyle: "--word-underline-style", charScale: "--word-run-native-w", charPosition: "--word-run-native-position", vanish: "--word-run-native-vanish", emphasis: "--word-run-native-em", charBorder: "--word-run-border", runShading: "--word-run-shading", kerning: "--word-kerning-threshold", snapToGrid: "--word-run-snap-to-grid", openTypeLigatures: "--word-opentype-ligatures", openTypeNumSpacing: "--word-opentype-num-spacing", openTypeNumForm: "--word-opentype-num-form", openTypeStylisticSet: "--word-opentype-stylistic-set", openTypeContextualAlternates: "--word-opentype-contextual-alternates", csFontSize: "--word-font-size-cs", csBold: "--word-bold-cs", csItalic: "--word-italic-cs", langVal: "--word-language-val", langEastAsia: "--word-language-eastAsia", langBidi: "--word-language-bidi",
};
const ordinary: Readonly<Record<string, string>> = { background: "background-color", color: "color", fontSize: "font-size", underlineColor: "text-decoration-color", verticalAlign: "vertical-align", fontVariant: "font-variant", textTransform: "text-transform", letterSpacing: "letter-spacing" };
const booleanKeys = new Set(["textEmboss","textImprint","textOutline", "textShadow", "textReflection", "eastAsianVertical", "dstrike", "vanish", "snapToGrid", "openTypeContextualAlternates", "csBold", "csItalic"]);
const resets: Readonly<Record<string, string>> = { textOutlineEffect:"none",textShadowEffect:"none",textEmboss:"0",textImprint:"0",textOutline:"0",textShadow:"0",textGlow:"none",textReflection:"0",textFillGradient:"none",textBevel:"none",text3d:"none",eastAsianCombine:"none",eastAsianVertical:"0",fitText:"none", dstrike: "0", underlineStyle: "none", underlineColor: "currentColor", verticalAlign: "baseline", fontVariant: "normal", textTransform: "none", letterSpacing: "0pt", charScale: "100", charPosition: "0", vanish: "0", emphasis: "none", charBorder: "none", runShading: "transparent", kerning: "0pt", snapToGrid: "0", openTypeLigatures: "none", openTypeNumSpacing: "default", openTypeNumForm: "default", openTypeStylisticSet: "none", openTypeContextualAlternates: "0", csFontSize: "12pt", csBold: "0", csItalic: "0", langVal: '"und"', langEastAsia: '"und"', langBidi: '"und"' };
export function wordMarkCssEntries(marks: Readonly<Record<string, KernelValue>>, sourceMarks: Readonly<Record<string, KernelValue>> = {}, runText = "", runPath: readonly WordSourceElement[] = []): readonly (readonly [
    string,
    string
])[] {
    const css: [
        string,
        string
    ][] = [];
    let decoration = false, font = false;
    for (const key of Object.keys(marks)) {
        const value = marks[key];
        if (value === undefined || sourceMarks[key] === value)
            continue;
        if (["underline", "strike", "dstrike", "underlineStyle", "underlineColor"].includes(key))
            decoration = true;
        if (key === "bold" || key === "italic")
            css.push([key === "bold" ? "font-weight" : "font-style", value === true ? key === "bold" ? "bold" : "italic" : key === "bold" ? "normal" : "normal"]);
        else if (["ascii", "hAnsi", "eastAsia", "cs"].includes(key)) {
            css.push(["--word-font-" + key, value === null ? "initial" : String(value)]);
            font = true;
        }
        else if (ordinary[key]) {
            const reset = resets[key] ?? (key === "background" ? "transparent" : "inherit");
            css.push([ordinary[key]!, value === null ? reset : typeof value === "number" && ["fontSize", "letterSpacing"].includes(key) ? value + "pt" : String(value)]);
        }
        else if (wordNativeMarkProperties[key]) {
            const text = value === null ? resets[key] ?? "initial" : key==="eastAsianVertical"&&value==="compress" ? "compress" : booleanKeys.has(key) ? value === true || value === "1" ? "1" : "0" : key.startsWith("lang") ? JSON.stringify(value) : typeof value === "number" && ["kerning", "csFontSize", "fitText"].includes(key) ? value + "pt" : String(value);
            css.push([wordNativeMarkProperties[key]!, text]);
            if (key === "underlineStyle")
                css.push(["text-decoration-style", /double/i.test(text) ? "double" : /^dotted/i.test(text) ? "dotted" : /dash/i.test(text) ? "dashed" : /wav/i.test(text) ? "wavy" : "solid"]);
        }
    }
    if (marks.underline === false && sourceMarks.underline !== false && marks.underlineStyle === undefined)
        css.push(["--word-underline-style", "none"]);
    if (decoration) {
        const effective = { ...sourceMarks, ...marks }, underline = marks.underline === false ? false : marks.underline === true && effective.underlineStyle === "none" ? true : effective.underlineStyle !== undefined && effective.underlineStyle !== null ? effective.underlineStyle !== "none" : effective.underline === true, strike = effective.dstrike === true || effective.strike === true;
        if (marks.underline === true && effective.underlineStyle === "none") css.push(["--word-underline-style", "single"], ["text-decoration-style", "solid"]);
        css.push(["text-decoration-line", [underline ? "underline" : "", strike ? "line-through" : ""].filter(Boolean).join(" ") || "none"], ["--office-font-decoration-reset", "all"]);
    }
    if (font) {
        let role: string | undefined;
        for (const item of runPath)
            if (item.attributes["data-word-script"])
                role = item.attributes["data-word-script"];
        role ??= wordScriptRole(String.fromCodePoint(runText.codePointAt(0) ?? 32));
        css.push(["font-family", `var(--word-font-${role},var(--word-font-ascii,inherit))`]);
    }
    return css;
}
/** Source profiles carry primitive native values, so Peritext coalesces adjacent runs. */
export function wordCssMarks(css: Readonly<Record<string, string>>): Readonly<Record<string, KernelValue>> {
    const marks: Record<string, KernelValue> = {};
    for (const [key, property] of Object.entries({ ...ordinary, ...wordNativeMarkProperties })) {
        const value = css[property];
        if (value === undefined)
            continue;
        if(key==="eastAsianVertical"&&value==="compress")marks[key]="compress";
        else if (booleanKeys.has(key))
            marks[key] = value === "1";
        else if (key.startsWith("lang")) {
            try {
                marks[key] = JSON.parse(value) as string;
            }
            catch {
                marks[key] = value.replace(/^["']|["']$/g, "");
            }
        }
        else if (key === "fitText") {
            if (value === "none") marks[key] = null;
            else {
                const width = Number(value.replace(/(?:px|pt)$/, "")) * (value.endsWith("px") ? .75 : 1);
                if (Number.isFinite(width) && width > 0) marks[key] = width;
            }
        }
        else if (["charScale", "charPosition"].includes(key))
            marks[key] = Number(value);
        else
            marks[key] = key === "letterSpacing" && value === "normal" ? 0 : value;
    }
    return marks;
}
/** Primitive defaults keep newly added marks inside the frozen Op envelope. */
export function wordMarkResetValue(key: string): KernelValue {
    if (booleanKeys.has(key))
        return false;
    if (["charScale", "charPosition", "letterSpacing", "kerning", "csFontSize"].includes(key))
        return key === "charScale" ? 100 : key === "csFontSize" ? 12 : 0;
    if (resets[key] !== undefined)
        return key.startsWith("lang") ? "und" : resets[key]!;
    return { wordReset: true };
}
export function wordHasDecorationOverride(runs: readonly import("./types.js").WordInlineRun[]): boolean { return runs.some(run => ["underline", "strike", "dstrike", "underlineStyle", "underlineColor"].some(key => run.marks[key] !== undefined && run.marks[key] !== run.sourceMarks?.[key])); }
/** CSS decorations propagate from ancestors; rebuild them on each effective run. */
export function wordDecorationRun(run: import("./types.js").WordInlineRun, reset: boolean): import("./types.js").WordInlineRun {
    if (!reset)
        return run;
    const source = { ...run.sourceMarks }, effective = { ...source, ...run.marks }, marks = { ...run.marks };
    for (const key of ["underline", "strike", "dstrike", "underlineStyle", "underlineColor"]) {
        if (effective[key] !== undefined)
            marks[key] = effective[key]!;
        delete source[key];
    }
    return { ...run, marks, sourceMarks: source, path: run.path.map(node => ({ ...node, attributes: { ...node.attributes, style: [node.attributes.style, "text-decoration:none;text-decoration-line:none;--word-underline-style:none;--word-dstrike:0"].filter(Boolean).join(";") } })) };
}
