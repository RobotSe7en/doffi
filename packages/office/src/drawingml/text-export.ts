import type { Css } from "../export/css.js";
import { colorXml } from "../export/drawing-paint.js";
import { cssString, emu, integer, points, unsupported } from "../export/drawing-values.js";
import type { SourceElement } from "../export/source.js";
import { fontName } from "../export/values.js";
import { attributes, empty } from "../ooxml/xml-escape.js";

const present = (own: Css, ...keys: string[]): boolean => keys.some(key => own[key] !== undefined);

const themeFontRegex = /^var\(\s*--office-(major|minor)-(ascii|h-ansi|east-asia|complex-script)\s*\)$/;
const themeFontSlot: Readonly<Record<string, string>> = {
  ascii: "lt",
  "h-ansi": "lt",
  "east-asia": "ea",
  "complex-script": "cs",
};
const nativeUnderlineStyle: Readonly<Record<string, string>> = {
  sng: "solid",
  heavy: "solid",
  dbl: "double",
  dotted: "dotted",
  dash: "dashed",
  wavy: "wavy",
};
const cssUnderlineStyle: Readonly<Record<string, string>> = {
  solid: "sng",
  double: "dbl",
  dotted: "dotted",
  dashed: "dash",
  wavy: "wavy",
};
const runFontRoles = [
  ["ascii", "latin"],
  ["east-asia", "ea"],
  ["complex-script", "cs"],
  ["symbol", "sym"],
] as const;
const paragraphAlignMap: Readonly<Record<string, string>> = {
  left: "l",
  start: "l",
  center: "ctr",
  right: "r",
  end: "r",
  justify: "just",
};
const paragraphMargins = [
  ["marL", "margin-left"],
  ["marR", "margin-right"],
  ["indent", "text-indent"],
] as const;
const paragraphSpacings = [
  ["line-height", "lnSpc"],
  ["margin-top", "spcBef"],
  ["margin-bottom", "spcAft"],
] as const;
const listNumberingMap: Readonly<Record<string, string>> = {
  "lower-alpha": "alphaLcPeriod",
  "upper-alpha": "alphaUcPeriod",
  "lower-roman": "romanLcPeriod",
  "upper-roman": "romanUcPeriod",
};

function font(css: Css, raw: Css, role: string): string | undefined {
  const key = "--office-font-" + role;
  const value = raw[key];
  if (value === undefined) return;
  const theme = themeFontRegex.exec(value);
  if (theme) {
    return "+" + (theme[1] === "major" ? "mj" : "mn") + "-" + themeFontSlot[theme[2]!]!;
  }
  return fontName(css[key] ?? value);
}

/** Emit only authored overrides. Native placeholders continue to inherit from
 * their editable layout/master rather than receiving frozen computed styles. */
export function runProperties(
  css: Css,
  own: Css,
  raw: Css = own,
  extra: {
    lang?: string | undefined;
    hyperlink?: string | undefined;
  } = {},
): string {
  const attrs: Record<string, string | number | undefined> = { lang: extra.lang };
  let contents = "";
  const wordSpacing = css["word-spacing"];
  if (wordSpacing && wordSpacing !== "normal" && wordSpacing !== "0" && wordSpacing !== "0pt" && wordSpacing !== "0px") {
    unsupported("Independent word spacing has no supported native PPTX representation.");
  }
  if (own["text-transform"] !== undefined && css["text-transform"] !== "none" && css["text-transform"] !== "uppercase") {
    unsupported("This text transformation has no supported native PPTX representation.");
  }
  if (own["font-style"] !== undefined && css["font-style"] !== "normal" && css["font-style"] !== "italic") {
    unsupported("This font slant has no supported native PPTX representation.");
  }
  if (own["font-variant"] !== undefined && css["font-variant"] !== "normal" && css["font-variant"] !== "small-caps") {
    unsupported("This font variant has no supported native PPTX representation.");
  }
  if (own["font-size"] !== undefined) {
    attrs.sz = integer(points(css["font-size"], css, 18), 100, 100, 400000);
  }
  if (own["font-weight"] !== undefined) {
    const weight = css["font-weight"]!;
    if (weight !== "normal" && weight !== "bold" && weight !== "400" && weight !== "700") {
      unsupported("PPTX supports regular and bold font weights in this profile.");
    }
    attrs.b = weight === "bold" || weight === "700" ? 1 : 0;
  }
  if (own["font-style"] !== undefined) {
    attrs.i = css["font-style"] === "normal" ? 0 : 1;
  }
  if (own["letter-spacing"] !== undefined) {
    attrs.spc = integer(
      css["letter-spacing"] === "normal" ? 0 : points(css["letter-spacing"], css),
      100,
      -400000,
      400000,
    );
  }
  if (own["vertical-align"] !== undefined) {
    const v = css["vertical-align"]!;
    attrs.baseline =
      v === "super"
        ? 30000
        : v === "sub"
          ? -25000
          : v === "baseline"
            ? 0
            : v.endsWith("%")
              ? integer(parseFloat(v), 1000, -100000, 100000)
              : unsupported("This text baseline has no native PPTX representation.");
  }
  if (own["text-transform"] !== undefined || own["font-variant"] !== undefined) {
    attrs.cap =
      css["text-transform"] === "uppercase"
        ? "all"
        : css["font-variant"] === "small-caps"
          ? "small"
          : "none";
  }
  if (
    present(
      own,
      "text-decoration-line",
      "text-decoration-style",
      "--office-underline",
      "--office-strike",
      "--office-font-decoration-reset",
    )
  ) {
    const line = css["text-decoration-line"] ?? "none";
    const style = css["text-decoration-style"] ?? "solid";
    if (
      line.includes("underline") &&
      own["text-decoration-color"] !== undefined &&
      css["text-decoration-color"]?.toLowerCase() !== "currentcolor"
    ) {
      unsupported("Independent underline color is outside the native PPTX text profile.");
    }
    if (line.includes("overline")) {
      unsupported("Overline text is outside the native PPTX profile.");
    }
    const native = css["--office-underline"];
    const independentUnderline: Readonly<Record<string, string>> = { none: "none", single: "sng", double: "dbl", dotted: "dotted", dashed: "dash" };
    // Existing imported DrawingML uses sng/dbl/dash; retain that CSS-only path.
    const nativeStyle = native ? nativeUnderlineStyle[native] : undefined;
    attrs.u = css["text-decoration-line"] !== undefined && !line.includes("underline") ? "none" : native && independentUnderline[native] !== undefined
      ? independentUnderline[native]
      : line.includes("underline")
        ? nativeStyle === style ? native : (cssUnderlineStyle[style] ?? unsupported("This underline style is outside the PPTX profile."))
        : "none";
    const strike = css["--office-strike"];
    const independentStrike: Readonly<Record<string, string>> = { none: "noStrike", single: "sngStrike", double: "dblStrike", noStrike: "noStrike", sngStrike: "sngStrike", dblStrike: "dblStrike" };
    if (css["text-decoration-line"] !== undefined && !line.includes("line-through")) attrs.strike = "noStrike";
    else if (strike && independentStrike[strike] !== undefined) attrs.strike = independentStrike[strike];
    else {
      if (line.includes("line-through") && style !== "solid" && style !== "double") unsupported("This strike style is outside the native PPTX text profile.");
      attrs.strike = line.includes("line-through") ? style === "double" ? "dblStrike" : "sngStrike" : "noStrike";
    }
  }
  if (own.color !== undefined || own["--office-text-color"] !== undefined) {
    const hasNative = css["--office-text-color"] !== undefined;
    const paint = hasNative ? css : { ...css, "--office-text-color": css.color ?? "#000000" };
    const rawPaint = hasNative
      ? raw
      : { ...raw, "--office-text-color": raw.color ?? css.color ?? "#000000" };
    contents += "<a:solidFill>" + colorXml(paint, "--office-text", rawPaint) + "</a:solidFill>";
  }
  if (own["--office-highlight-color"] !== undefined) {
    contents += "<a:highlight>" + colorXml(css, "--office-highlight", raw) + "</a:highlight>";
  }
  for (const [role, tag] of runFontRoles) {
    let name = font(css, own, role);
    if (role === "ascii" && own["font-family"] !== undefined && own["--office-font-ascii"] === undefined) {
      name = fontName(css["font-family"]!);
    }
    if (name !== undefined) {
      contents += empty("a:" + tag, { typeface: name });
    }
  }
  if (
    own["--office-font-h-ansi"] !== undefined &&
    font(css, own, "h-ansi") !== (font(css, own, "ascii") ?? fontName(css["font-family"]!))
  ) {
    unsupported(
      "DrawingML has one Latin font slot; differing ASCII and HANSI faces cannot be exported losslessly.",
    );
  }
  if (extra.hyperlink) contents += extra.hyperlink;
  return attributes(attrs) + ">" + contents;
}

function spacing(css: Css, name: string, tag: string, format: "pptx" | "xlsx"): string {
  const value = css[name];
  if (value === undefined || value === "normal") return "";
  if (name !== "line-height" && value.includes("%")) {
    unsupported("Percentage paragraph margins have no supported native PPTX representation.");
  }
  const proportional = /^[-+.\d]+$/.test(value) || value.endsWith("em") || value.endsWith("%");
  // Native percentages scale PowerPoint's 1.2em base line box. CSS numbers
  // already express a multiple of font size. Imported native ratios retain their units.
  const base =
    format === "pptx" && name === "line-height" && css["--office-line-spacing-rule"] !== "proportional"
      ? 1.2
      : 1;
  const ratio = (parseFloat(value) * (value.endsWith("%") ? 0.01 : 1)) / base;
  return (
    "<a:" +
    tag +
    ">" +
    empty(proportional ? "a:spcPct" : "a:spcPts", {
      val: proportional
        ? integer(ratio, 100000, 0, 2147483647)
        : integer(points(value, css), 100, 0, 2147483647),
    }) +
    "</a:" +
    tag +
    ">"
  );
}

export function paragraphProperties(
  format: "pptx" | "xlsx",
  css: Css,
  own: Css,
  raw: Css = own,
  node?: SourceElement,
  level?: number,
): string {
  const attrs: Record<string, string | number | undefined> = { lvl: level };
  let contents = "";
  if (own["text-align"] !== undefined) {
    attrs.algn =
      paragraphAlignMap[css["text-align"]!] ??
      unsupported("This paragraph alignment is outside the PPTX profile.");
  }
  for (const [name, key] of paragraphMargins) {
    if (own[key] !== undefined) {
      attrs[name] = emu(points(css[key], css), -2147483648, 2147483647);
    }
  }
  if (own["tab-size"] !== undefined && css["tab-size"] && !/^\d+(?:\.\d+)?$/.test(css["tab-size"]!)) {
    attrs.defTabSz = emu(points(css["tab-size"], css), 0, 2147483647);
  }
  if (own["--office-ea-line-break"] !== undefined) {
    attrs.eaLnBrk = css["--office-ea-line-break"] === "true" ? 1 : 0;
  }
  if (own["--office-latin-line-break"] !== undefined) {
    attrs.latinLnBrk = css["--office-latin-line-break"] === "true" ? 1 : 0;
  }
  if (own["--office-hanging-punctuation"] !== undefined) {
    attrs.hangingPunct = css["--office-hanging-punctuation"] === "allow-end" ? 1 : 0;
  }
  for (const [key, tag] of paragraphSpacings) {
    if (own[key] !== undefined) contents += spacing(css, key, tag, format);
  }
  if (own["--office-bullet-color"] !== undefined) {
    contents += "<a:buClr>" + colorXml(css, "--office-bullet", raw) + "</a:buClr>";
  }
  if (css["--office-bullet-size"] && own["--office-bullet-size"] !== undefined) {
    const size = css["--office-bullet-size"]!;
    if (
      size.endsWith("em") &&
      Math.abs(parseFloat(size) * 100 - Math.round(parseFloat(size) * 100)) > 1e-8
    ) {
      unsupported("A fractional bullet percentage has no exact native representation in this profile.");
    }
    contents += empty(size.endsWith("em") ? "a:buSzPct" : "a:buSzPts", {
      val: size.endsWith("em")
        ? String(integer(parseFloat(size), 100, 25, 400)) + "%"
        : integer(points(size, css), 100, 100, 400000),
    });
  }
  if (own["--office-bullet-font"] !== undefined) {
    contents += empty("a:buFont", { typeface: fontName(css["--office-bullet-font"]!) });
  }
  const kind =
    node?.attrs["data-office-list-none"] === "true"
      ? "none"
      : node?.attrs["data-office-bullet"] !== undefined
        ? "bullet"
        : node?.attrs["data-office-numbering"] !== undefined
          ? "number"
          : own["--office-list-kind"] !== undefined
            ? css["--office-list-kind"]
            : node?.tag === "li"
              ? node.parent?.tag === "ol"
                ? "number"
                : "bullet"
              : undefined;
  if (kind === "none") {
    contents += "<a:buNone/>";
  } else if (kind === "bullet") {
    contents += empty("a:buChar", {
      char: node?.attrs["data-office-bullet"] ?? cssString(css["--office-list-character"] ?? '"•"'),
    });
  } else if (kind === "number") {
    contents += empty("a:buAutoNum", {
      type:
        node?.attrs["data-office-numbering"] ??
        css["--office-list-numbering"] ??
        listNumberingMap[css["list-style-type"] ?? ""] ??
        "arabicPeriod",
      startAt: integer(
        Number(
          node?.attrs["data-office-numbering-start"] ??
            css["--office-list-start"] ??
            node?.parent?.attrs.start ??
            1,
        ),
        1,
        1,
        32767,
      ),
    });
  }
  if (own["--office-tab-origin"] !== undefined && css["--office-tab-origin"] === "left") {
    contents += '<a:tabLst><a:tab pos="0" algn="l"/></a:tabLst>';
  }
  const run = runProperties(css, own, raw);
  contents += "<a:defRPr" + run + "</a:defRPr>";
  return attributes(attrs) + ">" + contents;
}
