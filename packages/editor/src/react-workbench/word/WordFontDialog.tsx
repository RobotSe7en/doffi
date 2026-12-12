import { useEffect, useRef, useState } from "react";
import type { CSSProperties, ReactElement } from "react";
import {
  wordCssMarks,
  wordCssProperties,
  wordMarkCssEntries,
} from "@doffi/core";
import type { KernelValue, WordFormat } from "@doffi/core";
import { loadWordWebFonts } from "@doffi/render";
import { OfficeFieldList } from "../OfficeFieldList.js";
import {
  officeSizeLabel,
  officeSizePresets,
  parseOfficeFontSize,
  wordSizeNames,
} from "../font-presets.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
export interface WordFontDialogProps {
  readonly runtime: WordWorkbenchRuntime;
}
const underlineValues: readonly (readonly [string, string])[] = [
  ["none", "无"],
  ["solid", "单线"],
  ["words", "仅字下划线"],
  ["double", "双线"],
  ["thick", "粗线"],
  ["dotted", "点线"],
  ["dottedHeavy", "粗点线"],
  ["dashed", "虚线"],
  ["dashedHeavy", "粗虚线"],
  ["dashLong", "长虚线"],
  ["dashLongHeavy", "粗长虚线"],
  ["dotDash", "点划线"],
  ["dashDotHeavy", "粗点划线"],
  ["dotDotDash", "双点划线"],
  ["dashDotDotHeavy", "粗双点划线"],
  ["wavy", "波浪线"],
  ["wavyHeavy", "粗波浪线"],
  ["wavyDouble", "双波浪线"],
];
export function WordFontDialog({
  runtime: r,
}: WordFontDialogProps): ReactElement {
  const state = useRef(r.editor.getState().selection!).current,
    native = useRef({
      ...state.characterProperties,
      ...Object.fromEntries(
        wordMarkCssEntries(
          state as unknown as Readonly<Record<string, KernelValue>>,
        ),
      ),
    }).current,
    changed = useRef(new Set<string>()),
    [activeTab, setActiveTab] = useState(0);
  const readName = (value: string | null | undefined): string => {
      const match = /^\s*(?:"([^"]*)"|'([^']*)'|([^,]+))/.exec(value ?? "");
      return match?.[1] ?? match?.[2] ?? match?.[3] ?? "";
    },
    points = (value: string | null | undefined): string =>
      value && Number.isFinite(parseFloat(value))
        ? String(parseFloat(value) * (value.endsWith("px") ? 0.75 : 1))
        : "",
    rgb = /^rgb\(\s*(\d+)[, ]+\s*(\d+)[, ]+\s*(\d+)\s*\)$/.exec(
      state.color ?? "",
    ),
    rawPosition = Number(native["--word-run-native-position"] ?? "0"),
    rawUnderline = native["--word-underline-style"],
    normalized =
      rawUnderline === "single"
        ? "solid"
        : rawUnderline === "dash"
          ? "dashed"
          : rawUnderline === "wave"
            ? "wavy"
            : rawUnderline;
  const mixedMap: Readonly<Record<string, keyof typeof state.mixed>> = {
    ascii: "ascii",
    hAnsi: "hAnsi",
    eastAsia: "eastAsia",
    cs: "cs",
    size: "fontSize",
    weight: "bold",
    italic: "italic",
    underline: "underlineStyle",
    underlineColor: "underlineColor",
    emphasis: "emphasis",
    kern: "kerning",
    snap: "snapToGrid",
    strike: "strike",
    vertical: "verticalAlign",
    caps: "fontVariant",
    spacing: "letterSpacing",
    scale: "charScale",
    posAmount: "charPosition",
    posMode: "charPosition",
    color: "color",
    background: "runShading",
    complexSize: "csFontSize",
    complexBold: "csBold",
    complexItalic: "csItalic",
    langVal: "langVal",
    langEastAsia: "langEastAsia",
    langBidi: "langBidi",
    doubleStrike: "dstrike",
    strikeBox: "strike",
    hidden: "vanish",
    smallCaps: "fontVariant",
    allCaps: "textTransform",
    superBox: "verticalAlign",
    subBox: "verticalAlign",
    context: "openTypeContextualAlternates",
    ligatures: "openTypeLigatures",
    numSpacing: "openTypeNumSpacing",
    numForm: "openTypeNumForm",
    stylistic: "openTypeStylisticSet",
  };
  const initial: Record<string, string> = {
    family: readName(state.fontFamily),
    ascii: readName(native["--word-font-ascii"]),
    hAnsi: readName(native["--word-font-hAnsi"]),
    eastAsia: readName(native["--word-font-eastAsia"] ?? state.fontFamily),
    cs: readName(native["--word-font-cs"]),
    size: officeSizeLabel(
      "document",
      typeof state.fontSize === "number"
        ? state.fontSize
        : parseFloat(state.fontSize ?? "12"),
    ),
    shape: state.bold
      ? state.italic
        ? "boldItalic"
        : "bold"
      : state.italic
        ? "italic"
        : "normal",
    weight: state.bold === undefined ? "" : state.bold ? "700" : "400",
    italic:
      state.italic === undefined ? "" : state.italic ? "italic" : "normal",
    underline:
      state.underline === undefined
        ? ""
        : state.underline
          ? normalized && normalized !== "none"
            ? normalized
            : (native["text-decoration-style"] ?? "solid")
          : "none",
    strike: state.strike ? "line-through" : "none",
    vertical: state.verticalAlign ?? "baseline",
    caps:
      native["font-variant"] === "small-caps"
        ? "small-caps"
        : native["text-transform"] === "uppercase"
          ? "uppercase"
          : "none",
    color: /^#[0-9a-f]{6}$/i.test(state.color ?? "")
      ? state.color!
      : rgb
        ? "#" +
          rgb
            .slice(1)
            .map((v) => Number(v).toString(16).padStart(2, "0"))
            .join("")
        : "#000000",
    background: state.runShading ?? native["--word-run-shading"] ?? "",
    underlineColor: native["text-decoration-color"] ?? "",
    emphasis: native["--word-run-native-em"] ?? "",
    spacing: points(native["letter-spacing"]),
    scale: native["--word-run-native-w"] ?? (state.collapsed ? "100" : ""),
    complexSize: points(native["--word-font-size-cs"]),
    complexBold: native["--word-bold-cs"] ?? "",
    complexItalic: native["--word-italic-cs"] ?? "",
    kern: points(native["--word-kerning-threshold"]),
    langVal: readName(native["--word-language-val"]),
    langEastAsia: readName(native["--word-language-eastAsia"]),
    langBidi: readName(native["--word-language-bidi"]),
    posMode:
      rawPosition > 0
        ? "raised"
        : rawPosition < 0
          ? "lowered"
          : native["--word-run-native-position"] !== undefined
            ? "normal"
            : "",
    posAmount: rawPosition
      ? String(Math.abs(rawPosition) / 2)
      : native["--word-run-native-position"] !== undefined
        ? "0"
        : "",
    ligatures: native["--word-opentype-ligatures"] ?? "",
    numSpacing: native["--word-opentype-num-spacing"] ?? "",
    numForm: native["--word-opentype-num-form"] ?? "",
    stylistic: native["--word-opentype-stylistic-set"] ?? "",
  };
  for (const key of Object.keys(initial))
    if (
      key !== "color" &&
      ((mixedMap[key] && state.mixed[mixedMap[key]!]) ||
        (key === "underline" && state.mixed.underline))
    )
      initial[key] = "";
  if (state.mixed.bold || state.mixed.italic) initial.shape = "";
  const [draft, setDraft] = useState(initial),
    [flags, setFlags] = useState<Record<string, boolean>>({
      strikeBox: !!state.strike,
      doubleStrike: state.dstrike === true || native["--word-dstrike"] === "1",
      smallCaps: native["font-variant"] === "small-caps",
      allCaps: native["text-transform"] === "uppercase",
      superBox: state.verticalAlign === "super",
      subBox: state.verticalAlign === "sub",
      hidden: native["--word-run-native-vanish"] === "1",
      snap: native["--word-run-snap-to-grid"] !== "0",
      context: native["--word-opentype-contextual-alternates"] === "1",
      mark: false,
      kernBox: Number(initial.kern) > 0,
    }),
    families = Array.from(
      new Set([
        ...[
          state.fontFamily,
          state.ascii,
          state.hAnsi,
          state.eastAsia,
          state.cs,
          ...r.editor.canvas.fontResolutions().map((f) => f.requestedFamily),
        ]
          .filter((value): value is string => typeof value === "string")
          .map((value) => readName(value)),
        ...(r.config.fonts ?? []).map((f) => f.family),
        "宋体",
        "等线",
        "微软雅黑",
        "黑体",
        "仿宋",
        "楷体",
        "Arial",
        "Calibri",
        "Aptos",
        "Times New Roman",
        "Noto Serif CJK SC",
        "Noto Sans CJK SC",
      ]),
    );
  const mixed = (key: string): boolean =>
    !changed.current.has(key) &&
    !!(
      (mixedMap[key] && state.mixed[mixedMap[key]!]) ||
      (key === "underline" && state.mixed.underline)
    );
  const set = (key: string, value: string): void => {
    changed.current.add(key);
    setDraft((previous) => ({ ...previous, [key]: value }));
  };
  const flag = (
    key: string,
    label: string,
    work?: (checked: boolean) => void,
  ): ReactElement => (
    <WordFlag
      key={key}
      label={label}
      checked={flags[key] ?? false}
      mixed={mixed(key)}
      onChange={(value) => {
        changed.current.add(key);
        setFlags((previous) => ({ ...previous, [key]: value }));
        work?.(value);
      }}
    />
  );
  const setFlag = (key: string, value: boolean): void => {
    changed.current.add(key);
    setFlags((previous) => ({ ...previous, [key]: value }));
  };
  const field = (
    key: string,
    label: string,
    type = "text",
    min?: number,
    max?: number,
    step?: string,
  ): ReactElement => (
    <WordField
      key={key}
      label={label}
      type={type}
      value={draft[key] ?? ""}
      mixed={mixed(key)}
      onChange={(value) => set(key, value)}
      {...(min === undefined ? {} : { min })}
      {...(max === undefined ? {} : { max })}
      {...(step ? { step } : {})}
    />
  );
  const choice = (
    key: string,
    label: string,
    values: readonly (readonly [string, string])[],
    work?: (value: string) => void,
  ): ReactElement => (
    <WordField
      label={label}
      value={draft[key] ?? ""}
      mixed={mixed(key)}
      onChange={(value) => {
        set(key, value);
        work?.(value);
      }}
    >
      {wordOptions([["", "保留"], ...values])}
    </WordField>
  );
  const lineStyle = (value: string): string =>
    value === "double"
      ? "double"
      : ["dotted", "dottedHeavy"].includes(value)
        ? "dotted"
        : ["wavy", "wavyHeavy", "wavyDouble"].includes(value)
          ? "wavy"
          : [
                "dashed",
                "dashedHeavy",
                "dashLong",
                "dashLongHeavy",
                "dotDash",
                "dashDotHeavy",
                "dotDotDash",
                "dashDotDotHeavy",
              ].includes(value)
            ? "dashed"
            : "solid";
  const preview: CSSProperties = {
    fontFamily: JSON.stringify(draft.eastAsia || draft.ascii),
    fontSize:
      Math.min(
        (wordSizeNames[draft.size ?? ""] ?? Number(draft.size)) || 12,
        40,
      ) + "pt",
    fontWeight: draft.weight,
    fontStyle: draft.italic,
    color: draft.color,
    textTransform: flags.allCaps ? "uppercase" : "none",
    fontVariant: flags.smallCaps ? "small-caps" : "normal",
    textDecorationLine: [
      draft.underline && draft.underline !== "none" ? "underline" : "",
      draft.strike === "line-through" ? "line-through" : "",
    ]
      .filter(Boolean)
      .join(" "),
    textDecorationStyle: lineStyle(
      draft.underline ?? "",
    ) as CSSProperties["textDecorationStyle"],
    textDecorationColor: draft.underlineColor?.trim() || "currentColor",
    backgroundImage: flags.doubleStrike
      ? "linear-gradient(to bottom, transparent 40%, currentColor 40%, currentColor 46%, transparent 46%, transparent 56%, currentColor 56%, currentColor 62%, transparent 62%)"
      : "",
    textEmphasisStyle: ["dot", "underDot"].includes(draft.emphasis ?? "")
      ? "filled dot"
      : draft.emphasis === "comma"
        ? "filled sesame"
        : draft.emphasis === "circle"
          ? "open circle"
          : "none",
    textEmphasisPosition: ["dot", "underDot"].includes(draft.emphasis ?? "")
      ? "under right"
      : "over right",
    opacity: flags.hidden ? 0.45 : 1,
  };
  useEffect(() => () => r.editor.livePreview.clear(), [r]);
  const fontTab = (
    <div className="dialog-stack" style={{ minHeight: 530 }}>
      <div className="dialog-grid wb-word-font-fields">
        <OfficeFieldList
          label="东亚字体"
          displayLabel="中文字体:"
          values={families}
          value={draft.eastAsia ?? ""}
          mixed={mixed("eastAsia")}
          onChange={(value) => set("eastAsia", value)}
          fontPreview
        />
        {choice(
          "shape",
          "字形",
          [
            ["normal", "常规"],
            ["bold", "加粗"],
            ["italic", "斜体"],
            ["boldItalic", "加粗斜体"],
          ],
          (value) => {
            set(
              "weight",
              value === "bold" || value === "boldItalic" ? "700" : "400",
            );
            set(
              "italic",
              value === "italic" || value === "boldItalic"
                ? "italic"
                : "normal",
            );
          },
        )}
        <OfficeFieldList
          label="字符字号（磅）"
          displayLabel="字号:"
          values={[
            ...Object.keys(wordSizeNames),
            ...officeSizePresets.document.map(String),
          ]}
          value={draft.size ?? ""}
          mixed={mixed("size")}
          onChange={(value) => set("size", value)}
        />
        <OfficeFieldList
          label="ASCII 字体"
          displayLabel="西文字体:"
          values={families}
          value={draft.ascii ?? ""}
          mixed={mixed("ascii")}
          onChange={(value) => set("ascii", value)}
          fontPreview
        />
      </div>
      <fieldset style={{ marginTop: 8 }}>
        <legend>颜色和下划线</legend>
        <div className="dialog-grid wb-font-colors">
          {field("color", "字符颜色", "color")}
          {choice("underline", "字符下划线", underlineValues)}
          {field("underlineColor", "下划线颜色")}
          {choice("emphasis", "着重号", [
            ["none", "(无)"],
            ["dot", "圆点（下）"],
            ["comma", "顿号（上）"],
            ["circle", "空心圆（上）"],
            ["underDot", "下圆点"],
          ])}
        </div>
      </fieldset>
      <fieldset style={{ marginTop: 10 }}>
        <legend>效果</legend>
        <div
          className="dialog-grid"
          style={{ gridTemplateColumns: "1fr 1fr", gap: "4px 40px" }}
        >
          {flag("strikeBox", "删除线", (checked) => {
            set("strike", checked ? "line-through" : "none");
            if (checked) setFlag("doubleStrike", false);
          })}
          {flag("smallCaps", "小型大写字母", (checked) => {
            set("caps", checked ? "small-caps" : "none");
            if (checked) setFlag("allCaps", false);
          })}
          {flag("doubleStrike", "双删除线", (checked) => {
            if (checked) {
              setFlag("strikeBox", false);
              set("strike", "none");
            }
          })}
          {flag("allCaps", "全部大写字母", (checked) => {
            set("caps", checked ? "uppercase" : "none");
            if (checked) setFlag("smallCaps", false);
          })}
          {flag("superBox", "上标", (checked) => {
            set("vertical", checked ? "super" : "baseline");
            if (checked) setFlag("subBox", false);
          })}
          {flag("hidden", "隐藏")}
          {flag("subBox", "下标", (checked) => {
            set("vertical", checked ? "sub" : "baseline");
            if (checked) setFlag("superBox", false);
          })}
        </div>
      </fieldset>
      <div hidden>
        {choice("weight", "字符字重", [
          ["400", "常规"],
          ["700", "加粗"],
        ])}
        {choice("italic", "字符倾斜", [
          ["normal", "正体"],
          ["italic", "斜体"],
        ])}
        {choice("strike", "字符删除线", [
          ["none", "无"],
          ["line-through", "删除线"],
        ])}
        {choice("vertical", "字符位置", [
          ["baseline", "基线"],
          ["super", "上标"],
          ["sub", "下标"],
        ])}
        {choice("caps", "字符大小写", [
          ["none", "正常"],
          ["uppercase", "全部大写"],
          ["small-caps", "小型大写"],
        ])}
      </div>
      <div>预览</div>
      <div className="dialog-preview" style={preview}>
        微软卓越　AaBbCc
      </div>
    </div>
  );
  const advanced = (
    <div className="dialog-stack">
      <fieldset>
        <legend>字符间距</legend>
        {field("scale", "字符缩放（百分比）", "number", 1, 600, "1")}
        <WordField
          label="间距"
          value={
            Number(draft.spacing) < 0
              ? "condensed"
              : Number(draft.spacing) > 0
                ? "expanded"
                : "normal"
          }
          onChange={(value) =>
            set(
              "spacing",
              value === "normal"
                ? "0"
                : String(
                    (value === "condensed" ? -1 : 1) *
                      Math.abs(Number(draft.spacing) || 1),
                  ),
            )
          }
        >
          {wordOptions([
            ["normal", "标准"],
            ["expanded", "加宽"],
            ["condensed", "紧缩"],
          ])}
        </WordField>
        {field("spacing", "字符间距（磅）", "number")}
        {choice(
          "posMode",
          "字符位置偏移",
          [
            ["normal", "标准"],
            ["raised", "提升"],
            ["lowered", "降低"],
          ],
          (value) => {
            if (value === "normal") set("posAmount", "0");
            else if (!(Number(draft.posAmount) > 0)) set("posAmount", "3");
          },
        )}
        <WordField
          label="位置磅值"
          type="number"
          min={0}
          max={1585}
          step=".5"
          value={draft.posAmount ?? ""}
          mixed={mixed("posAmount")}
          onChange={(value) => {
            set("posAmount", value);
            if (
              Number(value) > 0 &&
              (!draft.posMode || draft.posMode === "normal")
            )
              set("posMode", "raised");
          }}
        />
        {flag("kernBox", "为字体调整字间距:", (checked) =>
          set("kern", checked ? "12" : "0"),
        )}
        {field("kern", "字距调整起始字号（磅）", "number", 0)}
        {flag("snap", "定义文档网格时对齐网格")}
      </fieldset>
      <fieldset>
        <legend>高级版式</legend>
        {choice("ligatures", "连字", [
          ["none", "无"],
          ["standard", "仅标准"],
          ["standardContextual", "标准和上下文"],
          ["standardHistorical", "历史和自由"],
          ["all", "全部"],
        ])}
        {choice("numSpacing", "数字间距", [
          ["default", "默认"],
          ["proportional", "比例"],
          ["tabular", "表格"],
        ])}
        {choice("numForm", "数字形式", [
          ["default", "默认"],
          ["lining", "齐线"],
          ["oldStyle", "旧式"],
        ])}
        {choice("stylistic", "样式集", [
          ["none", "默认"],
          ...Array.from(
            { length: 20 },
            (_, i) => [String(i + 1), `样式集 ${i + 1}`] as const,
          ),
        ])}
        {flag("context", "使用上下文替换")}
      </fieldset>
      <details>
        <summary>其他语言设置</summary>
        {field("family", "统一字体")}
        {field("hAnsi", "高位 ANSI 字体")}
        {field("cs", "复杂文字字体")}
        {field("background", "字符底纹")}
        {field("complexSize", "复杂文字字号（磅）", "number", 1, 1638)}
        {choice("complexBold", "复杂文字字重", [
          ["0", "常规"],
          ["1", "加粗"],
        ])}
        {choice("complexItalic", "复杂文字倾斜", [
          ["0", "正体"],
          ["1", "斜体"],
        ])}
        {field("langVal", "西文语言")}
        {field("langEastAsia", "东亚语言")}
        {field("langBidi", "复杂文字语言")}
        {flag("mark", "仅设置段落标记")}
      </details>
      <div className="dialog-preview" style={preview}>
        微软卓越　AaBbCc
      </div>
    </div>
  );
  const submit = async (): Promise<void> => {
    const changedValue = (key: string): string =>
        changed.current.has(key) ? (draft[key] ?? "") : "",
      properties = new Map<string, string>();
    const markNode = r.editor.session
        .getChunk(state.chunkId)
        ?.nodes.get(state.paragraphId),
      markCss = wordCssProperties(
        markNode?.runs?.find((run) => run.embed?.kind === "paragraph-mark")
          ?.embed?.source.attributes.style ?? "",
      ),
      basis = flags.mark ? { ...state, ...wordCssMarks(markCss) } : state;
    if (
      changed.current.has("underlineColor") &&
      draft.underlineColor?.trim() &&
      !r.hostElement.ownerDocument.defaultView!.CSS.supports(
        "color",
        draft.underlineColor.trim(),
      )
    )
      throw new Error("请输入有效颜色，或留空使用自动颜色。");
    if (changedValue("size")) {
      const size = parseOfficeFontSize("document", draft.size ?? "");
      if (size === undefined) {
        setActiveTab(0);
        throw new Error("请输入 1～1638 磅的有效字号。");
      }
      properties.set("font-size", size + "pt");
    }
    if (
      (changed.current.has("posMode") || changed.current.has("posAmount")) &&
      draft.posMode &&
      draft.posMode !== "normal"
    ) {
      const amount = Number(draft.posAmount);
      if (
        !Number.isFinite(amount) ||
        amount < 0 ||
        amount > 1585 ||
        !Number.isInteger(amount * 2)
      ) {
        setActiveTab(1);
        throw new Error("请输入 0～1585 磅的有效偏移值（步长 0.5 磅）。");
      }
    }
    if (changedValue("family").trim()) {
      const family = JSON.stringify(changedValue("family").trim());
      properties.set("font-family", family);
      for (const role of ["ascii", "hAnsi", "eastAsia", "cs"])
        properties.set("--word-font-" + role, family);
    }
    for (const role of ["ascii", "hAnsi", "eastAsia", "cs"])
      if (changedValue(role).trim())
        properties.set(
          "--word-font-" + role,
          JSON.stringify(changedValue(role).trim()),
        );
    for (const [key, css] of [
      ["weight", "font-weight"],
      ["italic", "font-style"],
      ["vertical", "vertical-align"],
      ["scale", "--word-run-native-w"],
      ["emphasis", "--word-run-native-em"],
      ["ligatures", "--word-opentype-ligatures"],
      ["numSpacing", "--word-opentype-num-spacing"],
      ["numForm", "--word-opentype-num-form"],
      ["stylistic", "--word-opentype-stylistic-set"],
      ["complexBold", "--word-bold-cs"],
      ["complexItalic", "--word-italic-cs"],
    ])
      if (changedValue(key!)) properties.set(css!, changedValue(key!));
    for (const [key, css] of [
      ["spacing", "letter-spacing"],
      ["complexSize", "--word-font-size-cs"],
      ["kern", "--word-kerning-threshold"],
    ])
      if (changedValue(key!)) properties.set(css!, changedValue(key!) + "pt");
    if (changed.current.has("underlineColor"))
      properties.set(
        "text-decoration-color",
        draft.underlineColor?.trim() || "currentColor",
      );
    if (changedValue("color").trim())
      properties.set("color", changedValue("color").trim());
    if (changed.current.has("background"))
      properties.set(
        "--word-run-shading",
        draft.background?.trim() || "transparent",
      );
    if (changedValue("underline") || changedValue("strike")) {
      const lines = [
        ...(changedValue("underline")
          ? draft.underline === "none"
            ? []
            : ["underline"]
          : basis.underline
            ? ["underline"]
            : []),
        ...(changedValue("strike")
          ? draft.strike === "none"
            ? []
            : ["line-through"]
          : basis.strike
            ? ["line-through"]
            : []),
      ];
      properties.set("text-decoration-line", lines.join(" ") || "none");
      if (changedValue("underline")) {
        properties.set(
          "--word-underline-style",
          draft.underline === "solid"
            ? "single"
            : draft.underline === "dashed"
              ? "dash"
              : draft.underline === "wavy"
                ? "wave"
                : draft.underline!,
        );
        if (draft.underline !== "none")
          properties.set("text-decoration-style", lineStyle(draft.underline!));
      }
    }
    for (const [key, css] of [
      ["doubleStrike", "--word-dstrike"],
      ["hidden", "--word-run-native-vanish"],
      ["context", "--word-opentype-contextual-alternates"],
      ["snap", "--word-run-snap-to-grid"],
    ])
      if (changed.current.has(key!))
        properties.set(css!, flags[key!] ? "1" : "0");
    if (changed.current.has("posMode") || changed.current.has("posAmount"))
      properties.set(
        "--word-run-native-position",
        String(
          draft.posMode === "normal"
            ? 0
            : Math.round(Number(draft.posAmount || "0") * 2) *
                (draft.posMode === "lowered" ? -1 : 1),
        ),
      );
    if (changedValue("caps")) {
      properties.set(
        "font-variant",
        draft.caps === "small-caps" ? "small-caps" : "normal",
      );
      properties.set(
        "text-transform",
        draft.caps === "uppercase" ? "uppercase" : "none",
      );
    }
    for (const [key, role] of [
      ["langVal", "val"],
      ["langEastAsia", "eastAsia"],
      ["langBidi", "bidi"],
    ])
      if (changedValue(key!).trim())
        properties.set(
          "--word-language-" + role,
          JSON.stringify(changedValue(key!).trim()),
        );
    if (!properties.size) return;
    const css = Object.fromEntries(properties),
      format = {
        ...wordCssMarks(css),
        ...(css["font-weight"] !== undefined
          ? { bold: /bold|^[6-9]00$/.test(css["font-weight"]) }
          : {}),
        ...(css["font-style"] !== undefined
          ? { italic: css["font-style"] === "italic" }
          : {}),
        ...(css["text-decoration-line"] !== undefined
          ? {
              underline: css["text-decoration-line"].includes("underline"),
              strike: css["text-decoration-line"].includes("line-through"),
            }
          : {}),
        ...Object.fromEntries(
          ["ascii", "hAnsi", "eastAsia", "cs"]
            .filter((role) => css["--word-font-" + role] !== undefined)
            .map((role) => [role, css["--word-font-" + role]]),
        ),
      } as WordFormat;
    const requested = new Set(
      [format.ascii, format.hAnsi, format.eastAsia, format.cs]
        .filter((value): value is string => typeof value === "string")
        .map((value) => value.replace(/^["']|["']$/g, "").toLowerCase()),
    );
    if (requested.size)
      await loadWordWebFonts(
        r.hostElement.ownerDocument,
        r.config.fonts ?? [],
        requested,
      );
    if (flags.mark) {
      await r.editor.commands.formatParagraphMark(format);
    } else await r.editor.commands.format(format);
  };
  return (
    <WordDialogFrame
      runtime={r}
      title="字体"
      slot="font"
      width="675px"
      extraFooterButtons={[{ label: "默认…", disabled: true, run: () => {} }]}
      activeTab={activeTab}
      onTabChange={setActiveTab}
      tabs={[
        { label: "字体", content: fontTab },
        { label: "高级", content: advanced },
      ]}
      onSubmit={submit}
    />
  );
}
