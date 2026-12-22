import { useRef, useState } from "react";
import type { CSSProperties, ReactElement, ReactNode } from "react";
import {
  createWorkbookNumberFormatter,
  workbookBuiltinNumberFormat,
  resolveWorkbookDisplayLocale,
  DocumentError,
} from "@doffi/core";
import type { WorkbookCellValue, WorkbookSharedData } from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import type { WorkbookV3SelectionFormat } from "../../editors/workbook/format-state.js";
import { OfficeDialog } from "../OfficeDialog.js";
import { OfficeComboBox } from "../OfficeComboBox.js";
import { createWorkbenchId } from "../contracts.js";
import { CJK_FONTS, officeSizePresets } from "../font-presets.js";
export const workbookNumberCategories: readonly (readonly [string, string])[] =
  [
    ["常规", "General"],
    ["数值", "0.00"],
    ["货币", "¥#,##0.00"],
    ["会计专用", '_ ¥* #,##0.00_ ;_ ¥* -#,##0.00_ ;_ ¥* "-"??_ ;_ @_ '],
    ["日期", "yyyy/m/d"],
    ["时间", "h:mm:ss"],
    ["百分比", "0.00%"],
    ["分数", "# ?/?"],
    ["科学记数", "0.00E+00"],
    ["文本", "@"],
    ["特殊", "000000"],
    ["自定义", ""],
  ];
export interface WorkbookFormatDialogProps {
  readonly open: boolean;
  readonly onClose: () => void;
  readonly state: WorkbookV3SelectionFormat;
  readonly shared: WorkbookSharedData;
  readonly sample?: WorkbookCellValue;
  readonly fonts?: readonly WordWebFont[];
  readonly missingFonts?: readonly string[];
  readonly tab?: string;
  readonly apply: (
    properties: Readonly<Record<string, string>>,
    numberFormatCode?: string,
  ) => Promise<void>;
  readonly restoreFocus: () => void;
  readonly selectionKey: () => unknown;
}
interface Field {
  readonly tab: string;
  readonly label: string;
  readonly initial: string;
  readonly type?: string;
  readonly choices?: readonly (readonly [string, string])[];
  readonly min?: number;
  readonly max?: number;
  readonly step?: number;
}
const tabs: readonly string[] = [
  "数字",
  "对齐",
  "字体",
  "边框",
  "填充",
  "保护",
];
const quickColors: readonly string[] = [
  "#ffffff",
  "#000000",
  "#e7e6e6",
  "#44546a",
  "#4472c4",
  "#ed7d31",
  "#a5a5a5",
  "#ffc000",
  "#5b9bd5",
  "#70ad47",
  "#c00000",
  "#ff0000",
  "#ffff00",
  "#00b050",
  "#00b0f0",
  "#7030a0",
  "#d9e1f2",
  "#fce4d6",
  "#ededed",
  "#fff2cc",
  "#ddebf7",
  "#e2efda",
  "#8ea9db",
  "#f4b084",
  "#c9c9c9",
  "#ffd966",
  "#9bc2e6",
  "#a9d18e",
  "#305496",
  "#c65911",
  "#7b7b7b",
  "#bf9000",
];
export function WorkbookFormatDialog(
  props: WorkbookFormatDialogProps,
): ReactElement | null {
  return props.open ? <FormatDraft {...props} /> : null;
}
function FormatDraft(props: WorkbookFormatDialogProps): ReactElement {
  const [sizesId] = useState(createWorkbenchId);
  const state = props.state,
    property = (name: string, fallback = ""): string =>
      state.properties[name] ?? fallback,
    flag = (value: boolean | undefined): string =>
      value === undefined ? "" : String(value),
    family = (value: string | undefined): string =>
      value
        ?.split(",")[0]
        ?.trim()
        .replace(/^['"]|['"]$/g, "") ?? "";
  const fields = useRef<readonly Field[] | null>(null);
  if (!fields.current) {
    let numberCode = state.numberFormatCode ?? "";
    if (!numberCode && state.numberFormatBuiltinId !== undefined) {
      try {
        numberCode = workbookBuiltinNumberFormat(
          state.numberFormatBuiltinId,
          resolveWorkbookDisplayLocale({
            documentLocale: props.shared.locale ?? "zh-CN",
          }),
        );
      } catch {
        /* Unknown native IDs retain an empty code. */
      }
    }
    const draft: Field[] = [],
      input = (
        tab: string,
        label: string,
        initial = "",
        type = "text",
        min?: number,
        max?: number,
        step?: number,
      ): void => {
        draft.push({
          tab,
          label,
          initial,
          type,
          ...(min === undefined ? {} : { min }),
          ...(max === undefined ? {} : { max }),
          ...(step === undefined ? {} : { step }),
        });
      },
      select = (
        tab: string,
        label: string,
        choices: readonly (readonly [string, string])[],
        initial = "",
      ): void => {
        draft.push({ tab, label, initial, choices });
      };
    input("字体", "西文字体", family(state.ascii ?? state.fontFamily), "font");
    input(
      "字体",
      "中文字体",
      family(state.eastAsia ?? state.fontFamily),
      "font",
    );
    input(
      "字体",
      "字号（磅）",
      state.fontSize === undefined ? "" : String(state.fontSize),
      "number",
      1,
      409,
      0.5,
    );
    select(
      "字体",
      "字形",
      [
        ["normal", "常规"],
        ["italic", "斜体"],
        ["bold", "加粗"],
        ["boldItalic", "加粗斜体"],
      ],
      state.bold === undefined || state.italic === undefined
        ? ""
        : state.bold
          ? state.italic
            ? "boldItalic"
            : "bold"
          : state.italic
            ? "italic"
            : "normal",
    );
    input("字体", "文字颜色", state.color ?? "");
    select(
      "字体",
      "下划线",
      [
        ["none", "无"],
        ["single", "单线"],
        ["double", "双线"],
        ["singleAccounting", "会计单线"],
        ["doubleAccounting", "会计双线"],
      ],
      state.underline,
    );
    select(
      "字体",
      "删除线",
      [
        ["true", "有"],
        ["false", "无"],
      ],
      flag(state.strike),
    );
    select(
      "对齐",
      "水平对齐",
      [
        ["general", "常规"],
        ["left", "靠左"],
        ["center", "居中"],
        ["right", "靠右"],
        ["fill", "填充"],
        ["justify", "两端对齐"],
        ["centerContinuous", "跨列居中"],
        ["distributed", "分散对齐"],
      ],
      state.horizontal,
    );
    select(
      "对齐",
      "垂直对齐",
      [
        ["top", "靠上"],
        ["center", "居中"],
        ["bottom", "靠下"],
        ["justify", "两端对齐"],
        ["distributed", "分散对齐"],
      ],
      state.vertical,
    );
    input(
      "对齐",
      "缩进",
      state.indent === undefined ? "" : String(state.indent),
      "number",
      0,
      250,
      1,
    );
    select(
      "对齐",
      "自动换行",
      [
        ["true", "开启"],
        ["false", "关闭"],
      ],
      flag(state.wrap),
    );
    select(
      "对齐",
      "缩小字体填充",
      [
        ["true", "开启"],
        ["false", "关闭"],
      ],
      flag(state.shrinkToFit),
    );
    input(
      "对齐",
      "文字旋转角度",
      state.rotation === undefined || state.rotation === 255
        ? ""
        : String(state.rotation > 90 ? 90 - state.rotation : state.rotation),
      "number",
      -90,
      90,
      1,
    );
    select(
      "对齐",
      "文字方向",
      [
        ["horizontal", "横排"],
        ["vertical", "竖排"],
      ],
      state.rotation === 255 ? "vertical" : "horizontal",
    );
    select("边框", "边框位置", [
      ["all", "所有边框"],
      ["left", "左"],
      ["right", "右"],
      ["top", "上"],
      ["bottom", "下"],
      ["diagonalUp", "上斜线"],
      ["diagonalDown", "下斜线"],
      ["diagonalBoth", "双斜线"],
    ]);
    select("边框", "边框线型", [
      ["none", "无"],
      ["thin", "细线"],
      ["medium", "中线"],
      ["thick", "粗线"],
      ["double", "双线"],
      ["dashed", "虚线"],
      ["dotted", "点线"],
      ["hair", "发丝线"],
      ["mediumDashed", "中虚线"],
      ["dashDot", "点划线"],
      ["mediumDashDot", "中点划线"],
      ["dashDotDot", "双点划线"],
      ["mediumDashDotDot", "中双点划线"],
      ["slantDashDot", "斜点划线"],
    ]);
    input("边框", "边框颜色", "#000000");
    const patterns = [
        "mediumGray",
        "darkGray",
        "lightGray",
        "darkHorizontal",
        "darkVertical",
        "darkDown",
        "darkUp",
        "darkGrid",
        "darkTrellis",
        "lightHorizontal",
        "lightVertical",
        "lightDown",
        "lightUp",
        "lightGrid",
        "lightTrellis",
        "gray125",
        "gray0625",
      ],
      patternNames = [
        "中灰",
        "深灰",
        "浅灰",
        "深横线",
        "深竖线",
        "深向下斜线",
        "深向上斜线",
        "深网格",
        "深斜网格",
        "浅横线",
        "浅竖线",
        "浅向下斜线",
        "浅向上斜线",
        "浅网格",
        "浅斜网格",
        "稀疏点",
        "细稀疏点",
      ],
      fillKind = property("--office-cell-fill-kind");
    select(
      "填充",
      "填充方式",
      [
        ["none", "无填充"],
        ["solid", "纯色"],
        ["linear", "线性渐变"],
        ["path", "路径渐变"],
        ...patterns.map(
          (pattern, index) => [pattern, patternNames[index]!] as const,
        ),
      ],
      fillKind === "gradient"
        ? property("--office-cell-gradient-kind", "linear")
        : fillKind,
    );
    input("填充", "填充前景色", state.fillColor ?? "#ffffff");
    input(
      "填充",
      "填充背景色",
      property("--office-cell-fill-background-color", "#ffffff"),
    );
    input(
      "填充",
      "渐变角度",
      property("--office-cell-gradient-degree", "0"),
      "number",
      -360000,
      360000,
      0.1,
    );
    for (const side of ["left", "right", "top", "bottom"])
      input(
        "填充",
        "渐变边缘 " + side,
        property("--office-cell-gradient-" + side, "0.5"),
        "number",
        0,
        1,
        0.01,
      );
    select(
      "数字",
      "数字分类",
      workbookNumberCategories.map(([name]) => [name, name] as const),
      workbookNumberCategories.find(([, code]) => code === numberCode)?.[0] ??
        "自定义",
    );
    input("数字", "数字格式代码", numberCode);
    fields.current = draft;
  }
  const initial = useRef<Readonly<Record<string, string>>>(
      Object.fromEntries(
        fields.current.map((field) => [field.label, field.initial]),
      ),
    ),
    [draft, setDraft] = useState<Record<string, string>>({
      ...initial.current,
    }),
    live = useRef(draft);
  live.current = draft;
  const [borderDraft, setBorderDraft] = useState<Record<string, string>>({}),
    [borderError, setBorderError] = useState<string | null>(null),
    value = (label: string): string => live.current[label] ?? "",
    changed = (label: string): string =>
      value(label) !== initial.current[label] ? value(label) : "";
  const set = (label: string, next: string): void => {
    const updated = { ...live.current, [label]: next };
    if (label === "文字旋转角度") updated["文字方向"] = "horizontal";
    if (label === "数字分类") {
      const code = workbookNumberCategories.find(
        ([name]) => name === next,
      )?.[1];
      if (code) updated["数字格式代码"] = code;
    }
    live.current = updated;
    setDraft(updated);
  };
  function currentBorder(): Record<string, string> {
    const properties: Record<string, string> = {},
      target = value("边框位置"),
      kind = value("边框线型");
    if (target) {
      if (!kind)
        throw new DocumentError("InvalidOperation", "请选择边框线型。");
      const diagonal = target.startsWith("diagonal"),
        sides =
          target === "all"
            ? ["left", "right", "top", "bottom"]
            : [diagonal ? "diagonal" : target];
      for (const side of sides) {
        const prefix = `--office-cell-border-${side}`;
        properties[prefix + "-kind"] = kind;
        properties[prefix + "-color"] = value("边框颜色") || "#000000";
        properties[prefix + "-tint"] = "0";
        properties[prefix + "-native-alpha"] = "initial";
      }
      if (diagonal) {
        properties["--office-cell-border-diagonal-up"] = String(
          target !== "diagonalDown",
        );
        properties["--office-cell-border-diagonal-down"] = String(
          target !== "diagonalUp",
        );
      }
    } else if (changed("边框线型"))
      throw new DocumentError("InvalidOperation", "请先选择边框位置。");
    return properties;
  }
  function appearance(): Record<string, string> {
    const properties: Record<string, string> = {},
      put = (label: string, name: string): void => {
        if (changed(label)) properties[name] = value(label);
      },
      paint = (prefix: string, color: string): void => {
        properties[prefix + "-color"] = color;
        properties[prefix + "-tint"] = "0";
        properties[prefix + "-native-alpha"] = "initial";
      };
    if (changed("西文字体")) {
      properties["font-family"] = JSON.stringify(value("西文字体").trim());
      for (const role of ["ascii", "h-ansi", "complex-script"])
        properties["--office-font-" + role] = properties["font-family"]!;
    }
    if (changed("中文字体"))
      properties["--office-font-east-asia"] = JSON.stringify(
        value("中文字体").trim(),
      );
    if (changed("字号（磅）"))
      properties["font-size"] = value("字号（磅）") + "pt";
    if (changed("字形")) {
      properties["font-weight"] = ["bold", "boldItalic"].includes(value("字形"))
        ? "bold"
        : "normal";
      properties["font-style"] = ["italic", "boldItalic"].includes(
        value("字形"),
      )
        ? "italic"
        : "normal";
    }
    put("文字颜色", "color");
    put("下划线", "--office-font-underline");
    put("删除线", "--office-font-strike");
    put("水平对齐", "--office-cell-horizontal");
    put("垂直对齐", "--office-cell-vertical");
    put("缩进", "--office-cell-indent");
    put("自动换行", "--office-cell-wrap");
    put("缩小字体填充", "--office-cell-shrink-to-fit");
    if (
      value("文字方向") === "vertical" &&
      value("文字旋转角度") !== "" &&
      Number(value("文字旋转角度")) !== 0
    )
      throw new DocumentError(
        "InvalidOperation",
        "竖排文字不能同时设置旋转角度。",
      );
    if (changed("文字方向") && value("文字方向") === "vertical")
      properties["--office-cell-text-rotation"] = "255";
    else if (changed("文字旋转角度")) {
      const angle = Number(value("文字旋转角度"));
      properties["--office-cell-text-rotation"] = String(
        angle < 0 ? 90 - angle : angle,
      );
    } else if (changed("文字方向"))
      properties["--office-cell-text-rotation"] = "0";
    if (
      [
        "填充方式",
        "填充前景色",
        "填充背景色",
        "渐变角度",
        ...["left", "right", "top", "bottom"].map((side) => "渐变边缘 " + side),
      ].some((label) => value(label) !== initial.current[label])
    ) {
      const kind = value("填充方式");
      if (!kind)
        throw new DocumentError("InvalidOperation", "请先选择填充方式。");
      if (kind !== "none" && !value("填充前景色").trim())
        throw new DocumentError("InvalidOperation", "请选择填充前景色。");
      if (["linear", "path"].includes(kind) && !value("填充背景色").trim())
        throw new DocumentError(
          "InvalidOperation",
          "渐变填充需要设置两种颜色。",
        );
      properties["--office-cell-fill-kind"] = ["linear", "path"].includes(kind)
        ? "gradient"
        : kind;
      if (["linear", "path"].includes(kind)) {
        properties["--office-cell-gradient-kind"] = kind;
        properties["--office-cell-gradient-degree"] = value("渐变角度") || "0";
        properties["--office-cell-gradient-stops"] = "2";
        for (const side of ["left", "right", "top", "bottom"])
          properties["--office-cell-gradient-" + side] = value(
            "渐变边缘 " + side,
          );
        for (const [index, color] of [
          value("填充前景色"),
          value("填充背景色"),
        ].entries()) {
          properties[`--office-cell-gradient-stop-${index}-position`] =
            String(index);
          paint(`--office-cell-gradient-stop-${index}`, color);
        }
      } else if (kind !== "none") {
        paint("--office-cell-fill", value("填充前景色"));
        paint("--office-cell-fill-background", value("填充背景色"));
      }
    }
    Object.assign(properties, borderDraft, currentBorder());
    return properties;
  }
  const previewStyle: CSSProperties = {
    fontFamily: [value("西文字体"), value("中文字体")]
      .filter(Boolean)
      .map((name) => JSON.stringify(name))
      .join(","),
    fontSize: (value("字号（磅）") || "12") + "pt",
    color: value("文字颜色"),
    fontWeight: ["bold", "boldItalic"].includes(value("字形"))
      ? "bold"
      : "normal",
    fontStyle: ["italic", "boldItalic"].includes(value("字形"))
      ? "italic"
      : "normal",
    textDecorationLine:
      [
        ...(value("下划线") && value("下划线") !== "none" ? ["underline"] : []),
        ...(value("删除线") === "true" ? ["line-through"] : []),
      ].join(" ") || "none",
    textDecorationStyle: value("下划线").toLowerCase().includes("double")
      ? "double"
      : "solid",
  };
  const kind = value("填充方式"),
    foreground = value("填充前景色"),
    background = value("填充背景色"),
    fillStyle: CSSProperties = {
      background:
        kind === "none"
          ? "transparent"
          : kind === "linear"
            ? `linear-gradient(${value("渐变角度") || 0}deg,${foreground},${background})`
            : kind === "path"
              ? `radial-gradient(${foreground},${background})`
              : kind && kind !== "solid"
                ? `repeating-linear-gradient(45deg,${foreground} 0 2px,${background} 2px 6px)`
                : foreground,
    };
  const borderStyle: CSSProperties = {};
  for (const side of ["left", "right", "top", "bottom"]) {
    const styles = { ...state.properties, ...borderDraft },
      kind = styles[`--office-cell-border-${side}-kind`] ?? "none",
      color = styles[`--office-cell-border-${side}-color`] ?? "#000000",
      cssKind =
        kind === "double"
          ? "double"
          : /[Dd]ash/.test(kind)
            ? "dashed"
            : kind === "dotted"
              ? "dotted"
              : kind === "none"
                ? "none"
                : "solid";
    (borderStyle as Record<string, string>)[
      "border" + side[0]!.toUpperCase() + side.slice(1)
    ] =
      (kind === "double" || kind === "thick"
        ? "3"
        : kind.startsWith("medium")
          ? "2"
          : "1") +
      "px " +
      cssKind +
      " " +
      color;
  }
  let numberSample = "";
  const formatter = createWorkbookNumberFormatter({
    dateSystem: props.shared.dateSystem,
    ...(props.shared.locale ? { documentLocale: props.shared.locale } : {}),
  });
  try {
    const sample =
        typeof props.sample === "number" || typeof props.sample === "string"
          ? props.sample
          : 1234.567,
      result = formatter.format(
        sample,
        value("数字格式代码")
          ? { code: value("数字格式代码") }
          : state.numberFormatBuiltinId !== undefined
            ? { builtinId: state.numberFormatBuiltinId }
            : { builtinId: 0 },
      );
    numberSample =
      result.kind === "overflow"
        ? "####"
        : result.parts
            .map((part) =>
              part.kind === "text"
                ? part.text
                : part.kind === "space"
                  ? " "
                  : part.character,
            )
            .join("");
  } catch (error) {
    numberSample = error instanceof Error ? error.message : String(error);
  } finally {
    formatter.dispose();
  }
  const infos: Readonly<Record<string, string>> = {
    常规: "常规格式的单元格没有特定的数字格式。",
    数值: "数值格式用于一般数字，可指定小数位数和千位分隔符。",
    货币: "货币格式为金额显示货币符号。",
    会计专用: "会计专用格式对齐货币符号和小数点。",
    日期: "日期格式将日期序列值显示为年月日。",
    时间: "时间格式将数值显示为时、分、秒。",
    百分比: "百分比格式将单元格数值乘以 100 并显示百分号。",
    分数: "分数格式将数值显示为分数。",
    科学记数: "科学记数格式使用指数表示数值。",
    文本: "文本格式保留输入的文字。",
    特殊: "特殊格式用于固定长度等显示。",
    自定义: "输入数字格式代码以自定义显示。",
  };
  const renderField = (field: Field): ReactElement => {
    const content: ReactNode =
      field.type === "font" ? (
        <OfficeComboBox
          label={field.label}
          value={value(field.label)}
          options={Array.from(
            new Set([
              field.initial,
              ...(props.fonts ?? []).flatMap((font) => [
                font.family,
                ...font.aliases,
              ]),
              ...CJK_FONTS,
              "Arial",
              "Aptos",
              "Calibri",
              "Cambria",
              "Times New Roman",
            ]),
          ).filter(Boolean)}
          fontPreview
          fonts={props.fonts ?? []}
          missingFonts={props.missingFonts ?? []}
          queryLocalFonts
          onInput={(next) => set(field.label, next)}
          commit={(next) => set(field.label, next)}
        />
      ) : field.choices ? (
        <select
          aria-label={field.label}
          value={value(field.label)}
          size={field.label === "数字分类" ? 12 : undefined}
          onChange={(event) => set(field.label, event.currentTarget.value)}
        >
          {field.label !== "数字分类" && <option value="">保持原设置</option>}
          {field.choices.map(([v, label]) => (
            <option key={v} value={v}>
              {label}
            </option>
          ))}
        </select>
      ) : (
        <input
          aria-label={field.label}
          type={field.type ?? "text"}
          value={value(field.label)}
          min={field.min}
          max={field.max}
          step={field.step}
          list={field.label === "字号（磅）" ? sizesId : undefined}
          onChange={(event) => set(field.label, event.currentTarget.value)}
        />
      );
    return (
      <label key={field.label}>
        {field.label}
        {["文字颜色", "填充前景色", "填充背景色"].includes(field.label) ? (
          <span className="wb-color-field">
            {content}
            <input
              type="color"
              aria-label={field.label + "取色器"}
              value={
                /^#[0-9a-f]{6}$/i.test(value(field.label))
                  ? value(field.label)
                  : "#000000"
              }
              onChange={(event) => set(field.label, event.currentTarget.value)}
            />
          </span>
        ) : (
          content
        )}
      </label>
    );
  };
  return (
    <OfficeDialog
      open
      title="设置单元格格式"
      width="660px"
      onClose={props.onClose}
      selectionKey={props.selectionKey}
      restoreFocus={(_submitted, changedSelection) => {
        if (!changedSelection) props.restoreFocus();
      }}
      onSubmit={async () => {
        const properties = appearance(),
          number = changed("数字格式代码");
        await props.apply(properties, number || undefined);
      }}
      activeTab={tabs.indexOf(props.tab ?? "数字")}
      tabs={tabs.map((tab) => ({
        label: tab,
        content: (
          <div className="wb-dialog-grid">
            {tab === "填充" && (
              <div className="wb-excel-color-grid wide" aria-label="快捷背景色">
                {quickColors.map((color) => (
                  <button
                    key={color}
                    type="button"
                    style={{ backgroundColor: color }}
                    aria-label={"背景色 " + color}
                    onClick={() => {
                      const next = {
                        ...live.current,
                        填充方式: "solid",
                        填充前景色: color,
                      };
                      live.current = next;
                      setDraft(next);
                    }}
                  />
                ))}
              </div>
            )}
            {fields
              .current!.filter((field) => field.tab === tab)
              .map(renderField)}
            {tab === "字体" && (
              <>
                <datalist id={sizesId}>
                  {officeSizePresets.workbook.map((size) => (
                    <option key={size} value={size} />
                  ))}
                </datalist>
                <div
                  className="wb-dialog-preview"
                  aria-label="字体预览"
                  style={previewStyle}
                >
                  AaBbCc　字样
                </div>
              </>
            )}
            {tab === "数字" && (
              <>
                <div className="wb-dialog-preview" aria-label="数字格式示例">
                  {numberSample}
                </div>
                <p className="wide" aria-label="数字分类说明">
                  {infos[value("数字分类")]}
                </p>
              </>
            )}
            {tab === "边框" && (
              <>
                <button
                  type="button"
                  onClick={() => {
                    try {
                      setBorderDraft((previous) => ({
                        ...previous,
                        ...currentBorder(),
                      }));
                      setBorderError(null);
                    } catch (error) {
                      setBorderError(String(error));
                    }
                  }}
                >
                  应用边框到预览
                </button>
                <div
                  className="wb-dialog-preview"
                  aria-label="边框预览"
                  style={borderStyle}
                  role={borderError ? "alert" : undefined}
                >
                  {borderError ??
                    (borderDraft["--office-cell-border-diagonal-kind"] &&
                    borderDraft["--office-cell-border-diagonal-kind"] !== "none"
                      ? "边框预览 ↗ ↘"
                      : "边框预览")}
                </div>
              </>
            )}
            {tab === "填充" && (
              <div
                className="wb-fill-preview wide"
                aria-label="填充预览"
                style={fillStyle}
              >
                字样
              </div>
            )}
            {tab === "保护" && (
              <>
                <label className="office-checkbox-label">
                  <input
                    type="checkbox"
                    aria-label="锁定"
                    checked
                    disabled
                    readOnly
                  />
                  锁定
                </label>
                <label className="office-checkbox-label">
                  <input
                    type="checkbox"
                    aria-label="隐藏"
                    checked={false}
                    disabled
                    readOnly
                  />
                  隐藏
                </label>
                <p>保护属性仅供查看，当前不支持更改工作表保护。</p>
              </>
            )}
          </div>
        ),
      }))}
    />
  );
}
