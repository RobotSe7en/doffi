import { useRef, useState } from "react";
import type { CSSProperties, ReactElement } from "react";
import {
  SourceStyleResolver,
  DEFAULT_DOCUMENT_READ_LIMITS,
  builtinWordStyle,
  wordCssProperties,
} from "@doffi/core";
import type { WordStyleInput } from "@doffi/core";
import { OfficeDockedPane } from "../OfficeDockedPane.js";
import { createWorkbenchId } from "../contracts.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
const regions = [
  "wholeTable",
  "firstRow",
  "lastRow",
  "firstCol",
  "lastCol",
  "band1Vert",
  "band2Vert",
  "band1Horz",
  "band2Horz",
  "neCell",
  "nwCell",
  "seCell",
  "swCell",
] as const;
const builtins = [
  "Normal",
  "NoSpacing",
  "Heading1",
  "Heading2",
  "Heading3",
  "Heading4",
  "Heading5",
  "Heading6",
  "Title",
  "Subtitle",
  "Quote",
  "IntenseQuote",
  "Strong",
  "Emphasis",
  "SubtleEmphasis",
  "IntenseEmphasis",
  "BookTitle",
];
export interface WordStylesPaneProps {
  readonly runtime: WordWorkbenchRuntime;
}
export function WordStylesPane({
  runtime: r,
}: WordStylesPaneProps): ReactElement {
  const [selected, setSelected] = useState(r.state.selection?.styleId ?? ""),
    [version, setVersion] = useState(0),
    close = (): void => {
      r.pane = null;
      r.refresh();
    };
  return (
    <OfficeDockedPane
      open
      title="样式"
      ariaLabel="样式管理"
      width="360px"
      onClose={close}
      restoreFocus={() => {
        r.editor.canvas.stage.focus({ preventScroll: true });
        r.editor.input.restore();
      }}
    >
      <StylesEditor
        key={selected + ":" + version}
        runtime={r}
        selected={selected}
        onSelect={setSelected}
        onSaved={(id) => {
          setSelected(id);
          setVersion((v) => v + 1);
        }}
      />
    </OfficeDockedPane>
  );
}
interface StylesEditorProps {
  readonly runtime: WordWorkbenchRuntime;
  readonly selected: string;
  readonly onSelect: (id: string) => void;
  readonly onSaved: (id: string) => void;
}
function borderValue(props: Readonly<Record<string, string | null>>): string {
  if (Object.prototype.hasOwnProperty.call(props, "border"))
    return props.border ?? "";
  for (const side of ["top", "bottom", "left", "right"])
    if (
      props[`border-${side}-style`] &&
      props[`border-${side}-style`] !== "none"
    )
      return `${props[`border-${side}-width`] ?? "0pt"} ${props[`border-${side}-style`]} ${props[`border-${side}-color`] ?? "#000000"}`;
  return "";
}
function StylesEditor({
  runtime: r,
  selected,
  onSelect,
  onSaved,
}: StylesEditorProps): ReactElement {
  const e = r.editor,
    styles = e.session.getStyles(),
    known = styles.word.metadata.word!.styles,
    source = known.find((s) => s.styleId === selected),
    resolver = useRef(
      new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS),
    ).current,
    css = useRef(source ? resolver.classStyle(source.cssClass) : {}).current,
    changed = useRef(new Set<string>()),
    conditionDrafts = useRef(
      new Map<string, NonNullable<WordStyleInput["conditions"]>[number]>(),
    ),
    activeRegion = useRef(""),
    regionDirty = useRef(false),
    regionTouched = useRef(new Set<string>()),
    [region, setRegion] = useState(""),
    [regionForm, setRegionForm] = useState<Record<string, string>>({
      fill: "",
      border: "",
      paragraph: "",
      font: "",
      table: "",
      cell: "",
      row: "",
    }),
    [regionFlags, setRegionFlags] = useState({ clear: false, bold: false });
  const initial: Record<string, string> = {
    name: source?.name ?? source?.styleId ?? "新样式",
    aliases: source?.aliases ?? "",
    kind: source?.kind ?? "paragraph",
    base: source?.basedOn ?? "",
    next: source?.nextStyleId ?? "",
    linked: source?.linkedStyleId ?? "",
    outline:
      source?.outlineLevel === undefined ? "" : String(source.outlineLevel),
    priority: String(source?.uiPriority ?? 99),
    rowBand: String(source?.rowBandSize ?? 1),
    columnBand: String(source?.columnBandSize ?? 1),
    replacement:
      known.find(
        (s) => s.kind === source?.kind && s.styleId !== source?.styleId,
      )?.styleId ?? "",
    ...Object.fromEntries(
      [
        "font-family",
        "font-size",
        "color",
        "--word-language-val",
        "--word-language-eastAsia",
        "--word-language-bidi",
        "margin-left",
        "margin-right",
        "margin-top",
        "margin-bottom",
        "line-height",
        "text-align",
      ].map((key) => [
        key,
        key === "font-size"
          ? String(
              parseFloat(css[key] ?? "12") *
                (/px$/.test(css[key] ?? "") ? 0.75 : 1),
            )
          : (css[key] ?? ""),
      ]),
    ),
  };
  const tableFields: readonly (readonly [
    "table" | "cell" | "row",
    string,
    string,
  ])[] = [
    ["cell", "background-color", "单元格底纹"],
    ["cell", "border", "单元格边框"],
    ["cell", "padding", "单元格边距（磅）"],
    ["table", "border", "外边框"],
    ["row", "break-inside", "跨页断行"],
    ["row", "--word-row-repeat-header", "重复表头"],
  ];
  for (const [role, key] of tableFields) {
    const props = source?.components?.[role]
      ? resolver.specifiedClass(source.components[role]!)
      : {};
    initial[role + ":" + key] =
      props[key] ??
      (key === "padding"
        ? props["padding-top"]
        : key === "border"
          ? borderValue(props)
          : "") ??
      "";
  }
  const [draft, setDraft] = useState(initial),
    [flags, setFlags] = useState<Record<string, boolean>>({
      qformat: source?.qFormat !== false,
      defaultStyle: source?.default ?? false,
      hidden: source?.hidden ?? false,
      semiHidden: source?.semiHidden ?? false,
      unhideWhenUsed: source?.unhideWhenUsed ?? false,
      locked: source?.locked ?? false,
      bold: /bold|^[6-9]00$/.test(css["font-weight"] ?? ""),
      italic: css["font-style"] === "italic",
      resetFont: false,
      resetParagraph: false,
      resetTable: false,
    });
  const set = (key: string, value: string): void => {
    changed.current.add(key);
    setDraft((previous) => ({ ...previous, [key]: value }));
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
      value={draft[key] ?? ""}
      type={type}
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
    disabled = false,
  ): ReactElement => (
    <WordField
      label={label}
      value={draft[key] ?? ""}
      disabled={disabled}
      onChange={(value) => {
        set(key, value);
        if (key === "kind") {
          set("base", "");
          set("linked", "");
        }
      }}
    >
      {wordOptions(values)}
    </WordField>
  );
  const flag = (key: string, label: string): ReactElement => (
    <WordFlag
      key={key}
      label={label}
      checked={flags[key] ?? false}
      onChange={(value) => {
        changed.current.add(key);
        setFlags((previous) => ({ ...previous, [key]: value }));
      }}
    />
  );
  const clearRegion = (): void => {
    setRegionForm({
      fill: "",
      border: "",
      paragraph: "",
      font: "",
      table: "",
      cell: "",
      row: "",
    });
    setRegionFlags((previous) => ({ ...previous, bold: false }));
  };
  const saveCondition = (): void => {
    const region = activeRegion.current;
    if (!region || !regionDirty.current) return;
    if (regionFlags.clear) {
      conditionDrafts.current.set(region, {
        region: region as (typeof regions)[number],
        clear: true,
      });
      return;
    }
    const prior = conditionDrafts.current.get(region),
      components = Object.fromEntries(
        (["paragraph", "font", "table", "cell", "row"] as const).map((role) => [
          role,
          {
            ...Object.fromEntries(
              Object.entries(prior?.[role] ?? {}).filter(([, v]) => v === null),
            ),
            ...wordCssProperties(regionForm[role] ?? ""),
          },
        ]),
      ) as Record<
        "paragraph" | "font" | "table" | "cell" | "row",
        Record<string, string | null>
      >;
    if (regionTouched.current.has("fill"))
      components.cell["background-color"] = regionForm.fill || null;
    if (regionTouched.current.has("border")) {
      if (!regionForm.border)
        for (const key of Object.keys(components.cell))
          if (key.startsWith("border-")) delete components.cell[key];
      components.cell.border = regionForm.border || null;
    }
    if (regionTouched.current.has("bold"))
      components.font["font-weight"] = regionFlags.bold ? "bold" : "normal";
    conditionDrafts.current.set(region, {
      region: region as (typeof regions)[number],
      ...components,
    });
  };
  const selectRegion = (value: string): void => {
    saveCondition();
    activeRegion.current = value;
    setRegion(value);
    regionDirty.current = false;
    regionTouched.current.clear();
    const draft = conditionDrafts.current.get(value),
      condition = source?.conditions?.find((c) => c.region === value);
    setRegionFlags({ clear: !!draft?.clear, bold: false });
    if (draft?.clear) {
      clearRegion();
      return;
    }
    const cell = condition
        ? resolver.specifiedClass(
            condition.components?.cell ?? condition.cssClass,
          )
        : {},
      font = condition
        ? resolver.specifiedClass(condition.components?.r ?? condition.cssClass)
        : {},
      valueOf = (
        props: Readonly<Record<string, string | null>> | undefined,
        key: string,
        fallback: string,
      ): string =>
        props && Object.prototype.hasOwnProperty.call(props, key)
          ? (props[key] ?? "")
          : fallback;
    setRegionFlags({
      clear: false,
      bold:
        valueOf(draft?.font, "font-weight", font["font-weight"] ?? "") ===
        "bold",
    });
    const next: Record<string, string> = {
      fill: valueOf(
        draft?.cell,
        "background-color",
        cell["background-color"] ?? "",
      ),
      border: valueOf(draft?.cell, "border", borderValue(draft?.cell ?? cell)),
    };
    for (const role of ["paragraph", "font", "table", "cell", "row"] as const) {
      const name =
          condition?.components?.[
            role === "paragraph" ? "p" : role === "font" ? "r" : role
          ],
        props = draft?.[role] ?? (name ? resolver.specifiedClass(name) : {});
      next[role] = Object.entries(props)
        .filter(([, v]) => typeof v === "string")
        .map(([k, v]) => k + ":" + v)
        .join(";");
    }
    setRegionForm(next);
  };
  const updateRegion = (key: string, value: string): void => {
    regionDirty.current = true;
    if (key === "fill" || key === "border") regionTouched.current.add(key);
    if (key === "cell") {
      regionTouched.current.delete("fill");
      regionTouched.current.delete("border");
    }
    if (key === "font") regionTouched.current.delete("bold");
    setRegionForm((previous) => ({ ...previous, [key]: value }));
  };
  const button = (
    label: string,
    work: () => Promise<unknown>,
    disabled = false,
  ): ReactElement => (
    <button
      type="button"
      disabled={disabled}
      onClick={() => void r.run(work).catch((error) => r.report(error))}
    >
      {label}
    </button>
  );
  const save = async (): Promise<void> => {
    const id = source?.styleId ?? "word-style-" + createWorkbenchId(),
      fontProperties: Record<string, string | null> = {},
      paragraphProperties: Record<string, string | null> = {},
      tableProperties: Record<string, string | null> = {};
    for (const key of [
      "font-family",
      "font-size",
      "color",
      "--word-language-val",
      "--word-language-eastAsia",
      "--word-language-bidi",
      "margin-left",
      "margin-right",
      "margin-top",
      "margin-bottom",
      "line-height",
    ])
      if (changed.current.has(key)) {
        const target = /^(font-|color|--word-language)/.test(key)
          ? fontProperties
          : paragraphProperties;
        target[key] = draft[key]
          ? key === "font-size"
            ? draft[key] + "pt"
            : draft[key]!
          : null;
      }
    if (flags.bold !== /bold|^[6-9]00$/.test(css["font-weight"] ?? ""))
      fontProperties["font-weight"] = flags.bold ? "bold" : "normal";
    if (flags.italic !== (css["font-style"] === "italic"))
      fontProperties["font-style"] = flags.italic ? "italic" : "normal";
    if (draft["text-align"])
      paragraphProperties["text-align"] = draft["text-align"]!;
    saveCondition();
    const roles = {
      table: tableProperties,
      cell: {} as Record<string, string | null>,
      row: {} as Record<string, string | null>,
    };
    for (const [role, key] of tableFields)
      if (changed.current.has(role + ":" + key)) {
        const value = draft[role + ":" + key];
        roles[role][key] = value
          ? key === "padding" && !/[A-Za-z%]/.test(value)
            ? value + "pt"
            : value
          : null;
      }
    const input: WordStyleInput = {
      styleId: id,
      name: draft.name!,
      aliases: draft.aliases!,
      kind: draft.kind as WordStyleInput["kind"],
      basedOn: draft.base || null,
      linkedStyleId: draft.linked || null,
      qFormat: !!flags.qformat,
      uiPriority: Number(draft.priority),
      default: !!flags.defaultStyle,
      ...Object.fromEntries(
        ["hidden", "semiHidden", "unhideWhenUsed", "locked"].map((key) => [
          key,
          !!flags[key],
        ]),
      ),
      ...(draft.kind === "table"
        ? {
            rowBandSize: Number(draft.rowBand),
            columnBandSize: Number(draft.columnBand),
            cell: roles.cell,
            row: roles.row,
          }
        : {}),
      font: fontProperties,
      ...(draft.kind !== "character"
        ? {
            paragraph: paragraphProperties,
            outlineLevel: draft.outline === "" ? null : Number(draft.outline),
            nextStyleId: draft.next || null,
            resetParagraph: !!flags.resetParagraph,
          }
        : {}),
      table: tableProperties,
      resetFont: !!flags.resetFont,
      resetTable: !!flags.resetTable,
      ...(conditionDrafts.current.size
        ? { conditions: [...conditionDrafts.current.values()] }
        : {}),
    };
    await e.session.defineWordStyle(input);
    onSaved(id);
  };
  return (
    <div className="dialog-grid">
      <div
        className="wb-style-list wide"
        role="listbox"
        aria-label="文档样式列表"
      >
        {known
          .filter((s) => s.kind !== "numbering")
          .map((style) => {
            const css = resolver.classStyle(
                style.runCssClass ?? style.cssClass,
              ),
              format = Object.fromEntries(
                ["font-family", "font-weight", "font-style", "color"]
                  .filter((key) => css[key])
                  .map((key) => [
                    key.replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()),
                    css[key],
                  ]),
              ) as CSSProperties;
            return (
              <button
                type="button"
                role="option"
                key={style.styleId}
                aria-selected={selected === style.styleId}
                onClick={() => onSelect(style.styleId)}
              >
                <span style={format}>{style.name ?? style.styleId}</span>
                <span className="wb-style-badge">
                  {style.kind === "paragraph"
                    ? "¶"
                    : style.kind === "character"
                      ? "a"
                      : "⊞"}
                </span>
              </button>
            );
          })}
      </div>
      <WordField label="文档样式" value={selected} onChange={onSelect}>
        {wordOptions([
          ["", "新建样式"],
          ...known
            .filter((s) => s.kind !== "numbering")
            .map((s) => [s.styleId, s.name ?? s.styleId] as const),
        ])}
      </WordField>
      {field("name", "名称")}
      {field("aliases", "别名")}
      {choice(
        "kind",
        "样式类型",
        [
          ["paragraph", "段落"],
          ["character", "字符"],
          ["table", "表格"],
        ],
        !!source,
      )}
      {choice("base", "基于样式", [
        ["", "无"],
        ...known
          .filter((s) => s.kind === draft.kind && s.styleId !== source?.styleId)
          .map((s) => [s.styleId, s.name ?? s.styleId] as const),
      ])}
      <span hidden={draft.kind !== "paragraph"}>
        {choice("next", "后续段落样式", [
          ["", "无"],
          ...known
            .filter((s) => s.kind === "paragraph")
            .map((s) => [s.styleId, s.name ?? s.styleId] as const),
        ])}
      </span>
      <span hidden={draft.kind === "table"}>
        {choice("linked", "链接样式", [
          ["", "无"],
          ...known
            .filter(
              (s) =>
                s.styleId !== source?.styleId &&
                s.kind ===
                  (draft.kind === "paragraph" ? "character" : "paragraph"),
            )
            .map((s) => [s.styleId, s.name ?? s.styleId] as const),
        ])}
      </span>
      <span hidden={draft.kind !== "paragraph"}>
        {choice("outline", "大纲级别", [
          ["", "正文文本"],
          ...Array.from(
            { length: 9 },
            (_, n) => [String(n), n + 1 + " 级"] as const,
          ),
        ])}
      </span>
      {flag("qformat", "在快速样式库中显示")}
      {field("priority", "显示优先级", "number", 0, 65535, "1")}
      {flag("defaultStyle", "默认样式")}
      {[
        ["hidden", "隐藏样式"],
        ["semiHidden", "半隐藏样式"],
        ["unhideWhenUsed", "使用时取消隐藏"],
        ["locked", "锁定样式"],
      ].map(([key, label]) => flag(key!, label!))}
      <fieldset className="wide">
        <legend>字体</legend>
        {field("font-family", "字体")}
        {field("font-size", "字号（磅）", "number", 1, 1638)}
        {field("color", "文字颜色")}
        {field("--word-language-val", "西文语言")}
        {field("--word-language-eastAsia", "东亚语言")}
        {field("--word-language-bidi", "复杂文字语言")}
        {flag("bold", "加粗")}
        {flag("italic", "斜体")}
        {flag("resetFont", "恢复字体继承")}
      </fieldset>
      <fieldset className="wide" hidden={draft.kind === "character"}>
        <legend>段落</legend>
        {choice("text-align", "对齐方式", [
          ["", "继承"],
          ["left", "左对齐"],
          ["center", "居中"],
          ["right", "右对齐"],
          ["justify", "两端对齐"],
        ])}
        {[
          ["margin-left", "左缩进"],
          ["margin-right", "右缩进"],
          ["margin-top", "段前间距"],
          ["margin-bottom", "段后间距"],
          ["line-height", "行距"],
        ].map(([key, label]) => field(key!, label!))}
        {flag("resetParagraph", "恢复段落继承")}
      </fieldset>
      <fieldset className="wide" hidden={draft.kind !== "table"}>
        <legend>表格与条件区域</legend>
        {flag("resetTable", "恢复表格继承")}
        <WordField label="条件表格区域" value={region} onChange={selectRegion}>
          {wordOptions([
            ["", "整个样式"],
            ...regions.map(
              (region, i) =>
                [
                  region,
                  [
                    "整个表格",
                    "首行",
                    "末行",
                    "首列",
                    "末列",
                    "奇数列条带",
                    "偶数列条带",
                    "奇数行条带",
                    "偶数行条带",
                    "右上角单元格",
                    "左上角单元格",
                    "右下角单元格",
                    "左下角单元格",
                  ][i]!,
                ] as const,
            ),
          ])}
        </WordField>
        <WordFlag
          label="删除并重置选定区域"
          checked={regionFlags.clear}
          onChange={(value) => {
            regionDirty.current = true;
            setRegionFlags((previous) => ({ ...previous, clear: value }));
            if (value) clearRegion();
          }}
        />
        <WordField
          label="区域底纹"
          value={regionForm.fill ?? ""}
          onChange={(value) => updateRegion("fill", value)}
        />
        <WordField
          label="区域边框"
          value={regionForm.border ?? ""}
          onChange={(value) => updateRegion("border", value)}
        />
        <WordFlag
          label="区域文字加粗"
          checked={regionFlags.bold}
          onChange={(value) => {
            regionDirty.current = true;
            regionTouched.current.add("bold");
            setRegionFlags((previous) => ({ ...previous, bold: value }));
          }}
        />
        {tableFields.map(([role, key, label]) =>
          key === "break-inside"
            ? choice(role + ":" + key, label, [
                ["", "继承"],
                ["auto", "允许"],
                ["avoid", "禁止"],
              ])
            : key === "--word-row-repeat-header"
              ? choice(role + ":" + key, label, [
                  ["", "继承"],
                  ["1", "是"],
                  ["0", "否"],
                ])
              : field(role + ":" + key, label),
        )}
        {field("rowBand", "行条带大小", "number", 0, 65535, "1")}
        {field("columnBand", "列条带大小", "number", 0, 65535, "1")}
        {[
          ["paragraph", "段落"],
          ["font", "字体"],
          ["table", "表格"],
          ["cell", "单元格"],
          ["row", "行"],
        ].map(([role, label]) => (
          <WordField
            key={role}
            label={"区域" + label + "格式"}
            value={regionForm[role!] ?? ""}
            onChange={(value) => updateRegion(role!, value)}
          />
        ))}
        <button
          type="button"
          onClick={() => {
            if (region) {
              conditionDrafts.current.set(region, {
                region: region as (typeof regions)[number],
                clear: true,
              });
              setRegionFlags({ clear: true, bold: false });
              regionDirty.current = true;
              clearRegion();
            }
          }}
        >
          删除当前条件格式
        </button>
      </fieldset>
      <div className="wide">
        {button("新建", async () => onSelect(""))}
        {button("保存样式", save)}
        {button("应用", async () => {
          if (source) await e.commands.applyStyle(source.styleId);
        })}
      </div>
      {choice(
        "replacement",
        "删除后的替代样式",
        known
          .filter(
            (s) => s.kind === source?.kind && s.styleId !== source?.styleId,
          )
          .map((s) => [s.styleId, s.name ?? s.styleId] as const),
      )}
      {button(
        "删除并替换全文引用",
        async () => {
          if (source) {
            await e.session.deleteWordStyle(source.styleId, draft.replacement!);
            onSaved(draft.replacement!);
          }
        },
        !source ||
          !!source.default ||
          ["Normal", "DefaultParagraphFont", "TableNormal"].includes(
            source.styleId,
          ) ||
          !draft.replacement,
      )}
      <div className="wide">
        {builtins.map((id) => (
          <button
            key={id}
            type="button"
            onClick={() =>
              void r
                .run(() => e.commands.applyStyle(id))
                .catch((error) => r.report(error))
            }
          >
            {builtinWordStyle(id).name ?? id}
          </button>
        ))}
      </div>
    </div>
  );
}
