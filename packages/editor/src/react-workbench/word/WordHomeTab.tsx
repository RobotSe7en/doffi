import { useMemo, useRef, useState } from "react";
import type { CSSProperties, ReactElement, ReactNode } from "react";
import {
  builtinWordStyle,
  DEFAULT_DOCUMENT_READ_LIMITS,
  SourceStyleResolver,
  wordCssMarks,
} from "@doffi/core";
import type { WordFormat } from "@doffi/core";
import { loadWordWebFonts } from "@doffi/render";
import type { WorkbenchContextMenuItem } from "../contracts.js";
import { OfficeMenu } from "../OfficeMenu.js";
import { OfficeComboBox } from "../OfficeComboBox.js";
import { OfficeColorMenu } from "../OfficeColorMenu.js";
import { OfficeIcon, workbenchCommandIcon } from "../icons.js";
import type { OfficeIconName } from "../icons.js";
import {
  RibbonDivider,
  RibbonGroup,
  RibbonRow,
  RibbonSplitButton,
  RibbonStack,
  RibbonTool,
} from "../RibbonPrimitives.js";
import {
  officeSizeLabel,
  officeSizePresets,
  parseOfficeFontSize,
  wordSizeNames,
} from "../font-presets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
export interface WordMenuButtonProps {
  readonly label: string;
  readonly commandId: string;
  readonly runtime: WordWorkbenchRuntime;
  readonly items: () => readonly WorkbenchContextMenuItem[];
  readonly children?: ReactNode;
  readonly glyph?: ReactNode;
  readonly icon?: OfficeIconName;
  readonly large?: boolean;
  readonly onClose?: () => void;
}
export function WordMenuButton(props: WordMenuButtonProps): ReactElement {
  const anchor = useRef<HTMLButtonElement | null>(null),
    [open, setOpen] = useState(false),
    state = props.runtime.commands().find((c) => c.id === props.commandId);
  const close = (): void => {
    setOpen(false);
    props.onClose?.();
  };
  return (
    <span className="wb-menu-button">
      <button
        ref={anchor}
        type="button"
        data-command-id={props.commandId}
        className={
          "ribbon-tool wb-ribbon-menu-tool" + (props.large ? " large" : "")
        }
        aria-label={props.label}
        title={props.label}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={!state?.enabled}
        onPointerDown={(event) => event.preventDefault()}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        {props.glyph ? (
          <span className="ribbon-glyph">{props.glyph}</span>
        ) : (
          <OfficeIcon
            name={
              props.icon ?? workbenchCommandIcon(props.commandId) ?? "chevron"
            }
            size={props.large ? 32 : 17}
          />
        )}
        <span className="wb-ribbon-label">{props.label}</span>
        <i className="wb-menu-arrow" aria-hidden="true">
          ⌄
        </i>
      </button>
      {open && (
        <OfficeMenu
          open
          anchorRef={anchor}
          onClose={close}
          label={props.label}
          items={props.items}
          onError={(error) => props.runtime.report(error)}
        >
          {props.children}
        </OfficeMenu>
      )}
    </span>
  );
}
export interface WordHomeTabProps {
  readonly runtime: WordWorkbenchRuntime;
}
export function WordHomeTab({ runtime: r }: WordHomeTabProps): ReactElement {
  const e = r.editor,
    s = r.state.selection,
    enabled =
      r.commands().find((c) => c.id === "font-dialog")?.enabled ?? false,
    fonts = r.config.fonts ?? [],
    missing = r.config.missingFonts ?? [],
    source = e.session.getStyles(),
    galleryCatalog = source;
  const [moreOpen, setMoreOpen] = useState(false),
    more = useRef<HTMLButtonElement | null>(null),
    family = useRef<HTMLInputElement | null>(null),
    size = useRef<HTMLInputElement | null>(null);
  const names = Array.from(
    new Set(
      [
        s?.fontFamily,
        s?.ascii,
        s?.hAnsi,
        s?.eastAsia,
        s?.cs,
        ...e.canvas.fontResolutions().map((f) => f.requestedFamily),
        ...fonts.map((f) => f.family),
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
      ]
        .filter((v): v is string => typeof v === "string")
        .map((v) => v.replace(/^["']|["']$/g, "")),
    ),
  );
  const gallery = useMemo(() => {
    const known = galleryCatalog.word.metadata.word!.styles,
      entries = new Map(
        [
          "Normal",
          "NoSpacing",
          "Heading1",
          "Heading2",
          "Heading3",
          "Heading4",
          "Title",
          "Subtitle",
          "SubtleEmphasis",
          "Emphasis",
          "IntenseEmphasis",
          "Strong",
          "Quote",
          "IntenseQuote",
          "BookTitle",
        ].map((id) => [id, builtinWordStyle(id).name ?? id]),
      );
    for (const style of known)
      if (style.qFormat === false) entries.delete(style.styleId);
      else if (style.kind === "paragraph" || style.kind === "character")
        entries.set(
          style.styleId,
          style.name &&
            (style.name !== style.styleId || !entries.has(style.styleId))
            ? style.name
            : (entries.get(style.styleId) ?? style.styleId),
        );
    const resolver = new SourceStyleResolver(
      [galleryCatalog.themeCss],
      DEFAULT_DOCUMENT_READ_LIMITS,
    );
    return Array.from(entries).map(([id, label]) => {
      const style = known.find((v) => v.styleId === id),
        css = style
          ? resolver.classStyle(style.cssClass)
          : (builtinWordStyle(id).font ?? {});
      return { id, label, css, kind: style?.kind ?? builtinWordStyle(id).kind };
    });
  }, [galleryCatalog]);
  const tool = (
    id: string,
    glyph?: ReactNode,
    label?: string,
  ): ReactElement => (
    <RibbonTool
      key={id}
      target={r}
      commandId={id}
      {...(label ? { label } : {})}
      {...(glyph ? { glyph } : {})}
      onError={(error) => r.report(error)}
    />
  );
  const choices = (
    values: readonly string[],
    labels: readonly string[],
    work: (value: string) => Promise<unknown>,
  ): readonly WorkbenchContextMenuItem[] =>
    values.map((value, i) => ({
      label: labels[i] ?? value,
      run: () => r.run(() => work(value)),
    }));
  const items = (ids: readonly string[]): readonly WorkbenchContextMenuItem[] =>
    ids.map((id) => {
      const command = r.commands().find((c) => c.id === id);
      return {
        id,
        label: command?.label ?? id,
        enabled: command?.enabled ?? false,
        run: () => r.executeCommand(id),
      };
    });
  const theme = source.word.metadata.word?.theme;
  const styleCard = (item: (typeof gallery)[number]): ReactElement => {
    const preview: Record<string, string | number> = {};
    for (const key of ["font-family", "font-weight", "font-style", "color"])
      if (item.css[key])
        preview[
          key.replace(/-([a-z])/g, (_, letter: string) => letter.toUpperCase())
        ] = item.css[key]!;
    const raw = parseFloat(item.css["font-size"] ?? "12"),
      points = /pt$/.test(item.css["font-size"] ?? "") ? (raw * 4) / 3 : raw;
    // Leave room for the bold Latin sample in the 68px gallery content box.
    preview.fontSize = Math.max(11, Math.min(13, points));
    return (
      <button
        key={item.id}
        type="button"
        data-word-style={item.id}
        aria-label={item.label}
        title={item.label}
        aria-pressed={s?.styleId === item.id}
        disabled={!enabled}
        onPointerDown={(event) => event.preventDefault()}
        onMouseDown={(event) => event.preventDefault()}
        onPointerEnter={() => {
          if (item.kind === "character") {
            const css = item.css,
              values = Object.fromEntries(
                Object.entries(css).filter(
                  (entry): entry is [string, string] =>
                    typeof entry[1] === "string",
                ),
              );
            e.livePreview.format({
              ...wordCssMarks(values),
              ...(values["font-weight"] !== undefined
                ? { bold: /bold|^[6-9]00$/.test(values["font-weight"]) }
                : {}),
              ...(values["font-style"] !== undefined
                ? { italic: values["font-style"] === "italic" }
                : {}),
              ...(values["text-decoration-line"] !== undefined
                ? {
                    underline:
                      values["text-decoration-line"].includes("underline"),
                    strike:
                      values["text-decoration-line"].includes("line-through"),
                  }
                : {}),
              ...Object.fromEntries(
                ["ascii", "hAnsi", "eastAsia", "cs"]
                  .filter((role) => values["--word-font-" + role] !== undefined)
                  .map((role) => [role, values["--word-font-" + role]]),
              ),
            } as WordFormat);
          } else
            e.livePreview.paragraph(
              Object.fromEntries(
                Object.entries(item.css).filter(
                  (entry): entry is [string, string] =>
                    typeof entry[1] === "string",
                ),
              ),
            );
        }}
        onPointerLeave={() => e.livePreview.clear()}
        onClick={() => {
          e.livePreview.clear();
          setMoreOpen(false);
          void r
            .run(() => e.commands.applyStyle(item.id))
            .catch((error) => r.report(error));
        }}
      >
        <span className="wb-style-sample" style={preview as CSSProperties}>
          AaBbCcDd
        </span>
        <small>{item.label}</small>
      </button>
    );
  };
  return (
    <>
      <RibbonGroup title="剪贴板" className="clipboard-group">
        <RibbonSplitButton
          target={r}
          commandId="paste"
          label="粘贴"
          menuLabel="粘贴选项"
          large
          items={() =>
            items(["paste", "paste-merge", "paste-plain", "paste-special"])
          }
          onError={(error) => r.report(error)}
        />
        <RibbonStack>
          {tool("cut")}
          {tool("copy")}
          <RibbonTool
            target={r}
            commandId="format-painter"
            label={
              e.commands.formatPainterMode === "sticky"
                ? "格式刷（已锁定，按 Esc 退出）"
                : "格式刷"
            }
            onClick={() => {
              e.commands.setFormatPainter(
                e.commands.formatPainterMode === "off" ? "once" : "off",
              );
              e.changedSelection();
            }}
            onDoubleClick={() => {
              e.commands.setFormatPainter("sticky");
              e.changedSelection();
            }}
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup
        title="字体"
        className="font-group"
        launcher={{ id: "font-dialog", label: "字体…", target: r }}
      >
        <RibbonRow className="ribbon-font-selects">
          <OfficeComboBox
            label="字体"
            className="font-family-field"
            placeholder={s?.mixed.ascii || s?.mixed.hAnsi ? "混合" : ""}
            inputRef={family}
            nextField={size}
            value={
              s?.mixed.ascii || s?.mixed.hAnsi
                ? ""
                : (s?.ascii ?? s?.hAnsi ?? s?.fontFamily ?? "").replace(
                    /^["']|["']$/g,
                    "",
                  )
            }
            options={names}
            fonts={fonts}
            missingFonts={[
              ...missing,
              ...e.canvas
                .fontResolutions()
                .filter((f) => f.substituted || f.missingCharacters?.length)
                .map((f) => f.requestedFamily),
            ]}
            themeFonts={Array.from(
              new Set(
                [
                  theme?.majorLatin,
                  theme?.minorLatin,
                  theme?.majorEastAsia,
                  theme?.minorEastAsia,
                ].filter((v): v is string => !!v),
              ),
            )}
            fontPreview
            queryLocalFonts
            commandId="font-family"
            disabled={!enabled}
            openRequest={r.openRequests["font-family"] ?? 0}
            commit={(value) =>
              r.run(async () => {
                await loadWordWebFonts(
                  r.hostElement.ownerDocument,
                  fonts,
                  new Set([value.toLowerCase()]),
                );
                await e.commands.setFontFamily(value);
              })
            }
            onHover={(value) =>
              e.livePreview.format(
                value
                  ? {
                      ascii: JSON.stringify(value),
                      hAnsi: JSON.stringify(value),
                      eastAsia: JSON.stringify(value),
                      cs: JSON.stringify(value),
                    }
                  : null,
              )
            }
            more={{ label: "字体…", run: () => r.openDialog("font") }}
            onError={(error) => r.report(error)}
          />
          <OfficeComboBox
            label="字号"
            placeholder={s?.mixed.fontSize ? "混合" : ""}
            className="font-size-field"
            inputRef={size}
            previousField={family}
            value={
              s?.mixed.fontSize ? "" : officeSizeLabel("document", r.points())
            }
            options={[
              ...Object.keys(wordSizeNames),
              ...officeSizePresets.document.map(String),
            ]}
            commandId="font-size"
            disabled={!enabled}
            openRequest={r.openRequests["font-size"] ?? 0}
            commit={(value) => {
              const n = parseOfficeFontSize("document", value);
              return n === undefined
                ? "字号必须为 1～1638 磅，步长 0.5"
                : r.run(() => e.commands.setFontSize(n));
            }}
            onHover={(value) => {
              const n = value
                ? parseOfficeFontSize("document", value)
                : undefined;
              e.livePreview.format(n ? { fontSize: n } : null);
            }}
            onError={(error) => r.report(error)}
          />
          {tool(
            "font-grow",
            <>
              A<sup>⌃</sup>
            </>,
          )}
          {tool(
            "font-shrink",
            <>
              A<sup>⌄</sup>
            </>,
          )}
          <WordMenuButton
            runtime={r}
            commandId="font-dialog"
            label="更改大小写"
            glyph="Aa"
            items={() =>
              items([
                "case-sentence",
                "case-lower",
                "case-upper",
                "case-title",
                "case-toggle",
              ])
            }
          />
          {tool("clear-format")}
          <RibbonTool
            commandId="ruby"
            label="拼音指南"
            icon="pinyin"
            target={r}
          />
          {tool("char-border")}
        </RibbonRow>
        <RibbonRow>
          {tool("bold", <b>B</b>)}
          {tool("italic", <i>I</i>)}
          <RibbonSplitButton
            target={r}
            commandId="underline"
            label="下划线"
            glyph={<u>U</u>}
            menuLabel="下划线线型"
            items={() => [
              ...choices(
                [
                  "none",
                  "single",
                  "double",
                  "thick",
                  "dotted",
                  "dash",
                  "dotDash",
                  "dotDotDash",
                  "wave",
                  "words",
                ],
                [
                  "无",
                  "单线",
                  "双线",
                  "粗线",
                  "点线",
                  "虚线",
                  "点划线",
                  "双点划线",
                  "波浪线",
                  "仅字下划线",
                ],
                (underlineStyle) =>
                  e.commands.format({
                    underline: underlineStyle !== "none",
                    underlineStyle: underlineStyle as NonNullable<
                      WordFormat["underlineStyle"]
                    >,
                  }),
              ),
              { label: "其他下划线…", run: () => r.openDialog("font") },
            ]}
          />
          {tool("strike", <s>abc</s>)}
          {tool(
            "vertical-sub",
            <>
              x<sub>2</sub>
            </>,
          )}
          {tool(
            "vertical-super",
            <>
              x<sup>2</sup>
            </>,
          )}
          <RibbonTool
            commandId="text-effects"
            label="文本效果"
            className="wb-ribbon-menu-tool"
            icon="textEffects"
            target={r}
          />
          <RibbonDivider />
          <OfficeColorMenu
            label="高亮颜色"
            highlight
            commandId="highlight"
            disabled={!enabled}
            value={s?.background ?? "#ffff00"}
            mixed={!!s?.mixed.background}
            openRequest={r.openRequests.highlight ?? 0}
            apply={(value) => r.run(() => e.commands.setHighlightColor(value))}
            onHover={(value) =>
              e.livePreview.format(value ? { background: value } : null)
            }
          />

          <OfficeColorMenu
            label="文字颜色"
            commandId="text-color"
            disabled={!enabled}
            value={s?.color ?? "#000000"}
            mixed={!!s?.mixed.color}
            themeColors={s?.themeColors ?? []}
            openRequest={r.openRequests["text-color"] ?? 0}
            apply={(value) => r.run(() => e.commands.setTextColor(value))}
            onHover={(value) =>
              e.livePreview.format(value ? { color: value } : null)
            }
          />
          {tool(
            "char-shading",
            <span style={{ background: "#ccc", padding: "0 2px" }}>A</span>,
          )}
          <RibbonTool
            commandId="deferred:enclose"
            label="带圈字符"
            icon="enclose"
            disabled
          />
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup
        title="段落"
        className="paragraph-group"
        launcher={{ id: "paragraph-dialog", label: "段落…", target: r }}
      >
        <RibbonRow>
          {(["bullet", "decimal"] as const).map((kind) => (
            <RibbonSplitButton
              key={kind}
              target={r}
              commandId={"list-" + kind}
              label={kind === "bullet" ? "无序列表" : "有序列表"}
              menuLabel={kind === "bullet" ? "项目符号选项" : "编号选项"}
              items={() => [
                ...choices(
                  kind === "bullet"
                    ? ["disc", "circle", "square"]
                    : ["decimal", "lowerLetter", "upperRoman"],
                  kind === "bullet"
                    ? ["• 实心圆点", "○ 空心圆点", "▪ 实心方块"]
                    : ["1. 2. 3.", "a. b. c.", "I. II. III."],
                  (preset) =>
                    e.commands.setSelectedList(
                      "doffi-" + (preset === "disc" ? "bullet" : preset),
                    ),
                ),
                {
                  label: "无",
                  run: () => r.run(() => e.commands.setSelectedList(null)),
                },
                { label: "定义…", run: () => r.openPane("lists") },
              ]}
            />
          ))}
          <WordMenuButton
            runtime={r}
            commandId="list-pane"
            icon="numbering"
            label="多级列表"
            items={() => [
              ...Array.from({ length: 9 }, (_, n) => ({
                label: String(n + 1) + " 级",
                run: () =>
                  r.run(() =>
                    e.commands.setSelectedList(
                      s?.numberingId ?? "doffi-decimal",
                      n,
                    ),
                  ),
              })),
              { label: "定义…", run: () => r.openPane("lists") },
            ]}
          />
          {tool("indent-less")}
          {tool("indent-more")}
          <WordMenuButton commandId="east-asian" label="中文版式" icon="textDirection" runtime={r} items={() => [
            {label:"拼音指南…",run:()=>r.openDialog("ruby")},
            {label:"带圈字符…",run:()=>r.openDialog("enclosed")},
            {label:"双行合一／纵横混排…",run:()=>r.openDialog("east-asian")},
          ]} />
          <RibbonTool
            commandId="paragraph-sort"
            label="排序"
            icon="sort"
            target={r}
          />
          {tool("format-marks", "¶")}
        </RibbonRow>
        <RibbonRow>
          {[
            "align-left",
            "align-center",
            "align-right",
            "align-justify",
            "align-distributed",
          ].map((id) => tool(id))}
          <WordMenuButton
            runtime={r}
            commandId="paragraph-dialog"
            label="行距"
            icon="lineSpacing"
            items={() => [
              ...choices(
                ["1", "1.15", "1.5", "2", "2.5", "3"],
                ["1.0", "1.15", "1.5", "2.0", "2.5", "3.0"],
                (n) =>
                  e.commands.setParagraphProperties({
                    lineHeight: Number(n),
                    properties: { "--word-line-rule": "auto" },
                  }),
              ),
              { label: "行距选项…", run: () => r.openDialog("paragraph") },
            ]}
          />
          <OfficeColorMenu
            label="段落底纹"
            fill
            commandId="paragraph-dialog"
            disabled={!enabled}
            value={s?.paragraphBackground ?? "transparent"}
            mixed={!!s?.mixedParagraphProperties?.["background-color"]}
            themeColors={s?.themeColors ?? []}
            apply={(value) =>
              r.run(() =>
                e.commands.setParagraphProperties({
                  properties: { "background-color": value },
                }),
              )
            }
            onHover={(value) =>
              e.livePreview.paragraph(
                value ? { "background-color": value } : null,
              )
            }
          />
          <WordMenuButton
            runtime={r}
            commandId="paragraph-borders"
            label="段落边框"
            items={() => [
              ...[
                "下框线",
                "上框线",
                "左框线",
                "右框线",
                "无框线",
                "所有框线",
                "外侧框线",
              ].map((label, i) => ({
                label,
                run: () =>
                  r.run(() =>
                    e.commands.setParagraphProperties({
                      properties: Object.fromEntries(
                        (i < 4
                          ? [["bottom", "top", "left", "right"][i]!]
                          : ["top", "right", "bottom", "left"]
                        ).map((side) => [
                          "border-" + side,
                          i === 4 ? "0pt none #000000" : "0.5pt solid #000000",
                        ]),
                      ),
                    }),
                  ),
              })),
              { label: "边框和底纹…", run: () => r.openDialog("borders") },
            ]}
          />
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup
        title="样式"
        className="styles-group"
        launcher={{ id: "styles-pane", label: "管理样式…", target: r }}
      >
        <div className="wb-style-gallery">{gallery.map(styleCard)}</div>
        <span className="wb-style-gallery-menu">
          <button
            ref={more}
            type="button"
            className="ribbon-tool"
            aria-label="更多样式"
            title="更多样式"
            data-command-id="styles-pane"
            disabled={!enabled}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => setMoreOpen(!moreOpen)}
          >
            <OfficeIcon name="styles" size={25} />
            <span>样式</span>
            <span className="gallery-chevron" aria-hidden="true">
              ▾
            </span>
          </button>
          {moreOpen && (
            <OfficeMenu
              open
              anchorRef={more}
              onClose={() => {
                setMoreOpen(false);
                e.livePreview.clear();
              }}
              label="更多样式"
              items={[
                {
                  label: "清除格式",
                  run: () => r.executeCommand("clear-format"),
                },
                {
                  label: "根据格式创建新样式…",
                  run: () => r.openDialog("style"),
                },
                { label: "管理样式…", run: () => r.openPane("styles") },
              ]}
            >
              <div className="wb-style-grid">{gallery.map(styleCard)}</div>
            </OfficeMenu>
          )}
        </span>
      </RibbonGroup>
      <RibbonGroup title="样式窗格" className="wb-styles-pane-group">
        <RibbonTool
          target={r}
          commandId="styles-pane"
          label="样式窗格"
          large
          onError={(error) => r.report(error)}
        />
      </RibbonGroup>
      <RibbonGroup title="编辑">
        <RibbonStack>
          {tool("find")}
          {tool("replace")}
          <RibbonTool
            commandId="goto"
            label="定位"
            icon="arrow"
            disabled={
              !r.loaded ||
              r.state.composing ||
              !!r.config.busy ||
              r.registry.queue.pending > 0 ||
              r.state.pageCount <= 1
            }
            onClick={() =>
              r.element
                ?.querySelector<HTMLInputElement>('[aria-label="目标页码"]')
                ?.focus()
            }
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup title="听写">
        <RibbonTool
          commandId="dictate"
          label="听写"
          icon="mic"
          large
          disabled
        />
      </RibbonGroup>
      <RibbonGroup title="加载项">
        <RibbonTool
          commandId="addins"
          label="加载项"
          icon="addins"
          large
          disabled
        />
      </RibbonGroup>
      <RibbonGroup title="编辑器">
        <RibbonTool
          commandId="proofing"
          label="编辑器"
          icon="editor"
          large
          disabled
        />
      </RibbonGroup>
    </>
  );
}
