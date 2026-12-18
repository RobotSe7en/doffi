import { OfficeIcon } from "../icons.js";
import type { OfficeIconName } from "../icons.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode } from "react";
import {
  RibbonGroup,
  RibbonTool,
  RibbonSplitButton,
  RibbonRow,
  RibbonStack,
  useWorkbenchCommands,
} from "../RibbonPrimitives.js";
import { OfficeComboBox } from "../OfficeComboBox.js";
import { OfficeColorMenu } from "../OfficeColorMenu.js";
import { OfficeMenu } from "../OfficeMenu.js";
import {
  CJK_FONTS,
  officeSizePresets,
  parseOfficeFontSize,
  officeNumberPresets,
  officeNumberLabel,
  defaultThemeColors,
} from "../font-presets.js";
import type { WorkbenchContextMenuItem } from "../contracts.js";
import {
  WorkbookController,
  workbookStyleLabel,
} from "./workbook-controller.js";
export interface WorkbookHomeTabProps {
  readonly controller: WorkbookController;
}
interface MenuProps {
  readonly controller: WorkbookController;
  readonly label: string;
  readonly displayLabel?: string;
  readonly icon?: OfficeIconName | undefined;
  readonly large?: boolean;
  readonly children?: ReactNode;
  readonly command?: string;
  readonly items: () => readonly WorkbenchContextMenuItem[];
}
function MenuTool({
  controller: c,
  label,
  command = "format-cells",
  items,
  icon,
  large,
  displayLabel,
  children,
}: MenuProps): ReactElement {
  const anchor = useRef<HTMLButtonElement | null>(null),
    [open, setOpen] = useState(false),
    commands = useWorkbenchCommands(c),
    enabled = commands.find((state) => state.id === command)?.enabled;
  useEffect(() => {
    if (c.menu === label) {
      setOpen(true);
      c.menu = null;
    }
  }, [c.menu, label]);
  return (
    <span className="wb-menu-button">
      <button
        ref={anchor}
        className={
          "ribbon-tool " +
          (large ? "large" : icon ? "wb-ribbon-menu-tool" : "ribbon-text-tool")
        }
        type="button"
        data-command-id={command}
        aria-label={label}
        title={label}
        aria-haspopup="menu"
        aria-expanded={open}
        disabled={!enabled}
        onPointerDown={(event) => event.preventDefault()}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => setOpen(!open)}
      >
        {icon && <OfficeIcon name={icon} size={large ? 32 : 17} />}
        <span className="wb-ribbon-label">{displayLabel ?? label}</span>
        <i className="wb-menu-arrow" aria-hidden="true">
          ⌄
        </i>
      </button>
      {open && (
        <OfficeMenu
          open
          anchorRef={anchor}
          label={label}
          items={items}
          onClose={() => setOpen(false)}
          onError={c.report}
        >
          {children && <div className="wb-menu-form" onClick={event => { if ((event.target as Element).closest("button[data-command-id]")) setOpen(false); }}>{children}</div>}
        </OfficeMenu>
      )}
    </span>
  );
}
const quickStyles = [
  ["差", "#9c0006", "#ffc7ce"], ["好", "#006100", "#c6efce"], ["适中", "#9c5700", "#ffeb9c"],
  ["计算", "#fa7d00", "#f2f2f2", "bold"], ["检查单元格", "#ffffff", "#808080", "bold"],
  ["解释性文本", "#808080", undefined, "italic"], ["警告文本", "#ff0000", undefined, "bold"],
  ["链接单元格", "#fa7d00", undefined, "underline"],
] as const;

function QuickStyles({controller:c,disabled}:{controller:WorkbookController;disabled:boolean}) {
  const normal = c.session.getStyles().workbook.cellStyles?.names.find(n=>!n.hidden && n.builtinId===0);
  return <div className="wb-cell-style-gallery" role="group" aria-label="快速单元格样式">
    <button type="button" disabled={disabled} aria-label="常规单元格样式"
      aria-pressed={normal ? c.state.format?.namedCellStyleId===normal.styleId : false}
      onClick={()=>c.run(()=>normal ? c.editor.applyNamedCellStyle(normal.styleId) : c.editor.applyStyleToSelection(0))}>
      {normal?.name ?? "常规"}
    </button>
    {quickStyles.map(([label,color,fill,emphasis])=>{
      const style = {
        color, "--office-cell-foreground-color":color, "--office-cell-foreground-tint":"0",
        "--office-cell-foreground-native-alpha":"initial",
        ...(fill ? { "background-color":fill, "--office-cell-fill-color":fill, "--office-cell-fill-kind":"solid",
          "--office-cell-fill-tint":"0", "--office-cell-fill-native-alpha":"initial" } : {}),
        "font-weight":emphasis==="bold"?"bold":"normal", "font-style":emphasis==="italic"?"italic":"normal",
        "text-decoration-line":emphasis==="underline"?"underline":"none",
      };
      return <button type="button" key={label} disabled={disabled} title={label}
        style={{color,backgroundColor:fill,fontWeight:style["font-weight"],fontStyle:style["font-style"],textDecoration:style["text-decoration-line"]}}
        onClick={()=>c.run(()=>c.editor.formatSelection(style))}>{label}</button>;
    })}
  </div>;
}
export function WorkbookHomeTab({
  controller: c,
}: WorkbookHomeTabProps): ReactElement {
  const format = c.state.format,
    font = (format?.eastAsia ?? format?.fontFamily ?? "")
      .split(",")[0]!
      .trim()
      .replace(/^['"]|['"]$/g, ""),
    config = c.config(),
    commands = useWorkbenchCommands(c),
    disabled = !commands.find((state) => state.id === "format-cells")?.enabled;
  const button = (
    id: string,
    label?: string,
    glyph?: ReactNode,
  ): ReactElement => (
    <RibbonTool
      key={id}
      commandId={id}
      target={c}
      {...(label ? { label } : {})}
      {...(glyph ? { glyph } : {})}
      onError={c.report}
    />
  );
  const menu = (
    label: string,
    ids: readonly string[],
    command?: string,
  ): ReactElement => (
    <MenuTool
      controller={c}
      label={label}
      items={() => c.items(ids)}
      icon={
        label === "边框"
          ? "table"
          : label === "方向"
            ? "textDirection"
            : label === "清除"
              ? "eraser"
              : undefined
      }
      {...(command ? { command } : {})}
    />
  );
  const probe = useRef<{ font: string; fonts: typeof config.fonts }>({
    font: "",
    fonts: undefined,
  });
  useEffect(() => {
    if (
      !font ||
      (probe.current.font === font && probe.current.fonts === config.fonts)
    )
      return;
    probe.current = { font, fonts: config.fonts };
    const previous = Array.from(c.missingFonts).sort().join("\n");
    for (const report of c.editor.surface.resolveCellFont(font))
      if (report.substituted) c.missingFonts.add(report.requestedFamily);
      else c.missingFonts.delete(report.requestedFamily);
    if (previous !== Array.from(c.missingFonts).sort().join("\n")) c.notify();
  }, [font, config.fonts, c]);
  const names = Array.from(
      new Set([
        font,
        ...(config.fonts ?? []).flatMap((face) => [
          face.family,
          ...face.aliases,
        ]),
        ...CJK_FONTS,
        "Arial",
        "Aptos",
        "Calibri",
        "Cambria",
        "Times New Roman",
        "Liberation Sans",
        "Liberation Serif",
      ]),
    ).filter(Boolean),
    themeFonts = [
      format?.properties["--office-minor-ascii"],
      format?.properties["--office-minor-east-asia"],
    ]
      .filter((value): value is string => !!value)
      .map((value) => value.replace(/^['"]|['"]$/g, ""));
  return (
    <>
      <RibbonGroup title="剪贴板" className="clipboard-group">
        <RibbonSplitButton commandId="paste" target={c} large onError={c.report}
          items={() => c.items(["paste", "paste-values", "paste-formats", "paste-special"])} />
        <RibbonStack>
          {button("cut")}
          {button("copy")}
          <RibbonTool
            commandId="deferred:format-painter"
            label="格式刷"
            icon="brush"
            disabled
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup
        title="字体"
        className="font-group"
        launcher={{
          id: "format-字体",
          label: "设置单元格格式 · 字体",
          target: c,
          onError: c.report,
        }}
      >
        <RibbonRow className="ribbon-font-selects">
          <OfficeComboBox
            label="字体"
            className="font-family-field"
            value={font}
            mixed={format?.mixed.includes("fontFamily") ?? false}
            options={names}
            disabled={disabled}
            fontPreview
            fonts={config.fonts ?? []}
            missingFonts={[...c.missingFonts, ...(config.missingFonts ?? [])]}
            themeFonts={themeFonts}
            queryLocalFonts
            commandId="font-family"
            commit={(value) => {
              if (!value.trim()) return "请输入字体名称。";
              return c.run(() =>
                c.apply({ "font-family": JSON.stringify(value.trim()) }),
              );
            }}
            onHover={(value) =>
              c.editor.previewFormat(
                value === null
                  ? undefined
                  : {
                      "font-family": JSON.stringify(value),
                      ...Object.fromEntries(
                        ["ascii", "h-ansi", "east-asia", "complex-script"].map(
                          (role) => [
                            "--office-font-" + role,
                            JSON.stringify(value),
                          ],
                        ),
                      ),
                    },
              )
            }
            more={{ label: "设置单元格格式…", run: () => c.openFormat("字体") }}
            onError={c.report}
          />
          <OfficeComboBox
            label="字号"
            className="font-size-field"
            value={
              format?.fontSize === undefined ? "" : String(format.fontSize)
            }
            mixed={format?.mixed.includes("fontSize") ?? false}
            options={officeSizePresets.workbook.map(String)}
            disabled={disabled}
            commandId="font-size"
            commit={(value) => {
              const size = parseOfficeFontSize("workbook", value);
              if (size === undefined)
                return "字号须为 1～409 磅，步长 0.5 磅。";
              return c.run(() => c.apply({ "font-size": size + "pt" }));
            }}
            onHover={(value) =>
              c.editor.previewFormat(
                value === null ? undefined : { "font-size": value + "pt" },
              )
            }
            more={{ label: "设置单元格格式…", run: () => c.openFormat("字体") }}
            onError={c.report}
          />
          {button("font-grow", undefined, "A⌃")}
          {button("font-shrink", undefined, "A⌄")}
        </RibbonRow>
        <RibbonRow>
          {button("bold", undefined, <b>B</b>)}
          {button("italic", undefined, <i>I</i>)}
          <RibbonSplitButton
            commandId="underline"
            target={c}
            glyph="U"
            items={() =>
              c.items([
                "underline-single",
                "underline-double",
                "underline-singleAccounting",
                "underline-doubleAccounting",
                "underline-none",
              ])
            }
            onError={c.report}
          />

          {menu("边框", [
            "border-bottom",
            "border-top",
            "border-left",
            "border-right",
            "border-none",
            "border-all",
            "border-outside",
            "border-thick",
            "border-diagonal",
            "format-边框",
          ])}
          <OfficeColorMenu
            label="填充颜色"
            commandId="fill-color"
            fill
            value={format?.fillColor ?? "transparent"}
            mixed={format?.mixed.includes("fillColor") ?? false}
            disabled={disabled}
            themeColors={format?.themeColors ?? defaultThemeColors}
            apply={(color) =>
              c.run(() =>
                c.apply(
                  color === "transparent"
                    ? {
                        "background-color": "transparent",
                        "--office-cell-fill-kind": "none",
                      }
                    : { "background-color": color },
                ),
              )
            }
            onHover={(color) =>
              c.editor.previewFormat(
                color === null
                  ? undefined
                  : {
                      "background-color": color,
                      "--office-cell-fill-kind":
                        color === "transparent" ? "none" : "solid",
                      "--office-cell-fill-color": color,
                      "--office-cell-fill-tint": "0",
                    },
              )
            }
            onError={c.report}
          />
          <OfficeColorMenu
            label="字体颜色"
            commandId="font-color"
            value={format?.color ?? "#000000"}
            mixed={format?.mixed.includes("color") ?? false}
            disabled={disabled}
            themeColors={format?.themeColors ?? defaultThemeColors}
            apply={(color) => c.run(() => c.apply({ color }))}
            onHover={(color) =>
              c.editor.previewFormat(
                color === null
                  ? undefined
                  : {
                      color,
                      "--office-cell-foreground-color": color,
                      "--office-cell-foreground-tint": "0",
                    },
              )
            }
            onError={c.report}
          />
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup
        title="对齐方式"
        className="workbook-alignment"
        launcher={{
          id: "format-对齐",
          label: "设置单元格格式 · 对齐",
          target: c,
          onError: c.report,
        }}
      >
        <RibbonStack>
          <RibbonRow>
            {["vertical-top", "vertical-center", "vertical-bottom"].map((id) =>
              button(id),
            )}
            {menu("方向", [
              "rotate-counterclockwise",
              "rotate-clockwise",
              "text-vertical",
              "rotate-up",
              "rotate-down",
              "text-horizontal",
              "format-对齐",
            ])}
          </RibbonRow>
          <RibbonRow>
            {[
              "align-left",
              "align-center",
              "align-right",
              "indent-less",
              "indent-more",
            ].map((id) => button(id))}
          </RibbonRow>
        </RibbonStack>
        <RibbonStack>
          {button("wrap-text")}
          <RibbonSplitButton
            commandId="merge-center"
            label="合并后居中"
            target={c}
            items={() => c.items(["merge", "merge-clear", "unmerge"])}
            onError={c.report}
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup
        title="数字"
        className="number-group"
        launcher={{
          id: "format-数字",
          label: "设置单元格格式 · 数字",
          target: c,
          onError: c.report,
        }}
      >
        <RibbonRow>
          <OfficeComboBox
            label="数字格式"
            value={
              format?.mixed.includes("numberFormatId")
                ? ""
                : officeNumberLabel(format ?? {})
            }
            mixed={format?.mixed.includes("numberFormatId") ?? false}
            options={officeNumberPresets.map(([label]) => label)}
            disabled={disabled}
            commandId="format-数字"
            commit={(value) => {
              const preset = officeNumberPresets.find(
                ([label]) => label === value,
              );
              return preset
                ? c.executeCommand(preset[1])
                : "请选择已列出的数字格式，或使用其他数字格式。";
            }}
            more={{ label: "其他数字格式…", run: () => c.openFormat("数字") }}
            onError={c.report}
          />
        </RibbonRow>
        <RibbonRow>
          {[
            "numberAccounting",
            "numberPercent",
            "number-comma",
            "decimal-increase",
            "decimal-decrease",
          ].map((id) => button(id))}
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup title="样式" className="workbook-styles-group">
        <RibbonTool
          commandId="conditional" target={c} onError={c.report}
          label="条件格式"
          icon="conditionalFormat"
          large
        />
        <RibbonTool
          commandId="tables" target={c} onError={c.report}
          label="套用表格格式"
          icon="tableFormat"
          large
        />
        <QuickStyles controller={c} disabled={disabled}/>
        <MenuTool
          controller={c}
          label="命名单元格样式"
          displayLabel="单元格样式"
          icon="cellStyles"
          large
          command="named-style-menu"
          items={() => {
            const model = c.session.getStyles().workbook.cellStyles;
            return [
              ...(model?.names ?? [])
                .filter((name) => !name.hidden)
                .map((name) => ({
                  label: "应用：" + name.name,
                  enabled: !disabled,
                  ...(format?.namedCellStyleId === name.styleId
                    ? { active: true }
                    : {}),
                  run: () =>
                    c.run(() => c.editor.applyNamedCellStyle(name.styleId)),
                })),
              { separator: true },
              ...c.items(["named-style-new"]),
              ...(model?.names ?? []).flatMap((name) => [
                {
                  label: "修改：" + name.name + "…",
                  run: () => c.openStyles(name.name),
                },
                {
                  label: "删除：" + name.name,
                  run: () =>
                    c.run(() => c.session.removeNamedCellStyleName(name.name)),
                },
              ]),
            ];
          }}
        >
          <select
            aria-label="工作簿样式"
            title="应用文档中已有的单元格格式；命名单元格样式请使用样式库。"
            data-command-id="apply-style"
            disabled={
              !commands.find((state) => state.id === "apply-style")?.enabled
            }
            value={c.chosenStyle ?? c.activeStyle}
            onChange={(event) => {
              c.chosenStyle = Number(event.currentTarget.value);
              c.notify();
            }}
          >
            {c.session.getStyles().workbook.styles.map((style, index) => (
              <option key={index} value={index}>
                {workbookStyleLabel(style, index, config.styleLabels)}
              </option>
            ))}
          </select>
          {button("apply-style")}
        </MenuTool>
      </RibbonGroup>
      <RibbonGroup title="单元格" className="workbook-cells">
        <RibbonStack>
          <MenuTool
            controller={c}
            label="插入"
            icon="insertCells"
            command="insert-row"
            items={() =>
              c.items([
                "insert-row-before",
                "insert-row-after",
                "insert-row-none",
                "insert-column-before",
                "insert-column-after",
                "insert-column-none",
              ])
            }
          />
          <MenuTool
            controller={c}
            label="删除"
            icon="deleteCells"
            command="delete-row"
            items={() => c.items(["delete-row", "delete-column"])}
          />
          <MenuTool
            controller={c}
            label="格式"
            icon="table"
            command="sheet-manager"
            items={() =>
              c.items([
                "row-height-dialog",
                "column-width-dialog",
                "hide-row",
                "unhide-row",
                "hide-column",
                "unhide-column",
                "sheet-manager",
                "format-cells",
              ])
            }
          >
            <div className="wb-menu-axis">
              <RibbonRow>
                <input
                  type="number"
                  className="wb-book-axis"
                  aria-label="行高"
                  min={0}
                  max={409 / 0.75}
                  value={c.rowHeight}
                  disabled={
                    !commands.find((state) => state.id === "row-height")
                      ?.enabled
                  }
                  onChange={(event) => {
                    c.rowHeight = event.currentTarget.value;
                    c.notify();
                  }}
                />
                <input
                  type="number"
                  className="wb-book-axis"
                  aria-label="列宽"
                  min={0}
                  max={1785}
                  value={c.columnWidth}
                  disabled={
                    !commands.find((state) => state.id === "column-width")
                      ?.enabled
                  }
                  onChange={(event) => {
                    c.columnWidth = event.currentTarget.value;
                    c.notify();
                  }}
                />
                {[
                  "row-height",
                  "column-width",
                  "row-height-dialog",
                  "column-width-dialog",
                ].map((id) => button(id))}
              </RibbonRow>
            </div>
          </MenuTool>
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup title="编辑" className="workbook-edit">
        <RibbonStack>
          {button("auto-sum", "自动求和", "Σ")}
          <MenuTool
            controller={c}
            label="填充"
            icon="download"
            command="fill-menu"
            items={() => [
              ...c.items([
                "fill-down",
                "fill-right",
                "fill-up",
                "fill-left",
                "fill-series",
              ]),
              { separator: true },
              ...(
                [
                  ["source", "复制源格式"],
                  ["preserve", "保留目标格式"],
                  ["formatsOnly", "仅填充格式"],
                ] as const
              ).map(([value, label]) => ({
                label,
                active: c.fillFormat === value,
                run: () => {
                  c.fillFormat = c.editor.defaultFillFormat = value;
                  c.notify();
                },
              })),
            ]}
          />
          {menu(
            "清除",
            ["clear-all", "clear-contents", "clear-formats", "clear-comments", "clear-special"],
            "clear-contents",
          )}
        </RibbonStack>
        <MenuTool
          controller={c}
          label="排序和筛选"
          icon="sortFilter"
          large
          command="filter"
          items={() =>
            c.items([
              "sort-ascending",
              "sort-descending",
              "sort-settings",
              "filter-settings",
              "reapply-filter",
              "filter",
              "clear-filter",
            ])
          }
        />
        <MenuTool
          controller={c}
          label="查找和选择"
          icon="search"
          large
          command="find"
          items={() => c.items(["find"])}
        />
      </RibbonGroup>
      <RibbonGroup title="加载项">
        <RibbonTool
          commandId="deferred:addins"
          label="加载项"
          icon="addins"
          large
          disabled
        />
      </RibbonGroup>
    </>
  );
}
