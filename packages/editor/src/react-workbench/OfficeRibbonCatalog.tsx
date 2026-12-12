import { Fragment } from "react";
import type { ReactElement, ReactNode } from "react";
import type { WorkbenchCommandTarget, WorkbenchKind } from "./contracts.js";
import {
  RibbonGroup,
  RibbonStack,
  RibbonTool,
  useWorkbenchCommands,
} from "./RibbonPrimitives.js";
import { OfficeIcon } from "./icons.js";
import type { OfficeIconName } from "./icons.js";
import { wordParityCommandIds } from "./word/WordParity.js";
import { ribbonCatalog } from "./ribbon-catalog.js";
import type {
  RibbonCatalogItem,
  RibbonCatalogSection,
} from "./ribbon-catalog.js";

// Only equivalent, currently implemented actions may cross this UI boundary.
const commandIds: Readonly<
  Record<WorkbenchKind, Readonly<Record<string, string>>>
> = {
  document: {
    ...wordParityCommandIds,
    "w:pageBreak": "page-break",
    "w:insertImage": "image",
    "w:insertLink": "link",
    newComment: "comment",
    comments: "comments",
    "w:fontSettings": "font-dialog",
    fields: "directory-update",
    "w:outline": "outline",
    "w:find": "find",
    "w:replace": "replace",
  },
  workbook: {
    zoom: "zoom", zoom100: "zoom100",
    sortAscending: "sort-ascending",
    sortDescending: "sort-descending",
    worksheets: "sheet-manager",
    formatCells: "format-cells",
    find: "find",
    freezePanes: "freeze",
    unfreezePanes: "unfreeze",
  },
  presentation: {
    newSlide: "add-slide",
    insertTable: "insert-table-dialog",
    insertImage: "insert-image",
    insertTextBox: "insert-text",
    slideShowFromStart: "present-start",
    slideShowFromCurrent: "present-current",
    fitSlide: "fit",
    comments: "comments",
    newComment: "comment",
    fontSettings: "font-dialog",
    editNotes: "notes",
  },
};
export interface OfficeRibbonCatalogProps {
  readonly kind: WorkbenchKind;
  readonly tab: string;
  readonly target?: WorkbenchCommandTarget | null;
  readonly onError?: (error: unknown) => void;
  readonly excludeGroups?: readonly string[];
  readonly sections?: readonly RibbonCatalogSection[];
  readonly renderCommand?: (
    id: string,
    label: string,
    icon: OfficeIconName,
    large: boolean,
  ) => ReactNode;
}
export function OfficeRibbonCatalog(
  props: OfficeRibbonCatalogProps,
): ReactElement {
  const commands = useWorkbenchCommands(props.target);
  const item = (
    entry: RibbonCatalogItem,
    large: boolean,
    index: number,
  ): ReactNode => {
    const [label, icon, legacy] = entry,
      custom = legacy
        ? props.renderCommand?.(legacy, label, icon, large)
        : undefined;
    if (custom !== undefined)
      return (
        <span key={index} className="wb-catalog-control">
          {custom}
        </span>
      );
    const id =
        legacy === "worksheets" && !["导航", "工作表管理"].includes(label)
          ? undefined
          : legacy
            ? commandIds[props.kind][legacy]
            : undefined,
      command = id ? commands.find((c) => c.id === id) : undefined;
    return (
      <RibbonTool
        key={index}
        commandId={id ?? "deferred:" + (legacy ?? label)}
        label={label}
        icon={
          id === "comment"
            ? "newComment"
            : id === "comments"
              ? "comments"
              : icon
        }
        large={large}
        {...(legacy?.endsWith("Menu")
          ? {
              className: large
                ? "wb-catalog-menu-large"
                : "wb-catalog-menu-small",
            }
          : {})}
        command={
          command ?? {
            id: "deferred:" + (legacy ?? label),
            label,
            enabled: false,
            reason: "暂不可用",
          }
        }
        {...(command && props.target ? { target: props.target } : {})}
        {...(props.onError ? { onError: props.onError } : {})}
      />
    );
  };
  if (props.tab === "绘图")
    return (
      <>
        <RibbonGroup title="工具">
          <RibbonTool
            commandId="deferred:draw"
            label="绘图"
            icon="pen"
            large
            disabled
          />
          <RibbonTool
            commandId="deferred:erase"
            label="橡皮擦"
            icon="eraser"
            large
            disabled
          />
          {props.kind !== "document" && (
            <RibbonTool
              commandId="deferred:lasso"
              label="套索选择"
              icon="cursor"
              large
              disabled
            />
          )}
        </RibbonGroup>
        <RibbonGroup title="笔">
          <div className="wb-native-pen-gallery">
            {["#161616", "#d21b23", "#888888", "#ffff00", "#e9cf73"].map(
              (color, index) => (
                <button
                  key={color}
                  type="button"
                  disabled
                  aria-label={
                    ["黑色笔", "红色笔", "铅笔", "黄色荧光笔", "荧光笔"][index]
                  }
                  style={{ color }}
                >
                  <OfficeIcon name="pen" size={37} />
                </button>
              ),
            )}
          </div>
          <RibbonTool
            commandId="deferred:add-pen"
            label="添加"
            icon="plus"
            disabled
          />
        </RibbonGroup>
        {props.kind === "presentation" && (
          <RibbonGroup title="转换">
            {item(["墨迹转换为文本", "textBox"], true, 0)}
            {item(["将墨迹转换为形状", "shapes"], true, 1)}
            {item(["将墨迹转换为数学公式", "numbering"], true, 2)}
          </RibbonGroup>
        )}
        <RibbonGroup title="触控板">
          {item(["使用触控板绘图", "pen"], true, 0)}
        </RibbonGroup>
      </>
    );
  const sections = props.sections ?? ribbonCatalog[props.kind][props.tab] ?? [];
  return (
    <>
      {sections
        .filter(([title]) => !props.excludeGroups?.includes(title))
        .map(([title, ...columns]) => (
          <RibbonGroup
            key={title}
            title={title}
            {...(props.kind === "document" &&
            props.tab === "布局" &&
            ["页面设置", "缩进和间距"].includes(title)
              ? {
                  launcher: {
                    id: title === "页面设置" ? "page-settings" : "paragraph-dialog",
                    label:
                      title === "页面设置" ? "页面设置对话框" : "段落对话框",
                    ...(props.target ? {target:props.target} : {}),
                    disabled: !commands.find(command => command.id === (title === "页面设置" ? "page-settings" : "paragraph-dialog"))?.enabled,
                  },
                }
              : {})}
          >
            {columns.map((column, index) => {
              if ("stack" in column)
                return (
                  <RibbonStack key={index}>
                    {column.stack.map((entry, i) => item(entry, false, i))}
                  </RibbonStack>
                );
              if ("gallery" in column)
                return (
                  <div
                    key={index}
                    className={
                      "wb-native-command-gallery " +
                      (column.category ?? "theme")
                    }
                  >
                    {column.gallery.map((label, i) => (
                      <button
                        key={label}
                        type="button"
                        aria-label={label}
                        title={commands.find(command => command.id === "word-style-set:" + label)?.enabled ? label : label + "（暂不可用）"}
                        disabled={!commands.find(command => command.id === "word-style-set:" + label)?.enabled}
                        onClick={() => { if (props.target) void props.target.executeCommand("word-style-set:" + label).catch(error => props.onError?.(error)); }}
                      >
                        <span
                          style={{
                            borderTopColor:
                              props.kind === "document" && props.tab === "设计"
                                ? [
                                    "#4472c4",
                                    "#b7472a",
                                    "#595959",
                                    "#1f7a8c",
                                    "#2b579a",
                                    "#6b4f3a",
                                    "#107c41",
                                    "#444444",
                                    "#44546a",
                                    "#000000",
                                  ][i]
                                : ["#4472c4", "#b7472a", "#107c41", "#767171"][
                                    i % 4
                                  ],
                          }}
                        >
                          {column.category === "transition" ? (
                            <OfficeIcon name="slides" size={26} />
                          ) : (
                            <>
                              <b
                                style={
                                  props.kind === "document" &&
                                  props.tab === "设计"
                                    ? {
                                        color: [
                                          "#2f5496",
                                          "#9c2b1e",
                                          "#262626",
                                          "#1f7a8c",
                                          "#1f3864",
                                          "#4a3728",
                                          "#107c41",
                                          "#111111",
                                          "#44546a",
                                          "#000000",
                                        ][i],
                                        fontStyle:
                                          i === 5 ? "italic" : "normal",
                                      }
                                    : undefined
                                }
                              >
                                Aa
                              </b>
                              <i />
                            </>
                          )}
                        </span>
                        <small>{label}</small>
                      </button>
                    ))}
                  </div>
                );
              if ("wordIndentSpacing" in column)
                return <Fragment key={index}>{props.renderCommand?.("wordIndentSpacing", "缩进和间距", "lineSpacing", false) ?? (
                  <div key={index} className="wb-ribbon-spacing">
                    {[
                      ["左缩进", "右缩进"],
                      ["段前", "段后"],
                    ].map((labels, i) => (
                      <RibbonStack key={i}>
                        {labels.map((label) => (
                          <label key={label}>
                            {label}
                            <input
                              type="number"
                              aria-label={label}
                              value={0}
                              disabled
                              readOnly
                            />
                            <span>磅</span>
                          </label>
                        ))}
                      </RibbonStack>
                    ))}
                  </div>
                )}</Fragment>;
              return item(column, true, index);
            })}
          </RibbonGroup>
        ))}
    </>
  );
}
