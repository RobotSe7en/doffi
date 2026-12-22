import { useRef, useState } from "react";
import type { ReactElement } from "react";
import {
  workbookBuiltinNumberFormat,
  resolveWorkbookDisplayLocale,
  DocumentError,
  SourceStyleResolver,
  DEFAULT_DOCUMENT_READ_LIMITS,
  workbookStyleGroup,
  workbookCssDeclarations,
} from "@doffi/core";
import type {
  WorkbookKernelSession,
  WorkbookCellStyles,
  WorkbookNamedCellStyleDefinition,
} from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import { OfficeDialog } from "../OfficeDialog.js";
import { createWorkbenchId } from "../contracts.js";
import { WorkbookFormatDialog } from "./WorkbookFormatDialog.js";
import { readWorkbookV3SelectionFormat } from "../../editors/workbook/format-state.js";
import type { WorkbookV3SelectionFormat } from "../../editors/workbook/format-state.js";
export interface WorkbookStyleDialogProps {
  readonly open: boolean;
  readonly onClose: () => void;
  readonly session: WorkbookKernelSession;
  readonly state?: WorkbookV3SelectionFormat;
  readonly existingName?: string;
  readonly fonts?: readonly WordWebFont[];
  readonly missingFonts?: readonly string[];
  readonly loadFonts?: (
    properties: Readonly<Record<string, string>>,
  ) => Promise<void>;
  readonly run: <T>(action: () => Promise<T>) => Promise<T>;
  readonly restoreFocus: () => void;
}
export function WorkbookStyleDialog(
  props: WorkbookStyleDialogProps,
): ReactElement | null {
  return props.open ? <StyleDraft {...props} /> : null;
}
function StyleDraft(props: WorkbookStyleDialogProps): ReactElement {
  const [model] = useState(() => {
    const session = props.session,
      shared = session.getStyles().workbook,
      revision = session.previewRevision,
      styles =
        shared.cellStyles ??
        (
          shared.nativeMetadata as unknown as {
            cellStyles?: WorkbookCellStyles;
          }
        )?.cellStyles,
      existing = styles?.names.find((name) => name.name === props.existingName),
      definition = styles?.definitions.find(
        (style) => style.styleId === existing?.styleId,
      ),
      styleId = definition?.styleId ?? createWorkbenchId(),
      cssClass = definition?.cssClass ?? createWorkbenchId(),
      resolver = new SourceStyleResolver(
        [session.getStyles().themeCss],
        DEFAULT_DOCUMENT_READ_LIMITS,
      ),
      css = definition
        ? resolver.classStyle(
            definition.cssClass,
            resolver.classStyle("xlsx-theme"),
          )
        : (props.state?.properties ?? {}),
      base = readWorkbookV3SelectionFormat(
        [
          {
            styleId: 0,
            value: props.state?.sampleValue ?? 1234.567,
            style: css,
          },
        ],
        {
          ...shared,
          styles: [
            {
              cssClass,
              numberFormatId:
                definition?.numberFormatId ??
                props.state?.numberFormatId ??
                "num-0",
            },
          ],
        },
      );
    let numberCode = base.numberFormatCode ?? "";
    if (!numberCode && base.numberFormatBuiltinId !== undefined) {
      try {
        numberCode = workbookBuiltinNumberFormat(
          base.numberFormatBuiltinId,
          resolveWorkbookDisplayLocale({
            documentLocale: shared.locale ?? "zh-CN",
          }),
        );
      } catch {
        /* preserve unknown native */
      }
    }
    return {
      shared,
      revision,
      existing,
      definition,
      styleId,
      cssClass,
      base,
      numberCode,
    };
  });
  const { shared, revision, existing, definition, styleId, cssClass, base } =
      model,
    [fields, setFields] = useState<Record<string, string>>({
      样式名称: existing?.name ?? "新样式",
      字体: base.fontFamily?.split(",")[0]?.replace(/^['"]|['"]$/g, "") ?? "",
      字号: base.fontSize === undefined ? "" : String(base.fontSize),
      字体颜色: base.color ?? "",
      填充颜色: base.fillColor ?? "",
      数字格式: model.numberCode,
    }),
    live = useRef(fields);
  live.current = fields;
  const [bold, setBold] = useState(base.bold ?? false),
    [hidden, setHidden] = useState(existing?.hidden ?? false),
    [flags, setFlags] = useState<WorkbookNamedCellStyleDefinition["apply"]>({
      font: definition?.apply.font ?? true,
      fill: definition?.apply.fill ?? true,
      border: definition?.apply.border ?? true,
      alignment: definition?.apply.alignment ?? true,
      numberFormat: definition?.apply.numberFormat ?? true,
      protection: definition?.apply.protection ?? true,
    }),
    initial = useRef<Record<string, string>>({ ...fields, 加粗: String(bold) }),
    draft = useRef<Record<string, string>>({}),
    draftNumber = useRef<string | undefined>(undefined),
    [inner, setInner] = useState<WorkbookV3SelectionFormat | null>(null);
  const seeded = useRef(false);
  if (!seeded.current) {
    seeded.current = true;
    if (!existing) {
      for (const [key, value] of Object.entries(base.properties)) {
        try {
          workbookStyleGroup(key);
          if (value && !["initial", "inherit", "unset"].includes(value))
            draft.current[key] = value;
        } catch {
          /* theme variables outside appearance */
        }
      }
      if (base.fontSize) draft.current["font-size"] = base.fontSize + "pt";
    }
  }
  const value = (label: string): string => live.current[label] ?? "",
    set = (label: string, next: string): void => {
      const result = { ...live.current, [label]: next };
      live.current = result;
      setFields(result);
    };
  function appearance(): Record<string, string> {
    const properties = { ...draft.current };
    if (value("字体") !== initial.current["字体"] && value("字体").trim()) {
      properties["font-family"] = JSON.stringify(value("字体").trim());
      for (const role of ["ascii", "h-ansi", "east-asia", "complex-script"])
        properties["--office-font-" + role] = properties["font-family"];
    }
    if (value("字号") !== initial.current["字号"] && value("字号"))
      properties["font-size"] = value("字号") + "pt";
    if (
      value("字体颜色") !== initial.current["字体颜色"] &&
      value("字体颜色")
    ) {
      properties.color = value("字体颜色");
      properties["--office-cell-foreground-color"] = value("字体颜色");
      properties["--office-cell-foreground-tint"] = "0";
      properties["--office-cell-foreground-native-alpha"] = "initial";
    }
    if (
      value("填充颜色") !== initial.current["填充颜色"] &&
      value("填充颜色")
    ) {
      properties["background-color"] = value("填充颜色");
      properties["--office-cell-fill-color"] = value("填充颜色");
      properties["--office-cell-fill-kind"] =
        value("填充颜色") === "transparent" ? "none" : "solid";
      properties["--office-cell-fill-tint"] = "0";
      properties["--office-cell-fill-native-alpha"] = "initial";
    }
    if (String(bold) !== initial.current["加粗"])
      properties["font-weight"] = bold ? "bold" : "normal";
    return properties;
  }
  const readDraft = (): WorkbookV3SelectionFormat => {
    const css = new SourceStyleResolver(
      [
        `.style-draft{${workbookCssDeclarations({ ...base.properties, ...draft.current })}}`,
      ],
      DEFAULT_DOCUMENT_READ_LIMITS,
    ).classStyle("style-draft");
    return readWorkbookV3SelectionFormat(
      [{ styleId: 0, value: base.sampleValue ?? 1234.567, style: css }],
      {
        ...shared,
        styles: [
          {
            cssClass,
            numberFormatId:
              definition?.numberFormatId ?? base.numberFormatId ?? "num-0",
          },
        ],
      },
    );
  };
  const openInner = (): void => {
    Object.assign(draft.current, appearance());
    if (value("数字格式") !== initial.current["数字格式"])
      draftNumber.current = value("数字格式");
    setInner({ ...readDraft(), numberFormatCode: value("数字格式") });
  };
  const syncOuter = (): void => {
    const state = readDraft(),
      next = {
        ...live.current,
        字体:
          state.fontFamily?.split(",")[0]?.replace(/^['"]|['"]$/g, "") ?? "",
        字号: state.fontSize === undefined ? "" : String(state.fontSize),
        字体颜色: state.color ?? "",
        填充颜色: state.fillColor ?? "",
        ...(draftNumber.current === undefined
          ? {}
          : { 数字格式: draftNumber.current }),
      };
    live.current = next;
    setFields(next);
    setBold(state.bold ?? false);
    initial.current = { ...next, 加粗: String(state.bold ?? false) };
  };
  return (
    <>
      <OfficeDialog
        open
        title={existing ? "修改命名单元格样式" : "新建命名单元格样式"}
        width="540px"
        onClose={props.onClose}
        restoreFocus={() => props.restoreFocus()}
        extraFooterButtons={[{ label: "格式…", run: openInner }]}
        onSubmit={async () => {
          if (!value("样式名称").trim())
            throw new DocumentError("InvalidOperation", "请输入样式名称。");
          if (revision !== props.session.previewRevision)
            throw new DocumentError(
              "RevisionConflict",
              "命名样式对话框的来源已变化，请重新打开。",
            );
          const properties = appearance(),
            next: WorkbookNamedCellStyleDefinition = {
              styleId,
              cssClass,
              numberFormatId:
                definition?.numberFormatId ?? base.numberFormatId ?? "num-0",
              apply: flags,
            };
          await props.run(async () => {
            await props.loadFonts?.(properties);
            const code =
              value("数字格式") !== initial.current["数字格式"]
                ? value("数字格式")
                : (draftNumber.current ??
                  (!existing ? value("数字格式") || "General" : undefined));
            await props.session.defineNamedCellStyle(next, properties, {
              name: {
                name: value("样式名称").trim(),
                styleId,
                hidden,
                customBuiltin: existing?.customBuiltin ?? false,
                ...(existing?.builtinId === undefined
                  ? {}
                  : { builtinId: existing.builtinId }),
                ...(existing?.level === undefined
                  ? {}
                  : { level: existing.level }),
              },
              ...(existing ? { previousName: existing.name } : {}),
              ...(code === undefined ? {} : { numberFormatCode: code }),
            });
          });
        }}
      >
        <div className="wb-dialog-grid">
          {["样式名称", "字体", "字号", "字体颜色", "填充颜色", "数字格式"].map(
            (label) => (
              <label key={label}>
                {label}
                <span
                  className={
                    label.includes("颜色") ? "wb-color-field" : undefined
                  }
                >
                  <input
                    type={label === "字号" ? "number" : "text"}
                    role={label === "字体" ? "textbox" : undefined}
                    aria-label={label}
                    maxLength={label === "样式名称" ? 255 : undefined}
                    min={label === "字号" ? 1 : undefined}
                    max={label === "字号" ? 409 : undefined}
                    step={label === "字号" ? 0.5 : undefined}
                    value={value(label)}
                    onChange={(event) => set(label, event.currentTarget.value)}
                  />
                  {label.includes("颜色") && (
                    <input
                      type="color"
                      aria-label={label + "取色器"}
                      value={
                        /^#[0-9a-f]{6}$/i.test(value(label))
                          ? value(label)
                          : "#000000"
                      }
                      onChange={(event) =>
                        set(label, event.currentTarget.value)
                      }
                    />
                  )}
                </span>
              </label>
            ),
          )}
          <label className="office-checkbox-label">
            <input
              type="checkbox"
              aria-label="加粗"
              checked={bold}
              onChange={(event) => setBold(event.currentTarget.checked)}
            />
            加粗
          </label>
          <label className="office-checkbox-label">
            <input
              type="checkbox"
              aria-label="隐藏样式"
              checked={hidden}
              onChange={(event) => setHidden(event.currentTarget.checked)}
            />
            隐藏样式
          </label>
          {(
            [
              ["font", "字体"],
              ["fill", "填充"],
              ["border", "边框"],
              ["alignment", "对齐"],
              ["numberFormat", "数字格式"],
              ["protection", "保护"],
            ] as const
          ).map(([key, label]) => (
            <label key={key} className="office-checkbox-label">
              <input
                type="checkbox"
                aria-label={"更新关联格式：" + label}
                checked={flags[key]}
                onChange={(event) => {
                  const checked = event.currentTarget.checked;
                  setFlags((previous) => ({ ...previous, [key]: checked }));
                }}
              />
              {"更新关联格式：" + label}
            </label>
          ))}
          <div
            className="wb-style-preview wide"
            aria-label="样式预览"
            style={{
              fontFamily: value("字体") ? JSON.stringify(value("字体")) : "",
              fontSize: (value("字号") || 12) + "pt",
              fontWeight: bold ? "bold" : "normal",
              color: value("字体颜色"),
              backgroundColor: value("填充颜色") || "transparent",
            }}
          >
            AaBbCc　字样
          </div>
        </div>
      </OfficeDialog>
      {inner && (
        <WorkbookFormatDialog
          open
          state={inner}
          shared={shared}
          fonts={props.fonts ?? []}
          missingFonts={props.missingFonts ?? []}
          onClose={() => setInner(null)}
          selectionKey={() => revision}
          restoreFocus={() => {}}
          apply={async (properties, code) => {
            Object.assign(draft.current, properties);
            if (properties.color !== undefined) {
              draft.current["--office-cell-foreground-color"] =
                properties.color;
              draft.current["--office-cell-foreground-tint"] = "0";
              draft.current["--office-cell-foreground-native-alpha"] =
                "initial";
            }
            if (properties["background-color"] !== undefined) {
              draft.current["--office-cell-fill-color"] =
                properties["background-color"];
              draft.current["--office-cell-fill-kind"] =
                properties["background-color"] === "transparent"
                  ? "none"
                  : "solid";
            }
            if (properties["--office-cell-fill-kind"] === "none") {
              draft.current["background-color"] = "transparent";
              draft.current["--office-cell-fill-color"] = "initial";
            } else if (
              properties["--office-cell-fill-kind"] === "solid" &&
              properties["--office-cell-fill-color"]
            ) {
              draft.current["background-color"] =
                properties["--office-cell-fill-color"];
            } else if (properties["--office-cell-fill-kind"] !== undefined)
              delete draft.current["background-color"];
            if (code !== undefined) draftNumber.current = code;
            syncOuter();
          }}
        />
      )}
    </>
  );
}
