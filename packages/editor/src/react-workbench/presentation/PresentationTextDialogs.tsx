import { quotePresentationFont } from "../../editors/presentation/state.js";
import { useEffect, useRef, useState } from "react";
import type { ReactElement, ReactNode } from "react";
import { DocumentError } from "@doffi/core";
import type {
  PresentationParagraphProperties,
  PresentationTextFormat,
  PresentationTextBoxProperties,
} from "@doffi/core";
import type { PresentationV3TextFormatState } from "../../editors/presentation/index.js";
import {
  CJK_FONTS,
  officeSizePresets,
  parseOfficeFontSize,
} from "../font-presets.js";
import { OfficeDialog } from "../OfficeDialog.js";
import { OfficeFieldList } from "../OfficeFieldList.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
export interface PresentationTextDialogRequest {
  readonly kind: "font" | "paragraph";
  readonly tab?: "字体" | "字符间距";
  readonly id: number;
}
export interface PresentationTextDialogsProps {
  readonly runtime: PresentationRuntime;
  readonly request: PresentationTextDialogRequest | null;
  readonly onClose: () => void;
}
const noFormat: PresentationV3TextFormatState = {
  bold: false,
  italic: false,
  underline: false,
};
export function presentationThemeFonts(
  runtime: PresentationRuntime,
): readonly string[] {
  const scene = runtime.editor.stage.scene,
    css = scene?.resolver.get(scene.source);
  return css
    ? [
        ...new Set(
          ["major", "minor"]
            .flatMap((kind) =>
              ["ascii", "east-asia"].map((role) =>
                (css["--office-" + kind + "-" + role] ?? "")
                  .trim()
                  .replace(/^"|"$/g, ""),
              ),
            )
            .filter(Boolean),
        ),
      ]
    : [];
}
export function presentationFontNames(
  runtime: PresentationRuntime,
): readonly string[] {
  const state =
    runtime.state?.textEditing ??
    runtime.state?.selectionTextFormat ??
    noFormat;
  return [
    ...new Set(
      [
        ...presentationThemeFonts(runtime),
        ...(runtime.props.fonts ?? []).flatMap((font) => [
          font.family,
          ...font.aliases,
        ]),
        ...CJK_FONTS,
        "Arial",
        "Calibri",
        "Cambria",
        "Times New Roman",
        "Liberation Sans",
        "Liberation Serif",
        state.ascii ?? "",
        state.eastAsia ?? "",
      ].filter(Boolean),
    ),
  ];
}
export function PresentationTextDialogs(
  props: PresentationTextDialogsProps,
): ReactElement | null {
  if (!props.request) return null;
  return props.request.kind === "font" ? (
    <FontDialog
      key={props.request.id}
      runtime={props.runtime}
      request={props.request}
      onClose={props.onClose}
    />
  ) : (
    <ParagraphDialog
      key={props.request.id}
      runtime={props.runtime}
      onClose={props.onClose}
    />
  );
}
interface FontDialogProps {
  readonly runtime: PresentationRuntime;
  readonly request: PresentationTextDialogRequest;
  readonly onClose: () => void;
}
interface DraftInputProps {
  readonly label: string;
  readonly value: string;
  readonly type?: string;
  readonly mixed?: boolean;
  readonly min?: number;
  readonly max?: number;
  readonly step?: string;
  readonly onInput: (field: HTMLInputElement) => void;
}
function DraftInput(props: DraftInputProps): ReactElement {
  return (
    <label>
      {props.label}
      <input
        aria-label={props.label}
        type={props.type ?? "text"}
        defaultValue={props.value}
        placeholder={props.mixed ? "混合" : undefined}
        aria-valuetext={props.mixed ? "混合" : undefined}
        data-mixed={props.mixed ? "true" : undefined}
        min={props.min}
        max={props.max}
        step={props.step}
        onInput={(event) => {
          delete event.currentTarget.dataset.mixed;
          event.currentTarget.removeAttribute("aria-valuetext");
          props.onInput(event.currentTarget);
        }}
      />
    </label>
  );
}
interface DraftSelectProps {
  readonly label: string;
  readonly value: string;
  readonly options: readonly (readonly [string, string])[];
  readonly onChange: (value: string) => void;
}
function DraftSelect(props: DraftSelectProps): ReactElement {
  return (
    <label>
      {props.label}
      <select
        aria-label={props.label}
        defaultValue={props.value}
        onChange={(event) => {
          if (event.currentTarget.value !== "")
            props.onChange(event.currentTarget.value);
        }}
      >
        {!props.value && <option value="">混合</option>}
        {props.options.map(([value, label]) => (
          <option key={value} value={value}>
            {label}
          </option>
        ))}
      </select>
    </label>
  );
}
function FontDialog({
  runtime,
  request,
  onClose,
}: FontDialogProps): ReactElement {
  const [state] = useState<PresentationV3TextFormatState>(
      () =>
        runtime.state?.textEditing ??
        runtime.state?.selectionTextFormat ??
        noFormat,
    ),
    [selection] = useState(() => runtime.key()),
    draft = useRef<Record<string, unknown>>({}),
    previewRef = useRef<HTMLDivElement | null>(null),
    spacingRef = useRef<HTMLDivElement | null>(null),
    boxes = useRef(new Map<string, HTMLInputElement>()),
    sizeField = useRef<HTMLInputElement | null>(null),
    dirtyFields = useRef(new Set<string>()),
    [sizeText, setSizeText] = useState(
      state.mixed?.fontSize ? "" : String(state.fontSize ?? 18),
    ),
    [latin, setLatin] = useState(
      state.mixed?.ascii ? "" : state.ascii || state.fontFamily || "",
    ),
    [cjk, setCjk] = useState(
      state.mixed?.eastAsia ? "" : state.eastAsia || state.fontFamily || "",
    );
  const preview = (): void => {
    const next = { ...state, ...draft.current };
    for (const node of [previewRef.current, spacingRef.current])
      if (node) {
        node.style.fontFamily = String(
          next.ascii || next.eastAsia || next.fontFamily || "sans-serif",
        );
        node.style.fontSize = Math.min(Number(next.fontSize ?? 18), 40) + "pt";
        node.style.fontWeight = next.bold ? "bold" : "normal";
        node.style.fontStyle = next.italic ? "italic" : "normal";
        node.style.color = String(next.color || "#000000");
        node.style.textDecorationLine =
          [
            next.underlineStyle !== "none" &&
            (next.underline || draft.current.underlineStyle)
              ? "underline"
              : "",
            next.strike ? "line-through" : "",
          ]
            .filter(Boolean)
            .join(" ") || "none";
        node.style.textDecorationStyle =
          next.underlineStyle === "none"
            ? "solid"
            : (next.underlineStyle ?? "solid");
        node.style.verticalAlign = next.verticalAlign ?? "baseline";
        node.style.fontVariant = next.fontVariant ?? "normal";
        node.style.textTransform = next.textTransform ?? "none";
        node.style.letterSpacing = Number(next.letterSpacing ?? 0) + "pt";
      }
    runtime.editor.previewTextFormat(
      Object.keys(draft.current).length
        ? (draft.current as PresentationTextFormat)
        : null,
    );
  };
  useEffect(() => {
    preview();
    return () => runtime.editor.previewTextFormat(null);
  }, []);
  const effect = (
    label: string,
    key: string,
    yes: unknown,
    no: unknown,
    checked: boolean,
    mixed: boolean,
  ): ReactElement => (
    <label key={label} className="office-checkbox-label">
      <input
        ref={(node) => {
          if (node) {
            if (boxes.current.get(label) !== node) node.indeterminate = mixed;
            boxes.current.set(label, node);
          }
        }}
        type="checkbox"
        aria-label={label}
        defaultChecked={mixed ? false : checked}
        onChange={(event) => {
          const box = event.currentTarget;
          box.indeterminate = false;
          draft.current[key] = box.checked ? yes : no;
          if (box.checked && (label === "上标" || label === "下标")) {
            const other = boxes.current.get(label === "上标" ? "下标" : "上标");
            if (other) {
              other.checked = false;
              other.indeterminate = false;
            }
          }
          if (
            box.checked &&
            (label === "小型大写字母" || label === "全部大写字母")
          ) {
            const other = boxes.current.get(
              label === "小型大写字母" ? "全部大写字母" : "小型大写字母",
            );
            if (other) {
              other.checked = false;
              other.indeterminate = false;
            }
            draft.current[
              label === "小型大写字母" ? "textTransform" : "fontVariant"
            ] = label === "小型大写字母" ? "none" : "normal";
          }
          preview();
        }}
      />
      {label}
    </label>
  );
  const rgb = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(
      state.color ?? "",
    ),
    color = rgb
      ? "#" +
        rgb
          .slice(1)
          .map((channel) => Number(channel).toString(16).padStart(2, "0"))
          .join("")
      : state.color;
  const fontField = (
    label: string,
    value: string,
    change: (value: string) => void,
    mixed: boolean | undefined,
  ): ReactElement => (
    <div data-mixed={mixed ? "true" : undefined}>
      <OfficeFieldList
        label={label}
        value={value}
        values={presentationFontNames(runtime)}
        fontPreview
        mixed={!!mixed && !dirtyFields.current.has(label)}
        placeholder={mixed && !dirtyFields.current.has(label) ? "混合" : ""}
        onChange={(value) => {
          dirtyFields.current.add(label);
          change(value);
        }}
      />
    </div>
  );
  // Keep draft field events synchronous; React owns structure and lifecycle.
  const font = (
    <>
      <div className="dialog-grid">
        {fontField(
          "西文字体",
          latin,
          (value) => {
            setLatin(value);
            if (!value.trim()) {
              delete draft.current.ascii;
              delete draft.current.hAnsi;
            } else {
              draft.current.ascii = quotePresentationFont(value);
              draft.current.hAnsi = quotePresentationFont(value);
            }
            preview();
          },
          state.mixed?.ascii || state.mixed?.fontFamily,
        )}
        {fontField(
          "中文字体",
          cjk,
          (value) => {
            setCjk(value);
            if (!value.trim()) delete draft.current.eastAsia;
            else draft.current.eastAsia = quotePresentationFont(value);
            preview();
          },
          state.mixed?.eastAsia || state.mixed?.fontFamily,
        )}
        <DraftSelect
          label="字形"
          options={[
            ["normal", "常规"],
            ["bold", "加粗"],
            ["italic", "斜体"],
            ["boldItalic", "加粗斜体"],
          ]}
          value={
            state.mixed?.bold || state.mixed?.italic
              ? ""
              : state.bold
                ? state.italic
                  ? "boldItalic"
                  : "bold"
                : state.italic
                  ? "italic"
                  : "normal"
          }
          onChange={(value) => {
            draft.current.bold = value === "bold" || value === "boldItalic";
            draft.current.italic = value === "italic" || value === "boldItalic";
            preview();
          }}
        />
        <label>
          字号（磅）
          <OfficeFieldList
            label="字号（磅）"
            inputRef={sizeField}
            value={sizeText}
            values={officeSizePresets.presentation.map(String)}
            inputType="number"
            min={1}
            max={4000}
            step=".1"
            mixed={!!state.mixed?.fontSize && !dirtyFields.current.has("size")}
            placeholder={
              state.mixed?.fontSize && !dirtyFields.current.has("size")
                ? "混合"
                : ""
            }
            onChange={(raw) => {
              dirtyFields.current.add("size");
              setSizeText(raw);
              const field = sizeField.current!;
              if (!raw.trim()) {
                delete draft.current.fontSize;
                field.setCustomValidity("");
              } else {
                const size = parseOfficeFontSize("presentation", raw, "dialog");
                field.setCustomValidity(
                  size === undefined ? "字号须为 1～4000 磅，步长 0.1。" : "",
                );
                if (size !== undefined) draft.current.fontSize = size;
              }
              if (field.checkValidity()) preview();
            }}
          />
        </label>
        <DraftInput
          label="字体颜色"
          type="color"
          value={/^#[0-9a-f]{6}$/i.test(color ?? "") ? color! : "#000000"}
          mixed={!!state.mixed?.color}
          onInput={(field) => {
            draft.current.color = field.value;
            preview();
          }}
        />
        <DraftSelect
          label="下划线样式"
          options={[
            ["none", "(无)"],
            ["solid", "单线"],
            ["double", "双线"],
            ["dotted", "点线"],
            ["dashed", "虚线"],
          ]}
          value={
            state.mixed?.underlineStyle
              ? ""
              : (state.underlineStyle ?? (state.underline ? "solid" : "none"))
          }
          onChange={(value) => {
            draft.current.underlineStyle = value;
            draft.current.underline = value !== "none";
            preview();
          }}
        />
      </div>
      <fieldset>
        <legend>效果</legend>
        {effect(
          "删除线",
          "strike",
          true,
          false,
          state.strike ?? false,
          state.mixed?.strike ?? false,
        )}
        {effect(
          "小型大写字母",
          "fontVariant",
          "small-caps",
          "normal",
          state.fontVariant === "small-caps",
          state.mixed?.fontVariant ?? false,
        )}
        {effect(
          "全部大写字母",
          "textTransform",
          "uppercase",
          "none",
          state.textTransform === "uppercase",
          state.mixed?.textTransform ?? false,
        )}
        {effect(
          "上标",
          "verticalAlign",
          "super",
          "baseline",
          state.verticalAlign === "super",
          state.mixed?.verticalAlign ?? false,
        )}
        {effect(
          "下标",
          "verticalAlign",
          "sub",
          "baseline",
          state.verticalAlign === "sub",
          state.mixed?.verticalAlign ?? false,
        )}
      </fieldset>
      {[
        ...(runtime.props.missingFonts ?? []),
        ...runtime.editor.stage.fonts
          .filter(
            (font) => font.substituted || font.missingCharacters.length > 0,
          )
          .map((font) => font.requestedFamily),
      ].some((name) => name === latin || name === cjk) && (
        <p>所选字体缺失，预览使用替代字体，源字体名保持不变。</p>
      )}
      <div ref={previewRef} className="dialog-preview">
        字体预览 AaBb 中文 123
      </div>
    </>
  );
  const spacing = (
    <>
      <DraftInput
        label="间距（磅）"
        type="number"
        value={
          state.mixed?.letterSpacing ? "" : String(state.letterSpacing ?? 0)
        }
        mixed={!!state.mixed?.letterSpacing}
        min={-1000}
        max={1000}
        step=".1"
        onInput={(field) => {
          if (!field.value.trim()) delete draft.current.letterSpacing;
          else if (field.checkValidity())
            draft.current.letterSpacing = Number(field.value);
          if (field.checkValidity()) preview();
        }}
      />
      <div
        ref={spacingRef}
        className="dialog-preview"
        aria-label="字符间距预览"
      >
        字符间距预览 AaBb 中文 123
      </div>
    </>
  );
  return (
    <OfficeDialog
      open
      title="字体"
      width="574px"
      activeTab={request.tab === "字符间距" ? 1 : 0}
      tabs={[
        { label: "字体", content: font },
        { label: "字符间距", content: spacing },
      ]}
      onClose={onClose}
      onCleanup={() => runtime.editor.previewTextFormat(null)}
      selectionKey={() => runtime.key()}
      restoreFocus={(_submitted, changed) => {
        if (!changed && !runtime.disposed) runtime.editor.focusTextSelection();
      }}
      onSubmit={async () => {
        runtime.editor.previewTextFormat(null);
        if (selection !== runtime.key())
          throw new DocumentError(
            "RevisionConflict",
            "属性窗口打开后选区已改变，请重新打开。",
          );
        await runtime.run(() => {
          if (selection !== runtime.key())
            throw new DocumentError(
              "RevisionConflict",
              "属性命令等待期间选区已改变，请重新打开。",
            );
          return Object.keys(draft.current).length
            ? runtime.editor.formatSelection(
                draft.current as PresentationTextFormat,
              )
            : Promise.resolve();
        });
      }}
    />
  );
}
interface ParagraphDialogProps {
  readonly runtime: PresentationRuntime;
  readonly onClose: () => void;
}
function ParagraphDialog({
  runtime,
  onClose,
}: ParagraphDialogProps): ReactElement {
  const [state] = useState(
      () =>
        runtime.state?.textEditing ??
        runtime.state?.selectionTextFormat ??
        noFormat,
    ),
    [selection] = useState(() => runtime.key()),
    paragraph = useRef<Record<string, unknown>>({}),
    textBox = useRef<Record<string, unknown>>({}),
    listKind = useRef<"none" | "bullet" | "number" | undefined>(undefined);
  const number = (
    label: string,
    value: number | undefined,
    min: number,
    max: number,
    key: string,
  ): ReactNode => (
    <DraftInput
      key={key}
      label={label}
      value={value === undefined ? "" : String(value)}
      type="number"
      min={min}
      max={max}
      step="any"
      onInput={(field) => {
        if (!field.value.trim()) delete paragraph.current[key];
        else paragraph.current[key] = Number(field.value);
      }}
    />
  );
  const p = (
    <div className="dialog-grid">
      <DraftSelect
        label="水平对齐"
        options={[
          ["left", "左对齐"],
          ["center", "居中"],
          ["right", "右对齐"],
          ["justify", "两端对齐"],
        ]}
        value={state.mixed?.textAlign ? "" : (state.textAlign ?? "left")}
        onChange={(value) => {
          paragraph.current.textAlign = value;
        }}
      />
      <DraftSelect
        label="列表类型"
        options={[
          ["none", "无列表"],
          ["bullet", "项目符号"],
          ["number", "编号列表"],
        ]}
        value={state.mixed?.listKind ? "" : (state.listKind ?? "none")}
        onChange={(value) => {
          listKind.current = value as "none" | "bullet" | "number";
        }}
      />
      {number(
        "行距倍数",
        state.mixed?.lineHeight ? undefined : (state.lineHeight ?? 1),
        0.1,
        20,
        "lineHeight",
      )}
      {number(
        "段前间距（磅）",
        state.mixed?.spaceBefore ? undefined : (state.spaceBefore ?? 0),
        0,
        10000,
        "marginTop",
      )}
      {number(
        "段后间距（磅）",
        state.mixed?.spaceAfter ? undefined : (state.spaceAfter ?? 0),
        0,
        10000,
        "marginBottom",
      )}
    </div>
  );
  const layout = (
    <div className="dialog-grid">
      <DraftSelect
        label="文本自适应"
        options={[
          ["inherit", "继承布局"],
          ["none", "固定文本框"],
          ["normal", "溢出时缩小文字"],
          ["shape", "随文字扩展文本框"],
        ]}
        value={state.mixed?.autoFit ? "" : (state.autoFit ?? "inherit")}
        onChange={(value) => {
          textBox.current.autoFit = value === "inherit" ? null : value;
        }}
      />
      <DraftSelect
        label="文本换行"
        options={[
          ["inherit", "继承换行"],
          ["true", "自动换行"],
          ["false", "不换行"],
        ]}
        value={
          state.mixed?.wrap
            ? ""
            : state.wrap === null || state.wrap === undefined
              ? "inherit"
              : String(state.wrap)
        }
        onChange={(value) => {
          textBox.current.wrap = value === "inherit" ? null : value === "true";
        }}
      />
      <DraftSelect
        label="垂直对齐"
        options={[
          ["inherit", "继承布局"],
          ["t", "顶端"],
          ["ctr", "居中"],
          ["b", "底端"],
        ]}
        value={state.mixed?.textAnchor ? "" : (state.textAnchor ?? "inherit")}
        onChange={(value) => {
          textBox.current.anchor = value === "inherit" ? null : value;
        }}
      />
    </div>
  );
  return (
    <OfficeDialog
      open
      title="段落和文本布局"
      tabs={[
        { label: "段落", content: p },
        {
          label: "文本布局",
          content: layout,
          disabled: !runtime.state?.selectedObjects.some(
            (object) => object.type === "text" || object.type === "geometry",
          ),
        },
      ]}
      onClose={onClose}
      selectionKey={() => runtime.key()}
      restoreFocus={(_submitted, changed) => {
        if (!changed && !runtime.disposed) runtime.editor.focusTextSelection();
      }}
      onSubmit={async () => {
        if (selection !== runtime.key())
          throw new DocumentError(
            "RevisionConflict",
            "属性窗口打开后选区已改变，请重新打开。",
          );
        await runtime.run(() => {
          if (selection !== runtime.key())
            throw new DocumentError(
              "RevisionConflict",
              "属性命令等待期间选区已改变，请重新打开。",
            );
          return runtime.editor.setParagraphAndTextLayout({
            ...(Object.keys(paragraph.current).length
              ? {
                  paragraph:
                    paragraph.current as PresentationParagraphProperties,
                }
              : {}),
            ...(listKind.current
              ? { listKind: listKind.current, listLevel: state.listLevel ?? 0 }
              : {}),
            ...(Object.keys(textBox.current).length
              ? { textBox: textBox.current as PresentationTextBoxProperties }
              : {}),
          });
        });
      }}
    />
  );
}
