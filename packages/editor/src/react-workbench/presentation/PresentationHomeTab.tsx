import { DocumentError, type PresentationObject } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import { quotePresentationFont } from "../../editors/presentation/state.js";
import { OfficeRibbonMenu } from "../OfficeRibbonMenu.js";
import { useRef, useState } from "react";
import type { ReactElement } from "react";
import type { WorkbenchContextMenuItem } from "../contracts.js";
import {
  RibbonGroup,
  RibbonRow,
  RibbonStack,
  RibbonTool,
  RibbonSplitButton,
} from "../RibbonPrimitives.js";
import { OfficeMenu } from "../OfficeMenu.js";
import { OfficeComboBox } from "../OfficeComboBox.js";
import { OfficeColorMenu } from "../OfficeColorMenu.js";
import { officeSizePresets, parseOfficeFontSize } from "../font-presets.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
import {
  presentationFontNames,
  presentationThemeFonts,
} from "./PresentationTextDialogs.js";
export interface PresentationHomeTabProps {
  readonly runtime: PresentationRuntime | null;
}
interface PresentationMenuToolProps {
  readonly runtime: PresentationRuntime;
  readonly id: string;
  readonly disabled?: boolean;
  readonly label: string;
  readonly items: () => readonly WorkbenchContextMenuItem[];
}
export function PresentationMenuTool({
  runtime,
  id,
  label,
  disabled,
  items,
}: PresentationMenuToolProps): ReactElement {
  const [open, setOpen] = useState(false),
    anchor = useRef<HTMLSpanElement | null>(null),
    inactive = disabled ?? !runtime.registry.commands().find((command) => command.id === id)?.enabled;
  return (
    <span ref={anchor} tabIndex={-1} className="wb-split-button">
      <RibbonTool
        commandId={id}
        label={label}
        target={runtime.registry}
        onError={runtime.report}
        onClick={() => setOpen(!open)}
        disabled={inactive}
      />
      {open && (
        <OfficeMenu
          open
          anchorRef={anchor}
          label={label}
          items={items}
          onClose={() => setOpen(false)}
          onError={runtime.report}
        />
      )}
    </span>
  );
}
type Layout = NonNullable<Extract<PresentationObject, { kind: "text" | "geometry" }>["text"]>;

function selectedTextBoxes(runtime: PresentationRuntime): Layout[] {
  const chunkId = runtime.editor.stage.activeChunkId;
  const view = chunkId && runtime.editor.session.getSlide(chunkId);
  if (!view) return [];
  return (runtime.state?.selectedObjects ?? []).flatMap(({ nodeId }) => {
    const object = view.nodes.get(nodeId)?.properties.object as unknown as PresentationObject | undefined;
    return object?.kind === "text" || object?.kind === "geometry" ? [object.text ?? {}] : [];
  });
}

function onSelected(runtime: PresentationRuntime, selection: string, work: () => Promise<void>): Promise<void> {
  return runtime.run(() => {
    if (runtime.key() !== selection) throw new DocumentError("RevisionConflict", "命令等待期间选区已改变。");
    return work();
  });
}

function ColumnDialog({ runtime, close }: { runtime: PresentationRuntime; close: () => void }): ReactElement {
  const [selection] = useState(() => runtime.key());
  const [boxes] = useState(() => selectedTextBoxes(runtime));
  const draft = useRef<{ columns?: number; columnSpacing?: number }>({});
  const field = (key: "columns" | "columnSpacing", label: string, min: number, max: number) => {
    const value = boxes[0]?.[key] ?? min;
    const mixed = boxes.some(box => (box[key] ?? min) !== value);
    return (
      <label>
        {label}
        <input type="number" aria-label={label} step={key === "columns" ? 1 : "any"}
          min={min} max={max} defaultValue={mixed ? "" : value} required={!mixed}
          placeholder={mixed ? "混合" : ""} onInput={event => {
            if (event.currentTarget.value) draft.current[key] = event.currentTarget.valueAsNumber;
            else delete draft.current[key];
          }} />
      </label>
    );
  };
  return (
    <OfficeDialog open title="分栏" width="292px" selectionKey={() => runtime.key()} onClose={close}
      restoreFocus={(_, changed) => { if (!changed && !runtime.disposed) runtime.editor.focusTextSelection(); }}
      onSubmit={() => {
        if (Object.keys(draft.current).length)
          return onSelected(runtime, selection, () => runtime.editor.setParagraphAndTextLayout({ textBox: draft.current }));
        return undefined;
      }}>
      {field("columns", "栏数", 1, 16)}
      {field("columnSpacing", "间距 (磅)", 0, 10000)}
    </OfficeDialog>
  );
}

function ShapeColorMenu({ runtime, selection, outline }: { runtime: PresentationRuntime; selection: string; outline: boolean }): ReactElement {
  const state = runtime.state;
  const selected = state?.selectedObjects ?? [];
  const field = outline ? "strokeColor" : "fillColor";
  const colors = selected.map(object => object[field] ?? "transparent");
  const theme = state?.selectionTextFormat?.themeColors;
  const editable = state?.mode === "edit" && !state.presenting && !runtime.unavailable()
    && selected.length > 0 && selected.every(object =>
      object.type === "geometry" || object.type === "text" || (outline && object.type === "connector"));
  return (
    <OfficeColorMenu key={selection} label={outline ? "形状轮廓" : "形状填充"}
      commandId={outline ? "shape-line" : "shape-fill"}
      split={false} fill={!outline} outline={outline} disabled={!editable}
      value={colors[0] ?? "transparent"} mixed={colors.some(color => color !== colors[0])}
      {...(theme?.length ? { themeColors: theme } : {})}
      apply={color => onSelected(runtime, selection, () =>
        runtime.editor.setSelectionStyle({ [field]: color === "transparent" ? null : color }))}
      onError={runtime.report}
    />
  );
}

export function PresentationHomeTab({
  runtime,
}: PresentationHomeTabProps): ReactElement {
  const [columnsOpen, setColumnsOpen] = useState(false);
  if (!runtime) return <></>;
  const selection = runtime.key();
  const state = runtime.state,
    layoutEnabled = state?.mode === "edit" && !state.presenting && !runtime.unavailable()
      && state.selectedObjects.length > 0 && state.selectedObjects.every(item => item.type === "text" || item.type === "geometry"),
    format = state?.textEditing ?? state?.selectionTextFormat,
    commands = runtime.registry.commands(),
    enabled = (id: string): boolean =>
      commands.find((command) => command.id === id)?.enabled ?? false;
  const tools = (ids: readonly string[]): ReactElement[] =>
    ids.map((id) => (
      <RibbonTool
        key={id}
        commandId={id}
        target={runtime.registry}
        onError={runtime.report}
      />
    ));
  const missing = [
    ...new Set([
      ...(runtime.props.missingFonts ?? []),
      ...runtime.editor.stage.fonts
        .filter((font) => font.substituted || font.missingCharacters.length > 0)
        .map((font) => font.requestedFamily),
    ]),
  ];
  return (
    <>
      <RibbonGroup title="剪贴板" className="clipboard-group">
        <RibbonTool
          commandId="paste"
          label="粘贴"
          target={runtime.registry}
          large
          onError={runtime.report}
        />
        <RibbonStack>
          <RibbonTool commandId="cut" label="剪切" target={runtime.registry} onError={runtime.report} />
          <RibbonTool commandId="copy" label="复制" target={runtime.registry} onError={runtime.report} />
          <RibbonTool
            commandId="format-painter"
            label="格式刷"
            icon="brush"
            target={runtime.registry}
            onClick={() => runtime.paintFormat()}
            onDoubleClick={() => runtime.paintFormat(true)}
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup title="幻灯片" className="wb-ppt-slides-group">
        <RibbonTool
          commandId="add-slide"
          label="新建幻灯片"
          target={runtime.registry}
          large
          onError={runtime.report}
        />
        <RibbonStack>
          <RibbonTool
            commandId="slide-layout"
            label="版式"
            icon="grid"
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="deferred:reset-slide"
            label="重置"
            icon="reset"
            disabled
          />
          <RibbonTool
            commandId="deferred:sections"
            label="节"
            icon="section"
            disabled
          />
        </RibbonStack>
      </RibbonGroup>
      <RibbonGroup
        title="字体"
        className="font-group"
        launcher={{
          id: "font-dialog",
          label: "字体设置",
          target: runtime.registry,
          onError: runtime.report,
        }}
      >
        <RibbonRow className="ribbon-font-selects">
          <OfficeComboBox
            label="字体"
            className="font-family-field"
            options={() => presentationFontNames(runtime)}
            placeholder={format?.mixed?.fontFamily ? "混合" : ""}
            value={
              format?.mixed?.fontFamily
                ? ""
                : (format?.fontFamily ?? format?.ascii ?? "")
            }
            fontPreview
            themeFonts={() => presentationThemeFonts(runtime)}
            fonts={runtime.props.fonts ?? []}
            missingFonts={missing}
            queryLocalFonts
            commandId="font-family"
            disabled={!enabled("font-family")}
            commit={async (value) => {
              if (!value) return "请输入字体名称。";
              await runtime.format({
                ascii: quotePresentationFont(value),
                eastAsia: quotePresentationFont(value),
                cs: quotePresentationFont(value),
              });
              runtime.editor.focusTextSelection();
              return undefined;
            }}
            onHover={(value) =>
              runtime.editor.previewTextFormat(
                value === null
                  ? null
                  : {
                      ascii: quotePresentationFont(value),
                      eastAsia: quotePresentationFont(value),
                      cs: quotePresentationFont(value),
                    },
              )
            }
            more={{ label: "字体…", run: () => runtime.openFontDialog() }}
            onError={runtime.report}
          />
          <OfficeComboBox
            label="字号"
            className="font-size-field"
            options={officeSizePresets.presentation.map(String)}
            placeholder={format?.mixed?.fontSize ? "混合" : ""}
            value={
              format?.mixed?.fontSize
                ? ""
                : format?.fontSize === undefined
                  ? ""
                  : String(format.fontSize)
            }
            commandId="font-size"
            disabled={!enabled("font-size")}
            commit={async (raw) => {
              const size = parseOfficeFontSize("presentation", raw);
              if (size === undefined) return "字号须为 1～3600 磅，步长 0.1。";
              await runtime.format({ fontSize: size });
              runtime.editor.focusTextSelection();
              return undefined;
            }}
            onHover={(raw) => {
              const size =
                raw === null
                  ? undefined
                  : parseOfficeFontSize("presentation", raw);
              runtime.editor.previewTextFormat(
                size === undefined ? null : { fontSize: size },
              );
            }}
            more={{ label: "字体…", run: () => runtime.openFontDialog() }}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="increase-font-size"
            glyph={
              <span>
                A<sup>⌃</sup>
              </span>
            }
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="decrease-font-size"
            glyph={
              <span>
                A<sup>⌄</sup>
              </span>
            }
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="deferred:change-case"
            label="更改大小写"
            glyph="Aa"
            className="wb-ribbon-menu-tool"
            disabled
          />
          <RibbonTool
            commandId="clear-text-format"
            target={runtime.registry}
            onError={runtime.report}
          />
        </RibbonRow>
        <RibbonRow>
          <RibbonTool
            commandId="bold"
            glyph={<b>B</b>}
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="italic"
            glyph={<i>I</i>}
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonSplitButton
            commandId="underline"
            target={runtime.registry}
            label="下划线"
            glyph={<u>U</u>}
            menuLabel="下划线线型"
            items={() => [
              ...[
                ["single", "单线"],
                ["double", "双线"],
                ["dotted", "点线"],
                ["dashed", "虚线"],
                ["none", "无"],
              ].map(([id, label]) => ({
                ...commands.find((command) => command.id === "underline-" + id),
                label: label!,
                run: () => runtime.registry.executeCommand("underline-" + id),
              })),
              { label: "其他下划线…", run: () => runtime.openFontDialog() },
            ]}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="strike"
            glyph={<s>abc</s>}
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="text-sub"
            glyph="x₂"
            target={runtime.registry}
            onError={runtime.report}
          />
          <RibbonTool
            commandId="text-super"
            glyph="x²"
            target={runtime.registry}
            onError={runtime.report}
          />
          <OfficeColorMenu
            label="文本突出显示颜色"
            highlight
            split
            disabled
            value="#ffff00"
            apply={() => undefined}
          />
          <OfficeColorMenu
            label="字体颜色"
            split
            commandId="font-color"
            value={format?.color ?? "#000000"}
            mixed={!!format?.mixed?.color}
            disabled={!enabled("font-color")}
            themeColors={format?.themeColors ?? []}
            apply={async (value) => {
              await runtime.format({ color: value });
              runtime.editor.focusTextSelection();
              return undefined;
            }}
            onHover={(value) =>
              runtime.editor.previewTextFormat(
                value === null ? null : { color: value },
              )
            }
            onError={runtime.report}
          />
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup
        title="段落"
        className="paragraph-group"
        launcher={{
          id: "paragraph-dialog",
          label: "段落和文本布局设置",
          target: runtime.registry,
          onError: runtime.report,
        }}
      >
        <RibbonRow>
          {tools([
            "text-bullet",
            "text-numbering",
            "text-level-down",
            "text-level-up",
          ])}
          <PresentationMenuTool
            runtime={runtime}
            id="line-spacing"
            label="行距"
            items={() => [
              ...[1, 1.5, 2, 2.5, 3].map((value) => ({
                label: value.toFixed(1),
                active:
                  !format?.mixed?.lineHeight && format?.lineHeight === value,
                run: () =>
                  runtime.run(() =>
                    runtime.editor.setParagraphAndTextLayout({
                      paragraph: { lineHeight: value },
                    }),
                  ),
              })),
              {
                label: "行距选项…",
                active: false,
                run: async () => runtime.openParagraphDialog(),
              },
            ]}
          />
          <PresentationMenuTool
            key={"columns" + selection}
            id="columns"
            runtime={runtime}
            label="栏"
            disabled={!layoutEnabled}
            items={() => {
              const boxes = selectedTextBoxes(runtime);
              return [
                ...["一栏", "两栏", "三栏"].map((label, index) => ({
                  label, active: boxes.every(box => (box.columns ?? 1) === index + 1),
                  run: () => onSelected(runtime, selection, () =>
                    runtime.editor.setParagraphAndTextLayout({ textBox: { columns: index + 1 } })),
                })),
                { label: "更多栏…", run: () => setColumnsOpen(true) },
              ];
            }}
          />
          {columnsOpen && <ColumnDialog runtime={runtime} close={() => setColumnsOpen(false)} />}
        </RibbonRow>
        <RibbonRow>
          {tools([
            "text-align-left",
            "text-align-center",
            "text-align-right",
            "text-align-justify",
          ])}
          <RibbonTool
            commandId="deferred:distributed"
            label="分散对齐"
            icon="distributed"
            disabled
          />
          <PresentationMenuTool
            key={"direction" + selection}
            id="text-direction"
            runtime={runtime}
            label="文字方向"
            disabled={!layoutEnabled}
            items={() => {
              const boxes = selectedTextBoxes(runtime);
              return ([["horizontal", "横排"], ["vertical", "竖排"], ["vertical270", "旋转 270°"]] as const)
                .map(([direction, label]) => ({
                  label, active: boxes.every(box => (box.direction ?? "horizontal") === direction),
                  run: () => onSelected(runtime, selection, () =>
                    runtime.editor.setParagraphAndTextLayout({ textBox: { direction } })),
                }));
            }}
          />

          <PresentationMenuTool
            runtime={runtime}
            id="text-anchor"
            label="对齐文本"
            items={() =>
              (
                [
                  ["t", "顶端"],
                  ["ctr", "居中"],
                  ["b", "底端"],
                ] as const
              ).map(([anchor, label]) => ({
                label,
                active:
                  !format?.mixed?.textAnchor && format?.textAnchor === anchor,
                run: () =>
                  runtime.run(() =>
                    runtime.editor.setParagraphAndTextLayout({
                      textBox: { anchor },
                    }),
                  ),
              }))
            }
          />
          <RibbonTool
            commandId="deferred:smartart"
            label="转换为 SmartArt"
            icon="diagram"
            disabled
          />
        </RibbonRow>
      </RibbonGroup>
      <RibbonGroup title="插入" className="wb-ppt-insert-group">
        {[
          ["insert-image", "图片"],
          ["insert-shape", "形状"],
          ["insert-text", "文本框"],
        ].map(([id, label]) => (
          <RibbonTool
            key={id}
            large
            commandId={id!}
            label={label!}
            target={runtime.registry}
            onError={runtime.report}
          />
        ))}
      </RibbonGroup>
      <RibbonGroup title="绘图" className="wb-ppt-drawing-group">
        <OfficeRibbonMenu
          label="排列"
          icon="arrange"
          large
          disabled={runtime.unavailable()}
        >
          {tools([
            "front",
            "back",
            "forward",
            "backward",
            "group",
            "ungroup",
            "clone",
            "delete",
            "select-all",
            "align-left",
            "align-center",
            "align-right",
            "align-top",
            "align-middle",
            "align-bottom",
            "distribute-horizontal",
            "distribute-vertical",
            "inspector",
          ])}
        </OfficeRibbonMenu>
        <RibbonTool
          commandId="deferred:quick-styles"
          label="快速样式"
          icon="quickStyles"
          large
          disabled
        />
        <RibbonStack>
          <ShapeColorMenu runtime={runtime} selection={selection} outline={false} />
          <ShapeColorMenu runtime={runtime} selection={selection} outline />
          <RibbonTool
            commandId="deferred:shape-effects"
            label="形状效果"
            icon="shapes"
            disabled
          />
        </RibbonStack>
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
      <RibbonGroup title="设计器">
        <RibbonTool
          commandId="deferred:designer"
          label="设计器"
          icon="sparkles"
          large
          disabled
        />
      </RibbonGroup>
    </>
  );
}
