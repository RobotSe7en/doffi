import { useRef, useState } from "react";
import type { CSSProperties, ReactElement, ReactNode } from "react";
import {
  DocumentError,
  wordCssProperties,
  wordMarkCssEntries,
  wordStage3MarkKeys,
} from "@doffi/core";
import type { KernelValue, WordTabStops } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type {
  OfficeDialogTab,
  OfficeDialogFooterButton,
} from "../OfficeDialog.js";
import { createWorkbenchId } from "../contracts.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
export interface WordDialogFrameProps {
  readonly runtime: WordWorkbenchRuntime;
  readonly title: string;
  readonly slot: string;
  readonly children?: ReactNode;
  readonly tabs?: readonly OfficeDialogTab[];
  readonly onSubmit: () => Promise<unknown>;
  readonly submitLabel?: string;
  readonly extraFooterButtons?: readonly OfficeDialogFooterButton[];
  readonly width?: string;
  readonly onCleanup?: () => void;
  readonly activeTab?: number;
  readonly onTabChange?: (index: number) => void;
}
export function WordDialogFrame(props: WordDialogFrameProps): ReactElement {
  const r = props.runtime,
    e = r.editor,
    range = useRef(e.selection.range),
    submitted = useRef<typeof e.selection.range>(undefined);
  return (
    <OfficeDialog
      open
      title={props.title}
      width={props.width ?? "650px"}
      onClose={() => r.closeDialog(props.slot)}
      selectionKey={() => {
        const current=e.selection.range;
        const identity=(p:NonNullable<typeof current>["anchor"])=>p.chunkId.length+"-"+p.chunkId+p.nodeId.length+"-"+p.nodeId+"-"+p.offset;
        return current?identity(current.anchor)+"/"+identity(current.focus):"";
      }}
      restoreFocus={(accepted, changed) => {
        if (changed || r.disposed) return;
        const resume = e.input.suspendSelection();
        try {
          const current = accepted
            ? (submitted.current ?? range.current)
            : range.current;
          if (current) e.selection.set(current.anchor, current.focus);
          e.canvas.stage.focus({ preventScroll: true });
          e.input.restore();
        } finally {
          resume();
        }
      }}
      onSubmit={async () => {
        await r.run(props.onSubmit, true, false);
        submitted.current = e.selection.range;
      }}
      {...(props.tabs ? { tabs: props.tabs } : {})}
      {...(props.submitLabel ? { submitLabel: props.submitLabel } : {})}
      {...(props.extraFooterButtons
        ? { extraFooterButtons: props.extraFooterButtons }
        : {})}
      {...(props.onCleanup ? { onCleanup: props.onCleanup } : {})}
      {...(props.activeTab === undefined ? {} : { activeTab: props.activeTab })}
      {...(props.onTabChange ? { onTabChange: props.onTabChange } : {})}
    >
      {props.children}
    </OfficeDialog>
  );
}
export interface WordParagraphDialogsProps {
  readonly runtime: WordWorkbenchRuntime;
}
export function WordParagraphDialogs({
  runtime: r,
}: WordParagraphDialogsProps): ReactElement {
  return (
    <>
      {r.dialog === "paragraph" && <ParagraphDialog runtime={r} />}
      {r.tabsDialog && <TabsDialog runtime={r} />}
      {r.dialog === "borders" && <BordersDialog runtime={r} />}
      {r.dialog === "link" && <LinkDialog runtime={r} />}
      {r.dialog === "table" && <TableDialog runtime={r} />}
      {r.dialog === "paste" && <PasteDialog runtime={r} />}
      {r.dialog === "style" && <StyleSelectionDialog runtime={r} />}
    </>
  );
}
function LinkDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [url, setUrl] = useState(r.state.selection?.hyperlink ?? "");
  return (
    <WordDialogFrame
      runtime={r}
      title="编辑链接"
      slot="link"
      submitLabel="应用链接"
      onSubmit={async () => {
        const value = url.trim();
        if (value && !/^(?:https?:|mailto:)/i.test(value))
          throw new DocumentError(
            "InvalidOperation",
            "链接必须使用 https://、http:// 或 mailto:。",
          );
        await r.editor.commands.setHyperlink(value || null);
      }}
      extraFooterButtons={[
        {
          label: "移除链接",
          run: async () => {
            await r.run(() => r.editor.commands.setHyperlink(null));
            r.closeDialog("link");
          },
        },
      ]}
    >
      <WordField label="链接地址" value={url} onChange={setUrl} />
    </WordDialogFrame>
  );
}
function TableDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [rows, setRows] = useState("2"),
    [columns, setColumns] = useState("2");
  return (
    <WordDialogFrame
      runtime={r}
      title="插入表格"
      slot="table"
      submitLabel="插入表格"
      onSubmit={() => r.insertTable(Number(rows), Number(columns))}
    >
      <WordField
        label="表格行数"
        type="number"
        min={1}
        max={100}
        step="1"
        value={rows}
        onChange={setRows}
      />
      <WordField
        label="表格列数"
        type="number"
        min={1}
        max={100}
        step="1"
        value={columns}
        onChange={setColumns}
      />
    </WordDialogFrame>
  );
}
function ParagraphDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const current = useRef(r.editor.getState().selection!).current,
    css = current.paragraphProperties,
    changed = useRef(new Set<string>());
  const [unitPt] = useState(() => {
    const paragraph = r.editor.canvas.stage.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(current.paragraphId) + '"]');
    const pixels = paragraph && parseFloat(getComputedStyle(paragraph).fontSize);
    if (pixels && pixels > 0 && Number.isFinite(pixels)) return pixels * .75;
    const size = String(current.fontSize ?? ""), amount = parseFloat(size);
    return amount > 0 && Number.isFinite(amount) ? amount * (size.endsWith("px") ? .75 : 1) : 12;
  });
  const initial: Record<string, string> = {
    ...Object.fromEntries(
      [
        "margin-left",
        "margin-right",
        "margin-top",
        "margin-bottom",
        "text-indent",
      ].map((key) => [key, String(parseFloat(css[key] ?? "0") || 0)]),
    ),
    "text-align": current.align,
    outlineLevel:
      current.outlineLevel === null ? "body" : String(current.outlineLevel),
    "line-height": String(parseFloat(css["line-height"] ?? "1") || 1),
    "--word-line-rule":
      (css["--word-line-rule"] ?? "auto") === "auto"
        ? ((
            { "1": "single", "1.5": "oneHalf", "2": "double" } as Record<
              string,
              string
            >
          )[css["line-height"] ?? ""] ?? "auto")
        : css["--word-line-rule"]!,
  };
  for (const key of Object.keys(initial))
    if (
      key === "outlineLevel"
        ? current.mixed.outlineLevel
        : key === "text-align"
          ? current.mixed.align || current.mixedParagraphProperties?.[key]
          : current.mixedParagraphProperties?.[key]
    )
      initial[key] = "";
  const [draft, setDraft] = useState(initial),
    [special, setSpecial] = useState(
      parseFloat(css["text-indent"] ?? "0") < 0
        ? "hanging"
        : parseFloat(css["text-indent"] ?? "0") > 0
          ? "firstLine"
          : "none",
    ),
    [flags, setFlags] = useState<Record<string, boolean>>({});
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
      type={type}
      value={draft[key] ?? ""}
      mixed={
        key === "outlineLevel"
          ? !!current.mixed.outlineLevel
          : key === "text-align"
            ? !!(current.mixed.align || current.mixedParagraphProperties?.[key])
            : !!current.mixedParagraphProperties?.[key]
      }
      onChange={(value) => set(key, value)}
      {...(min === undefined ? {} : { min })}
      {...(max === undefined ? {} : { max })}
      {...(step ? { step } : {})}
    />
  );
  const relativeField = (key: string, label: string, signed = false): ReactElement => (
    <WordField
      label={label}
      type="number"
      step="any"
      min={signed ? -1584 / unitPt : 0}
      max={1584 / unitPt}
      mixed={!!current.mixedParagraphProperties?.[key]}
      value={draft[key] ? String(Number((Number(draft[key]) / unitPt).toFixed(4))) : ""}
      onChange={value => set(key, value === "" ? "" : String(Number((Number(value) * unitPt).toFixed(5))))}
    />
  );
  const choice = (
    key: string,
    label: string,
    values: readonly (readonly [string, string])[],
    onChange?: (v: string) => void,
  ): ReactElement => (
    <WordField
      label={label}
      value={draft[key] ?? ""}
      mixed={
        key === "outlineLevel"
          ? !!current.mixed.outlineLevel
          : key === "text-align"
            ? !!(current.mixed.align || current.mixedParagraphProperties?.[key])
            : !!current.mixedParagraphProperties?.[key]
      }
      onChange={(value) => {
        set(key, value);
        onChange?.(value);
      }}
    >
      {wordOptions(values)}
    </WordField>
  );
  const definitions: readonly (readonly [string, string, string, string])[] = [
    ["--word-contextual-spacing", "相同样式的段落之间不添加间距", "1", "0"],
    [
      "--word-paragraph-snap-to-grid",
      "如果定义了文档网格，则对齐到网格",
      "1",
      "0",
    ],
    ["widows", "孤行控制", "2", "1"],
    ["break-after", "与下段同页", "avoid", "auto"],
    ["break-inside", "段中不分页", "avoid", "auto"],
    ["break-before", "段前分页", "page", "auto"],
    ["--word-kinsoku", "按中文习惯控制首尾字符", "1", "0"],
    ["--word-word-wrap", "允许西文在单词中间换行", "0", "1"],
    ["--word-overflow-punctuation", "允许标点溢出边界", "1", "0"],
    ["--word-top-line-punctuation", "压缩行首标点", "1", "0"],
    ["--word-auto-space-de", "自动调整中文与西文的间距", "1", "0"],
    ["--word-auto-space-dn", "自动调整中文与数字的间距", "1", "0"],
  ];
  const flag = (definition: (typeof definitions)[number]): ReactElement => {
    const [key, label, yes, no] = definition,
      defaultYes = [
        "--word-paragraph-snap-to-grid",
        "widows",
        "--word-kinsoku",
        "--word-overflow-punctuation",
        "--word-auto-space-de",
        "--word-auto-space-dn",
      ].includes(key);
    return (
      <WordFlag
        key={key}
        label={label}
        checked={flags[key] ?? (css[key] ?? (defaultYes ? yes : no)) === yes}
        mixed={
          !changed.current.has(key) && !!current.mixedParagraphProperties?.[key]
        }
        onChange={(value) => {
          changed.current.add(key);
          setFlags((previous) => ({ ...previous, [key]: value }));
        }}
      />
    );
  };
  const preview: CSSProperties = {
    whiteSpace: "pre-wrap",
    textAlign: (draft["text-align"] || "left") as CSSProperties["textAlign"],
    marginLeft: (draft["margin-left"] || 0) + "pt",
    marginRight: (draft["margin-right"] || 0) + "pt",
    marginTop: (draft["margin-top"] || 0) + "pt",
    marginBottom: (draft["margin-bottom"] || 0) + "pt",
    lineHeight:
      (draft["line-height"] || "1") +
      (["exact", "atLeast"].includes(draft["--word-line-rule"] ?? "")
        ? "pt"
        : ""),
    textIndent:
      (special === "none"
        ? 0
        : (special === "hanging" ? -1 : 1) *
          Math.abs(Number(draft["text-indent"]))) + "pt",
  };
  const first = (
    <div className="dialog-grid">
      {choice("text-align", "对齐方式", [
        ["left", "左对齐"],
        ["center", "居中"],
        ["right", "右对齐"],
        ["justify", "两端对齐"],
        ["distributed", "分散对齐"],
      ])}
      {choice("outlineLevel", "大纲级别", [
        ["body", "正文文本"],
        ...Array.from(
          { length: 9 },
          (_, n) => [String(n), n + 1 + " 级"] as const,
        ),
      ])}
      {relativeField("margin-left", "左侧（字符）", true)}
      {relativeField("margin-right", "右侧（字符）", true)}
      {relativeField("margin-top", "段前（行）")}
      {relativeField("margin-bottom", "段后（行）")}
      {field("margin-left", "左缩进（磅）", "number", -1584, 1584, "any")}
      {field("margin-right", "右缩进（磅）", "number", -1584, 1584, "any")}
      {field("margin-top", "段前（磅）", "number", 0, 1584, "any")}
      {field("margin-bottom", "段后（磅）", "number", 0, 1584, "any")}
      <WordField
        label="特殊格式"
        value={special}
        onChange={(value) => {
          changed.current.add("text-indent");
          setSpecial(value);
        }}
      >
        {wordOptions([
          ["none", "无"],
          ["firstLine", "首行缩进"],
          ["hanging", "悬挂缩进"],
        ])}
      </WordField>
      <WordField
        label="缩进值（磅）"
        type="number"
        min={0}
        max={1584}
        value={
          draft["text-indent"] === ""
            ? ""
            : String(Math.abs(Number(draft["text-indent"])))
        }
        mixed={!!current.mixedParagraphProperties?.["text-indent"]}
        onChange={(value) => set("text-indent", value)}
      />
      {choice(
        "--word-line-rule",
        "行距类型",
        [
          ["single", "单倍行距"],
          ["oneHalf", "1.5 倍行距"],
          ["double", "2 倍行距"],
          ["auto", "多倍行距"],
          ["exact", "固定值"],
          ["atLeast", "最小值"],
        ],
        (value) => {
          const preset = (
            { single: "1", oneHalf: "1.5", double: "2" } as Record<
              string,
              string
            >
          )[value];
          if (preset) set("line-height", preset);
        },
      )}
      <WordField
        label="设置值"
        type="number"
        min={0.1}
        max={1584}
        step="any"
        value={draft["line-height"] ?? ""}
        mixed={!!current.mixedParagraphProperties?.["line-height"]}
        onChange={(value) => {
          set("line-height", value);
          const preset = (
            { single: "1", oneHalf: "1.5", double: "2" } as Record<
              string,
              string
            >
          )[draft["--word-line-rule"] ?? ""];
          if (
            !draft["--word-line-rule"] ||
            (preset && Number(value) !== Number(preset))
          )
            set("--word-line-rule", "auto");
        }}
      />
      {definitions.slice(0, 2).map(flag)}
    </div>
  );
  return (
    <WordDialogFrame
      runtime={r}
      title="段落"
      slot="paragraph"
      width="580px"
      tabs={[
        { label: "缩进和间距", content: first },
        {
          label: "换行和分页",
          content: (
            <div className="dialog-grid">
              {definitions.slice(2, 6).map(flag)}
            </div>
          ),
        },
        {
          label: "中文版式",
          content: (
            <div className="dialog-grid">{definitions.slice(6).map(flag)}</div>
          ),
        },
      ]}
      extraFooterButtons={[
        { label: "制表位…", run: () => r.openDialog("tabs") },
      ]}
      onSubmit={async () => {
        const properties: Record<string, string> = {};
        for (const key of changed.current) {
          if (key === "outlineLevel") continue;
          const definition = definitions.find((row) => row[0] === key);
          if (definition)
            properties[key] = flags[key] ? definition[2] : definition[3];
          else if (draft[key] !== "") properties[key] = draft[key]!;
        }
        for (const key of [
          "margin-left",
          "margin-right",
          "margin-top",
          "margin-bottom",
          "text-indent",
        ])
          if (properties[key] !== undefined) properties[key] += "pt";
        if (changed.current.has("text-indent") && draft["text-indent"] !== "")
          properties["text-indent"] =
            (special === "none"
              ? 0
              : (special === "hanging" ? -1 : 1) *
                Math.abs(Number(draft["text-indent"]))) + "pt";
        if (
          changed.current.has("line-height") ||
          changed.current.has("--word-line-rule")
        ) {
          const rule = draft["--word-line-rule"] ?? "auto",
            preset = (
              { single: "1", oneHalf: "1.5", double: "2" } as Record<
                string,
                string
              >
            )[rule];
          delete properties["line-height"];
          delete properties["--word-line-rule"];
          if (preset || draft["line-height"] !== "") {
            properties["--word-line-rule"] = preset ? "auto" : rule || "auto";
            properties["line-height"] =
              preset ??
              draft["line-height"] + (["", "auto"].includes(rule) ? "" : "pt");
          }
        }
        if (properties.widows) properties.orphans = properties.widows;
        const align = properties["text-align"];
        delete properties["text-align"];
        await r.editor.commands.setParagraphProperties({
          properties,
          ...(align
            ? {
                align: align as
                  | "left"
                  | "right"
                  | "center"
                  | "justify"
                  | "distributed",
              }
            : {}),
          ...(changed.current.has("outlineLevel") && draft.outlineLevel !== ""
            ? {
                outlineLevel:
                  draft.outlineLevel === "body"
                    ? null
                    : Number(draft.outlineLevel),
              }
            : {}),
        });
      }}
    >
      <div className="paragraph-preview" aria-label="段落预览">
        <div style={preview}>
          中文段落预览 AaBbCcDd{"\n"}缩进、间距与对齐效果
        </div>
      </div>
    </WordDialogFrame>
  );
}
function TabsDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const state = useRef(r.editor.getState().selection!).current,
    [stops, setStops] = useState<readonly WordTabStops["stops"][number][]>(
      state.tabs.stops,
    ),
    [interval, setInterval] = useState(String(state.tabs.defaultInterval)),
    [position, setPosition] = useState("144"),
    [alignment, setAlignment] = useState("left"),
    [leader, setLeader] = useState("none"),
    list = useRef<HTMLSelectElement | null>(null),
    positionInput = useRef<HTMLDivElement | null>(null);
  return (
    <WordDialogFrame
      runtime={r}
      title="制表位"
      slot="tabs"
      onSubmit={() =>
        r.editor.commands.setParagraphTabStops({
          defaultInterval: Number(interval),
          stops: [...stops].sort((a, b) => a.position - b.position),
        })
      }
    >
      <WordField
        label="默认制表位（磅）"
        value={interval}
        type="number"
        min={6}
        max={400}
        onChange={setInterval}
      />
      <label>
        现有制表位
        <select
          ref={list}
          aria-label="现有制表位"
          onChange={(event) => {
            if (event.currentTarget.value === "") return;
            const stop = stops.find(
              (s) => s.position === Number(event.currentTarget.value),
            );
            if (stop) {
              setPosition(String(stop.position));
              setAlignment(stop.alignment);
              setLeader(stop.leader);
            }
          }}
        >
          {stops.length ? (
            [...stops]
              .sort((a, b) => a.position - b.position)
              .map((stop) => (
                <option key={stop.position} value={stop.position}>
                  {stop.position} pt —{" "}
                  {
                    (
                      {
                        left: "左对齐",
                        center: "居中",
                        right: "右对齐",
                        decimal: "小数点对齐",
                        clear: "清除",
                      } as const
                    )[stop.alignment]
                  }{" "}
                  (
                  {
                    (
                      {
                        none: "无",
                        dot: "点线",
                        hyphen: "虚线",
                        underscore: "下划线",
                        heavy: "粗线",
                        middleDot: "中点",
                      } as const
                    )[stop.leader]
                  }
                  )
                </option>
              ))
          ) : (
            <option value="">（暂无自定义制表位）</option>
          )}
        </select>
      </label>
      <div ref={positionInput}>
        <WordField
          label="制表位位置（磅）"
          value={position}
          type="number"
          min={0}
          max={1000}
          onChange={setPosition}
        />
      </div>
      <WordField label="对齐方式" value={alignment} onChange={setAlignment}>
        {wordOptions([
          ["left", "左对齐"],
          ["center", "居中"],
          ["right", "右对齐"],
          ["decimal", "小数点对齐"],
        ])}
      </WordField>
      <WordField label="前导符" value={leader} onChange={setLeader}>
        {wordOptions([
          ["none", "无"],
          ["dot", "点线"],
          ["hyphen", "虚线"],
          ["underscore", "下划线"],
        ])}
      </WordField>
      <button
        type="button"
        onClick={() => {
          const input = positionInput.current?.querySelector("input");
          if (input && !input.reportValidity()) return;
          const next = {
            position: Number(position),
            alignment: alignment as WordTabStops["stops"][number]["alignment"],
            leader: leader as WordTabStops["stops"][number]["leader"],
          };
          setStops((previous) => [
            ...previous.filter((stop) => stop.position !== next.position),
            next,
          ]);
        }}
      >
        设置
      </button>
      <button
        type="button"
        onClick={() => {
          const value = list.current?.value;
          if (value !== undefined && value !== "")
            setStops((previous) =>
              previous.filter((stop) => stop.position !== Number(value)),
            );
        }}
      >
        删除
      </button>
      <button type="button" onClick={() => setStops([])}>
        全部清除
      </button>
    </WordDialogFrame>
  );
}
function normalizeColor(value: string, fallback: string): string {
  if (/^#[0-9a-f]{6}$/i.test(value)) return value;
  if (/^#[0-9a-f]{3}$/i.test(value))
    return "#" + [...value.slice(1)].map((v) => v + v).join("");
  const rgb = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(value);
  return rgb
    ? "#" +
        rgb
          .slice(1)
          .map((v) => Math.min(255, Number(v)).toString(16).padStart(2, "0"))
          .join("")
    : fallback;
}
function BordersDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const current = useRef(r.editor.getState().selection!).current,
    node = r.editor.session
      .getChunk(current.chunkId)
      ?.nodes.get(current.paragraphId),
    css = useRef({
      ...current.paragraphProperties,
      ...wordCssProperties(node?.attributes.style ?? ""),
    }).current,
    sideCss = (side: string): string =>
      css["border-" + side] !== undefined
        ? css["border-" + side]!
        : `${css["border-" + side + "-width"] ?? "0pt"} ${css["border-" + side + "-style"] ?? "none"} ${css["border-" + side + "-color"] ?? "#000000"}`,
    initial =
      ["top", "bottom", "left", "right"]
        .map(sideCss)
        .find((v) => !v.includes("none")) ?? "",
    initialWidth = /([\d.]+)(pt|px)/.exec(initial),
    [line, setLine] = useState(
      /\b(solid|double|dotted|dashed)\b/.exec(initial)?.[1] ?? "solid",
    ),
    [width, setWidth] = useState(
      initialWidth
        ? String(
            Number(initialWidth[1]) * (initialWidth[2] === "px" ? 0.75 : 1),
          )
        : ".5",
    ),
    [color, setColor] = useState(
      normalizeColor(
        /#(?:[0-9a-f]{6}|[0-9a-f]{3})\b|rgb\([^)]*\)/i.exec(initial)?.[0] ?? "",
        "#000000",
      ),
    ),
    [sides, setSides] = useState<Record<string, boolean>>(
      Object.fromEntries(
        ["top", "bottom", "left", "right"].map((side) => [
          side,
          Boolean(
            sideCss(side) &&
            !/^\s*(?:none|0(?:pt|px)?\s+none)\b/i.test(sideCss(side)),
          ),
        ]),
      ),
    ),
    [fill, setFill] = useState(
      normalizeColor(css["background-color"] ?? "", "#ffffff"),
    ),
    [noFill, setNoFill] = useState(
      !css["background-color"] ||
        ["transparent", "rgba(0, 0, 0, 0)"].includes(
          css["background-color"] ?? "",
        ),
    ),
    borderChanged = useRef(false),
    fillChanged = useRef(false),
    count = Object.values(sides).filter(Boolean).length,
    preset = count === 4 ? "box" : count === 0 ? "none" : "custom";
  const border = (
    <>
      <WordField
        label="边框预设"
        value={preset}
        onChange={(value) => {
          if (value !== "custom") {
            borderChanged.current = true;
            setSides(
              Object.fromEntries(
                ["top", "bottom", "left", "right"].map((side) => [
                  side,
                  value === "box",
                ]),
              ),
            );
          }
        }}
      >
        {wordOptions([
          ["custom", "自定义"],
          ["box", "方框"],
          ["none", "无"],
        ])}
      </WordField>
      <WordField
        label="线型"
        value={line}
        onChange={(value) => {
          borderChanged.current = true;
          setLine(value);
        }}
      >
        {wordOptions([
          ["solid", "单线"],
          ["double", "双线"],
          ["dotted", "点线"],
          ["dashed", "虚线"],
        ])}
      </WordField>
      <WordField
        label="段落边框宽度（磅）"
        type="number"
        min={0}
        max={24}
        step=".25"
        value={width}
        onChange={(value) => {
          borderChanged.current = true;
          setWidth(value);
        }}
      />
      <WordField
        label="段落边框颜色"
        type="color"
        value={color}
        onChange={(value) => {
          borderChanged.current = true;
          setColor(value);
        }}
      />
      {[
        ["top", "上框线"],
        ["bottom", "下框线"],
        ["left", "左框线"],
        ["right", "右框线"],
      ].map(([side, label]) => (
        <WordFlag
          key={side}
          label={label!}
          checked={sides[side!] ?? false}
          onChange={(value) => {
            borderChanged.current = true;
            setSides((previous) => ({ ...previous, [side!]: value }));
          }}
        />
      ))}
      <div
        className="border-preview"
        aria-label="边框预览"
        style={
          Object.fromEntries(
            Object.entries(sides).map(([side, checked]) => [
              "border" + side[0]!.toUpperCase() + side.slice(1),
              checked ? `${width}pt ${line} ${color}` : "none",
            ]),
          ) as CSSProperties
        }
      >
        中文段落 AaBbCcDd
      </div>
    </>
  );
  const shading = (
    <>
      <WordField
        label="段落底纹颜色"
        type="color"
        value={fill}
        onChange={(value) => {
          fillChanged.current = true;
          setFill(value);
        }}
      />
      <WordFlag
        label="无颜色"
        checked={noFill}
        onChange={(value) => {
          fillChanged.current = true;
          setNoFill(value);
        }}
      />
      <div
        className="shading-preview"
        aria-label="底纹预览"
        style={{ backgroundColor: noFill ? "transparent" : fill }}
      >
        中文段落 AaBbCcDd
      </div>
    </>
  );
  return (
    <WordDialogFrame
      runtime={r}
      title="边框和底纹"
      slot="borders"
      tabs={[
        { label: "边框", content: border },
        { label: "底纹", content: shading },
      ]}
      onSubmit={async () => {
        const properties: Record<string, string> = {};
        if (fillChanged.current)
          properties["background-color"] = noFill ? "transparent" : fill;
        if (borderChanged.current)
          for (const [side, checked] of Object.entries(sides))
            properties["border-" + side] = checked
              ? `${width}pt ${line} ${color}`
              : "0pt none #000000";
        if (Object.keys(properties).length)
          await r.editor.commands.setParagraphProperties({ properties });
      }}
    />
  );
}
function PasteDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [value, setValue] = useState("html"),
    descriptions: Record<string, string> = {
      html: "保留源文字、段落和样式格式。",
      formatted: "使用目标格式，保留基本文字效果。",
      plain: "仅粘贴文字。",
      unicode: "仅粘贴 Unicode 文字。",
      image: "插入剪贴板中的图片。",
    };
  return (
    <WordDialogFrame
      runtime={r}
      title="选择性粘贴"
      slot="paste"
      onSubmit={async () => {
        if (value === "image") await r.editor.pasteImage();
        else
          await r.editor.pasteWithMode(
            value === "html"
              ? "keepSource"
              : value === "formatted"
                ? "mergeFormat"
                : "plainText",
          );
      }}
    >
      <WordField label="粘贴为" value={value} size={5} onChange={setValue}>
        {wordOptions([
          ["html", "HTML（保留源格式）"],
          ["formatted", "带格式文本（合并格式）"],
          ["plain", "无格式文本"],
          ["unicode", "无格式 Unicode 文本"],
          ["image", "图片（PNG / JPEG / WebP）"],
        ])}
      </WordField>
      <div className="dialog-preview">结果：{descriptions[value]}</div>
    </WordDialogFrame>
  );
}
function StyleSelectionDialog({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const state = useRef(r.editor.getState().selection!).current,
    [name, setName] = useState("新样式"),
    [kind, setKind] = useState("paragraph");
  return (
    <WordDialogFrame
      runtime={r}
      title="根据格式创建新样式"
      slot="style"
      onSubmit={async () => {
        const font = Object.fromEntries(
            wordMarkCssEntries(
              Object.fromEntries(
                wordStage3MarkKeys
                  .filter((key) => state[key] !== undefined)
                  .map((key) => [key, state[key]]),
              ) as Readonly<Record<string, KernelValue>>,
            ).filter(([key]) => key !== "font-family"),
          ),
          paragraph = Object.fromEntries(
            Object.entries(state.paragraphProperties).filter(([key]) =>
              /^(?:margin|text-indent|text-align|line-height|break-|widows|orphans|--word-(?:contextual|paragraph|kinsoku|word-wrap|auto-space|overflow-punctuation|top-line|distributed))/.test(
                key,
              ),
            ),
          );
        await r.editor.session.defineWordStyle({
          styleId: "word-style-" + createWorkbenchId(),
          name: name.trim(),
          kind: kind as "paragraph" | "character",
          ...(kind === "paragraph" &&
          r.editor.session
            .getStyles()
            .word.metadata.word!.styles.some(
              (s) => s.styleId === state.styleId && s.kind === "paragraph",
            )
            ? { basedOn: state.styleId }
            : {}),
          qFormat: true,
          font,
          ...(kind === "paragraph" ? { paragraph } : {}),
        });
      }}
    >
      <WordField label="样式名称" value={name} onChange={setName} required />
      <WordField label="样式类型" value={kind} onChange={setKind}>
        {wordOptions([
          ["paragraph", "段落"],
          ["character", "字符"],
        ])}
      </WordField>
      <div className="dialog-preview">AaBb 中文样式预览</div>
    </WordDialogFrame>
  );
}
