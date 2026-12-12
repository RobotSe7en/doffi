import { useState, type ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { OfficeIconName } from "../icons.js";
import { WordMenuButton } from "./WordHomeTab.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import { wordParityPoint, wordParitySection } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

type Props = { readonly runtime: WordWorkbenchRuntime };

export function WordBreaksMenu({
  runtime: r,
  icon,
  large,
  label,
}: Props & { icon: OfficeIconName; large: boolean; label: string }): ReactElement {
  const { session, selection } = r.editor;
  return (
    <WordMenuButton
      label={label}
      icon={icon}
      large={large}
      runtime={r}
      commandId="word-breaks"
      items={() => [
        ...(
          [
            ["page", "分页符"],
            ["column", "分栏符"],
            ["textWrapping", "自动换行符"],
          ] as const
        ).map(([kind, name]) => ({
          label: name,
          run: () =>
            r.run(async () => {
              const p = wordParityPoint(r);
              await session.insertWordBreak(p, p.offset, kind);
              selection.set({ ...p, offset: p.offset + 1 });
            }),
        })),
        ...(
          [
            ["nextPage", "下一页"],
            ["continuous", "连续"],
            ["evenPage", "偶数页"],
            ["oddPage", "奇数页"],
          ] as const
        ).map(([kind, name]) => ({
          label: "分节符（" + name + "）",
          run: () =>
            r.run(async () => {
              const p = wordParityPoint(r),
                next = await session.insertSectionBreak(p, p.offset, kind);
              selection.set({ chunkId: next.chunkId, nodeId: next.nodeId, offset: 0 });
            }),
        })),
        {
          label: "删除分隔符",
          run: () =>
            r.run(async () => {
              const p = wordParityPoint(r);
              await session.removeWordBreak(p, p.offset);
              const text = session.getChunk(p.chunkId)?.nodes.get(p.nodeId)?.text;
              if (text !== undefined) selection.set({ ...p, offset: Math.min(p.offset, text.length) });
            }),
        },
        {
          label: "删除分节符并合并上一节",
          disabled: wordParitySection(r) === session.getStyles().word.metadata.sections[0],
          run: () =>
            r.run(async () => {
              const point = wordParityPoint(r),
                section = wordParitySection(r),
                view = session.getChunk(point.chunkId)!;
              const previous = view.blocks[view.blocks.findIndex((node) => node.nodeId === point.nodeId) - 1];
              await session.removeSectionBreak(section.sectionId);
              if (previous?.text !== undefined && !session.getChunk(point.chunkId)?.nodes.has(point.nodeId))
                selection.set({ chunkId: point.chunkId, nodeId: previous.nodeId, offset: previous.text.length });
            }),
        },
      ]}
    />
  );
}

export function PageSettingsDialog({ runtime: r }: Props): ReactElement {
  const session = r.editor.session,
    section = wordParitySection(r),
    metadata = session.getStyles().word.metadata;
  const setup = section.pageSetup ?? metadata.pageSetup,
    cols = section.columns,
    lines = section.lineNumbers;
  const [width, setWidth] = useState(String(setup.width)),
    [height, setHeight] = useState(String(setup.height));
  const [margins, setMargins] = useState({
    top: String(setup.margins.top),
    bottom: String(setup.margins.bottom),
    left: String(setup.margins.left),
    right: String(setup.margins.right),
  });
  const [gutter, setGutter] = useState(String(section.gutter ?? 0)),
    [side, setSide] = useState(section.gutterPosition ?? "left");
  const [mirror, setMirror] = useState(!!metadata.word?.mirrorMargins),
    [vertical, setVertical] = useState(section.verticalAlign ?? "top");
  const [count, setCount] = useState(String(cols?.count ?? 1)),
    [gap, setGap] = useState(String(cols?.gap ?? 24));
  const [unequal, setUnequal] = useState(!!cols?.widths),
    [separator, setSeparator] = useState(!!cols?.separator);
  const [widths, setWidths] = useState(cols?.widths?.map(String) ?? []),
    [spaces, setSpaces] = useState(cols?.spaces?.map(String) ?? []);
  const [numbered, setNumbered] = useState(!!lines),
    [start, setStart] = useState(String(lines?.start ?? 1));
  const [distance, setDistance] = useState(String(lines?.distance ?? 18)),
    [by, setBy] = useState(String(lines?.countBy ?? 1));
  const [restart, setRestart] = useState(lines?.restart ?? "newPage");
  const n = Math.max(1, Math.min(12, Math.trunc(Number(count)) || 1));
  const available =
    Number(width) - Number(margins.left) - Number(margins.right) - (side === "top" ? 0 : Number(gutter));
  const columnWidth = (i: number): string =>
    widths[i] ?? String(Math.floor(((available - Number(gap) * (n - 1)) / n) * 100) / 100);
  const columnGap = (i: number): string => (i === n - 1 ? "0" : (spaces[i] ?? gap));
  const columns = Array.from({ length: n }, (_, i) => i);
  const apply = (): Promise<void> => {
    const total = columns.reduce((sum, i) => sum + Number(columnWidth(i)) + Number(columnGap(i)), 0);
    if (
      !(available > 0) ||
      Number(height) <= Number(margins.top) + Number(margins.bottom) + (side === "top" ? Number(gutter) : 0) ||
      (unequal ? total > available + 0.01 : Number(gap) * (n - 1) >= available)
    )
      throw new DocumentError("InvalidOperation", "页边距、装订线和分栏必须留出可排版区域。");
    return session.setWordOptions(
      { mirrorMargins: mirror },
      {
        sections: [
          {
            sectionId: section.sectionId,
            changes: {
              pageSetup: {
                ...setup,
                width: Number(width),
                height: Number(height),
                margins: {
                  top: Number(margins.top),
                  bottom: Number(margins.bottom),
                  left: Number(margins.left),
                  right: Number(margins.right),
                },
              },
              gutter: Number(gutter),
              gutterPosition: side,
              verticalAlign: vertical,
              columns: {
                count: n,
                gap: Number(gap),
                separator,
                ...(unequal
                  ? {
                      widths: columns.map((i) => Number(columnWidth(i))),
                      spaces: columns.map((i) => Number(columnGap(i))),
                    }
                  : {}),
              },
              lineNumbers: numbered
                ? { start: Number(start), distance: Number(distance), countBy: Number(by), restart }
                : null,
            },
          },
        ],
      },
    );
  };
  return (
    <WordDialogFrame
      runtime={r}
      slot="page-settings"
      title="页面设置"
      onSubmit={apply}
      tabs={[
        {
          label: "页边距",
          content: (
            <>
              {(["top", "bottom", "left", "right"] as const).map((key, i) => (
                <WordField
                  key={key}
                  label={["上边距", "下边距", "左边距", "右边距"][i] + " (pt)"}
                  type="number"
                  min={0}
                  step="any"
                  value={margins[key]}
                  onChange={(v) => setMargins({ ...margins, [key]: v })}
                />
              ))}
              <WordField label="装订线 (pt)" value={gutter} type="number" step="any" min={0} onChange={setGutter} />
              <WordField label="装订线位置" value={side} onChange={(v) => setSide(v as typeof side)}>
                {wordOptions([
                  ["left", "左"],
                  ["right", "右"],
                  ["top", "上"],
                ])}
              </WordField>
              <WordFlag label="对称页边距" checked={mirror} onChange={setMirror} />
            </>
          ),
        },
        {
          label: "纸张",
          content: (
            <>
              <WordField label="纸张宽度 (pt)" type="number" step="any" min={1} value={width} onChange={setWidth} />
              <WordField label="纸张高度 (pt)" type="number" step="any" min={1} value={height} onChange={setHeight} />
              <button
                type="button"
                onClick={() => {
                  setWidth(height);
                  setHeight(width);
                }}
              >
                切换横向／纵向
              </button>
            </>
          ),
        },
        {
          label: "版式",
          content: (
            <>
              <WordField label="分栏数量" type="number" min={1} max={12} value={count} onChange={setCount} />
              <WordField label="栏间距 (pt)" type="number" min={0} step="any" value={gap} onChange={setGap} />
              <WordFlag label="分隔线" checked={separator} onChange={setSeparator} />
              <WordFlag label="指定各栏宽度" checked={unequal} onChange={setUnequal} />
              {unequal &&
                columns.map((i) => (
                  <div key={i}>
                    <WordField
                      label={"第 " + (i + 1) + " 栏宽度 (pt)"}
                      value={columnWidth(i)}
                      type="number"
                      min={1}
                      step="any"
                      onChange={(value) => {
                        const next = [...widths];
                        next[i] = value;
                        setWidths(next);
                      }}
                    />
                    {i < n - 1 && (
                      <WordField
                        label={"第 " + (i + 1) + " 栏后间距 (pt)"}
                        value={columnGap(i)}
                        type="number"
                        min={0}
                        step="any"
                        onChange={(value) => {
                          const next = [...spaces];
                          next[i] = value;
                          setSpaces(next);
                        }}
                      />
                    )}
                  </div>
                ))}
              <WordField label="页面垂直对齐" value={vertical} onChange={(v) => setVertical(v as typeof vertical)}>
                {wordOptions([
                  ["top", "顶端"],
                  ["center", "居中"],
                  ["both", "两端对齐"],
                  ["bottom", "底端"],
                ])}
              </WordField>
              <WordFlag label="显示行号" checked={numbered} onChange={setNumbered} />
              {numbered && (
                <>
                  <WordField label="起始行号" type="number" min={0} max={32767} value={start} onChange={setStart} />
                  <WordField label="行号增量" type="number" min={1} max={100} value={by} onChange={setBy} />
                  <WordField
                    label="行号距正文 (pt)"
                    type="number"
                    min={0}
                    max={1584}
                    step="any"
                    value={distance}
                    onChange={setDistance}
                  />
                  <WordField label="行号重新编号" value={restart} onChange={(v) => setRestart(v as typeof restart)}>
                    {wordOptions([
                      ["newPage", "每页"],
                      ["newSection", "每节"],
                      ["continuous", "连续"],
                    ])}
                  </WordField>
                </>
              )}
            </>
          ),
        },
      ]}
    />
  );
}
