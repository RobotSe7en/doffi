import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordDrawing, WordDrawingChanges, WordNodeView } from "@doffi/core";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

interface Props {
  readonly runtime: WordWorkbenchRuntime;
}
const labels = { shape: "形状", group: "组合", image: "图片", textBox: "文本框", connector: "连接符", chart: "图表" };

export function drawingTab(r: WordWorkbenchRuntime): string | undefined {
  if (!r.selectedDrawingIds.length) return;
  const d = r.editor.session.getDrawings().find((item) => item.nodeId === r.selectedDrawingIds[0]);
  if (!d) return;
  return r.selectedDrawingIds.length === 1 && d.kind === "image"
    ? "picture-format"
    : r.selectedDrawingIds.length === 1 && d.kind === "chart"
      ? "chart-design"
      : "drawing-format";
}

function orderedDrawings(r: WordWorkbenchRuntime) {
  const focus = r.editor.selection.range?.focus;
  const view = focus && r.editor.session.getChunk(focus.chunkId);
  const contains = (node: WordNodeView): boolean => node.nodeId === focus?.nodeId || node.children.some(contains);
  const story = view && [...view.nodes.values()].find((node) => node.kind === "story" && contains(node));
  const directory = r.editor.session.getDrawingDirectory(story ? { rootNodeId: story.nodeId } : "main");
  const parents = new Map(directory.map((entry) => [entry.nodeId, entry.parentId]));
  const objects = [...directory].sort(
    (a, b) => (b.layout.zOrder ?? 0) - (a.layout.zOrder ?? 0) || a.nodeId.localeCompare(b.nodeId),
  );
  const byParent = new Map<string | undefined, typeof objects>();
  for (const item of objects) {
    if (!parents.has(item.nodeId)) continue;
    const parent = parents.get(item.nodeId);
    if (!byParent.has(parent)) byParent.set(parent, []);
    byParent.get(parent)!.push(item);
  }
  return { parents, byParent };
}

export async function changeDrawingOrder(r: WordWorkbenchRuntime, delta: -1 | 1 | "front" | "back"): Promise<void> {
  const id = r.selectedDrawingIds[0];
  if (!id) return;
  const { parents, byParent } = orderedDrawings(r);
  const siblings = byParent.get(parents.get(id)) ?? [];
  const at = siblings.findIndex((item) => item.nodeId === id);
  const destination = delta === "front" ? 0 : delta === "back" ? siblings.length - 1 : at + delta;
  const neighbor = siblings[destination];
  if (at === -1 || !neighbor) return;
  const selected = siblings[at]!;
  if (at === destination) return;
  if (delta === "front") {
    const zOrder = (siblings[0]!.layout.zOrder ?? 0) + 1;
    await r.editor.session.updateDrawing(id, { zOrder });
    return;
  }
  siblings.splice(at, 1);
  siblings.splice(destination, 0, selected);
  const orders = siblings.map((item) => item.layout.zOrder ?? 0).sort((a, b) => b - a);
  for (let i = orders.length - 2; i >= 0; i--) orders[i] = Math.max(orders[i]!, orders[i + 1]! + 1);
  await r.editor.session.updateDrawings(
    siblings.flatMap((item, i) =>
      orders[i] === (item.layout.zOrder ?? 0) ? [] : [{ nodeId: item.nodeId, changes: { zOrder: orders[i]! } }],
    ),
  );
}

export function SelectionPane({ runtime: r }: Props): ReactElement {
  const [name, setName] = useState<string>();
  const { byParent } = orderedDrawings(r);
  const session = r.editor.session,
    ids = r.selectedDrawingIds,
    editable = r.editor.editable;
  const rows: { item: ReturnType<typeof session.getDrawingDirectory>[number]; depth: number }[] = [];
  const append = (parent: string | undefined, depth: number): void => {
    for (const item of byParent.get(parent) ?? []) {
      rows.push({ item, depth });
      append(item.nodeId, depth + 1);
    }
  };
  append(undefined, 0);
  const selected = rows.find(({ item }) => ids[0] === item.nodeId)?.item;
  const action = (work: () => Promise<unknown>): void => {
    void r.run(work).catch((error) => r.report(error));
  };
  const choose = (id: string, multiple: boolean): void => {
    setName(undefined);
    const owner = rows.find(({ item }) => item.nodeId === id)?.item.chunkId;
    if (!owner) return;
    const select = (): void =>
      r.drawing.select(multiple ? (ids.includes(id) ? ids.filter((value) => value !== id) : [...ids, id]) : [id]);
    if (session.getChunk(owner)) select();
    else
      action(async () => {
        await session.ensureChunksLoaded([owner]);
        select();
      });
  };
  const remove = (): void =>
    action(async () => {
      await session.removeDrawings(ids);
      r.drawing.select([]);
    });
  const toggleAll = (hidden: boolean): void =>
    action(() =>
      session.updateDrawings(
        rows.flatMap(({ item }) =>
          !!item.layout.hidden === hidden ? [] : [{ nodeId: item.nodeId, changes: { hidden } }],
        ),
      ),
    );
  return (
    <aside className="wb-word-outline wb-word-selection-pane" role="region" aria-label="选择窗格">
      <div className="wb-word-panel-heading">
        <h2>选择窗格</h2>
        <button
          type="button"
          onClick={() => {
            r.selectionPaneVisible = false;
            r.refresh();
          }}
        >
          关闭选择窗格
        </button>
      </div>
      <div role="listbox" aria-label="文档对象" aria-multiselectable="true">
        {rows.map(({ item, depth }, index) => {
          const label = item.name || labels[item.kind] + " " + (index + 1);
          return (
            <div key={item.nodeId} style={{ paddingInlineStart: depth * 12 }}>
              <button
                role="option"
                type="button"
                aria-selected={ids.includes(item.nodeId)}
                onClick={(event) => choose(item.nodeId, event.shiftKey || event.ctrlKey || event.metaKey)}
                onKeyDown={(event) => {
                  if (event.nativeEvent.isComposing) return;
                  if (event.key === "ArrowDown" || event.key === "ArrowUp") {
                    event.preventDefault();
                    const next = index + (event.key === "ArrowDown" ? 1 : -1);
                    if (!rows[next]) return;
                    choose(rows[next]!.item.nodeId, event.shiftKey);
                    event.currentTarget
                      .closest('[role="listbox"]')
                      ?.querySelectorAll<HTMLElement>('[role="option"]')
                      [next]?.focus();
                  } else if ((event.key === "Delete" || event.key === "Backspace") && editable && ids.length) {
                    event.preventDefault();
                    event.stopPropagation();
                    remove();
                  }
                }}
              >
                {label}
                {item.layout.hidden ? "（已隐藏）" : ""}
              </button>
              <button
                type="button"
                aria-label={(item.layout.hidden ? "显示 " : "隐藏 ") + label}
                disabled={!editable}
                onClick={() => action(() => session.updateDrawing(item.nodeId, { hidden: !item.layout.hidden }))}
              >
                {item.layout.hidden ? "显示" : "隐藏"}
              </button>
            </div>
          );
        })}
      </div>
      <button type="button" disabled={!selected || !editable} onClick={() => setName(selected?.name ?? "")}>
        重命名
      </button>
      {name !== undefined && (
        <input
          aria-label="对象名称"
          value={name}
          onChange={(event) => setName(event.currentTarget.value)}
          onKeyDown={(event) => {
            if (event.key === "Enter" && selected && !event.nativeEvent.isComposing) {
              event.preventDefault();
              action(() => session.updateDrawing(selected.nodeId, { name }));
              setName(undefined);
            } else if (event.key === "Escape") setName(undefined);
          }}
        />
      )}
      <button type="button" disabled={!editable} onClick={() => toggleAll(false)}>
        全部显示
      </button>
      <button type="button" disabled={!editable} onClick={() => toggleAll(true)}>
        全部隐藏
      </button>
      <button type="button" disabled={!selected || !editable} onClick={() => action(() => changeDrawingOrder(r, -1))}>
        上移一层
      </button>
      <button type="button" disabled={!selected || !editable} onClick={() => action(() => changeDrawingOrder(r, 1))}>
        下移一层
      </button>
      <button type="button" disabled={!selected || !editable} onClick={() => r.openDialog("drawing-properties")}>
        属性
      </button>
      <button
        type="button"
        disabled={!selected || !editable}
        onClick={() => void r.executeCommand("duplicate-drawings").catch((error) => r.report(error))}
      >
        复制对象
      </button>
      <button type="button" disabled={!selected || !editable} onClick={remove}>
        删除对象
      </button>
    </aside>
  );
}

export function DrawingPropertiesDialog({ runtime: r }: Props): ReactElement {
  const drawing = r.editor.session.getDrawings().find((item) => r.selectedDrawingIds[0] === item.nodeId);
  const appearance = useDrawingAppearance(drawing);
  const [values, setValues] = useState(() => ({
    x: String(drawing?.geometry.x ?? 0),
    y: String(drawing?.geometry.y ?? 0),
    width: String(drawing?.geometry.width ?? 120),
    height: String(drawing?.geometry.height ?? 72),
    rotation: String(drawing?.geometry.rotation ?? 0),
  }));
  const [wrap, setWrap] = useState<"inline" | NonNullable<NonNullable<WordDrawingChanges["layout"]>["wrap"]>>(
    drawing?.layout.mode === "inline" ? "inline" : (drawing?.layout.wrap ?? "square"),
  );
  const [crop, setCrop] = useState(
    () => (drawing?.kind === "image" && drawing.crop) || { left: 0, right: 0, top: 0, bottom: 0 },
  );
  const chart = drawing?.kind === "chart" ? drawing.chart : undefined;
  const [title, setTitle] = useState(chart?.title ?? ""),
    [legend, setLegend] = useState(chart?.legend ?? "none"),
    [showLabels, setLabels] = useState(chart?.showLabels ?? false);
  const [series, setSeries] = useState(
    () =>
      chart?.series.map((s) => ({ name: s.name, values: s.values.map((v) => (v === null ? "" : String(v))) })) ?? [],
  );
  const chartChanges = (): WordDrawingChanges["chart"] => {
    if (!chart) return;
    return {
      title,
      legend,
      showLabels,
      series: chart.series.map((original, i) => ({
        ...original,
        name: series[i]!.name,
        values: series[i]!.values.map((value) => {
          if (!value.trim()) return null;
          if (!Number.isFinite(Number(value))) throw new DocumentError("InvalidOperation", "图表数据必须为数字。");
          return Number(value);
        }),
      })),
    };
  };
  const positions = {
    x: "水平位置（磅）",
    y: "垂直位置（磅）",
    width: "宽度（磅）",
    height: "高度（磅）",
    rotation: "旋转角度",
  };
  const sides = { left: "左", right: "右", top: "上", bottom: "下" };
  const tabs = [
    {
      label: "位置和大小",
      content: (
        <div className="dialog-grid">
          {(Object.keys(values) as (keyof typeof values)[]).map((key) => (
            <WordField
              key={key}
              label={positions[key]}
              type="number"
              step="any"
              value={values[key]}
              onChange={(value) => setValues({ ...values, [key]: value })}
            />
          ))}
          {appearance.flip}
        </div>
      ),
    },
    {
      label: "文字环绕",
      content: (
        <>
          <WordField label="环绕方式" value={wrap} onChange={(value) => setWrap(value as typeof wrap)}>
            {wordOptions([
              ["inline", "嵌入型"],
              ["none", "浮于文字上方"],
              ["square", "四周型"],
              ["tight", "紧密型"],
              ["through", "穿越型"],
              ["topAndBottom", "上下型"],
            ])}
          </WordField>
          {wrap !== "inline" && appearance.anchor}
        </>
      ),
    },
  ];
  if (drawing && ["shape", "textBox", "connector"].includes(drawing.kind))
    tabs.push({ label: "填充与轮廓", content: appearance.paint });
  if (drawing?.kind === "image")
    tabs.unshift({
      label: "裁剪",
      content: (
        <div className="dialog-grid">
          {(Object.keys(sides) as (keyof typeof sides)[]).map((key) => (
            <WordField
              key={key}
              label={sides[key] + "侧裁剪（%）"}
              type="number"
              step="any"
              min={0}
              max={99.999}
              value={String(Number((crop[key] * 100).toFixed(5)))}
              onChange={(value) => setCrop({ ...crop, [key]: Number(value) / 100 })}
            />
          ))}
        </div>
      ),
    });
  if (chart)
    tabs.unshift({
      label: "图表",
      content: (
        <>
          <WordField label="图表标题" value={title} onChange={setTitle} />
          <WordField label="图例位置" value={legend} onChange={(value) => setLegend(value as typeof legend)}>
            {wordOptions([
              ["none", "无"],
              ["left", "左侧"],
              ["right", "右侧"],
              ["top", "顶部"],
              ["bottom", "底部"],
            ])}
          </WordField>
          <WordFlag label="显示数据标签" checked={showLabels} onChange={setLabels} />
          {series.map((s, i) => (
            <fieldset key={i}>
              <legend>系列 {i + 1}</legend>
              <WordField
                label="系列名称"
                value={s.name}
                onChange={(name) => setSeries(series.map((row, j) => (j === i ? { ...row, name } : row)))}
              />
              {s.values.map((text, k) => (
                <WordField
                  key={k}
                  label={chart.categories[k] ?? String(k + 1)}
                  type="number"
                  step="any"
                  value={text}
                  onChange={(value) =>
                    setSeries(
                      series.map((row, j) =>
                        i === j ? { ...row, values: row.values.map((v, n) => (k === n ? value : v)) } : row,
                      ),
                    )
                  }
                />
              ))}
            </fieldset>
          ))}
        </>
      ),
    });
  return (
    <WordDialogFrame
      runtime={r}
      slot="drawing-properties"
      title="对象布局与属性"
      onSubmit={async () => {
        if (!drawing) throw new DocumentError("InvalidOperation", "请选择绘图对象。");
        const data = chartChanges();
        await r.editor.session.updateDrawing(drawing.nodeId, {
          ...appearance.changes,
          geometry: {
            ...drawing.geometry,
            ...appearance.flips,
            ...Object.fromEntries(Object.entries(values).map(([key, value]) => [key, Number(value)])),
          },
          layout:
            wrap === "inline"
              ? { mode: "inline" }
              : {
                  mode: "floating",
                  wrap,
                  ...appearance.layout,
                  ...(Number(values.x) !== drawing.geometry.x ? { alignH: null } : {}),
                  ...(Number(values.y) !== drawing.geometry.y ? { alignV: null } : {}),
                },
          ...(drawing.kind === "image" ? { crop } : {}),
          ...(data ? { chart: data } : {}),
        });
      }}
      tabs={tabs}
    />
  );
}

function useDrawingAppearance(drawing: DeepReadonly<WordDrawing> | undefined) {
  const [changes, setChanges] = useState<WordDrawingChanges>({});
  const [layout, setLayout] = useState<NonNullable<WordDrawingChanges["layout"]>>({});
  const [flipH, setFlipH] = useState(!!drawing?.geometry.flipH),
    [flipV, setFlipV] = useState(!!drawing?.geometry.flipV);
  const [distances, setDistances] = useState(drawing?.layout.distances ?? { left: 0, right: 0, top: 0, bottom: 0 });
  const sides = { left: "左", right: "右", top: "上", bottom: "下" };
  const anchor = (
    <>
      <WordField
        label="水平位置相对于"
        value={layout.horizontal ?? drawing?.layout.horizontal ?? "column"}
        onChange={(value) =>
          setLayout({ ...layout, horizontal: value as NonNullable<typeof layout.horizontal>, alignH: null })
        }
      >
        {wordOptions([
          ["page", "页面"],
          ["margin", "页边距"],
          ["column", "栏"],
          ["character", "字符"],
        ])}
      </WordField>
      <WordField
        label="垂直位置相对于"
        value={layout.vertical ?? drawing?.layout.vertical ?? "paragraph"}
        onChange={(value) =>
          setLayout({ ...layout, vertical: value as NonNullable<typeof layout.vertical>, alignV: null })
        }
      >
        {wordOptions([
          ["page", "页面"],
          ["margin", "页边距"],
          ["paragraph", "段落"],
          ["line", "行"],
        ])}
      </WordField>
      <WordFlag
        label="衬于文字下方"
        checked={layout.behindText ?? drawing?.layout.behindText ?? false}
        onChange={(behindText) => setLayout({ ...layout, behindText })}
      />
      {(Object.keys(sides) as (keyof typeof sides)[]).map((key) => (
        <WordField
          key={key}
          label={sides[key] + "侧环绕距离 (pt)"}
          type="number"
          step="any"
          min={0}
          value={String(distances[key])}
          onChange={(v) => {
            const next = { ...distances, [key]: Number(v) };
            setDistances(next);
            setLayout({ ...layout, distances: next });
          }}
        />
      ))}
    </>
  );
  const flip = (
    <>
      <WordFlag label="水平翻转" checked={flipH} onChange={setFlipH} />
      <WordFlag label="垂直翻转" checked={flipV} onChange={setFlipV} />
    </>
  );
  const paint = (
    <>
      {drawing?.kind !== "connector" && (
        <>
          <WordField
            label="形状填充"
            type="color"
            value={changes.fillColor ?? "#d9e2f3"}
            onChange={(fillColor) => setChanges({ ...changes, fillColor })}
          />
          <WordFlag
            label="无填充"
            checked={changes.fillColor === null}
            onChange={(clear) => setChanges({ ...changes, fillColor: clear ? null : "#d9e2f3" })}
          />
        </>
      )}
      <WordField
        label="轮廓颜色"
        type="color"
        value={changes.strokeColor ?? "#2f5496"}
        onChange={(strokeColor) => setChanges({ ...changes, strokeColor })}
      />
      <WordField
        label="轮廓宽度 (pt)"
        type="number"
        min={0}
        step="any"
        value={String(changes.strokeWidth ?? 1)}
        onChange={(v) => setChanges({ ...changes, strokeWidth: Number(v) })}
      />
      <WordFlag
        label="无轮廓"
        checked={changes.strokeColor === null}
        onChange={(clear) => setChanges({ ...changes, strokeColor: clear ? null : "#2f5496" })}
      />
    </>
  );
  return { anchor, paint, flip, changes, layout, flips: { flipH, flipV } };
}
