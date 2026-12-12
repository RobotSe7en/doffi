import { useState, type ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
import type { WorkbenchCommandSpec } from "../command-registry.js";
import type { OfficeIconName } from "../icons.js";
import { WordMenuButton } from "./WordHomeTab.js";
import { wordOptions, WordField } from "./WordFields.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { changeDrawingOrder } from "./WordDrawingPanel.js";
import { wordParityPoint } from "./word-parity-targets.js";

type Props = { runtime: WordWorkbenchRuntime };
type MenuProps = Props & { label: string; icon: OfficeIconName; large: boolean };

export function wordDrawingActions(r: WordWorkbenchRuntime): readonly WorkbenchCommandSpec[] {
  const has = () => r.selectedDrawingIds.length > 0;
  const toggle = (mode: "crop" | "region") => {
    r.drawing.tools.toggle(mode);
    r.refresh();
  };
  return [
    {
      id: "insert-text-box",
      label: "文本框",
      editing: true,
      enabled: () => !!r.state.selection,
      run: () => r.openDialog("insert-text-box"),
    },
    {
      id: "insert-connector",
      label: "连接线",
      editing: true,
      enabled: () => !!r.state.selection,
      run: () => r.openDialog("insert-connector"),
    },
    {
      id: "edit-connector",
      label: "连接线端点",
      editing: true,
      enabled: () =>
        r.selectedDrawingIds.length === 1 &&
        r.editor.session
          .getDrawings()
          .some((item) => item.nodeId === r.selectedDrawingIds[0] && item.kind === "connector"),
      run: () => r.openDialog("edit-connector"),
    },
    {
      id: "drawing-front",
      label: "置于顶层",
      editing: true,
      enabled: () => r.selectedDrawingIds.length === 1,
      run: () => changeDrawingOrder(r, "front"),
    },
    {
      id: "drawing-back",
      label: "置于底层",
      editing: true,
      enabled: () => r.selectedDrawingIds.length === 1,
      run: () => changeDrawingOrder(r, "back"),
    },
    { id: "drawing-rotate", label: "旋转", editing: true, enabled: has, run: () => r.openDialog("drawing-properties") },
    { id: "drawing-align", label: "对齐", editing: true, enabled: has, run: () => r.openDialog("drawing-properties") },
    {
      id: "drawing-crop",
      label: "裁剪",
      editing: true,
      enabled: () =>
        r.selectedDrawingIds.length === 1 &&
        r.editor.session.getDrawings().some((item) => item.nodeId === r.selectedDrawingIds[0] && item.kind === "image"),
      active: () => r.drawing.tools.cropMode,
      run: () => toggle("crop"),
    },
    { id: "drawing-region", label: "选择区域", active: () => r.drawing.tools.regionMode, run: () => toggle("region") },
  ];
}
export function DrawingRotateMenu(props: MenuProps): ReactElement {
  const r = props.runtime;
  return (
    <WordMenuButton
      {...props}
      commandId="drawing-rotate"
      items={() => [
        ...(["向右旋转 90°", "向左旋转 90°", "水平翻转", "垂直翻转"] as const).map((label, index) => ({
          label,
          run: () =>
            r.run(async () => {
              const ids = new Set(r.drawing.selectedRoots());
              const edits = r.editor.session
                .getDrawings()
                .filter((d) => ids.has(d.nodeId))
                .map((d) => {
                  const g = d.geometry;
                  return {
                    nodeId: d.nodeId,
                    changes: {
                      geometry: {
                        ...g,
                        ...(index < 2
                          ? { rotation: (g.rotation + (index === 0 ? 90 : 270)) % 360 }
                          : index === 2
                            ? { flipH: !g.flipH }
                            : { flipV: !g.flipV }),
                      },
                    },
                  };
                });
              await r.editor.session.updateDrawings(edits);
            }),
        })),
        { label: "其他旋转选项…", run: () => r.openDialog("drawing-properties") },
      ]}
    />
  );
}

export function DrawingAlignMenu(props: MenuProps): ReactElement {
  const r = props.runtime;
  return (
    <WordMenuButton
      {...props}
      commandId="drawing-align"
      items={() =>
        (["左对齐", "水平居中", "右对齐", "顶端对齐", "垂直居中", "底端对齐", "横向分布", "纵向分布"] as const).map(
          (label, index) => ({
            label,
            enabled: index < 6 || r.selectedDrawingIds.length >= 3,
            run: () =>
              r.run(() =>
                r.drawing.arrange(
                  index < 3 || index === 6 ? "x" : "y",
                  index >= 6 ? "distribute" : (["start", "middle", "end"] as const)[index % 3]!,
                ),
              ),
          }),
        )
      }
    />
  );
}
export function InsertTextBoxDialog({ runtime: r }: Props): ReactElement {
  const [text, setText] = useState(""),
    [width, setWidth] = useState("180"),
    [height, setHeight] = useState("72");
  return (
    <WordDialogFrame
      runtime={r}
      title="插入文本框"
      slot="insert-text-box"
      onSubmit={async () => {
        const point = wordParityPoint(r);
        const id = await r.editor.session.insertWordDrawing(point, point.offset, {
          geometry: {
            x: 36,
            y: 24,
            width: Number(width),
            height: Number(height),
            rotation: 0,
            flipH: false,
            flipV: false,
          },
          layout: { mode: "floating", horizontal: "column", vertical: "paragraph", wrap: "square" },
          object: { kind: "textBox", text },
        });
        r.drawing.select([id]);
      }}
    >
      <label>
        文本框内容
        <textarea aria-label="文本框内容" value={text} onChange={(event) => setText(event.currentTarget.value)} />
      </label>
      <WordField label="文本框宽度 (pt)" type="number" min={1} value={width} onChange={setWidth} required />
      <WordField label="文本框高度 (pt)" type="number" min={1} value={height} onChange={setHeight} required />
    </WordDialogFrame>
  );
}

export function ConnectorDialog({ runtime: r }: Props): ReactElement {
  const session = r.editor.session,
    point = wordParityPoint(r),
    drawings = session.getDrawings(),
    selected = r.selectedDrawingIds;
  const current =
    r.dialog === "edit-connector"
      ? drawings.find((d) => d.nodeId === selected[0] && d.kind === "connector")
      : undefined;
  const existing = current?.kind === "connector" ? current.connector : undefined;
  const root = current?.nodeId ?? selected[0];
  const owner = root && session.getDrawingDirectory().find((d) => d.nodeId === root);
  const chunkId = owner ? owner.chunkId : point.chunkId;
  const view = session.getChunk(chunkId);
  const paragraph =
    (root &&
      view &&
      [...view.nodes.values()].find((node) =>
        node.runs?.some((run) => run.embed?.source.attributes["data-node-id"] === root),
      )) ||
    view?.nodes.get(point.nodeId);
  const local = new Set(paragraph?.runs?.map((run) => run.embed?.source.attributes["data-node-id"]));
  const targets = drawings.filter(
    (d) =>
      local.has(d.nodeId) &&
      d.kind !== "connector" &&
      d.layout.mode === "floating" &&
      !d.layout.alignH &&
      !d.layout.alignV,
  );
  const [routing, setRouting] = useState(existing?.routing ?? "straight");
  const [start, setStart] = useState(
    existing?.startNodeId ?? (current ? "" : (targets.find((d) => d.nodeId === selected[0])?.nodeId ?? "")),
  );
  const [end, setEnd] = useState(
    existing?.endNodeId ?? (current ? "" : (targets.find((d) => d.nodeId === selected[1])?.nodeId ?? "")),
  );
  const [a, setA] = useState(String(existing?.startSite ?? 3)),
    [b, setB] = useState(String(existing?.endSite ?? 1));
  const submit = async () => {
    const connector = {
      routing,
      ...(start ? { startNodeId: start, startSite: Number(a) } : {}),
      ...(end ? { endNodeId: end, endSite: Number(b) } : {}),
    };
    if (current) {
      await session.updateDrawing(current.nodeId, { connector });
      return;
    }
    if (!paragraph) throw new DocumentError("InvalidOperation", "请先选择一个段落。");
    const reference = targets.find((target) => target.nodeId === (start || end))?.layout;
    const id = await session.insertWordDrawing(
      { chunkId, nodeId: paragraph.nodeId },
      point.nodeId === paragraph.nodeId ? point.offset : 0,
      {
        geometry: { x: 72, y: 48, width: 126, height: 50, rotation: 0, flipH: false, flipV: false },
        layout: {
          mode: "floating",
          wrap: "none",
          horizontal: reference?.horizontal ?? "column",
          vertical: reference?.vertical ?? "paragraph",
        },
        object: { kind: "connector", connector },
      },
    );
    r.drawing.select([id]);
  };
  const options = () =>
    wordOptions([
      ["", "不绑定"],
      ...targets.map((target, index): [string, string] => [target.nodeId, target.name || "对象 " + (index + 1)]),
    ]);
  const sites = () =>
    wordOptions([
      ["0", "顶部"],
      ["1", "左侧"],
      ["2", "底部"],
      ["3", "右侧"],
    ]);
  return (
    <WordDialogFrame runtime={r} slot={r.dialog!} title={current ? "连接线端点" : "插入连接线"} onSubmit={submit}>
      <WordField label="连接线类型" value={routing} onChange={(value) => setRouting(value as typeof routing)}>
        {wordOptions([
          ["straight", "直线"],
          ["elbow", "肘形"],
        ])}
      </WordField>
      <WordField label="起点对象" value={start} onChange={setStart}>
        {options()}
      </WordField>
      <WordField label="起点位置" value={a} onChange={setA} disabled={!start}>
        {sites()}
      </WordField>
      <WordField label="终点对象" value={end} onChange={setEnd}>
        {options()}
      </WordField>
      <WordField label="终点位置" value={b} onChange={setB} disabled={!end}>
        {sites()}
      </WordField>
      <p>可绑定同一段落中使用相同位置参考的浮动对象。</p>
    </WordDialogFrame>
  );
}

