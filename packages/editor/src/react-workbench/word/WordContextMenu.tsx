import { useEffect, useRef, useState } from "react";
import type { ReactElement } from "react";
import type { WorkbenchContextMenuItem } from "../contracts.js";
import { OfficeMenu } from "../OfficeMenu.js";
import { wordV3DomPoint } from "../../editors/word/selection.js";
import { firstWordWorkbenchParagraph } from "./WordPanels.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";
export interface WordContextMenuProps {
  readonly runtime: WordWorkbenchRuntime;
}
export function WordContextMenu({
  runtime: r,
}: WordContextMenuProps): ReactElement | null {
  const contextEpoch = useRef(0);
  const resume = useRef<(() => void) | null>(null);
  const close = (): void => {
    resume.current?.();
    resume.current = null;
    setHit(null);
  };
  const [hit, setHit] = useState<{
    target: Element;
    image: boolean;
    drawing: string | undefined;
    native: boolean;
    x: number;
    y: number;
    epoch: number;
  } | null>(null);
  useEffect(() => {
    const e = r.editor,
      context = (event: MouseEvent): void => {
        if (event.shiftKey || e.input.composing) return;
        const target = event
          .composedPath()
          .find((v) => (v as Node).nodeType === 1) as Element | undefined;
        if (!target || !e.canvas.stage.contains(target)) return;
        resume.current?.();
        resume.current = e.input.suspendSelection();
        const native = !!target.closest("[data-word-native-object]"),
          img = target.closest<HTMLImageElement>("img[data-word-asset-sha256]");
        try {
          const objectId = target.closest<HTMLElement>("[data-sdk-word-object]")?.dataset.sdkWordObject;
          const drawing = objectId && e.session.getDrawings().find(d => d.nodeId === objectId);
          if (drawing) {
            if (img && !native && drawing.kind==="image" && drawing.layout.mode==="inline") e.selectInlineImage(img);
            if (!r.selectedDrawingIds.includes(drawing.nodeId)) r.drawing.select([drawing.nodeId]);
          } else if (img && !native) e.selectInlineImage(img);
          else if (target.closest("td,th")) {
            const cell = target.closest("td,th"),
              focus = e.selection.range?.focus;
            let point = wordV3DomPoint(e.canvas.stage, target, 0);
            if (!point) {
              const id = cell?.getAttribute("data-node-id");
              for (const chunkId of e.session.loadedChunkIds) {
                const node = id
                    ? e.session.getChunk(chunkId)?.nodes.get(id)
                    : undefined,
                  p = node ? firstWordWorkbenchParagraph(node) : undefined;
                if (p) {
                  point = { chunkId, nodeId: p.nodeId, offset: 0 };
                  break;
                }
              }
            }
            if (
              point &&
              (!focus ||
                e.getState().inTable?.cellNodeId !==
                  cell?.getAttribute("data-node-id"))
            ) {
              e.selection.set(point);
              e.changedSelection();
            }
          }
          e.input.restore();
          event.preventDefault();
          setHit({
            epoch: ++contextEpoch.current,
            target,
            image: !!img && !native,
            drawing: drawing && !(img && drawing.kind==="image" && drawing.layout.mode==="inline") ? drawing.kind : undefined,
            native,
            x: event.clientX,
            y: event.clientY,
          });
        } catch (error) {
          resume.current?.();
          resume.current = null;
          r.report(error);
        }
      };
    e.canvas.stage.addEventListener("contextmenu", context);
    return () => {
      e.canvas.stage.removeEventListener("contextmenu", context);
      resume.current?.();
      resume.current = null;
    };
  }, [r]);
  if (!hit) return null;
  const commands = new Map(r.commands().map(command=>[command.id,command]));
  const item = (id: string): WorkbenchContextMenuItem => {
    const state = commands.get(id);
    return {
      id,
      label: state?.label ?? id,
      enabled: !!state?.enabled && !(hit.native && id !== "copy"),
      ...(state?.reason ? { reason: state.reason } : {}),
      run: () => r.executeCommand(id),
    };
  };
  const items: WorkbenchContextMenuItem[] = hit.drawing
    ? [
        item("cut-drawings"), item("copy-drawings"), item("paste-drawings"), item("delete-drawings"), item("comment"),
        { separator: true },
        ...(hit.drawing === "chart" ? [{ ...item("drawing-properties"), label:"编辑图表…" }] : []),
        ...(["shape","textBox"].includes(hit.drawing) ? [item("edit-drawing-text")] : []),
        item("drawing-forward"), item("drawing-backward"), item("drawing-front"), item("drawing-back"),
        item("group-drawings"), item("ungroup-drawing"),
        ...(hit.drawing === "connector" ? [item("edit-connector")] : []),
        ...(hit.drawing === "image" ? [item("drawing-crop")] : []),
        { ...item("drawing-properties"), label:"设置对象格式…" }, item("selection-pane"),
      ]
    : hit.image
    ? [item("cut"), item("copy"), item("delete-image"),item("comment"), item("drawing-crop"), item("drawing-properties")]
    : [
        item("cut"),
        item("copy"),
        item("paste"),
        item("paste-merge"),
        item("paste-plain"),
        ...(r.pasteDrawings ? [item("paste-drawings")] : []),
        { separator: true },
        item("clear-format"),
        item("font-dialog"),
        item("paragraph-dialog"),
        item("ruby"), item("enclosed"), item("drop-cap"), item("paragraph-sort"),
        item("paste-special"),
        { separator: true },
        item("link"),
        item("comment"),
      ];
  if (!hit.drawing && !hit.image && hit.target.closest("td,th"))
    items.push(
      { separator: true },
      ...[
        "table-row-before",
        "table-row-after",
        "table-row-delete",
        "table-column-before",
        "table-column-after",
        "table-column-delete",
        "table-merge",
        "table-split",
        "table-split-table",
      ].map(item),
      { ...item("table-formula"), label:"插入公式…" },
      { ...item("table-to-text-dialog"), label:"表格转换成文本…" },
      { ...item("table-properties"), label:"表格属性…" },
    );
  for (const extension of r.config.contextMenuExtensions ?? [])
    items.push(
      ...extension({
        kind: "document",
        target: hit.target,
        mode: r.editor.mode,
        commands: r.commands(),
      }),
    );
  return (
    <OfficeMenu
      key={hit.epoch}
      open
      position={{ x: hit.x, y: hit.y }}
      label="Word 上下文菜单"
      items={items}
      onClose={close}
      onError={(error) => r.report(error)}
    />
  );
}
