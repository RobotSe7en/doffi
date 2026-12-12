import { useState, useRef, type ReactElement } from "react";
import type { WordNodeView } from "@doffi/core";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

export function OutlineArranger({
  runtime: r,
}: {
  readonly runtime: WordWorkbenchRuntime;
}): ReactElement {
  const [collapsed, setCollapsed] = useState<ReadonlySet<string>>(
      () => new Set(),
    ),
    [limit, setLimit] = useState(200),
    entries: { chunkId: string; node: WordNodeView; level: number | null }[] =
      [];
  const drag = useRef<(typeof entries)[number] | null>(null);
  const {
    session,
    canvas: { layout },
  } = r.editor;
  const resident = session.loadedChunkIds
    .filter((id) => layout.hasChunk(id))
    .sort((a, b) => layout.chunkTop(a) - layout.chunkTop(b));
  for (const chunkId of resident) {
    const visit = (node: WordNodeView): void => {
      if (
        node.attributes["data-office-story"] &&
        node.attributes["data-office-story"] !== "main"
      )
        return;
      if (node.text !== undefined) {
        const explicit = node.attributes["data-word-outline-level"],
          level =
            explicit === undefined
              ? /^h[1-6]$/.test(node.tagName)
                ? Number(node.tagName[1])
                : null
              : explicit === "9"
                ? null
                : Number(explicit) + 1;
        entries.push({ chunkId, node, level });
      } else if (node.kind !== "table") node.children.forEach(visit);
    };
    r.editor.session.getChunk(chunkId)?.blocks.forEach(visit);
  }
  let hiddenBelow: number | undefined;
  const visible = entries.filter((entry) => {
    if (hiddenBelow !== undefined) {
      if (entry.level !== null && entry.level <= hiddenBelow)
        hiddenBelow = undefined;
      else return false;
    }
    if (entry.level !== null && collapsed.has(entry.node.nodeId))
      hiddenBelow = entry.level;
    return true;
  });
  const run = (work: () => Promise<unknown>): void => {
    void r.run(work).catch((error) => r.report(error));
  };
  return (
    <aside className="wb-word-outline" role="region" aria-label="大纲编排视图">
      <div className="wb-word-panel-heading">
        <h2>大纲视图</h2>
        <button
          type="button"
          onClick={() => {
            r.outlineArrange = false;
            r.refresh();
          }}
        >
          关闭大纲视图
        </button>
      </div>
      {visible.slice(0, limit).map((entry) => {
        const { chunkId, node, level } = entry,
          at = entries.indexOf(entry),
          next = entries[at + 1],
          children =
            level !== null &&
            next &&
            (next.level === null || next.level > level),
          target = { chunkId, nodeId: node.nodeId };
        return (
          <div
            key={chunkId + ":" + node.nodeId}
            data-outline-node={node.nodeId}
            draggable={r.editor.editable && level !== null}
            onDragStart={(event) => {
              drag.current = entry;
              event.dataTransfer.effectAllowed = "move";
              event.dataTransfer.setData("text/plain", node.text ?? "");
            }}
            onDragEnd={() => {
              drag.current = null;
            }}
            onDragOver={(event) => {
              if (
                drag.current?.chunkId === chunkId &&
                level === drag.current.level
              ) {
                event.preventDefault();
                event.dataTransfer.dropEffect = "move";
              }
            }}
            onDrop={(event) => {
              const from = drag.current;
              if (
                !from ||
                !r.editor.editable ||
                level === null ||
                from.level !== level ||
                from.chunkId !== chunkId
              )
                return;
              event.preventDefault();
              drag.current = null;
              if (from.node.nodeId !== node.nodeId)
                run(() =>
                  session.moveOutlineHeading(
                    { chunkId, nodeId: from.node.nodeId },
                    { to: target },
                  ),
                );
            }}
            style={{ paddingLeft: level === null ? 18 : (level - 1) * 12 }}
          >
            <button
              type="button"
              aria-label={collapsed.has(node.nodeId) ? "展开章节" : "折叠章节"}
              disabled={!children}
              onClick={() =>
                setCollapsed((old) => {
                  const next = new Set(old);
                  if (next.has(node.nodeId)) next.delete(node.nodeId);
                  else next.add(node.nodeId);
                  return next;
                })
              }
            >
              {children ? (collapsed.has(node.nodeId) ? "▸" : "▾") : "•"}
            </button>
            <button
              type="button"
              onClick={() =>
                void r.editor.canvas.jumpToNode(node.nodeId, chunkId)
              }
            >
              {(level === null ? "[正文] " : "[H" + level + "] ") +
                (node.text?.slice(0, 60) || "（空段落）")}
            </button>
            <button
              type="button"
              aria-label="升级"
              disabled={!r.editor.editable || level === 1}
              onClick={() =>
                run(() =>
                  r.editor.session.setParagraphProperties(target, {
                    outlineLevel: level === null ? 0 : Math.max(0, level - 2),
                  }),
                )
              }
            >
              ←
            </button>
            <button
              type="button"
              aria-label="降级"
              disabled={!r.editor.editable || level === 9}
              onClick={() =>
                run(() =>
                  r.editor.session.setParagraphProperties(target, {
                    outlineLevel: level === null ? 0 : Math.min(8, level),
                  }),
                )
              }
            >
              →
            </button>
            <button
              type="button"
              aria-label="降为正文"
              disabled={!r.editor.editable || level === null}
              onClick={() =>
                run(() =>
                  r.editor.session.setParagraphProperties(target, {
                    outlineLevel: null,
                  }),
                )
              }
            >
              正文
            </button>
            <button
              type="button"
              aria-label="上移"
              disabled={!r.editor.editable || level === null || at === 0}
              onClick={() =>
                run(() => r.editor.session.moveOutlineHeading(target, "up"))
              }
            >
              ↑
            </button>
            <button
              type="button"
              aria-label="下移"
              disabled={
                !r.editor.editable ||
                level === null ||
                at === entries.length - 1
              }
              onClick={() =>
                run(() => r.editor.session.moveOutlineHeading(target, "down"))
              }
            >
              ↓
            </button>
          </div>
        );
      })}
      {visible.length > limit && (
        <button type="button" onClick={() => setLimit(limit + 200)}>
          更多条目
        </button>
      )}
    </aside>
  );
}
