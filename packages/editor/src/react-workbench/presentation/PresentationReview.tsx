import { useRef, useState, type ReactElement } from "react";
import type { PresentationRuntime } from "./presentation-runtime.js";
import type { SlideAnnotation, SlideChunkView, SuggestionHunk } from "@doffi/core";

export function proposalsAllowed(runtime: PresentationRuntime): boolean {
  return (
    runtime.editor.session.canEditDefinitions &&
    runtime.props.hostActions?.canEditPresentationDefinitions !== false
  );
}
export function ProposalRequest({
  runtime,
  view,
  unavailable,
}: {
  readonly runtime: PresentationRuntime;
  readonly view: SlideChunkView;
  readonly unavailable: boolean;
}): ReactElement | null {
  const request = runtime.props.hostActions?.onRequestPresentationProposal;
  const [scope, setScope] = useState<"slide" | "presentation">("slide");
  const [text, setText] = useState("");
  if (!request) return null;
  return (
    <fieldset disabled={unavailable}>
      <legend>请求宿主提案</legend>
      <label>
        请求范围
        <select value={scope} onChange={(e) => setScope(e.currentTarget.value as typeof scope)}>
          <option value="slide">当前页</option>
          <option value="presentation" disabled={!proposalsAllowed(runtime)}>
            整个演示文稿
          </option>
        </select>
      </label>
      <textarea
        aria-label="提案要求"
        placeholder={scope === "presentation" ? "例如 背景 #E8F1FF" : "例如 备注 讲稿内容 或 填充 #3464D8"}
        maxLength={32767}
        value={text}
        onChange={(e) => setText(e.currentTarget.value)}
      />
      <button
        type="button"
        disabled={!text.trim() || (scope === "presentation" && !proposalsAllowed(runtime))}
        onClick={() => {
          const query = text.trim();
          void runtime
            .run(async () => {
              if (
                (scope === "presentation" && !proposalsAllowed(runtime)) ||
                view.chunkId !== runtime.editor.stage.activeChunkId
              )
                return;
              await request({
                scope,
                chunkId: view.chunkId,
                nodeIds: scope === "slide" ? [...runtime.editor.selectedNodeIds] : [],
                instruction: query,
              });
              setText((old) => (old.trim() === query ? "" : old));
            })
            .catch(runtime.report);
        }}
      >
        请求提案
      </button>
    </fieldset>
  );
}
export function definitionReview(
  runtime: PresentationRuntime | null,
  hunk: SuggestionHunk,
): { blocked: boolean; label: string } | undefined {
  const result = runtime?.editor.session.reviewDefinition(hunk);
  if (!result || !runtime) return;
  const { edit, affectedPages, stale } = result;
  const p = runtime.editor.session.getStyles().presentation.metadata.presentation;
  const detail =
    edit.kind === "size"
      ? "尺寸 " + p.size.width + "×" + p.size.height + " → " + edit.size.width + "×" + edit.size.height
      : edit.kind === "background"
        ? "背景 → " + edit.background.kind
        : edit.kind === "theme"
          ? "主题 " +
            edit.themeId +
            " → " +
            Object.values(edit.colors ?? {})
              .concat(Object.values(edit.fonts ?? {}))
              .join(" / ")
          : edit.kind === "masterTheme"
            ? edit.masterId + " → " + edit.themeId
            : edit.kind === "notesTheme"
              ? edit.notesMasterId + " → " + edit.themeId
              : edit.kind === "layoutMaster"
                ? edit.layoutId + " → " + edit.masterId
                : edit.kind === "template"
                  ? edit.action + " " + edit.id
                  : edit.id + " → " + edit.type + " " + edit.text;
  return {
    blocked: stale || !result.allowed || !proposalsAllowed(runtime),
    label:
      detail +
      " · 影响 " +
      affectedPages.length +
      " 页 " +
      affectedPages.slice(0, 12).join("、") +
      (affectedPages.length > 12 ? "…" : "") +
      (stale ? "（定义已更新，请重新请求）" : proposalsAllowed(runtime) ? "" : "（无定义编辑权限）"),
  };
}
export function CommentActions({
  runtime,
  view,
  comment,
  disabled,
}: {
  readonly runtime: PresentationRuntime;
  readonly view: SlideChunkView;
  readonly comment: SlideAnnotation;
  readonly disabled: boolean;
}): ReactElement {
  const { editor } = runtime,
    { session } = editor,
    { annotationId: id } = comment;
  const [mode, setMode] = useState<"reply" | "edit" | null>(null);
  const input = useRef<HTMLTextAreaElement>(null);
  const apply = (work: () => Promise<unknown>) => void runtime.run(work).catch(runtime.report);
  return (
    <>
      {comment.replies?.map((reply) => (
        <blockquote key={reply.replyId}>
          {reply.author?.name} {reply.instruction ?? view.nodes.get(reply.bodyNodeId!)?.text}
        </blockquote>
      ))}
      <button type="button" disabled={runtime.unavailable()} onClick={() => editor.focusComment(id)}>
        定位批注
      </button>
      <button type="button" disabled={disabled} onClick={() => setMode("reply")}>
        回复
      </button>
      <button type="button" disabled={disabled} onClick={() => setMode("edit")}>
        编辑批注
      </button>
      <button
        type="button"
        disabled={disabled}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() =>
          apply(async () => {
            const anchor = await editor.commentAnchor();
            await session.updateAnnotation(view.chunkId, id, {
              anchor,
              status: comment.status === "needs_reanchor" ? "open" : comment.status,
            });
            editor.focusComment(id);
          })
        }
      >
        重新定位到所选内容
      </button>
      <button
        type="button"
        disabled={disabled}
        onClick={() => apply(() => session.removeAnnotation(view.chunkId, id))}
      >
        删除批注
      </button>
      {mode && (
        <div>
          <textarea
            key={mode}
            maxLength={32767}
            ref={input}
            aria-label={mode === "edit" ? "批注正文" : "回复内容"}
            defaultValue={mode === "edit" ? comment.body : ""}
          />
          <button
            type="button"
            disabled={disabled}
            onClick={() =>
              apply(async () => {
                const value = input.current?.value.trim();
                if (!value) return;
                if (mode === "edit") await session.updateAnnotation(view.chunkId, id, { body: value });
                else await session.replyToAnnotation(view.chunkId, id, value);
                setMode(null);
              })
            }
          >
            {mode === "edit" ? "保存修改" : "发送回复"}
          </button>
          <button type="button" onClick={() => setMode(null)}>
            取消
          </button>
        </div>
      )}
    </>
  );
}
