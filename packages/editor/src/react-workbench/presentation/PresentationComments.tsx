import { CommentActions, ProposalRequest, definitionReview } from "./PresentationReview.js";
import { useRef, useState, type ReactElement } from "react";
import type { SuggestionHunk } from "@doffi/core";
import type { PresentationRuntime } from "./presentation-runtime.js";
export function PresentationComments({runtime,unavailable,commentsOpen}:{readonly runtime: PresentationRuntime | null; readonly unavailable: boolean;readonly commentsOpen:boolean}): ReactElement {
  const commentDraft = useRef<HTMLTextAreaElement | null>(null), [draftText,setDraftText]=useState("");
  const state = runtime?.state, chunkId = state?.slides[state.activeSlideIndex]?.chunkId,
    view = runtime && chunkId ? runtime.editor.session.getSlide(chunkId) : undefined;
  const anchor = useRef<ReturnType<PresentationRuntime["editor"]["commentAnchor"]> | undefined>(undefined);
  const hostReview = !!runtime?.props.hostActions?.collaboration;
  const run = (work: () => void | Promise<unknown>, editing = true): void => {
    if (runtime) void runtime.run(work, editing).catch(runtime.report);
  };
  const suggestions =
      hostReview ? [] : view?.suggestions.filter((hunk) => hunk.status === "pending") ?? [],
    branches = new Map<string, SuggestionHunk[]>();
  for (const hunk of suggestions) {
    const values = branches.get(hunk.branchId) ?? [];
    values.push(hunk);
    branches.set(hunk.branchId, values);
  }
  const runs = runtime && !hostReview
    ? Object.entries(
        runtime.editor.session.getStyles().presentation.collaboration
          ?.agentRunChunks ?? {},
      ).filter(([, ids]) => !!view && ids.includes(view.chunkId))
    : [];
return (
        <section
          className="wb-ppt-comments"
          aria-label="批注抽屉"
          hidden={!commentsOpen}
        >
          <h2>本页批注</h2>
          {runtime && <div>
            <button type="button" onClick={()=>run(()=>runtime.editor.stepComment(-1),false)}>上一条批注</button>
            <button type="button" onClick={()=>run(()=>runtime.editor.stepComment(1),false)}>下一条批注</button>
          </div>}
          {state?.comments.map((annotation) => (
            <article
              key={annotation.annotationId}
              className="wb-ppt-comment"
              data-annotation-id={annotation.annotationId}
            >
              <p>{annotation.body}</p>
              {runtime && view && <CommentActions runtime={runtime} view={view} comment={annotation} disabled={unavailable} />}
              <small>
                {
                  {
                    open: "待处理",
                    resolved: "已解决",
                    closed: "已关闭",
                    needs_reanchor: "待重新定位",
                  }[annotation.status]
                }
              </small>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() => {
                  if (runtime && view)
                    run(() =>
                      runtime.editor.session.updateAnnotation(
                        view.chunkId,
                        annotation.annotationId,
                        {
                          status:
                            annotation.status === "resolved"
                              ? "open"
                              : "resolved",
                        },
                      ),
                    );
                }}
              >
                {annotation.status === "resolved" ? "重新打开批注" : "解决批注"}
              </button>
            </article>
          ))}
          {!state?.comments.length && <p>当前页没有批注。</p>}
          <textarea
            ref={commentDraft}
            onMouseDown={()=>{if(runtime) anchor.current=runtime.editor.commentAnchor();}}
            aria-label="新批注"
            maxLength={32767}
            placeholder="对所选对象或当前页添加批注…"
            disabled={unavailable}
            onInput={(event) => setDraftText(event.currentTarget.value)}
          />
          <button
            type="button"
            disabled={unavailable || !draftText.trim()}
            onClick={() => {
              const body = commentDraft.current?.value.trim(),
                snapshot = runtime?.editor.getState(),
                chunkId = snapshot?.slides[snapshot.activeSlideIndex]?.chunkId,
                view =
                  runtime && chunkId
                    ? runtime.editor.session.getSlide(chunkId)
                    : undefined;
              if (!body || !chunkId || !view || !runtime) return;
              const selected = anchor.current ?? runtime.editor.commentAnchor();
              run(async () => {
                await runtime.editor.session.addAnnotation(
                  chunkId,
                  await selected,
                  body,
                );
                if (commentDraft.current?.value.trim() === body) {
                  anchor.current = undefined;
                  commentDraft.current.value = "";
                  setDraftText("");
                }
              });
            }}
          >
            添加批注
          </button>
          <h2>协作建议</h2>
          {view && runtime && <ProposalRequest runtime={runtime} view={view} unavailable={unavailable} />}
          {Array.from(branches).map(([branch, hunks]) => (
            <article
              key={branch}
              className="wb-ppt-comment"
              data-branch-id={branch}
            >
              <h3>建议 {branch.slice(4)}</h3>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable || hunks.some(h=>definitionReview(runtime,h)?.blocked)}
                onClick={() =>
                  run(() =>
                    runtime?.editor.acceptBranch(branch as `sug:${string}`),
                  )
                }
              >
                接受整支建议
              </button>
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() =>
                  run(() =>
                    runtime?.editor.rejectBranch(branch as `sug:${string}`),
                  )
                }
              >
                拒绝整支建议
              </button>
              {hunks.map((hunk) => (
                <div key={hunk.hunkId} data-hunk-id={hunk.hunkId}>
                  {definitionReview(runtime,hunk)?.label ?? "文稿修改建议"}
                  <button
                    type="button"
                    data-ppt-edit-control=""
                    disabled={unavailable || !!definitionReview(runtime,hunk)?.blocked}
                    onClick={() => run(() => runtime?.editor.acceptHunk(hunk))}
                  >
                    接受建议
                  </button>
                  <button
                    type="button"
                    data-ppt-edit-control=""
                    disabled={unavailable}
                    onClick={() => run(() => runtime?.editor.rejectHunk(hunk))}
                  >
                    拒绝建议
                  </button>
                </div>
              ))}
            </article>
          ))}
          {runs.map(([id]) => (
            <div key={id}>
              Agent {id}
              <button
                type="button"
                data-ppt-edit-control=""
                disabled={unavailable}
                onClick={() => run(() => runtime?.editor.revertAgentRun(id))}
              >
                撤回本次直写
              </button>
            </div>
          ))}
          {!suggestions.length && !runs.length && <p>没有待审建议。</p>}
        </section>
);
}
