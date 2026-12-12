import { useRef, useState } from "react";
import type { ReactElement } from "react";
import type { CollaborationBranch, WorkbenchCollaboration } from "./contracts.js";
import { OfficeDockedPane } from "./OfficeDockedPane.js";
import { OfficeIcon } from "./icons.js";

export interface CollaborationDrawerProps {
  readonly collaboration: WorkbenchCollaboration;
  readonly disabled?: boolean;
  readonly onClose: () => void;
  readonly onError?: (reason: unknown) => void;
}

function BranchReview({ branch, disabled, review }: {
  branch: CollaborationBranch;
  disabled: boolean;
  review: (accept: boolean, ids: readonly string[]) => void;
}): ReactElement {
  const [checked, setChecked] = useState<ReadonlySet<string>>(new Set());
  const available = branch.hunks.filter(h => !h.disabledReason).map(h => h.hunkId);
  const ids = available.filter(id => checked.has(id));
  const locked = disabled || !branch.canReview;
  return (
    <fieldset disabled={locked}>
      <legend>{branch.label}</legend>
      <div>{branch.scope} · {branch.canReview ? "可审阅" : "只读"}</div>
      {!!branch.affectedPages?.length && <div>影响页 {branch.affectedPages.join("、")}</div>}
      <label className="office-checkbox-label">
        <input type="checkbox" disabled={!available.length}
          checked={!!ids.length && ids.length === available.length}
          aria-checked={ids.length && ids.length < available.length ? "mixed" : !!ids.length}
          onChange={e => setChecked(new Set(e.target.checked ? available : []))} />
        选择本分支全部可审阅建议
      </label>
      {branch.hunks.map(hunk => (
        <label key={hunk.hunkId} className="office-checkbox-label" title={hunk.disabledReason}>
          <input type="checkbox" disabled={!!hunk.disabledReason}
            checked={!hunk.disabledReason && checked.has(hunk.hunkId)}
            onChange={e => {
              const next = new Set(checked);
              if (e.target.checked) next.add(hunk.hunkId);
              else next.delete(hunk.hunkId);
              setChecked(next);
            }} />
          {hunk.label}{hunk.disabledReason && " · " + hunk.disabledReason}
        </label>
      ))}
      <button type="button" disabled={!ids.length} onClick={() => review(true, ids)}>接受所选</button>
      <button type="button" disabled={!ids.length} onClick={() => review(false, ids)}>拒绝所选</button>
    </fieldset>
  );
}

export function CollaborationDrawer({ collaboration, disabled, onClose, onError }: CollaborationDrawerProps): ReactElement {
  const [busy, setBusy] = useState(false), [error, setError] = useState("");
  const active = useRef(false);
  const invoke = async (action: () => Promise<void>): Promise<void> => {
    if (disabled || active.current) return;
    active.current = true;
    setBusy(true); setError("");
    try { await action(); }
    catch (reason) { setError(reason instanceof Error ? reason.message : "协作操作失败"); onError?.(reason); }
    finally { active.current = false; setBusy(false); }
  };
  return (
    <OfficeDockedPane open title="协作审阅" onClose={onClose} width="320px">
      <div className="wb-collaboration" aria-busy={busy}>
        {!collaboration.branches.length && <p>没有待审建议</p>}
        {collaboration.branches.map(branch => (
          <BranchReview key={branch.branchId} branch={branch}
            disabled={!!disabled || busy || !collaboration.onReview}
            review={(accept, ids) => void invoke(() => collaboration.onReview!(branch.branchId, accept, ids))} />
        ))}
        {collaboration.runs?.map(run => (
          <button type="button" key={run.agentRunId}
            disabled={disabled || busy || !run.canRevert || !collaboration.onRevertAgentRun}
            onClick={() => void invoke(() => collaboration.onRevertAgentRun!(run.agentRunId))}>
            <OfficeIcon name="revertRun" size={16} /> 撤回任务「{run.label}」
          </button>
        ))}
        {error && <div role="alert">{error}</div>}
      </div>
    </OfficeDockedPane>
  );
}
