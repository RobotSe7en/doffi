import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError } from "@doffi/core";
import type { WorkbookKernelSession } from "@doffi/core";
import type { WorkbookEditorController } from "../../editors/workbook/editor.js";
import { OfficeDialog } from "../OfficeDialog.js";
export interface WorkbookSheetDialogProps {
  readonly open: boolean;
  readonly onClose: () => void;
  readonly session: WorkbookKernelSession;
  readonly editor: WorkbookEditorController;
  readonly run: <T>(action: () => Promise<T>) => Promise<T>;
}
export function WorkbookSheetDialog(
  props: WorkbookSheetDialogProps,
): ReactElement | null {
  return props.open ? <SheetDraft {...props} /> : null;
}
function SheetDraft(props: WorkbookSheetDialogProps): ReactElement {
  const [shared] = useState(() => props.session.getStyles().workbook),
    [sheet, setSheet] = useState(props.editor.surface.sheetId),
    [action, setAction] = useState("properties"),
    [before, setBefore] = useState(""),
    [name, setName] = useState(
      shared.sheets.find((s) => s.sheetId === sheet)!.name,
    ),
    [visibility, setVisibility] = useState(
      (
        shared.sheets.find((s) => s.sheetId === sheet)!.metadata as unknown as {
          visibility?: string;
        }
      )?.visibility ?? "visible",
    ),
    [conflicts, setConflicts] = useState<
      readonly {
        readonly id: string;
        readonly label: string;
        readonly value: string;
      }[]
    >([]);
  const refresh = (source: string, kind: string): void => {
    setConflicts([]);
    const current = shared.sheets.find((s) => s.sheetId === source)!;
    let next = current.name;
    if (kind === "copy" || kind === "insert") {
      const base = kind === "copy" ? current.name : "Sheet";
      let serial = 2;
      do {
        const suffix = " (" + serial++ + ")";
        next = base.slice(0, 31 - suffix.length) + suffix;
      } while (
        shared.sheets.some((s) => s.name.toUpperCase() === next.toUpperCase())
      );
    }
    setName(next);
    setVisibility(
      (current.metadata as unknown as { visibility?: string })?.visibility ??
        "visible",
    );
  };
  const select = (
    label: string,
    value: string,
    choices: readonly (readonly [string, string])[],
    change: (next: string) => void,
    disabled = false,
  ): ReactElement => (
    <label>
      {label}
      <select
        aria-label={label}
        value={value}
        disabled={disabled}
        onChange={(event) => change(event.currentTarget.value)}
      >
        {choices.map(([v, title]) => (
          <option key={v} value={v}>
            {title}
          </option>
        ))}
      </select>
    </label>
  );
  return (
    <OfficeDialog
      open
      title="工作表管理"
      width="530px"
      onClose={props.onClose}
      restoreFocus={() => props.editor.surface.element.focus()}
      onSubmit={async () => {
        if (props.session.getStyles().workbook !== shared)
          throw new DocumentError(
            "RevisionConflict",
            "工作表目录已变化，请关闭后重新打开。",
          );
        await props.run(async () => {
          let added: string | undefined;
          if (action === "properties")
            await props.session.updateSheet(sheet, {
              name,
              visibility: visibility as "visible" | "hidden" | "veryHidden",
            });
          else if (action === "copy") {
            try {
              added = await props.session.copySheet(sheet, name, {
                ...(before ? { beforeSheetId: before } : {}),
                ...(conflicts.length
                  ? {
                      nameConflicts: conflicts.map((c) => ({
                        nameId: c.id,
                        name: c.value,
                      })),
                    }
                  : {}),
              });
            } catch (error) {
              if (error instanceof DocumentError) {
                const next = [...conflicts];
                for (const detail of error.details)
                  if (
                    detail.code === "copy-name-conflict" &&
                    typeof detail.path[0] === "string" &&
                    !next.some((c) => c.id === detail.path[0])
                  )
                    next.push({
                      id: detail.path[0],
                      label: "复制名称冲突：" + detail.message,
                      value: "",
                    });
                setConflicts(next);
              }
              throw error;
            }
          } else if (action === "insert")
            added = await props.session.addSheet(
              name,
              before ? { beforeSheetId: before } : {},
            );
          else if (action === "move")
            await props.session.moveSheet(sheet, before || undefined);
          else if (action === "remove") await props.editor.deleteSheet(sheet);
          if (added) await props.editor.setSheet(added);
          else {
            const visible = props.session
              .getStyles()
              .workbook.sheets.filter(
                (s) =>
                  !["hidden", "veryHidden"].includes(
                    (s.metadata as unknown as { visibility?: string })
                      ?.visibility ?? "visible",
                  ),
              );
            if (
              !visible.some(
                (s) => s.sheetId === props.editor.surface.sheetId,
              ) &&
              visible[0]
            )
              await props.editor.setSheet(visible[0].sheetId);
          }
        });
      }}
    >
      <div className="wb-dialog-grid">
        {select(
          "管理工作表",
          sheet,
          shared.sheets.map((s) => [s.sheetId, s.name] as const),
          (next) => {
            setSheet(next);
            refresh(next, action);
          },
        )}
        {select(
          "工作表操作",
          action,
          [
            ["properties", "名称与可见性"],
            ["copy", "复制工作表"],
            ["insert", "新建工作表"],
            ["move", "移动工作表"],
            ["remove", "删除工作表"],
          ],
          (next) => {
            setAction(next);
            refresh(sheet, next);
          },
        )}
        <label>
          工作表名称
          <input
            aria-label="工作表名称"
            maxLength={31}
            value={name}
            disabled={!["properties", "copy", "insert"].includes(action)}
            onChange={(event) => setName(event.currentTarget.value)}
          />
        </label>
        {select(
          "工作表可见性",
          visibility,
          [
            ["visible", "显示"],
            ["hidden", "隐藏"],
            ["veryHidden", "深度隐藏"],
          ],
          setVisibility,
          action !== "properties",
        )}
        {select(
          "放在工作表之前",
          before,
          [
            ["", "末尾"],
            ...shared.sheets.map((s) => [s.sheetId, s.name] as const),
          ],
          setBefore,
          !["copy", "insert", "move"].includes(action),
        )}
        {conflicts.map((conflict) => (
          <label key={conflict.id} data-copy-name-conflict="true">
            {conflict.label}
            <input
              aria-label={conflict.label}
              value={conflict.value}
              onChange={(event) => {
                const value = event.currentTarget.value;
                setConflicts((previous) =>
                  previous.map((c) =>
                    c.id === conflict.id ? { ...c, value } : c,
                  ),
                );
              }}
            />
          </label>
        ))}
      </div>
    </OfficeDialog>
  );
}
