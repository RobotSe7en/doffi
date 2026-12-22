import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError, workbookSeriesUnit } from "@doffi/core";
import type {
  WorkbookKernelSession,
  WorkbookRange,
  WorkbookV3FillOptions,
} from "@doffi/core";
import type { WorkbookEditorController } from "../../editors/workbook/editor.js";
import { OfficeDialog } from "../OfficeDialog.js";
export interface WorkbookFillSeriesDialogProps {
  readonly open: boolean;
  readonly onClose: () => void;
  readonly session: WorkbookKernelSession;
  readonly editor: WorkbookEditorController;
  readonly run: <T>(action: () => Promise<T>) => Promise<T>;
  readonly format: WorkbookV3FillOptions["format"];
}
export function WorkbookFillSeriesDialog(
  props: WorkbookFillSeriesDialogProps,
): ReactElement | null {
  return props.open ? <SeriesDraft {...props} /> : null;
}
function SeriesDraft(props: WorkbookFillSeriesDialogProps): ReactElement {
  const [source] = useState(() => {
      const range = props.editor.selectionRanges()[0]!,
        revision = props.session.previewRevision,
        merges =
          (
            props.session
              .getStyles()
              .workbook.sheets.find((sheet) => sheet.sheetId === range.sheetId)
              ?.metadata as unknown as { merges?: readonly WorkbookRange[] }
          )?.merges ?? [];
      return { range, revision, merges };
    }),
    [axis, setAxis] = useState<"row" | "column">(
      source.range.from.column === source.range.to.column ||
        source.merges.some(
          (merge) =>
            merge.from.row === source.range.from.row &&
            merge.from.column === source.range.from.column &&
            merge.to.column === source.range.to.column,
        )
        ? "row"
        : "column",
    ),
    [count, setCount] = useState("2");
  return (
    <OfficeDialog
      open
      title="数列填充"
      onClose={props.onClose}
      restoreFocus={() => props.editor.surface.element.focus()}
      onSubmit={() =>
        props.run(async () => {
          if (source.revision !== props.session.previewRevision)
            throw new DocumentError("RevisionConflict", "数列来源已变化。");
          const seed = {
              from: { ...source.range.from },
              to: { ...source.range.to },
            },
            unit = workbookSeriesUnit(source.range, source.merges, axis);
          seed.to[axis] = seed.from[axis] + unit * Number(count) - 1;
          if (seed.to[axis] > source.range.to[axis])
            throw new DocumentError("InvalidOperation", "种子数量超出选区。");
          await props.editor.fill(seed, source.range, {
            mode: "series",
            axis,
            ...(props.format === undefined ? {} : { format: props.format }),
          });
        })
      }
    >
      <select
        aria-label="数列方向"
        value={axis}
        onChange={(event) =>
          setAxis(event.currentTarget.value as "row" | "column")
        }
      >
        <option value="row">按列向下</option>
        <option value="column">按行向右</option>
      </select>
      <label>
        种子逻辑单元格数量
        <input
          type="number"
          min={1}
          max={1024}
          step={1}
          aria-label="数列种子逻辑单元格数量"
          value={count}
          onChange={(event) => setCount(event.currentTarget.value)}
        />
      </label>
    </OfficeDialog>
  );
}
