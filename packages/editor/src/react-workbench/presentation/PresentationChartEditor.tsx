import { memo, useEffect, useRef, useState, type ReactElement, type NamedExoticComponent } from "react";
import { createOpaqueId, DocumentError, PresentationDataSetSchema, type PresentationMetadata } from "@doffi/core";
import type { PresentationEditorController, PresentationV3EditorState } from "../../editors/presentation/index.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
type ChartData = Omit<PresentationMetadata["dataSets"][number], "dataSetId">;
export interface ChartSource {
  readonly version: string | null;
  readonly chunkId: string;
  readonly chart: PresentationMetadata["charts"][number];
  readonly data: PresentationMetadata["dataSets"][number];
}
export function source(
  editor: PresentationEditorController,
  state: PresentationV3EditorState = editor.getState(),
): ChartSource | undefined {
  const chunkId = state.slides[state.activeSlideIndex]?.chunkId,
    view = chunkId ? editor.session.getSlide(chunkId) : undefined;
  if (!chunkId || !view || state.selectedObjects.length !== 1) return;
  const chart = (view.records.charts as unknown as PresentationMetadata["charts"] | undefined)?.find(
      (item) => item.nodeId === state.selectedObjects[0]?.nodeId,
    ),
    data = (view.records.dataSets as unknown as PresentationMetadata["dataSets"] | undefined)?.find(
      (item) => item.dataSetId === chart?.dataSetId,
    );
  return chart && data
    ? { chunkId, chart, data, version: view.chartDataVersions?.get(data.dataSetId) ?? null }
    : undefined;
}
function validateChart(raw: unknown, current: ChartSource): ChartData {
  if (!raw || typeof raw !== "object" || Array.isArray(raw))
    throw new DocumentError("InvalidOperation", "图表数据应为 categories 与 series 对象。");
  const parsed = PresentationDataSetSchema.parse({
    ...raw,
    dataSetId: current.data.dataSetId,
  });
  if (
    !parsed.categories.length ||
    !parsed.series.length ||
    parsed.categories.length * parsed.series.length > 10000
  )
    throw new DocumentError("ResourceLimitExceeded", "图表数据需包含分类和系列，且不超过 10000 个数值。");
  if (parsed.series.some((series) => series.values.length !== parsed.categories.length))
    throw new DocumentError("InvalidOperation", "每个系列的数值个数必须与分类一致。");
  if (
    current.chart.kind === "pie" &&
    (parsed.series.length !== 1 || parsed.series[0]!.values.some((value) => value !== null && value < 0))
  )
    throw new DocumentError("InvalidOperation", "饼图须为单系列非负数值。");
  return { categories: parsed.categories, series: parsed.series };
}
function cloneData(data: ChartData): ChartData {
  return {
    categories: [...data.categories],
    series: data.series.map((series) => ({
      ...series,
      values: [...series.values],
    })),
  };
}
interface ChartFormProps {
  readonly current: ChartSource;
  readonly runtime: PresentationRuntime;
  readonly disabled: boolean;
  readonly includeApply: boolean;
  readonly submitRef?: { current: (() => Promise<void>) | null };
}
// Worker projections may return fresh objects after an unrelated edit. Only
// the selected chart's data register or editing context can change this grid.
export const ChartForm: NamedExoticComponent<ChartFormProps> = memo(
  ChartDataForm,
  (a, b) =>
    a.current.chunkId === b.current.chunkId &&
    a.current.chart.chartId === b.current.chart.chartId &&
    a.current.chart.kind === b.current.chart.kind &&
    a.current.data.dataSetId === b.current.data.dataSetId &&
    a.current.version === b.current.version &&
    a.runtime === b.runtime &&
    a.submitRef === b.submitRef &&
    a.disabled === b.disabled &&
    a.includeApply === b.includeApply,
);
function ChartDataForm(props: ChartFormProps): ReactElement {
  const [draft] = useState(() => ({ current: cloneData(props.current.data) })),
    dirty = useRef(false),
    changes = useRef(0),
    base = useRef(props.current.version),
    advanced = useRef<HTMLDetailsElement>(null),
    json = useRef<HTMLTextAreaElement>(null),
    jsonEdited = useRef(false),
    jsonStale = useRef(true),
    [, redraw] = useState(0),
    [conflict, setConflict] = useState(false),
    [gridVersion, setGridVersion] = useState(0),
    latest = useRef(props);
  latest.current = props;
  const syncJSON = (): void => {
    if (!advanced.current?.open || !json.current || !jsonStale.current || jsonEdited.current) return;
    json.current.value = JSON.stringify(draft.current, null, 2);
    jsonStale.current = false;
  };
  const load = (current: ChartSource): void => {
    base.current = current.version;
    dirty.current = false;
    jsonEdited.current = false;
    jsonStale.current = true;
    draft.current = cloneData(current.data);
    syncJSON();
    setConflict(false);
    setGridVersion((value) => value + 1);
  };
  useEffect(() => {
    if (base.current === props.current.version) setConflict(false);
    else if (dirty.current) setConflict(true);
    else load(props.current);
  }, [props.current.version]);
  const submit = async (): Promise<void> => {
    const config = latest.current;
    if (config.disabled) throw new DocumentError("InvalidOperation", "当前不能修改图表数据。");
    const version = base.current,
      submitted = changes.current;
    const data = validateChart(
      jsonEdited.current ? JSON.parse(json.current!.value) : draft.current,
      config.current,
    );
    await config.runtime.run(async () => {
      const current = source(config.runtime.editor);
      if (
        !current ||
        current.chunkId !== config.current.chunkId ||
        current.chart.chartId !== config.current.chart.chartId ||
        current.data.dataSetId !== config.current.data.dataSetId
      )
        throw new DocumentError("RevisionConflict", "图表数据编辑期间选区已改变。");
      await config.runtime.editor.session.setChartData(current.chunkId, current.chart.chartId, data, {
        expectedDataVersion: version,
      });
      const view = config.runtime.editor.session.getSlide(current.chunkId);
      base.current = view?.chartDataVersions?.get(current.data.dataSetId) ?? null;
      setConflict(false);
      if (changes.current === submitted) {
        dirty.current = false;
        if (jsonEdited.current) {
          draft.current = data;
          jsonEdited.current = false;
          setGridVersion((value) => value + 1);
        }
      }
    });
  };
  if (props.submitRef) props.submitRef.current = submit;
  const editedGrid = (): void => {
    changes.current++;
    dirty.current = true;
    jsonEdited.current = false;
    jsonStale.current = true;
  };
  const edit = (change: (next: ChartData) => void): void => {
    if (props.disabled) return;
    change(draft.current);
    editedGrid();
    syncJSON();
    redraw((value) => value + 1);
  };
  const field = (label: string, value: string, change: (value: string) => void, type = "text"): ReactElement => (
    <input
      aria-label={label}
      type={type}
      defaultValue={value}
      disabled={props.disabled}
      onInput={(event) => {
        change(event.currentTarget.value);
        editedGrid();
      }}
      onBlur={syncJSON}
    />
  );
  return (
    <section data-doffi-chart-data="">
      <h2>图表数据</h2>
      {conflict && (
        <div role="status" data-chart-conflict="">
          图表数据已更新。已保留本地草稿，重新载入将丢弃草稿。
          <button type="button" onClick={() => load(props.current)}>
            重新载入图表数据
          </button>
        </div>
      )}
      <div className="wb-ppt-chart-grid">
        <table key={gridVersion}>
          <thead>
            <tr>
              <th>分类</th>
              {draft.current.series.slice(0, 8).map((series, i) => (
                <th key={series.seriesId}>
                  {field(`图表系列 ${i + 1} 名称`, series.name, (value) => {
                    draft.current.series[i]!.name = value;
                  })}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {draft.current.categories.slice(0, 80).map((value, row) => (
              <tr key={row}>
                <td>
                  {field(`图表分类 ${row + 1}`, value, (next) => {
                    draft.current.categories[row] = next;
                  })}
                </td>
                {draft.current.series.slice(0, 8).map((series, column) => (
                  <td key={series.seriesId}>
                    {field(
                      `图表系列 ${column + 1} 数值 ${row + 1}`,
                      series.values[row] === null || series.values[row] === undefined
                        ? ""
                        : String(series.values[row]),
                      (next) => {
                        draft.current.series[column]!.values[row] = next === "" ? null : Number(next);
                      },
                      "number",
                    )}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
        {(draft.current.categories.length > 80 || draft.current.series.length > 8) && (
          <p className="wb-ppt-muted">表格显示前 80 项分类与 8 个系列；完整数据可在高级编辑中修改。</p>
        )}
      </div>
      <div className="wb-ppt-chart-tools">
        <button
          type="button"
          disabled={props.disabled}
          onClick={() =>
            edit((next) => {
              if ((next.categories.length + 1) * next.series.length > 10000) return;
              next.categories.push("分类 " + (next.categories.length + 1));
              next.series.forEach((series) => series.values.push(null));
            })
          }
        >
          添加分类
        </button>
        <button
          type="button"
          disabled={props.disabled || draft.current.categories.length <= 1}
          onClick={() =>
            edit((next) => {
              next.categories.pop();
              next.series.forEach((series) => series.values.pop());
            })
          }
        >
          删除最后分类
        </button>
        <button
          type="button"
          disabled={
            props.disabled ||
            props.current.chart.kind === "pie" ||
            draft.current.categories.length * (draft.current.series.length + 1) > 10000
          }
          onClick={() =>
            edit((next) => {
              next.series.push({
                seriesId: "series-" + createOpaqueId(),
                name: "系列 " + (next.series.length + 1),
                values: next.categories.map(() => null),
              });
            })
          }
        >
          添加系列
        </button>
        <button
          type="button"
          disabled={props.disabled || draft.current.series.length <= 1}
          onClick={() =>
            edit((next) => {
              next.series.pop();
            })
          }
        >
          删除最后系列
        </button>
      </div>
      {props.includeApply && (
        <button
          type="button"
          disabled={props.disabled}
          onClick={() => {
            void submit().catch(props.runtime.report);
          }}
        >
          应用图表数据
        </button>
      )}
      <details ref={advanced} onToggle={syncJSON}>
        <summary>高级数据 JSON</summary>
        <textarea
          ref={json}
          className="wb-ppt-chart-json"
          aria-label="图表数据 JSON"
          maxLength={100000}
          disabled={props.disabled}
          onFocus={syncJSON}
          onInput={() => {
            changes.current++;
            dirty.current = true;
            jsonEdited.current = true;
          }}
          onBlur={(event) => {
            if (!jsonEdited.current) return;
            try {
              draft.current = validateChart(JSON.parse(event.currentTarget.value), props.current);
              setGridVersion((value) => value + 1);
            } catch {
              /* Keep incomplete JSON editable until explicit submission. */
            }
          }}
        />
      </details>
    </section>
  );
}
