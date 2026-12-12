import { useEffect, useRef, useState, type ReactElement } from "react";
import { createOpaqueId, DocumentError, PresentationDataSetSchema, type PresentationMetadata } from "@doffi/core";
import type { PresentationV3Editor, PresentationV3EditorState } from "../../presentation-v3/index.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
type ChartData = Omit<PresentationMetadata["dataSets"][number], "dataSetId">;
export interface ChartSource {
  readonly chunkId: string;
  readonly chart: PresentationMetadata["charts"][number];
  readonly data: PresentationMetadata["dataSets"][number];
}
export function source(
  editor: PresentationV3Editor,
  state: PresentationV3EditorState = editor.getState(),
): ChartSource | undefined {
  const chunkId = state.slides[state.activeSlideIndex]?.chunkId,
    view = chunkId ? editor.session.getSlide(chunkId) : undefined;
  if (!chunkId || !view || state.selectedObjects.length !== 1) return;
  const chart = (
      view.records.charts as unknown as
        | PresentationMetadata["charts"]
        | undefined
    )?.find((item) => item.nodeId === state.selectedObjects[0]?.nodeId),
    data = (
      view.records.dataSets as unknown as
        | PresentationMetadata["dataSets"]
        | undefined
    )?.find((item) => item.dataSetId === chart?.dataSetId);
  return chart && data ? { chunkId, chart, data } : undefined;
}
function validateChart(raw: unknown, current: ChartSource): ChartData {
  if (!raw || typeof raw !== "object" || Array.isArray(raw))
    throw new DocumentError(
      "InvalidOperation",
      "图表数据应为 categories 与 series 对象。",
    );
  const parsed = PresentationDataSetSchema.parse({
    ...raw,
    dataSetId: current.data.dataSetId,
  });
  if (
    !parsed.categories.length ||
    !parsed.series.length ||
    parsed.categories.length * parsed.series.length > 10000
  )
    throw new DocumentError(
      "ResourceLimitExceeded",
      "图表数据需包含分类和系列，且不超过 10000 个数值。",
    );
  if (
    parsed.series.some(
      (series) => series.values.length !== parsed.categories.length,
    )
  )
    throw new DocumentError(
      "InvalidOperation",
      "每个系列的数值个数必须与分类一致。",
    );
  if (
    current.chart.kind === "pie" &&
    (parsed.series.length !== 1 ||
      parsed.series[0]!.values.some((value) => value !== null && value < 0))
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
export function ChartForm(props: ChartFormProps): ReactElement {
  const draft = useRef(cloneData(props.current.data)),
    dirty = useRef(false),
    signature = useRef(JSON.stringify(props.current.data)),
    json = useRef<HTMLTextAreaElement | null>(null),
    [, redraw] = useState(0),
    [gridVersion, setGridVersion] = useState(0),
    latest = useRef(props);
  latest.current = props;
  const syncJSON = (): void => {
    if (json.current)
      json.current.value = JSON.stringify(
        { categories: draft.current.categories, series: draft.current.series },
        null,
        2,
      );
  };
  useEffect(() => {
    const next = JSON.stringify(props.current.data);
    if (!dirty.current && signature.current !== next) {
      signature.current = next;
      draft.current = cloneData(props.current.data);
      syncJSON();
      setGridVersion((value) => value + 1);
    }
  }, [props.current.data]);
  const submit = async (): Promise<void> => {
    const config = latest.current;
    if (config.disabled)
      throw new DocumentError("InvalidOperation", "当前不能修改图表数据。");
    const data = validateChart(JSON.parse(json.current!.value), config.current);
    await config.runtime.run(async () => {
      const current = source(config.runtime.editor);
      if (
        !current ||
        current.chunkId !== config.current.chunkId ||
        current.chart.chartId !== config.current.chart.chartId
      )
        throw new DocumentError(
          "RevisionConflict",
          "图表数据编辑期间选区已改变。",
        );
      await config.runtime.editor.session.setChartData(
        config.current.chunkId,
        config.current.chart.chartId,
        data,
      );
    });
    dirty.current = false;
    signature.current = JSON.stringify({
      ...data,
      dataSetId: config.current.data.dataSetId,
    });
  };
  if (props.submitRef) props.submitRef.current = submit;
  const edit = (change: (next: ChartData) => void): void => {
    if (props.disabled) return;
    const next = cloneData(draft.current);
    change(next);
    draft.current = next;
    dirty.current = true;
    syncJSON();
    redraw((value) => value + 1);
  };
  const field = (
    label: string,
    value: string,
    change: (value: string) => void,
    type = "text",
  ): ReactElement => (
    <input
      aria-label={label}
      type={type}
      defaultValue={value}
      disabled={props.disabled}
      onInput={(event) => {
        change(event.currentTarget.value);
        dirty.current = true;
        syncJSON();
      }}
    />
  );
  return (
    <section data-doffi-chart-data="">
      <h2>图表数据</h2>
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
                      series.values[row] === null ||
                        series.values[row] === undefined
                        ? ""
                        : String(series.values[row]),
                      (next) => {
                        draft.current.series[column]!.values[row] =
                          next === "" ? null : Number(next);
                      },
                      "number",
                    )}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
        {(draft.current.categories.length > 80 ||
          draft.current.series.length > 8) && (
          <p className="wb-ppt-muted">
            表格显示前 80 项分类与 8 个系列；完整数据可在高级编辑中修改。
          </p>
        )}
      </div>
      <div className="wb-ppt-chart-tools">
        <button
          type="button"
          disabled={props.disabled}
          onClick={() =>
            edit((next) => {
              if ((next.categories.length + 1) * next.series.length > 10000)
                return;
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
            draft.current.categories.length *
              (draft.current.series.length + 1) >
              10000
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
      <details>
        <summary>高级数据 JSON</summary>
        <textarea
          ref={json}
          className="wb-ppt-chart-json"
          aria-label="图表数据 JSON"
          maxLength={100000}
          defaultValue={JSON.stringify(
            {
              categories: draft.current.categories,
              series: draft.current.series,
            },
            null,
            2,
          )}
          disabled={props.disabled}
          onInput={(event) => {
            dirty.current = true;
            try {
              draft.current = cloneData(
                validateChart(
                  JSON.parse(event.currentTarget.value),
                  props.current,
                ),
              );
              setGridVersion((value) => value + 1);
            } catch {
              /*Keep incomplete JSON editable until submit.*/
            }
          }}
        />
      </details>
    </section>
  );
}
