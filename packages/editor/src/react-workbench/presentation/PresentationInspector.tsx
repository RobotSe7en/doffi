import { PresentationObjectTools } from "./PresentationObjectTools.js";
import { useEffect, useLayoutEffect, useRef } from "react";
import type { ReactElement } from "react";
import { DocumentError, type SlideNodeView } from "@doffi/core";
import type { PresentationV3EditorState, PresentationV3ObjectSummary } from "../../presentation-v3/index.js";
import type { PresentationRuntime } from "./presentation-runtime.js";
const useSafeLayoutEffect =
  typeof document === "undefined" ? useEffect : useLayoutEffect;
interface PropertyFieldProps {
  readonly runtime: PresentationRuntime;
  readonly state: PresentationV3EditorState;
  readonly label: string;
  readonly read: (
    object: PresentationV3ObjectSummary,
  ) => string | number | boolean | null;
  readonly apply: (value: any) => Promise<void>;
  readonly type: "number" | "text" | "checkbox";
  readonly min?: number;
  readonly max?: number;
  readonly disabled: boolean;
}
function PropertyField(props: PropertyFieldProps): ReactElement {
  const ref = useRef<HTMLInputElement | null>(null),
    dirty = useRef(false),
    key = useRef(""),
    original = useRef<string | number | boolean | null | undefined>(undefined),
    latest = useRef(props);
  latest.current = props;
  const values = props.state.selectedObjects.map(props.read),
    mixed = values.some((value) => value !== values[0]),
    selection = props.state.selectedObjects
      .map((object) => object.nodeId)
      .join("\u0000");
  useSafeLayoutEffect(() => {
    const field = ref.current!;
    if (key.current !== selection) {
      key.current = selection;
      dirty.current = false;
    }
    if (
      dirty.current &&
      field === (field.getRootNode() as Document | ShadowRoot).activeElement
    )
      return;
    original.current = mixed ? undefined : values[0];
    if (props.type === "checkbox") {
      field.indeterminate = mixed;
      field.checked = !mixed && original.current === true;
    } else
      field.value =
        mixed || original.current === null || original.current === undefined
          ? ""
          : String(original.current);
  }, [props.state, mixed, selection]);
  const commit = (): void => {
    const field = ref.current!,
      config = latest.current;
    if (!dirty.current || field.disabled || config.runtime.disposed) return;
    dirty.current = false;
    const selected = config.runtime.state?.selectedObjects
      .map((object) => object.nodeId)
      .join("\u0000");
    if (selected !== key.current || !field.reportValidity()) return;
    const raw = field.value,
      value =
        config.type === "checkbox"
          ? field.checked
          : config.type === "number"
            ? Number(raw)
            : raw.trim() || null;
    if (config.type === "number" && (!raw || !Number.isFinite(value))) return;
    if (value === original.current) return;
    void config.runtime
      .run(async () => {
        if (
          selected !==
          config.runtime.state?.selectedObjects
            .map((object) => object.nodeId)
            .join("\u0000")
        )
          throw new DocumentError(
            "RevisionConflict",
            "属性编辑期间选区已改变。",
          );
        await config.apply(value);
      })
      .catch(config.runtime.report);
  };
  return (
    <label>
      {props.label}
      <input
        ref={ref}
        type={props.type}
        aria-label={props.label}
        min={props.min}
        max={props.max}
        step={props.type === "number" ? "any" : undefined}
        disabled={props.disabled || !values.length}
        data-mixed={String(mixed)}
        placeholder={mixed ? "混合" : props.type === "text" ? "无" : ""}
        onInput={() => {
          dirty.current = true;
        }}
        onChange={
          props.type === "checkbox"
            ? () => {
                dirty.current = true;
                commit();
              }
            : undefined
        }
        onBlur={commit}
        onKeyDown={(event) => {
          if (event.key === "Enter" && !event.nativeEvent.isComposing) {
            event.preventDefault();
            commit();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            dirty.current = false;
            event.currentTarget.blur();
            props.runtime.refresh();
          }
        }}
      />
    </label>
  );
}
export function PresentationInspector({runtime,unavailable}:{readonly runtime: PresentationRuntime | null; readonly unavailable: boolean;}):ReactElement {
  const state = runtime?.state, chunkId = state?.slides[state.activeSlideIndex]?.chunkId,
    view = runtime && chunkId ? runtime.editor.session.getSlide(chunkId) : undefined;
  const run = (work: () => void | Promise<unknown>, editing = true): void => {
    if (runtime) void runtime.run(work, editing).catch(runtime.report);
  };
  const objects =
      view?.objects.filter(
        (object) => {
          let parent = view.nodes.get(object.nodeId)?.parentId;
          while (parent && parent !== view.descriptor.rootNodeId) parent = view.nodes.get(parent)?.parentId;
          return parent === view.descriptor.rootNodeId;
        },
      ) ?? [],
    text = (node: SlideNodeView | undefined): string =>
      node?.text ?? node?.children.map((child) => text(child)).join("") ?? "";
return <>
        <label>
          当前页对象
          <select
            multiple
            size={4}
            aria-label="选择对象"
            value={state?.selectedObjects.map((object) => object.nodeId) ?? []}
            disabled={
              !!runtime?.unavailable() ||
              state?.presenting ||
              state?.notesComposing ||
              !!state?.textEditing?.composing
            }
            onChange={(event) => {
              const ids = Array.from(event.currentTarget.selectedOptions).map(
                (option) => option.value,
              );
              run(async () => {
                await runtime?.editor.finishTextEdit();
                runtime?.editor.select(ids);
              }, false);
            }}
          >
            {objects.map((object, index) => {
              const kind = {
                  text: "文本框",
                  geometry: "形状",
                  image: "图片",
                  connector: "连接线",
                  table: "表格",
                  chart: "图表",
                  group: "组合",
                }[object.kind],
                summary =
                  object.name || text(view?.nodes.get(object.nodeId)).trim();
              return (
                <option key={object.nodeId} value={object.nodeId}>
                  {view?.nodes.get(object.nodeId)?.parentId !== view?.descriptor.rootNodeId ? "↳ " : ""}{index + 1}. {kind}
                  {summary ? " · " + summary.slice(0, 48) : ""}
                </option>
              );
            })}
          </select>
        </label>
        {runtime && state && view && state.selectedObjects.length === 1 &&
          <PresentationObjectTools key={view.chunkId + state.selectedObjects[0]!.nodeId + (state.activeTableCell?.cellNodeId ?? "")}
            runtime={runtime} view={view} nodeId={state.selectedObjects[0]!.nodeId} disabled={unavailable} />}
        {runtime && state && (
          <section hidden={!state.selectedObjects.length}>
            <h2>位置与尺寸</h2>
            <div className="wb-ppt-fields">
              {(
                [
                  ["x", "对象 X"],
                  ["y", "对象 Y"],
                  ["width", "对象宽度"],
                  ["height", "对象高度"],
                  ["rotation", "对象旋转"],
                ] as const
              ).map(([key, label]) => (
                <PropertyField
                  key={key}
                  runtime={runtime}
                  state={state}
                  label={label}
                  read={(object) => object[key]}
                  apply={(value) =>
                    runtime.editor.setSelectionGeometry({ [key]: value })
                  }
                  type="number"
                  {...(key === "width" || key === "height"
                    ? { min: 0.01 }
                    : {})}
                  disabled={unavailable}
                />
              ))}
            </div>
            <div className="wb-ppt-flips">
              {(
                [
                  ["flipH", "水平翻转"],
                  ["flipV", "垂直翻转"],
                ] as const
              ).map(([key, label]) => (
                <PropertyField
                  key={key}
                  runtime={runtime}
                  state={state}
                  label={label}
                  read={(object) => object[key]}
                  apply={(value) =>
                    runtime.editor.setSelectionGeometry({ [key]: value })
                  }
                  type="checkbox"
                  disabled={unavailable}
                />
              ))}
            </div>
            <h3>填充与描边</h3>
            <PropertyField
              runtime={runtime}
              state={state}
              label="填充色"
              read={(object) => object.fillColor}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ fillColor: value })
              }
              type="text"
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="填充不透明度"
              read={(object) => object.fillOpacity}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ fillOpacity: value })
              }
              type="number"
              min={0}
              max={1}
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="描边色"
              read={(object) => object.strokeColor}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ strokeColor: value })
              }
              type="text"
              disabled={unavailable}
            />
            <PropertyField
              runtime={runtime}
              state={state}
              label="描边线宽"
              read={(object) => object.strokeWidth}
              apply={(value) =>
                runtime.editor.setSelectionStyle({ strokeWidth: value })
              }
              type="number"
              min={0}
              disabled={unavailable}
            />
            <button
              type="button"
              data-ppt-edit-control=""
              disabled={unavailable}
              onClick={() =>
                run(() => runtime.editor.setSelectionStyle({ fillColor: null }))
              }
            >
              清除填充
            </button>
            <button
              type="button"
              data-ppt-edit-control=""
              disabled={unavailable}
              onClick={() =>
                run(() =>
                  runtime.editor.setSelectionStyle({ strokeColor: null }),
                )
              }
            >
              清除描边
            </button>
            <p className="wb-ppt-muted">
              位置与尺寸单位 pt；旋转单位 °；描边宽度单位 px。
            </p>
          </section>
        )}
</>;
}
