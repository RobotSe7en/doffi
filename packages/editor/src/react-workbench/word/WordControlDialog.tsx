import { useState, type ReactElement } from "react";
import {
  DocumentError,
  type DeepReadonly,
  type WordControl,
  type WordControlInput,
  type WordSourceNode,
} from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import { WordFlag, WordField, wordOptions } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

const controlKinds = [
  ["text", "纯文本"],
  ["richText", "富文本"],
  ["checkBox", "复选框"],
  ["dropDown", "下拉列表"],
  ["date", "日期"],
] as const;
export function canFill(r: WordWorkbenchRuntime): boolean {
  const protection = r.editor.session.getStyles().word.metadata.word?.protection;
  return (
    r.editor.mode === "edit" && (r.editor.editable || (protection?.enforcement === true && protection.edit === "forms"))
  );
}
function plainText(node: WordSourceNode): string {
  return node.kind === "text" ? node.text : node.kind === "element" ? node.children.map(plainText).join("") : "";
}
function initialValue(r: WordWorkbenchRuntime, control?: DeepReadonly<WordControl>): string {
  if (!control || control.showingPlaceholder) return "";
  if (control.kind === "date") return control.fullDate?.slice(0, 10) ?? "";
  if (control.kind === "dropDown") return control.value ?? "";
  for (const id of r.editor.session.loadedChunkIds) {
    const view = r.editor.session.getChunk(id)!;
    if (
      !view.records.some(
        (record) => record.field === "controls" && (record.value as { nodeId: string }).nodeId === control.nodeId,
      )
    )
      continue;
    for (const block of view.nodes.values()) {
      const source = block.runs?.find((run) => run.embed?.source.attributes["data-node-id"] === control.nodeId)?.embed
        ?.source;
      if (source) return plainText(source);
    }
  }
  return "";
}
export function WordControlDialog({ runtime: r }: { readonly runtime: WordWorkbenchRuntime }): ReactElement {
  const [controls] = useState(() =>
    r.editor.session
      .getControls()
      .filter((c) => c.level === "inline" && controlKinds.some(([kind]) => kind === c.kind)),
  );
  const [id, setId] = useState(r.controlId ?? (r.editor.editable ? "" : (controls[0]?.nodeId ?? "")));
  const current = controls.find((c) => c.nodeId === id);
  return (
    <ControlForm
      key={id}
      runtime={r}
      control={current}
      picker={
        <WordField label="目标控件" value={id} onChange={setId}>
          {r.editor.editable && <option value="">新建控件</option>}
          {controls.map((c, index) => (
            <option key={c.nodeId} value={c.nodeId}>
              {c.alias || c.tag || controlKinds.find(([v]) => c.kind === v)?.[1] + " " + (index + 1)}
            </option>
          ))}
        </WordField>
      }
    />
  );
}

function ControlForm({
  runtime: r,
  control: c,
  picker,
}: {
  readonly runtime: WordWorkbenchRuntime;
  readonly control: DeepReadonly<WordControl> | undefined;
  readonly picker: ReactElement;
}): ReactElement {
  const [action, setAction] = useState(c ? "fill" : "create"),
    [kind, setKind] = useState<WordControlInput["kind"]>((c?.kind as WordControlInput["kind"]) ?? "text");
  const [alias, setAlias] = useState(c?.alias ?? ""),
    [tag, setTag] = useState(c?.tag ?? ""),
    [lock, setLock] = useState(c?.lock ?? "unlocked"),
    [placeholder, setPlaceholder] = useState(c?.placeholder ?? "");
  const [value, setValue] = useState(() => initialValue(r, c)),
    [checked, setChecked] = useState(!!c?.checked),
    [bold, setBold] = useState(false),
    [preserve, setPreserve] = useState(true);
  const [list, setList] = useState(
      () => c?.items?.map((item) => item.displayText + "=" + item.value).join("\n") ?? "一=1\n二=2",
    ),
    [dateFormat, setDateFormat] = useState(c?.dateFormat ?? "yyyy-MM-dd");
  const items = list
    .split(/\r?\n/)
    .filter((s) => s.trim())
    .map((s) => {
      const at = s.indexOf("=");
      return at < 0 ? { displayText: s, value: s } : { displayText: s.slice(0, at), value: s.slice(at + 1) };
    });
  const properties = action === "create" || action === "properties";
  const submit = async () => {
    if (!canFill(r)) throw new DocumentError("InvalidOperation", "当前不能填写控件。");
    const session = r.editor.session;
    const definition = {
      alias,
      tag,
      lock,
      ...(placeholder ? { placeholder } : {}),
      ...(kind === "dropDown" ? { items } : {}),
      ...(kind === "date" ? { dateFormat } : {}),
    };
    const input = kind === "checkBox" ? checked : value;
    if (!c) {
      const point = wordParityPoint(r);
      await session.insertControl(point, point.offset, { ...definition, kind }, input === "" ? undefined : input);
      r.editor.selection.set({ ...point, offset: point.offset + 1 });
    } else if (action === "properties") await session.setControlProperties(c.nodeId, definition);
    else if (action === "remove") await session.removeControl(c.nodeId, preserve);
    else await session.setControlValue(c.nodeId, input, kind === "richText" && bold ? { bold: true } : undefined);
  };
  return (
    <OfficeDialog
      open
      title="内容控件"
      onClose={() => r.closeDialog("content-control")}
      onSubmit={() => r.run(submit, action !== "fill", false)}
    >
      {picker}
      {c && (
        <WordField label="控件操作" value={action} onChange={setAction}>
          <option value="fill">填写</option>
          {r.editor.editable && (
            <>
              <option value="properties">属性</option>
              <option value="remove">移除控件</option>
            </>
          )}
        </WordField>
      )}
      <WordField
        label="控件类型"
        disabled={!!c}
        value={kind}
        onChange={(next) => {
          setKind(next as typeof kind);
          setValue("");
        }}
      >
        {wordOptions(controlKinds)}
      </WordField>
      {properties && (
        <>
          <WordField label="控件标题" value={alias} onChange={setAlias} />
          <WordField label="控件标记" value={tag} onChange={setTag} />
          <WordField label="占位文字" value={placeholder} onChange={setPlaceholder} />
          <WordField label="锁定方式" value={lock} onChange={(next) => setLock(next as typeof lock)}>
            {wordOptions([
              ["unlocked", "未锁定"],
              ["sdtLocked", "不能删除控件"],
              ["contentLocked", "不能编辑内容"],
              ["sdtContentLocked", "不能删除或编辑"],
            ])}
          </WordField>
          {kind === "dropDown" && (
            <label>
              每行一个选项，格式为显示名=值
              <textarea aria-label="下拉选项" value={list} onChange={(e) => setList(e.currentTarget.value)} />
            </label>
          )}
          {kind === "date" && (
            <WordField label="日期格式" value={dateFormat} onChange={setDateFormat}>
              {wordOptions(
                ["yyyy-MM-dd", "yyyy年M月d日", "MM/dd/yyyy", "dd/MM/yyyy"].map((format) => [format, format]),
              )}
            </WordField>
          )}
        </>
      )}
      {(action === "create" || action === "fill") &&
        (kind === "checkBox" ? (
          <WordFlag label="已选中" checked={checked} onChange={setChecked} />
        ) : kind === "dropDown" ? (
          <WordField label="控件值" value={value} onChange={setValue}>
            <option value="">选择一项</option>
            {wordOptions(items.map((item) => [item.value, item.displayText]))}
          </WordField>
        ) : (
          <WordField label="控件值" type={kind === "date" ? "date" : "text"} value={value} onChange={setValue} />
        ))}
      {kind === "richText" && action === "fill" && <WordFlag label="加粗" checked={bold} onChange={setBold} />}
      {action === "remove" && <WordFlag label="保留文字" checked={preserve} onChange={setPreserve} />}
    </OfficeDialog>
  );
}
