import { proposalsAllowed } from "./PresentationReview.js";
import { useRef, useState, type ReactElement } from "react";
import { createOpaqueId, DocumentError } from "@doffi/core";
import type { PresentationDefinitionEdit, PresentationMetadata } from "@doffi/core";
import { OfficeDialog } from "../OfficeDialog.js";
import type { PresentationRuntime } from "./presentation-runtime.js";

export type DefinitionPage = "size" | "background" | "layout" | "template" | "theme" | "notes" | "zoom";
const labels = {
  size: "幻灯片大小",
  background: "设置背景格式",
  layout: "幻灯片版式",
  template: "母版和占位符",
  theme: "主题颜色和字体",
  notes: "备注位置",
  zoom: "缩放",
};
type Surface = "master" | "layout" | "notes-master";
type Placeholder = Extract<PresentationDefinitionEdit, { kind: "placeholder" }>;
interface Props {
  readonly runtime: PresentationRuntime;
  readonly initial: DefinitionPage;
  readonly chunkId: string;
  readonly close: () => void;
}

export function PresentationDefinitionEditor({ runtime, initial, chunkId, close }: Props): ReactElement {
  const session = runtime.editor.session,
    current = session.getSlide(chunkId)!;
  const p = session.getStyles().presentation.metadata.presentation;
  const slide = current.descriptor.slide,
    layout = p.layouts.find((l) => l.layoutId === slide.layoutId)!;
  const master = p.masters.find((m) => m.masterId === layout.masterId)!;
  const notes = ((current.records.stories ?? []) as unknown as PresentationMetadata["stories"]).find(
    (s) => s.kind === "notes",
  );
  const body = notes?.kind === "notes" && notes.bodyNodeId ? current.nodes.get(notes.bodyNodeId) : undefined;
  const [page, setPage] = useState(initial),
    fields = useRef<HTMLDivElement>(null);
  const [surface, setSurface] = useState<Surface>("master"),
    [selected, setSelected] = useState("");
  const [action, setAction] = useState<"create" | "rename" | "delete" | "clone" | "placeholder" | "switch">(
    "placeholder",
  );
  const [background, setBackground] = useState("solid"),
    [all, setAll] = useState(false);
  const [themeId, setTheme] = useState(master.themeId);
  const [size, setSize] = useState({ width: p.size.width, height: p.size.height });
  const masters = p.masters.map((m) => [m.masterId, m.masterId] as const);
  const layouts = p.layouts.map((l) => [l.layoutId, l.name ?? l.layoutId] as const);
  const notesMasters = p.notesMasters.map((n) => [n.notesMasterId, n.notesMasterId] as const);
  const themes = p.themes.map((t) => [t.themeId, t.themeId] as const);
  const choices = surface === "master" ? masters : surface === "layout" ? layouts : notesMasters;
  const id = selected || choices[0]?.[0] || "";
  const options = (values: readonly (readonly [string, string])[]) =>
    values.map(([key, label]) => (
      <option key={key} value={key}>
        {label}
      </option>
    ));
  const input = (name: string) => fields.current!.querySelector<HTMLInputElement>('[name="' + name + '"]')!;
  const value = (name: string) => input(name).value;
  const number = (name: string) => input(name).valueAsNumber;
  const positioning = (n: string, label: string, fallback: number) => (
    <label>
      {label}
      <input
        type="number"
        step="any"
        required
        name={n}
        defaultValue={page === "notes" ? Number(body?.properties[n] ?? fallback) : fallback}
      />
    </label>
  );
  const edit = (change: PresentationDefinitionEdit) => session.editDefinition(chunkId, change);
  const submit = async (): Promise<void> => {
    if (runtime.editor.stage.activeChunkId !== chunkId)
      throw new DocumentError("RevisionConflict", "当前页已切换，请重新打开设置。");
    if (page === "zoom") {
      runtime.editor.stage.setZoom(number("zoom") / 100);
      runtime.refresh();
      return;
    }
    await runtime.run(async () => {
      if (!proposalsAllowed(runtime) && page !== "layout" && page !== "notes")
        throw new DocumentError("InvalidOperation", "没有全局定义编辑权限。");
      if (page === "size") return edit({ kind: "size", size: { ...size, unit: "pt" } });
      if (page === "background") {
        if (background === "image") {
          const file = input("photo").files?.[0];
          if (!file || file.size > 150 * 1024 * 1024)
            throw new DocumentError("InvalidOperation", "请选择不超过 150 MB 的图片。");
          return session.setSlideImageBackground(
            chunkId,
            new Uint8Array(await file.arrayBuffer()),
            file.type,
            all,
          );
        }
        return edit({
          kind: "background",
          ...(!all ? { chunkId } : {}),
          background:
            background === "gradient"
              ? { kind: "gradient", from: value("fill"), to: value("end"), angle: number("angle") }
              : background === "theme"
                ? { kind: "theme", role: value("role") as "accent1" }
                : { kind: "solid", color: value("fill") },
        });
      }
      if (page === "layout")
        return session.setSlideOptions(chunkId, {
          layoutId: value("layout"),
          hidden: input("hide").checked,
          showMasterShapes: input("showMaster").checked,
        });
      if (page === "theme") {
        const fonts = {
          ...(value("title") ? { "major-ascii": value("title") } : {}),
          ...(value("text") ? { "minor-ascii": value("text") } : {}),
          ...(value("east") ? { "major-east-asia": value("east"), "minor-east-asia": value("east") } : {}),
        };
        return edit({ kind: "theme", themeId, colors: { [value("role")]: value("color") }, fonts });
      }
      const geometry = () => ({
        x: number("x"),
        y: number("y"),
        width: number("width"),
        height: number("height"),
      });
      if (page === "notes")
        return session.setNotesPlacement(chunkId, { notesMasterId: value("notes") || null, geometry: geometry() });
      if (action === "switch") {
        const parent = value("parent");
        return edit(
          surface === "layout"
            ? { kind: "layoutMaster", layoutId: id, masterId: parent }
            : surface === "master"
              ? { kind: "masterTheme", masterId: id, themeId: parent }
              : { kind: "notesTheme", notesMasterId: id, themeId: parent },
        );
      }
      if (action === "placeholder")
        return edit({
          kind: "placeholder",
          surface,
          id,
          type: value("type") as Placeholder["type"],
          index: number("index"),
          text: value("text"),
          visible: input("visible").checked,
          ...geometry(),
        });
      const creating = action === "create" || action === "clone";
      await edit({
        kind: "template",
        surface,
        action,
        id: creating ? "template-" + createOpaqueId() : id,
        ...(action === "clone" ? { sourceId: id } : {}),
        ...(action === "create" ? { parentId: value("parent") } : {}),
        ...(action !== "delete" ? { name: value("name") } : {}),
      });
    });
  };
  const count =
    page === "template" && id
      ? session.definitionImpact({ kind: "template", surface, id, action: "rename" }).length
      : page === "theme"
        ? session.definitionImpact({ kind: "theme", themeId, colors: { accent1: "#000000" } }).length
        : page === "size" || (page === "background" && all)
          ? session.getSlides().length
          : 1;
  const role = (
    <label>
      主题色
      <select name="role" defaultValue="accent1">
        {[
          "lt1",
          "dk1",
          "lt2",
          "dk2",
          "accent1",
          "accent2",
          "accent3",
          "accent4",
          "accent5",
          "accent6",
          "hlink",
          "folHlink",
        ].map((k) => (
          <option key={k}>{k}</option>
        ))}
      </select>
    </label>
  );
  return (
    <OfficeDialog
      open
      title={labels[page]}
      onClose={close}
      selectionKey={() => runtime.key()}
      restoreFocus={(_, changed) => {
        if (!changed && !runtime.disposed) runtime.editor.element.focus({ preventScroll: true });
      }}
      onSubmit={submit}
    >
      <div className="wb-ppt-definition" ref={fields} style={{ display: "grid", gap: 10 }}>
        {initial !== "zoom" && (
          <label>
            设置项目
            <select value={page} onChange={(event) => setPage(event.currentTarget.value as DefinitionPage)}>
              {Object.entries(labels)
                .filter(
                  ([key]) => key !== "zoom" && (proposalsAllowed(runtime) || key === "layout" || key === "notes"),
                )
                .map(([key, label]) => (
                  <option key={key} value={key}>
                    {label}
                  </option>
                ))}
            </select>
          </label>
        )}
        {page === "zoom" && (
          <label>
            缩放比例 (%)
            <input
              name="zoom"
              type="number"
              min={25}
              max={400}
              defaultValue={Math.max(25, Math.round(runtime.editor.stage.scale * 100))}
            />
          </label>
        )}
        {page === "size" && (
          <>
            <div>
              <button type="button" onClick={() => setSize({ width: 960, height: 540 })}>
                宽屏 (16:9)
              </button>
              <button type="button" onClick={() => setSize({ width: 720, height: 540 })}>
                标准 (4:3)
              </button>
            </div>
            {(["width", "height"] as const).map((key) => (
              <label key={key}>
                {key === "width" ? "宽度 (pt)" : "高度 (pt)"}
                <input
                  required
                  type="number"
                  step="any"
                  min={72}
                  max={4032}
                  value={size[key] || ""}
                  onChange={(e) => setSize({ ...size, [key]: e.currentTarget.valueAsNumber })}
                />
              </label>
            ))}
          </>
        )}
        {page === "layout" && (
          <>
            <label>
              当前页版式
              <select name="layout" defaultValue={slide.layoutId}>
                {options(layouts)}
              </select>
            </label>
            <label>
              <input name="hide" type="checkbox" defaultChecked={slide.hidden} />
              隐藏幻灯片
            </label>
            <label>
              <input name="showMaster" type="checkbox" defaultChecked={slide.showMasterShapes !== false} />
              显示母版图形
            </label>
          </>
        )}
        {page === "background" && (
          <>
            <label>
              背景填充
              <select value={background} onChange={(e) => setBackground(e.currentTarget.value)}>
                {options([
                  ["solid", "纯色"],
                  ["gradient", "渐变"],
                  ["theme", "主题色"],
                  ["image", "图片"],
                ])}
              </select>
            </label>
            {background === "image" ? (
              <input
                aria-label="背景图片"
                type="file"
                required
                name="photo"
                accept="image/png,image/jpeg,image/webp"
              />
            ) : background === "theme" ? (
              role
            ) : (
              <label>
                填充色
                <input type="color" name="fill" defaultValue="#dbeafe" />
              </label>
            )}
            {background === "gradient" && (
              <>
                <label>
                  终点色
                  <input name="end" type="color" defaultValue="#ffffff" />
                </label>
                <label>
                  角度 (°)
                  <input name="angle" type="number" defaultValue={90} min={-360} max={360} />
                </label>
              </>
            )}
            <label>
              <input type="checkbox" checked={all} onChange={(e) => setAll(e.currentTarget.checked)} />
              应用到全部
            </label>
          </>
        )}
        {page === "theme" && (
          <>
            <label>
              主题
              <select value={themeId} onChange={(e) => setTheme(e.currentTarget.value)}>
                {options(themes)}
              </select>
            </label>
            {role}
            <label>
              替换色
              <input type="color" name="color" defaultValue="#4472c4" />
            </label>
            {["标题字体", "正文字体", "东亚字体"].map((label, i) => (
              <label key={label}>
                {label}
                <input name={["title", "text", "east"][i]} maxLength={96} placeholder="保留原字体" />
              </label>
            ))}
          </>
        )}
        {page === "template" && (
          <>
            <label>
              定义类型
              <select
                value={surface}
                onChange={(e) => {
                  setSelected("");
                  setSurface(e.currentTarget.value as Surface);
                }}
              >
                {options([
                  ["master", "幻灯片母版"],
                  ["layout", "版式"],
                  ["notes-master", "备注母版"],
                ])}
              </select>
            </label>
            <label>
              编辑操作
              <select value={action} onChange={(e) => setAction(e.currentTarget.value as typeof action)}>
                {options([
                  ["placeholder", "编辑占位符与页眉页脚"],
                  ["switch", "切换关联"],
                  ["create", "新建"],
                  ["clone", "克隆"],
                  ["rename", "重命名"],
                  ["delete", "删除"],
                ])}
              </select>
            </label>
            {action !== "create" && (
              <label>
                目标定义
                <select required value={id} onChange={(e) => setSelected(e.currentTarget.value)}>
                  {options(choices)}
                </select>
              </label>
            )}
            {(action === "switch" || action === "create") && (
              <label>
                {surface === "layout" ? "关联母版" : "关联主题"}
                <select name="parent">{options(surface === "layout" ? masters : themes)}</select>
              </label>
            )}
            {["create", "clone", "rename"].includes(action) && (
              <label>
                名称
                <input name="name" required />
              </label>
            )}
            {action === "placeholder" && (
              <>
                <label>
                  占位符
                  <select name="type">
                    {options([
                      ["sldNum", "页码"],
                      ["dt", "日期"],
                      ["hdr", "页眉"],
                      ["ftr", "页脚"],
                      ["title", "标题"],
                      ["body", "正文"],
                      ["pic", "图片"],
                      ["obj", "内容"],
                    ])}
                  </select>
                </label>
                <label>
                  索引
                  <input name="index" type="number" min={0} defaultValue={0} />
                </label>
                <label>
                  内容
                  <input name="text" maxLength={32767} />
                </label>
                <label>
                  <input name="visible" type="checkbox" defaultChecked />
                  显示占位符
                </label>
              </>
            )}
          </>
        )}
        {page === "notes" && (
          <>
            <label>
              关联备注母版
              <select name="notes" defaultValue={current.descriptor.notesMasterId ?? ""}>
                <option value="">无</option>
                {options(notesMasters)}
              </select>
            </label>
            {!body && <p>请先在备注面板输入备注。</p>}
          </>
        )}
        {((page === "template" && action === "placeholder") || page === "notes") && (
          <div key={page} style={{ display: "grid", gap: 6 }}>
            {positioning("x", "左 (pt)", 24)}
            {positioning("y", "上 (pt)", p.size.height - 48)}
            {positioning("width", "宽 (pt)", 180)}
            {positioning("height", "高 (pt)", 32)}
          </div>
        )}
        {page !== "zoom" && (
          <output>
            预计影响 {page === "template" && (action === "clone" || action === "create") ? 0 : count} 页
          </output>
        )}
      </div>
    </OfficeDialog>
  );
}
