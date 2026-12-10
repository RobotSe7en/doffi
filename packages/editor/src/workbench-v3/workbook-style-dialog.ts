import { workbookBuiltinNumberFormat, resolveWorkbookDisplayLocale, DocumentError, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS, workbookStyleGroup, workbookCssDeclarations } from "@doffi/core";
import type { WorkbookKernelSession, WorkbookCellStyles, WorkbookNamedCellStyleDefinition } from "@doffi/core";
import type { WordWebFont } from "@doffi/render";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
import { createWorkbenchId } from "./contracts.js";
import { createWorkbookFormatDialog } from "./workbook-format-dialog.js";
import { readWorkbookV3SelectionFormat } from "../workbook-v3/format-state.js";
import type { WorkbookV3SelectionFormat } from "../workbook-v3/format-state.js";
export interface WorkbookStyleDialogOptions {
  readonly root: HTMLElement; readonly session: WorkbookKernelSession; readonly state?: WorkbookV3SelectionFormat; readonly existingName?: string;
  readonly fonts?: readonly WordWebFont[]; readonly missingFonts?: readonly string[]; readonly loadFonts?: (properties: Readonly<Record<string, string>>) => Promise<void>;
  readonly run: <T>(action: () => Promise<T>) => Promise<T>; readonly restoreFocus: () => void;
}
export function createWorkbookStyleDialog(options: WorkbookStyleDialogOptions): WorkbenchDialog {
  const { root, session } = options, document = root.ownerDocument, shared = session.getStyles().workbook, revision = session.previewRevision, model = shared.cellStyles ?? (shared.nativeMetadata as unknown as { cellStyles?: WorkbookCellStyles })?.cellStyles, existing = model?.names.find(name => name.name === options.existingName), definition = model?.definitions.find(style => style.styleId === existing?.styleId), styleId = definition?.styleId ?? createWorkbenchId(), cssClass = definition?.cssClass ?? createWorkbenchId(), fields = new Map<string, HTMLInputElement>(), initial = new Map<string, string>();
  const resolver = new SourceStyleResolver([session.getStyles().themeCss], DEFAULT_DOCUMENT_READ_LIMITS), css = definition ? resolver.classStyle(definition.cssClass, resolver.classStyle("xlsx-theme")) : options.state?.properties ?? {};
  const base = readWorkbookV3SelectionFormat([{ styleId: 0, value: options.state?.sampleValue ?? 1234.567, style: css }], { ...shared, styles: [{ cssClass, numberFormatId: definition?.numberFormatId ?? options.state?.numberFormatId ?? "num-0" }] });
  const draft: Record<string, string> = {}; let draftNumberCode: string | undefined, inner: WorkbenchDialog | undefined;
  if (!existing) { for (const [key, value] of Object.entries(base.properties)) { try { workbookStyleGroup(key); if (value && !["initial", "inherit", "unset"].includes(value)) draft[key] = value; } catch { /* Theme variables and layout defaults are not cell-style appearance groups. */ } } if (base.fontSize) draft["font-size"] = base.fontSize + "pt"; }
  const dialog = createWorkbenchDialog(document, { title: existing ? "修改命名单元格样式" : "新建命名单元格样式", width: "540px", container: root, restoreFocus: () => options.restoreFocus(), extraFooterButtons: [{ label: "格式…", run: () => {
    const merged = { ...base.properties, ...appearance() }, cellCss = new SourceStyleResolver([`.style-draft{${workbookCssDeclarations(merged)}}`], DEFAULT_DOCUMENT_READ_LIMITS).classStyle("style-draft"), state = readWorkbookV3SelectionFormat([{ styleId: 0, value: base.sampleValue ?? 1234.567, style: cellCss }], { ...shared, styles: [{ cssClass, numberFormatId: definition?.numberFormatId ?? base.numberFormatId ?? "num-0" }] });
    inner = createWorkbookFormatDialog({ root, shared, state, fonts: options.fonts ?? [], missingFonts: options.missingFonts ?? [], selectionKey: () => revision, restoreFocus: () => dialog.dialog.querySelector<HTMLButtonElement>(".wb-dialog-extra")?.focus(), apply: async (properties, code) => { Object.assign(draft, properties); if (code !== undefined) draftNumberCode = code; } }); inner.show();
  } }], onSubmit: async () => {
    if (!name.value.trim()) throw new DocumentError("InvalidOperation", "请输入样式名称。"); if (revision !== session.previewRevision) throw new DocumentError("RevisionConflict", "命名样式对话框的来源已变化，请重新打开。");
    const apply = Object.fromEntries([...flags].map(([key, checkbox]) => [key, checkbox.checked])) as WorkbookCellStyles["definitions"][number]["apply"], properties = appearance();
    const next: WorkbookNamedCellStyleDefinition = { styleId, cssClass, numberFormatId: definition?.numberFormatId ?? base.numberFormatId ?? "num-0", apply };
    await options.run(async () => { await options.loadFonts?.(properties); const code = format.value !== initial.get("数字格式") ? format.value : draftNumberCode ?? (!existing ? format.value || "General" : undefined); await session.defineNamedCellStyle(next, properties, { name: { name: name.value.trim(), styleId, hidden: hidden.checked, customBuiltin: existing?.customBuiltin ?? false, ...(existing?.builtinId === undefined ? {} : { builtinId: existing.builtinId }), ...(existing?.level === undefined ? {} : { level: existing.level }) }, ...(existing ? { previousName: existing.name } : {}), ...(code === undefined ? {} : { numberFormatCode: code }) }); });
  } });
  dialog.content.className = "wb-dialog-content wb-dialog-grid";
  const input = (label: string, value: string, type = "text"): HTMLInputElement => { const wrapper = document.createElement("label"), field = document.createElement("input"); field.type = type; field.value = value; field.setAttribute("aria-label", label); wrapper.append(label, field); dialog.content.append(wrapper); fields.set(label, field); initial.set(label, value); return field; };
  const name = input("样式名称", existing?.name ?? "新样式"), font = input("字体", base.fontFamily?.split(",")[0]?.replace(/^['"]|['"]$/g, "") ?? ""), size = input("字号", base.fontSize === undefined ? "" : String(base.fontSize), "number"); size.min = "1"; size.max = "409"; size.step = "0.5"; name.maxLength = 255;
  let numberCode = base.numberFormatCode ?? "";
  if (!numberCode && base.numberFormatBuiltinId !== undefined) { try { numberCode = workbookBuiltinNumberFormat(base.numberFormatBuiltinId, resolveWorkbookDisplayLocale({ documentLocale: shared.locale ?? "zh-CN" })); } catch { /* Keep unknown native formats unchanged. */ } }
  const foreground = input("字体颜色", base.color ?? ""), background = input("填充颜色", base.fillColor ?? ""), format = input("数字格式", numberCode), bold = input("加粗", "", "checkbox"), hidden = input("隐藏样式", "", "checkbox"); bold.checked = base.bold ?? false; initial.set("加粗", String(bold.checked)); hidden.checked = existing?.hidden ?? false;
  const flags = new Map<keyof WorkbookCellStyles["definitions"][number]["apply"], HTMLInputElement>();
  for (const [key, label] of [["font", "字体"], ["fill", "填充"], ["border", "边框"], ["alignment", "对齐"], ["numberFormat", "数字格式"], ["protection", "保护"]] as const) { const field = input("更新关联格式：" + label, "", "checkbox"); field.checked = definition?.apply[key] ?? true; flags.set(key, field); }
  function appearance(): Record<string, string> { const properties = { ...draft }; if (font.value !== initial.get("字体") && font.value.trim()) properties["font-family"] = JSON.stringify(font.value.trim()); if (size.value !== initial.get("字号") && size.value) properties["font-size"] = size.value + "pt"; if (foreground.value !== initial.get("字体颜色") && foreground.value) properties.color = foreground.value; if (background.value !== initial.get("填充颜色") && background.value) properties["background-color"] = background.value; if (String(bold.checked) !== initial.get("加粗")) properties["font-weight"] = bold.checked ? "bold" : "normal"; return properties; }
  const dispose = dialog.dispose.bind(dialog); dialog.dispose = () => { inner?.dispose(); dispose(); }; dialog.dialog.addEventListener("close", () => inner?.dispose()); return dialog;
}
