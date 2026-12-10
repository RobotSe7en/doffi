import { DocumentError } from "@doffi/core";
import type { WorkbookKernelSession } from "@doffi/core";
import type { WorkbookV3Editor } from "../workbook-v3/editor.js";
import { createWorkbenchDialog } from "./dialog.js";
import type { WorkbenchDialog } from "./dialog.js";
export function createWorkbookSheetDialog(root: HTMLElement, session: WorkbookKernelSession, editor: WorkbookV3Editor, run: <T>(action: () => Promise<T>) => Promise<T>): WorkbenchDialog {
  const document = root.ownerDocument, initialShared = session.getStyles().workbook, conflicts = new Map<string, HTMLInputElement>();
  const dialog = createWorkbenchDialog(document, { title: "工作表管理", width: "530px", container: root, restoreFocus: () => editor.surface.element.focus(), onSubmit: async () => {
    if (session.getStyles().workbook !== initialShared) throw new DocumentError("RevisionConflict", "工作表目录已变化，请关闭后重新打开。");
    await run(async () => { let added: string | undefined;
      if (action.value === "properties") await session.updateSheet(sheet.value, { name: name.value, visibility: visibility.value as "visible" | "hidden" | "veryHidden" });
      else if (action.value === "copy") { try { added = await session.copySheet(sheet.value, name.value, { ...(before.value ? { beforeSheetId: before.value } : {}), ...(conflicts.size ? { nameConflicts: [...conflicts].map(([nameId, field]) => ({ nameId, name: field.value })) } : {}) }); } catch (error) { if (error instanceof DocumentError) for (const detail of error.details) if (detail.code === "copy-name-conflict" && typeof detail.path[0] === "string" && !conflicts.has(detail.path[0])) { const field = input("复制名称冲突：" + detail.message); field.parentElement!.dataset.copyNameConflict="true"; conflicts.set(detail.path[0], field); } throw error; } }
      else if (action.value === "insert") { added = await session.addSheet(name.value, before.value ? { beforeSheetId: before.value } : {}); }
      else if (action.value === "move") await session.moveSheet(sheet.value, before.value || undefined);
      else if (action.value === "remove") await editor.deleteSheet(sheet.value);
      if (added) await editor.setSheet(added);
      else { const visible = session.getStyles().workbook.sheets.filter(sheet => !["hidden", "veryHidden"].includes((sheet.metadata as unknown as { visibility?: string })?.visibility ?? "visible")); if (!visible.some(sheet => sheet.sheetId === editor.surface.sheetId) && visible[0]) await editor.setSheet(visible[0].sheetId); }
    });
  } });
  dialog.content.className = "wb-dialog-content wb-dialog-grid";
  const select = (label: string, items: readonly (readonly [string, string])[]): HTMLSelectElement => { const field = document.createElement("select"), wrapper = document.createElement("label"); field.setAttribute("aria-label", label); for (const [value, title] of items) { const option = document.createElement("option"); option.value = value; option.textContent = title; field.append(option); } wrapper.append(label, field); dialog.content.append(wrapper); return field; };
  const input = (label: string): HTMLInputElement => { const field = document.createElement("input"), wrapper = document.createElement("label"); field.setAttribute("aria-label", label); wrapper.append(label, field); dialog.content.append(wrapper); return field; };
  const sheet = select("管理工作表", initialShared.sheets.map(sheet => [sheet.sheetId, sheet.name] as const)), action = select("工作表操作", [["properties", "名称与可见性"], ["copy", "复制工作表"], ["insert", "新建工作表"], ["move", "移动工作表"], ["remove", "删除工作表"]]), name = input("工作表名称"), visibility = select("工作表可见性", [["visible", "显示"], ["hidden", "隐藏"], ["veryHidden", "深度隐藏"]]), before = select("放在工作表之前", [["", "末尾"], ...initialShared.sheets.map(sheet => [sheet.sheetId, sheet.name] as const)]);
  sheet.value = editor.surface.sheetId; name.maxLength = 31;
  const refresh = (): void => { for(const field of conflicts.values())field.parentElement!.remove();conflicts.clear(); const source = initialShared.sheets.find(value => value.sheetId === sheet.value)!; name.value = source.name; visibility.value = (source.metadata as unknown as { visibility?: string })?.visibility ?? "visible"; if (action.value === "copy" || action.value === "insert") { const base = action.value === "copy" ? source.name : "Sheet"; let serial = 2; do { const suffix = " (" + serial++ + ")"; name.value = base.slice(0, 31 - suffix.length) + suffix; } while (initialShared.sheets.some(sheet => sheet.name.toUpperCase() === name.value.toUpperCase())); } name.disabled = !["properties", "copy", "insert"].includes(action.value); visibility.disabled = action.value !== "properties"; before.disabled = !["copy", "insert", "move"].includes(action.value); };
  sheet.addEventListener("change", refresh); action.addEventListener("change", refresh); refresh(); return dialog;
}
