import type { WordV3Editor } from "../word-v3/editor.js";
import { firstWordWorkbenchParagraph } from "./word-panels.js";
import { wordV3DomPoint } from "../word-v3/selection.js";
import { createWorkbenchContextMenu } from "./menu.js";
import type { WorkbenchMenu } from "./menu.js";
import type { WorkbenchCommandState, WorkbenchCommandTarget, WorkbenchContextMenuExtension, WorkbenchContextMenuItem } from "./contracts.js";
export interface WordWorkbenchContextMenuOptions {
  readonly container: HTMLElement;
  readonly editor: WordV3Editor;
  readonly target: WorkbenchCommandTarget;
  readonly extensions?: readonly WorkbenchContextMenuExtension[];
  readonly onError?: (error: unknown) => void;
}
/** Hit coordinates stay in the viewport; the fixed menu is outside the canvas. */
export function createWordV3WorkbenchContextMenu(options: WordWorkbenchContextMenuOptions): WorkbenchMenu {
  const { editor, target } = options;
  let hit: Element | null = null, image = false, native = false;
  const menu = createWorkbenchContextMenu({ container: options.container, label: "Word 上下文菜单", items: () => {
    const commands = target.commands(), states = new Map<string, WorkbenchCommandState>(commands.map(command => [command.id, command]));
    const item = (id: string): WorkbenchContextMenuItem => {
      const state = states.get(id);
      return { id, label: state?.label ?? id, enabled: !!state?.enabled && !(native && id !== "copy"), ...(state?.reason ? { reason: state.reason } : {}), run: () => target.executeCommand(id) };
    };
    const items: WorkbenchContextMenuItem[] = image ? [item("cut"), item("copy"), item("delete-image")] : [item("cut"), item("copy"), item("paste"), item("paste-merge"), item("paste-plain"), { separator: true }, item("clear-format"), item("font-dialog"), item("paragraph-dialog"), item("paste-special"), { separator: true }, item("link"), item("comment")];
    if (!image && hit?.closest("td,th")) items.push({ separator: true }, ...["table-row-before", "table-row-after", "table-row-delete", "table-column-before", "table-column-after", "table-column-delete", "table-merge", "table-split"].map(item));
    for (const extension of options.extensions ?? []) items.push(...extension({ kind: "document", target: hit, mode: editor.mode, commands }));
    return items;
  }, restoreFocus: () => { editor.canvas.stage.focus({ preventScroll: true }); editor.input.restore(); }, ...(options.onError ? { onError: options.onError } : {}) });
  const context = (event: MouseEvent): void => {
    if (event.shiftKey || editor.input.composing) return;
    hit = event.composedPath().find(value => (value as Node).nodeType === 1) as Element | undefined ?? null;
    if (!hit || !editor.canvas.stage.contains(hit)) return;
    native = !!hit.closest("[data-word-native-object]");
    const img = hit.closest<HTMLImageElement>("img[data-word-asset-sha256]"); image = !!img && !native;
    try {
      if (img && !native) editor.selectInlineImage(img);
      else if (hit.closest("td,th")) {
        const cell = hit.closest("td,th"), focus = editor.selection.range?.focus;
        let point = wordV3DomPoint(editor.canvas.stage, hit, 0);
        if (!point) { const id = cell?.getAttribute("data-node-id"); for (const chunkId of editor.session.loadedChunkIds) { const node = id ? editor.session.getChunk(chunkId)?.nodes.get(id) : undefined, paragraph = node ? firstWordWorkbenchParagraph(node) : undefined; if (paragraph) { point = { chunkId, nodeId: paragraph.nodeId, offset: 0 }; break; } } }
        const contextCell = editor.getState().inTable;
        if (point && (!focus || contextCell?.cellNodeId !== cell?.getAttribute("data-node-id"))) { editor.selection.set(point); editor.changedSelection(); }
      }
      event.preventDefault(); menu.open(event.clientX, event.clientY);
    } catch (error) { options.onError?.(error); }
  };
  editor.canvas.stage.addEventListener("contextmenu", context);
  return { element: menu.element, open: menu.open, close: menu.close, dispose(): void { editor.canvas.stage.removeEventListener("contextmenu", context); menu.dispose(); } };
}
