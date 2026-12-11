import { createWorkbenchId } from "./contracts.js";
import type { WorkbenchContextMenuItem } from "./contracts.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { captureWorkbenchScroll } from "./scroll-state.js";
export interface WorkbenchMenuOptions {
  readonly container: HTMLElement;
  readonly trigger?: HTMLElement;
  readonly items: () => readonly WorkbenchContextMenuItem[];
  readonly beforeOpen?: (element: HTMLElement, close: () => void) => void;
  readonly restoreFocus?: () => void;
  readonly onError?: (error: unknown) => void;
  readonly label?: string;
  readonly onClose?: () => void;
}
export interface WorkbenchMenu { readonly element: HTMLElement; open(x?: number, y?: number): void; close(restoreFocus?: boolean): void; dispose(): void }
export function createWorkbenchMenu(options: WorkbenchMenuOptions): WorkbenchMenu {
  const document = options.container.ownerDocument, view = document.defaultView!, element = document.createElement("div"), id = createWorkbenchId();
  element.className = "doffi-wb-menu"; element.id = id; element.setAttribute("role", "menu"); element.setAttribute("aria-label", options.label ?? "操作菜单"); element.hidden = true; element.tabIndex = -1;
  let controller: AbortController | undefined, disposed = false;
  const close = (restoreFocus = false): void => { controller?.abort(); controller = undefined; element.hidden = true; element.remove(); options.onClose?.(); options.trigger?.setAttribute("aria-expanded", "false"); if (restoreFocus) { if (options.restoreFocus) options.restoreFocus(); else options.trigger?.focus({ preventScroll: true }); } };
  const focusable = (): HTMLButtonElement[] => Array.from(element.querySelectorAll<HTMLButtonElement>("button:not(:disabled)"));
  element.addEventListener("pointerdown", event => { if (!(event.target as Element).matches("input,textarea,select")) event.preventDefault(); }); element.addEventListener("mousedown", event => { if (!(event.target as Element).matches("input,textarea,select")) event.preventDefault(); });
  element.addEventListener("keydown", event => {
    if (event.key === "Escape") { event.preventDefault(); event.stopPropagation(); close(true); return; }
    if ((event.target as Element).matches("input,textarea,select")) return;
    const items = focusable(), index = items.indexOf((element.getRootNode() as Document | ShadowRoot).activeElement as HTMLButtonElement);
    if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) { event.preventDefault(); event.stopPropagation(); const next = event.key === "Home" ? 0 : event.key === "End" ? items.length - 1 : (index + (event.key === "ArrowDown" ? 1 : -1) + items.length) % items.length; const chosen = items[next]; chosen?.focus({ preventScroll: true }); if (chosen) { const box = chosen.getBoundingClientRect(), viewport = element.getBoundingClientRect(); if (box.top < viewport.top) element.scrollTop -= viewport.top - box.top; else if (box.bottom > viewport.bottom) element.scrollTop += box.bottom - viewport.bottom; } }
    else if (event.key === "Enter" || event.key === " ") { event.preventDefault(); event.stopPropagation(); items[index]?.click(); }
  });
  const open = (x?: number, y?: number): void => {
    if (disposed || options.trigger?.matches(":disabled")) return; close(); controller = new view.AbortController(); const signal = controller.signal; element.replaceChildren();
    const cleaned: WorkbenchContextMenuItem[] = [];
    for (const item of options.items()) { if (item.separator && (!cleaned.length || cleaned[cleaned.length - 1]?.separator)) continue; cleaned.push(item); }
    if (cleaned[cleaned.length - 1]?.separator) cleaned.pop();
    for (const item of cleaned) {
      if (item.separator) { const separator = document.createElement("div"); separator.setAttribute("role", "separator"); element.append(separator); continue; }
      const button = document.createElement("button"); button.type = "button"; button.setAttribute("role", item.active === undefined ? "menuitem" : "menuitemcheckbox"); if (item.active !== undefined) button.setAttribute("aria-checked", String(item.active)); button.textContent = item.label ?? item.id ?? ""; button.disabled = item.enabled === false; if (item.id) button.dataset.commandId = item.id; if (item.reason) button.title = item.reason;
      button.addEventListener("click", () => { close(); try { void Promise.resolve(item.run?.()).catch(options.onError ?? (() => {})); } catch (error) { options.onError?.(error); } }); element.append(button);
    }
    options.container.append(element); ensureWorkbenchStyle(element, "doffi-workbench-chrome", workbenchChromeStyles); element.hidden = false;
    options.beforeOpen?.(element, () => close());
    const rect = options.trigger?.getBoundingClientRect(), top = y ?? rect?.bottom ?? 8, left = x ?? rect?.left ?? 8, box = element.getBoundingClientRect();
    element.style.left = Math.max(8, Math.min(left, view.innerWidth - box.width - 8)) + "px";
    element.style.top = Math.max(8, Math.min(top + box.height > view.innerHeight - 8 && y === undefined && rect ? rect.top - box.height : top, view.innerHeight - box.height - 8)) + "px";
    options.trigger?.setAttribute("aria-expanded", "true"); focusable()[0]?.focus({ preventScroll: true });
    document.addEventListener("pointerdown", event => { if (!event.composedPath().includes(element) && !event.composedPath().includes(options.trigger!)) close(); }, { capture: true, signal });
    const outsideFocus = (event: Event): void => { if (!event.composedPath().includes(element) && !event.composedPath().includes(options.trigger!)) close(); };
    document.addEventListener("focusin", outsideFocus, { capture: true, signal });
    const root = options.container.getRootNode(); if (root !== document) root.addEventListener("focusin", outsideFocus, { capture: true, signal });
    view.addEventListener("blur", () => close(), { signal }); view.addEventListener("resize", () => close(), { signal });
    const scrollChanged = captureWorkbenchScroll(options.trigger ?? options.container);
    const onScroll = (event: Event): void => { if (event.target !== element && !element.contains(event.target as Node) && scrollChanged(event)) close(); };
    document.addEventListener("scroll", onScroll, { capture: true, signal });
    if (root !== document) root.addEventListener("scroll", onScroll, { capture: true, signal });
  };
  const prevent = (event: Event): void => event.preventDefault(), toggle = (): void => { if (element.hidden) open(); else close(true); };
  const key = (event: KeyboardEvent): void => { if (event.key === "ArrowDown" || event.key === "ArrowUp") { event.preventDefault(); open(); if (event.key === "ArrowUp") focusable().slice(-1)[0]?.focus({ preventScroll: true }); } };
  options.trigger?.setAttribute("aria-controls", id); options.trigger?.setAttribute("aria-haspopup", "menu"); options.trigger?.setAttribute("aria-expanded", "false"); options.trigger?.addEventListener("pointerdown", prevent); options.trigger?.addEventListener("mousedown", prevent); options.trigger?.addEventListener("click", toggle); options.trigger?.addEventListener("keydown", key);
  return { element, open, close, dispose(): void { disposed = true; close(); options.trigger?.removeEventListener("pointerdown", prevent); options.trigger?.removeEventListener("mousedown", prevent); options.trigger?.removeEventListener("click", toggle); options.trigger?.removeEventListener("keydown", key); } };
}
export function createWorkbenchContextMenu(options: WorkbenchMenuOptions): WorkbenchMenu { return createWorkbenchMenu(options); }
