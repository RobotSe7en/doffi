import { createWorkbenchId } from "./contracts.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { captureWorkbenchScroll } from "./scroll-state.js";
/** Shared editable Office lists for the ordinary DOM font dialogs. */
export function attachWorkbenchFieldList(input: HTMLInputElement, values: readonly string[], externalSignal?: AbortSignal, fontPreview = false): { dispose(): void; close(): void } {
  const document = input.ownerDocument, view = document.defaultView!, holder = document.createElement("span"), caret = document.createElement("button"), popup = document.createElement("div");
  const controller = new view.AbortController(), signal = controller.signal;
  const original = new Map(["list", "role", "aria-autocomplete", "aria-expanded", "aria-controls", "aria-activedescendant"].map(name => [name, input.getAttribute(name)]));
  const label = input.getAttribute("aria-label") || "列表";
  holder.className = "wb-combobox wb-field-list"; popup.className = "doffi-wb-menu wb-combobox-options"; popup.hidden = true;
  popup.id = createWorkbenchId(); popup.setAttribute("role", "listbox"); popup.setAttribute("aria-label", label + "选项");
  input.removeAttribute("list"); input.setAttribute("role", "combobox"); input.setAttribute("aria-autocomplete", "list"); input.setAttribute("aria-expanded", "false"); input.setAttribute("aria-controls", popup.id);
  caret.type = "button"; caret.textContent = "⌄"; caret.tabIndex = -1; caret.setAttribute("aria-label", "展开" + label); caret.setAttribute("aria-expanded", "false");
  input.replaceWith(holder); holder.append(input, caret, popup);
  let active = -1, choices: string[] = [];
  let scrollChanged: ((event: Event) => boolean) | undefined;
  const close = () => { popup.hidden = true; input.setAttribute("aria-expanded", "false"); caret.setAttribute("aria-expanded", "false"); input.removeAttribute("aria-activedescendant"); };
  const select = (value: string) => { input.value = value; close(); input.dispatchEvent(new view.Event("input", { bubbles: true })); input.dispatchEvent(new view.Event("change", { bubbles: true })); close(); input.focus(); };
  const mark = () => { [...popup.children].forEach((button, index) => button.setAttribute("aria-selected", String(index === active))); const button = popup.children[active] as HTMLElement | undefined; if (button) { input.setAttribute("aria-activedescendant", button.id); const top = button.offsetTop, bottom = top + button.offsetHeight; if (top < popup.scrollTop) popup.scrollTop = top; else if (bottom > popup.scrollTop + popup.clientHeight) popup.scrollTop = bottom - popup.clientHeight; } };
  const open = (filter = "") => {
    if (input.disabled || signal.aborted) return;
    choices = values.filter(value => value.toLowerCase().includes(filter.toLowerCase())); active = choices.indexOf(input.value); popup.replaceChildren();
    for (const [index, value] of choices.entries()) { const button = document.createElement("button"); button.type = "button"; button.tabIndex = -1; button.id = popup.id + "-" + index; button.setAttribute("role", "option"); button.textContent = value;
      if (fontPreview) button.style.fontFamily = JSON.stringify(value) + ",sans-serif";
      button.addEventListener("mousedown", event => event.preventDefault()); button.addEventListener("click", () => select(value)); popup.append(button); }
    const rect = holder.getBoundingClientRect(), width = Math.min(view.innerWidth - 24, fontPreview ? Math.max(rect.width, 250) : Math.max(rect.width, 90));
    const below = view.innerHeight - rect.bottom - 12, above = rect.top - 12, up = below < 130 && above > below, height = Math.min(260, up ? above : below);
    popup.style.width = width + "px"; popup.style.left = Math.max(12, Math.min(rect.left, view.innerWidth - width - 12)) + "px"; popup.style.top = (up ? Math.max(12, rect.top - Math.min(height, choices.length * 30)) : rect.bottom) + "px"; popup.style.maxHeight = height + "px";
    popup.hidden = false; input.setAttribute("aria-expanded", "true"); caret.setAttribute("aria-expanded", "true"); mark(); scrollChanged = captureWorkbenchScroll(holder);
  };
  caret.addEventListener("mousedown", event => event.preventDefault(), { signal }); caret.addEventListener("click", () => { if (popup.hidden) open(); else close(); input.focus(); }, { signal });
  input.addEventListener("keydown", event => {
    if (event.isComposing) return;
    if (event.key === "Escape" && !popup.hidden) { event.preventDefault(); event.stopPropagation(); close(); }
    else if (event.key === "Tab") close();
    else if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) { event.preventDefault(); if (popup.hidden) open(); active = event.key === "Home" ? 0 : event.key === "End" ? choices.length - 1 : Math.max(0, Math.min(choices.length - 1, active + (event.key === "ArrowDown" ? 1 : -1))); mark(); }
    else if (event.key === "Enter" && !popup.hidden && choices[active]) { event.preventDefault(); event.stopPropagation(); select(choices[active]!); }
  }, { signal });
  input.addEventListener("input", event => { if (event.isTrusted) open(input.value); }, { signal });
  input.getRootNode().addEventListener("pointerdown", event => { if (!event.composedPath().includes(holder)) close(); }, { signal });
  caret.addEventListener("pointerdown", event => event.preventDefault(), { signal });
  popup.addEventListener("pointerdown", event => event.preventDefault(), { signal });
  popup.addEventListener("mousedown", event => event.preventDefault(), { signal });
  input.addEventListener("blur", close, { signal }); view.addEventListener("blur", close, { signal });
  const scroll = (event: Event): void => { if (!popup.hidden && event.target !== input && !event.composedPath().includes(popup) && scrollChanged?.(event)) close(); };
  document.addEventListener("scroll", scroll, { capture: true, signal });
  const root = input.getRootNode(); if (root !== document) root.addEventListener("scroll", scroll, { capture: true, signal });
  view.addEventListener("resize", close, { signal });
  ensureWorkbenchStyle(holder, "doffi-workbench-chrome", workbenchChromeStyles);
  let disposed = false;
  const dispose = (): void => { if (disposed) return; disposed = true; close(); controller.abort(); if (holder.parentNode) holder.replaceWith(input); for (const [name, value] of original) { if (value === null) input.removeAttribute(name); else input.setAttribute(name, value); } externalSignal?.removeEventListener("abort", dispose); };
  if (externalSignal?.aborted) dispose(); else externalSignal?.addEventListener("abort", dispose, { once: true });
  return { close, dispose };
}
