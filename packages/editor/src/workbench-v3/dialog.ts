import { createWorkbenchId } from "./contracts.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
export interface WorkbenchDialogOptions {
  readonly title: string;
  readonly container?: HTMLElement;
  readonly trigger?: HTMLElement | null;
  readonly submitLabel?: string;
  readonly onSubmit?: () => void | Promise<unknown>;
  readonly selectionKey?: () => unknown;
  readonly restoreFocus?: (submitted: boolean, userChangedSelection: boolean) => void;
}
export interface WorkbenchDialog {
  readonly dialog: HTMLDialogElement;
  readonly content: HTMLDivElement;
  readonly footer: HTMLDivElement;
  tab(label: string): HTMLDivElement;
  show(): void;
  close(): void;
  error(reason: unknown): void;
  dispose(): void;
}
/** Explicit checkbox label projection works in Firefox 115 without parent selectors. */
export function observeOfficeCheckboxLabels(root: HTMLElement): () => void {
  const mark = (): void => { for (const label of root.querySelectorAll("label")) label.classList.toggle("office-checkbox-label", !!label.querySelector('input[type="checkbox"]')); };
  mark(); const Observer = root.ownerDocument.defaultView?.MutationObserver;
  if (!Observer) return () => {};
  const observer = new Observer(mark); observer.observe(root, { childList: true, subtree: true, attributes: true, attributeFilter: ["type"] });
  return () => observer.disconnect();
}
export function createWorkbenchDialog(document: Document, options: WorkbenchDialogOptions): WorkbenchDialog {
  const dialog = document.createElement("dialog"), heading = document.createElement("h2"), content = document.createElement("div"), footer = document.createElement("div"), tabs = document.createElement("div"), alert = document.createElement("p"), id = createWorkbenchId();
  dialog.className = "doffi-wb-dialog"; heading.id = id + "-title"; heading.textContent = options.title; dialog.setAttribute("aria-labelledby", heading.id);
  content.className = "wb-dialog-content"; footer.className = "wb-dialog-footer"; tabs.className = "wb-dialog-tabs"; tabs.setAttribute("role", "tablist"); tabs.setAttribute("aria-label", options.title + "选项"); tabs.hidden = true;
  alert.setAttribute("role", "alert"); alert.hidden = true; dialog.append(heading, tabs, content, alert, footer);
  let stopLabels: (() => void) | undefined, busy = false, disposed = false, submitted = false, trigger = options.trigger, selection: unknown;
  const choices: { button: HTMLButtonElement; panel: HTMLDivElement }[] = [];
  const select = (index: number): void => { choices.forEach((item, i) => { item.button.setAttribute("aria-selected", String(i === index)); item.button.tabIndex = i === index ? 0 : -1; item.panel.hidden = i !== index; }); };
  const showError = (reason: unknown): void => { alert.textContent = reason instanceof Error ? reason.message : String(reason); alert.hidden = false; };
  const dispose = (): void => { if (disposed) return; disposed = true; if (dialog.open) dialog.close(); stopLabels?.(); stopLabels = undefined; dialog.remove(); };
  const close = (): void => { if (!busy && dialog.open) dialog.close(); else if (!busy) dispose(); };
  const restore = (): void => {
    const changed = options.selectionKey ? options.selectionKey() !== selection : false;
    if (options.restoreFocus) options.restoreFocus(submitted, changed); else if (!changed && trigger?.isConnected) trigger.focus({ preventScroll: true });
  };
  dialog.addEventListener("close", () => { if (!disposed) restore(); dispose(); });
  dialog.addEventListener("cancel", event => { event.preventDefault(); close(); });
  dialog.addEventListener("keydown", event => {
    if (event.key !== "Enter" || event.isComposing || event.defaultPrevented || (event.target as Element).matches("textarea,select,button")) return;
    const primary = footer.querySelector<HTMLButtonElement>("button.primary:not(:disabled)"); if (primary) { event.preventDefault(); primary.click(); }
  });
  if (options.onSubmit) {
    const cancel = document.createElement("button"), accept = document.createElement("button"); cancel.type = accept.type = "button"; cancel.textContent = "取消"; accept.textContent = options.submitLabel ?? "确定"; accept.className = "primary"; footer.append(cancel, accept);
    cancel.addEventListener("click", close);
    accept.addEventListener("click", () => {
      if (busy || disposed) return;
      const invalid = Array.from(dialog.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>("input,select,textarea")).find(field => !field.checkValidity());
      if (invalid) { const index = choices.findIndex(item => item.panel.contains(invalid)); if (index >= 0) select(index); invalid.reportValidity(); showError(invalid.validationMessage); return; }
      busy = true; accept.disabled = cancel.disabled = true; alert.hidden = true;
      void Promise.resolve().then(options.onSubmit).then(() => { if (!disposed) { submitted = true; busy = false; dialog.close(); } }, reason => { if (!disposed) { busy = false; accept.disabled = cancel.disabled = false; showError(reason); } });
    });
  }
  return { dialog, content, footer,
    tab(label: string): HTMLDivElement {
      const button = document.createElement("button"), panel = document.createElement("div"), index = choices.length;
      button.type = "button"; button.textContent = label; button.id = id + "-tab-" + index; panel.id = id + "-panel-" + index; button.setAttribute("role", "tab"); button.setAttribute("aria-controls", panel.id); panel.setAttribute("role", "tabpanel"); panel.setAttribute("aria-labelledby", button.id); tabs.hidden = false; tabs.append(button); content.append(panel); choices.push({ button, panel }); select(0);
      button.addEventListener("click", () => select(index)); button.addEventListener("keydown", event => { if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return; event.preventDefault(); const next = event.key === "Home" ? 0 : event.key === "End" ? choices.length - 1 : (index + (event.key === "ArrowRight" ? 1 : -1) + choices.length) % choices.length; select(next); choices[next]!.button.focus(); }); return panel;
    },
    show(): void {
      if (disposed || dialog.open) return; trigger ??= ((options.container?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? document.activeElement) as HTMLElement | null; selection = options.selectionKey?.();
      (options.container ?? document.body).append(dialog); ensureWorkbenchStyle(dialog, "doffi-workbench-chrome", workbenchChromeStyles); stopLabels = observeOfficeCheckboxLabels(dialog);
      try { dialog.showModal(); (Array.from(content.querySelectorAll<HTMLElement>("input:not(:disabled),textarea:not(:disabled),select:not(:disabled)")).find(field => !field.closest("[hidden]")) ?? footer.querySelector<HTMLElement>("button.primary:not(:disabled)") ?? dialog.querySelector<HTMLElement>("button:not(:disabled)") ?? dialog).focus(); } catch (error) { dispose(); throw error; }
    }, close, error: showError, dispose,
  };
}
