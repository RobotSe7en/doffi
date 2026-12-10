import { createWorkbenchId } from "./contracts.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
export interface WorkbenchDialogOptions {
  readonly title: string;
  readonly width?: string;
  readonly extraFooterButtons?: readonly { readonly label: string; readonly run: () => void | Promise<unknown>; readonly disabled?: boolean }[];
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
  selectTab(tab: number | string): void;
  setTabDisabled(tab: number | string, disabled: boolean): void;
  setTabHidden(tab: number | string, hidden: boolean): void;
  readonly activeTab: number;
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
  if (options.width) dialog.style.width = options.width;
  dialog.className = "doffi-wb-dialog"; heading.id = id + "-title"; heading.textContent = options.title; dialog.setAttribute("aria-labelledby", heading.id);
  content.className = "wb-dialog-content"; footer.className = "wb-dialog-footer"; tabs.className = "wb-dialog-tabs"; tabs.setAttribute("role", "tablist"); tabs.setAttribute("aria-label", options.title + "选项"); tabs.hidden = true;
  alert.setAttribute("role", "alert"); alert.hidden = true; dialog.append(heading, tabs, content, alert, footer);
  let stopLabels: (() => void) | undefined, busy = false, disposed = false, submitted = false, trigger = options.trigger, selection: unknown;
  const choices: { button: HTMLButtonElement; panel: HTMLDivElement }[] = [];
  let active = -1;
  const indexOf = (tab: number | string): number => typeof tab === "number" ? tab : choices.findIndex(item => item.button.textContent === tab);
  const select = (index: number): void => { if (index < 0) { active = -1; for (const item of choices) { item.button.setAttribute("aria-selected", "false"); item.button.tabIndex = -1; item.panel.hidden = true; } return; } if (!choices[index] || choices[index]!.button.disabled || choices[index]!.button.hidden) return; active = index; choices.forEach((item, i) => { item.button.setAttribute("aria-selected", String(i === index)); item.button.tabIndex = i === index ? 0 : -1; item.panel.hidden = i !== index; }); };
  const reconcileTabs = (): void => { const current = choices[active]; if (!current || current.button.disabled || current.button.hidden) select(choices.findIndex(item => !item.button.disabled && !item.button.hidden)); };
  const showError = (reason: unknown): void => { alert.textContent = reason instanceof Error ? reason.message : String(reason); alert.hidden = false; };
  const dispose = (): void => { if (disposed) return; disposed = true; if (dialog.open) dialog.close(); stopLabels?.(); stopLabels = undefined; dialog.remove(); };
  const close = (): void => { if (!busy && dialog.open) { dialog.close(); restoreOnce(); } else if (!busy) dispose(); };
  const restore = (): void => {
    const changed = options.selectionKey ? options.selectionKey() !== selection : false;
    if (options.restoreFocus) options.restoreFocus(submitted, changed); else if (!changed && trigger?.isConnected) trigger.focus({ preventScroll: true });
  };
  let restored = false;
  const restoreOnce = (): void => { if (restored) return; restored = true; restore(); };
  dialog.addEventListener("close", () => { if (!disposed) { restoreOnce(); dispose(); } });
  dialog.addEventListener("cancel", event => { event.preventDefault(); close(); });
  dialog.addEventListener("keydown", event => {
    if (event.key !== "Enter" || event.isComposing || event.defaultPrevented || (event.target as Element).matches("textarea,select,button")) return;
    const primary = footer.querySelector<HTMLButtonElement>("button.primary:not(:disabled)"); if (primary) { event.preventDefault(); primary.click(); }
  });
  for (const extra of options.extraFooterButtons ?? []) {
    const button = document.createElement("button"); button.type = "button"; button.textContent = extra.label; button.className = "wb-dialog-extra"; button.disabled = !!extra.disabled;
    button.addEventListener("click", () => { if (!busy) void Promise.resolve().then(extra.run).catch(showError); }); footer.append(button);
  }
  if (options.onSubmit) {
    const cancel = document.createElement("button"), accept = document.createElement("button"); cancel.type = accept.type = "button"; cancel.textContent = "取消"; accept.textContent = options.submitLabel ?? "确定"; accept.className = "primary"; footer.append(cancel, accept);
    cancel.addEventListener("click", close);
    accept.addEventListener("click", () => {
      if (busy || disposed) return;
      const invalid = Array.from(dialog.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>("input,select,textarea")).find(field => !field.checkValidity());
      if (invalid) { const index = choices.findIndex(item => item.panel.contains(invalid)); if (index >= 0) { choices[index]!.button.hidden = false; choices[index]!.button.disabled = false; select(index); } invalid.focus(); invalid.reportValidity(); showError(invalid.validationMessage); return; }
      busy = true; accept.disabled = cancel.disabled = true; alert.hidden = true;
      void Promise.resolve().then(options.onSubmit).then(() => { if (!disposed) { submitted = true; busy = false; dialog.close(); restoreOnce(); } }, reason => { if (!disposed) { busy = false; accept.disabled = cancel.disabled = false; showError(reason); } });
    });
  }
  return { dialog, content, footer,
    get activeTab(): number { return active; }, selectTab(tab): void { select(indexOf(tab)); },
    setTabDisabled(tab, disabled): void { const item = choices[indexOf(tab)]; if (!item) return; item.button.disabled = disabled; reconcileTabs(); },
    setTabHidden(tab, hidden): void { const item = choices[indexOf(tab)]; if (!item) return; item.button.hidden = hidden; reconcileTabs(); },
    tab(label: string): HTMLDivElement {
      const button = document.createElement("button"), panel = document.createElement("div"), index = choices.length;
      button.type = "button"; button.textContent = label; button.id = id + "-tab-" + index; panel.id = id + "-panel-" + index; panel.hidden = true; button.setAttribute("role", "tab"); button.setAttribute("aria-controls", panel.id); button.setAttribute("aria-selected", "false"); button.tabIndex = -1; panel.setAttribute("role", "tabpanel"); panel.setAttribute("aria-labelledby", button.id); tabs.hidden = false; tabs.append(button); content.append(panel); choices.push({ button, panel }); reconcileTabs();
      button.addEventListener("click", () => select(index)); button.addEventListener("keydown", event => { if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return; event.preventDefault(); const available = choices.filter(item => !item.button.disabled && !item.button.hidden), at = available.findIndex(item => item.button === button), next = event.key === "Home" ? 0 : event.key === "End" ? available.length - 1 : (at + (event.key === "ArrowRight" ? 1 : -1) + available.length) % available.length, item = available[next]; if (item) { select(choices.indexOf(item)); item.button.focus(); } }); return panel;
    },
    show(): void {
      if (disposed || dialog.open) return; trigger ??= ((options.container?.getRootNode() as Document | ShadowRoot | undefined)?.activeElement ?? document.activeElement) as HTMLElement | null; selection = options.selectionKey?.();
      (options.container ?? document.body).append(dialog); ensureWorkbenchStyle(dialog, "doffi-workbench-chrome", workbenchChromeStyles); stopLabels = observeOfficeCheckboxLabels(dialog);
      try { dialog.showModal(); (Array.from(content.querySelectorAll<HTMLElement>("input:not(:disabled),textarea:not(:disabled),select:not(:disabled)")).find(field => !field.closest("[hidden]")) ?? footer.querySelector<HTMLElement>("button.primary:not(:disabled)") ?? dialog.querySelector<HTMLElement>("button:not(:disabled)") ?? dialog).focus(); } catch (error) { dispose(); throw error; }
    }, close, error: showError, dispose,
  };
}
