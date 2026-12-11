import { createWorkbenchId } from "./contracts.js";
import { observeOfficeCheckboxLabels } from "./dialog.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
export interface WorkbenchDockedPaneOptions {
  readonly title: string; readonly ariaLabel?: string; readonly dock?: "left" | "right" | "floating";
  readonly closeLabel?: string; readonly width?: string; readonly container?: HTMLElement | ShadowRoot;
  readonly trigger?: HTMLElement | null; readonly signal?: AbortSignal;
  readonly onClose?: () => void; readonly restoreFocus?: () => void;
}
export interface WorkbenchDockedPane {
  readonly panel: HTMLElement; readonly header: HTMLElement; readonly body: HTMLElement; readonly closeButton: HTMLButtonElement;
  show(parent?: HTMLElement | ShadowRoot): void; close(): void; dispose(): void;
}
const panes = new WeakMap<HTMLElement, () => void>();
export function replaceSameSideDock(parent: ShadowRoot | HTMLElement, dock: "left" | "right" | "floating", keep?: HTMLElement): void {
  for (const panel of parent.querySelectorAll<HTMLElement>('.wb-dock-pane[data-dock="' + dock + '"]')) if (panel !== keep) panes.get(panel)?.();
}
export function createWorkbenchDockedPane(document: Document, options: WorkbenchDockedPaneOptions): WorkbenchDockedPane {
  const view = document.defaultView!, controller = new view.AbortController(), signal = controller.signal, panel = document.createElement("section"), header = document.createElement("div"), title = document.createElement("h3"), body = document.createElement("div"), closeButton = document.createElement("button");
  let disposed = false, trigger = options.trigger;
  panel.className = "wb-dock-pane"; panel.dataset.dock = options.dock ?? "right"; panel.setAttribute("role", "region"); panel.setAttribute("aria-label", options.ariaLabel ?? options.title); if (options.width) panel.style.width = options.width;
  header.className = "wb-dock-header"; title.textContent = options.title; title.id = createWorkbenchId(); panel.setAttribute("aria-labelledby", title.id); body.className = "wb-dock-body";
  closeButton.type = "button"; closeButton.textContent = "×"; closeButton.setAttribute("aria-label", options.closeLabel ?? "关闭" + options.title); header.append(title, closeButton); panel.append(header, body);
  const stopLabels = observeOfficeCheckboxLabels(panel);
  const dispose = (): void => { if (disposed) return; disposed = true; controller.abort(); stopLabels(); panel.remove(); panes.delete(panel); options.signal?.removeEventListener("abort", dispose); };
  const close = (): void => { if (disposed) return; dispose(); options.onClose?.(); if (options.restoreFocus) options.restoreFocus(); else if (trigger?.isConnected) trigger.focus({ preventScroll: true }); };
  panes.set(panel, close); closeButton.addEventListener("click", close, { signal }); panel.addEventListener("keydown", event => { if (event.key === "Escape" && !event.defaultPrevented) { event.preventDefault(); event.stopPropagation(); close(); } }, { signal });
  const show = (parent = options.container): void => { if (disposed || !parent) return; const root = parent.getRootNode() as Document | ShadowRoot; trigger ??= root.activeElement as HTMLElement | null; replaceSameSideDock(parent, options.dock ?? "right", panel); parent.append(panel); ensureWorkbenchStyle(panel, "doffi-workbench-chrome", workbenchChromeStyles); };
  if (options.signal?.aborted) dispose(); else options.signal?.addEventListener("abort", dispose, { once: true });
  if (options.container) show(); return { panel, header, body, closeButton, show, close, dispose };
}
