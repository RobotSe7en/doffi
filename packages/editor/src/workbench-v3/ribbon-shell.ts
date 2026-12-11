import { createWorkbenchMenu } from "./menu.js";
import type { WorkbenchContextMenuItem } from "./contracts.js";
import { createWorkbenchId } from "./contracts.js";
import type { WorkbenchCommandState, WorkbenchCommandTarget, WorkbenchContextualTabSpec, WorkbenchKind, WorkbenchMode, WorkbenchTabSpec, WorkbenchUpdate } from "./contracts.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { createOfficeIcon } from "./icons.js";
import type { OfficeIconName } from "./icons.js";
const wordInstances = new WeakMap<Document, Set<HTMLElement>>();
export interface RibbonShellOptions extends WorkbenchUpdate {
  readonly kind: WorkbenchKind;
  readonly target: WorkbenchCommandTarget;
  readonly tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[];
  readonly onModeChange: (mode: WorkbenchMode) => void;
  readonly onError?: (error: unknown) => void;
  readonly composing?: () => boolean;
}
export interface RibbonShell {
  readonly element: HTMLElement;
  readonly header: HTMLElement;
  readonly content: HTMLElement;
  readonly status: HTMLElement;
  readonly panel: HTMLElement;
  readonly activeTab: string;
  trackControls(element: HTMLElement): void;
  setTab(id: string): void;
  setTabs(tabs: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[]): void;
  update(options: WorkbenchUpdate): void;
  refresh(): void;
  dispose(): void;
}
export function createWorkbenchButton(parent: HTMLElement, id: string, target: WorkbenchCommandTarget, label?: string, onError: (error: unknown) => void = () => {}, icon?: OfficeIconName): HTMLButtonElement {
  const button = parent.ownerDocument.createElement("button"); button.type = "button"; button.dataset.commandId = id;
  const text = parent.ownerDocument.createElement("span"); text.textContent = label ?? target.commands().find(command => command.id === id)?.label ?? id;
  if (icon) button.append(createOfficeIcon(icon, 15, parent.ownerDocument)); button.append(text);
  button.addEventListener("pointerdown", event => event.preventDefault()); button.addEventListener("mousedown", event => event.preventDefault());
  button.addEventListener("click", () => { void target.executeCommand(id).catch(onError); }); parent.append(button); return button;
}
export interface WorkbenchGroupLauncher { readonly id: string; readonly target: WorkbenchCommandTarget; readonly label?: string; readonly onError?: (error: unknown) => void }
export function createWorkbenchGroup(parent: HTMLElement, label: string, launcher?: WorkbenchGroupLauncher): HTMLElement {
  const group = parent.ownerDocument.createElement("fieldset"), legend = parent.ownerDocument.createElement("legend"); group.className = "wb-group"; legend.textContent = label; group.append(legend); if (launcher) { const button = createWorkbenchButton(group, launcher.id, launcher.target, launcher.label ?? label + "选项", launcher.onError, "launcher"); button.className = "wb-group-launcher"; button.setAttribute("aria-label", launcher.label ?? label + "选项"); } parent.append(group); return group;
}
export interface WorkbenchSplitButtonOptions extends WorkbenchGroupLauncher { readonly items: () => readonly WorkbenchContextMenuItem[]; readonly icon?: OfficeIconName }
export function createWorkbenchSplitButton(parent: HTMLElement, options: WorkbenchSplitButtonOptions): { readonly element: HTMLElement; readonly button: HTMLButtonElement; readonly toggle: HTMLButtonElement; readonly menu: ReturnType<typeof createWorkbenchMenu>; dispose(): void } {
  const element = parent.ownerDocument.createElement("span"); element.className = "wb-split-button"; parent.append(element);
  const button = createWorkbenchButton(element, options.id, options.target, options.label, options.onError, options.icon), toggle = parent.ownerDocument.createElement("button"); toggle.type = "button"; toggle.textContent = "▾"; toggle.dataset.commandId = options.id; toggle.setAttribute("aria-label", "展开" + (options.label ?? options.id)); element.append(toggle);
  const menu = createWorkbenchMenu({ container: element, trigger: toggle, ...(options.label ? { label: options.label } : {}), items: options.items, ...(options.onError ? { onError: options.onError } : {}) });
  return { element, button, toggle, menu, dispose(): void { menu.dispose(); element.remove(); } };
}
function updateCommandControls(root: HTMLElement, commands: readonly WorkbenchCommandState[]): void {
  const states = new Map(commands.map(command => [command.id, command]));
  for (const control of [...(root.matches("[data-command-id]") ? [root as HTMLButtonElement | HTMLInputElement | HTMLSelectElement] : []), ...root.querySelectorAll<HTMLButtonElement | HTMLInputElement | HTMLSelectElement>("[data-command-id]")]) {
    if (control.closest(".doffi-wb-menu")) continue;
    const state = states.get(control.dataset.commandId!); control.disabled = !state?.enabled; control.title = state?.reason ?? state?.label ?? "";
    if (state?.active !== undefined) control.setAttribute("aria-pressed", String(state.active)); else control.removeAttribute("aria-pressed");
  }
}
export function createRibbonShell(container: HTMLElement, options: RibbonShellOptions): RibbonShell {
  const document = container.ownerDocument, view = document.defaultView!, id = createWorkbenchId(), root = document.createElement("section"), header = document.createElement("header"), title = document.createElement("h1"), qat = document.createElement("div"), extras = document.createElement("div"), tablist = document.createElement("div"), panel = document.createElement("div"), content = document.createElement("div"), status = document.createElement("footer");
  let config: RibbonShellOptions = options, tabs = options.tabs, active = options.activeTab ?? "home", disposed = false, tips = false, altOnly = false, prefix = "", extraSource = options.hostActions?.headerExtras;
  const tracked = new Set<HTMLElement>(), applyCommands = (commands: readonly WorkbenchCommandState[]): void => { for (const element of [header, panel, status, ...tracked]) updateCommandControls(element, commands); };
  if (options.kind === "document") { let instances = wordInstances.get(document); if (!instances) wordInstances.set(document, instances = new Set()); instances.add(root); }
  const entries = new Map<string, { button: HTMLButtonElement; panel: HTMLElement; spec: WorkbenchTabSpec | WorkbenchContextualTabSpec; rendered: boolean }>();
  root.className = "doffi-wb-root" + (options.className ? " " + options.className : ""); root.dataset.kind = options.kind; root.dataset.doffiWorkbench = options.kind; root.id = id;
  header.className = "wb-titlebar"; qat.className = "wb-qat"; qat.setAttribute("role", "toolbar"); qat.setAttribute("aria-label", "快速访问"); extras.className = "wb-header-extras";
  const file = document.createElement("button"); file.type = "button"; file.textContent = "文件"; file.setAttribute("aria-label", "文件菜单"); file.addEventListener("click", () => setTab("file")); qat.append(file);
  for (const [command, label] of [["undo", "撤销"], ["redo", "重做"], ["print", "打印预览"], ["export-native", options.kind === "document" ? "下载 DOCX" : options.kind === "workbook" ? "下载 XLSX" : "下载 PPTX"]] as const) createWorkbenchButton(qat, command, options.target, label, options.onError, command === "export-native" ? "download" : command);
  const back = document.createElement("button"); back.type = "button"; const backLabel = document.createElement("span"); backLabel.textContent = "返回首页"; back.append(createOfficeIcon("home", 15, document), backLabel); back.addEventListener("click", () => { void Promise.resolve(config.hostActions?.onBack?.()).catch(config.onError ?? (() => {})); });
  const autosave = document.createElement("span"), saveSwitch = document.createElement("button"); autosave.className = "wb-autosave"; autosave.textContent = "自动保存"; saveSwitch.type = "button"; saveSwitch.setAttribute("role", "switch"); saveSwitch.setAttribute("aria-label", "自动保存"); saveSwitch.addEventListener("click", () => { const auto = config.hostActions?.autosave; if (auto) auto.onChange(!auto.enabled); }); autosave.append(saveSwitch);
  const mode = document.createElement("button"); mode.type = "button"; mode.addEventListener("click", () => { try { config.onModeChange(config.mode === "edit" ? "readonly" : "edit"); } catch (error) { config.onError?.(error); } });
  const modeLabel = document.createElement("span"); mode.append(createOfficeIcon("edit", 15, document), modeLabel);
  header.append(qat, back, autosave, createOfficeIcon(options.kind === "document" ? "word" : options.kind === "workbook" ? "excel" : "powerPoint", 20, document), title, extras, mode);
  tablist.className = "wb-tabs"; tablist.setAttribute("role", "tablist"); tablist.setAttribute("aria-label", "功能区"); panel.className = "wb-ribbon"; content.className = "wb-content"; status.className = "wb-status"; status.setAttribute("role", "status"); root.append(header, tablist, panel, content, status); container.append(root); ensureWorkbenchStyle(root, "doffi-workbench-chrome", workbenchChromeStyles);
  const visible = (spec: WorkbenchTabSpec): boolean => spec.visible !== false && (!("isVisible" in spec) || (spec as WorkbenchContextualTabSpec).isVisible?.() !== false);
  const allowed = (spec: WorkbenchTabSpec): boolean => visible(spec) && !(config.mode === "readonly" && (spec.editOnly || "contextual" in spec));
  const closeTips = (): void => { tips = false; prefix = ""; for (const tip of tablist.querySelectorAll(".office-keytip")) tip.remove(); };
  function setTab(next: string): void {
    const entry = entries.get(next) ?? Array.from(entries.values()).find(value => value.spec.label === next); if (!entry || !allowed(entry.spec)) return;
    active = entry.spec.id; panel.scrollLeft = 0; closeTips(); refresh();
  }
  function refresh(): void {
    if (disposed) return;
    const current = entries.get(active); if (!current || !allowed(current.spec)) active = "home";
    title.textContent = config.title ?? "未命名"; root.dataset.mode = config.mode ?? "edit"; file.disabled = !!config.busy;
    modeLabel.textContent = config.mode === "edit" ? "切换查看" : "切换编辑"; mode.setAttribute("aria-label", modeLabel.textContent); mode.disabled = !!config.busy || !!config.composing?.();
    back.hidden = !config.hostActions?.onBack; back.disabled = !!config.busy; autosave.hidden = !config.hostActions?.autosave;
    saveSwitch.disabled = !!config.busy || !config.hostActions?.autosave || !!config.hostActions.autosave.disabled; saveSwitch.setAttribute("aria-checked", String(config.hostActions?.autosave?.enabled ?? false)); saveSwitch.textContent = config.hostActions?.autosave?.enabled ? "开" : "关";
    const collapsed = config.mode === "readonly" && active === "home"; panel.hidden = collapsed; panel.dataset.collapsed = String(collapsed);
    for (const [key, entry] of entries) {
      entry.button.hidden = !visible(entry.spec) || config.mode === "readonly" && "contextual" in entry.spec;
      entry.button.disabled = !allowed(entry.spec); entry.button.tabIndex = key === active ? 0 : -1; entry.button.setAttribute("aria-selected", String(key === active)); entry.panel.hidden = key !== active;
      if (key === active && !collapsed && !entry.rendered) { entry.rendered = true; entry.spec.render(entry.panel); }
    }
    applyCommands(config.target.commands());
    const source = config.hostActions?.headerExtras; if (source !== extraSource || !extras.childNodes.length && source) { extraSource = source; extras.replaceChildren(); if (source) extras.append(typeof source === "function" ? source() : source); }
  }
  const setTabs = (next: readonly (WorkbenchTabSpec | WorkbenchContextualTabSpec)[]): void => {
    tabs = next;
    const ids = new Set(next.map(spec => spec.id)); for (const [key, entry] of entries) if (!ids.has(key)) { entry.button.remove(); entry.panel.remove(); entries.delete(key); }
    for (const spec of next) {
      const existing = entries.get(spec.id); if (existing) { existing.spec = spec; continue; }
      const button = document.createElement("button"), pane = document.createElement("div"); button.type = "button"; button.textContent = spec.label; button.id = id + "-tab-" + spec.id; pane.id = id + "-panel-" + spec.id; button.setAttribute("role", "tab"); button.setAttribute("aria-controls", pane.id); pane.setAttribute("role", "tabpanel"); pane.setAttribute("aria-labelledby", button.id); button.addEventListener("pointerdown", event => event.preventDefault()); button.addEventListener("click", () => setTab(spec.id));
      button.addEventListener("keydown", event => { if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) return; event.preventDefault(); const enabled = tabs.filter(allowed), at = enabled.findIndex(value => value.id === spec.id), nextIndex = event.key === "Home" ? 0 : event.key === "End" ? enabled.length - 1 : (at + (event.key === "ArrowRight" ? 1 : -1) + enabled.length) % enabled.length, selected = enabled[nextIndex]; if (selected) { setTab(selected.id); entries.get(selected.id)?.button.focus(); } });
      tablist.append(button); panel.append(pane); entries.set(spec.id, { button, panel: pane, spec, rendered: false });
    }
    refresh();
  };
  const off = options.target.subscribeCommands(commands => applyCommands(commands));
  const inside = (event?: Event): boolean => {
    if (event?.composedPath().includes(root)) return true;
    const activeElement = (root.getRootNode() as Document | ShadowRoot).activeElement; if (activeElement && root.contains(activeElement)) return true;
    const focused = document.activeElement; return wordInstances.get(document)?.size === 1 && (!focused || focused === document.body || focused === document.documentElement);
  };
  const blocked = (): boolean => !!config.composing?.() || !!(root.getRootNode() as Document | ShadowRoot).querySelector("dialog[open]");
  const keydown = (event: KeyboardEvent): void => {
    if (options.kind !== "document" || !inside(event)) return;
    if (event.key === "Alt" && !event.ctrlKey && !event.metaKey && !event.shiftKey && !event.repeat && !blocked()) { altOnly = true; return; }
    altOnly = false;
    if (!tips) return;
    if (blocked() || event.key === "Escape" || event.ctrlKey || event.metaKey || event.altKey) { closeTips(); return; }
    const candidate = prefix + event.key.toUpperCase(), enabled = tabs.filter(spec => allowed(spec) && spec.keyTip?.startsWith(candidate));
    event.preventDefault(); if (!enabled.length || candidate.length > 2) { closeTips(); return; }
    const match = enabled.find(spec => spec.keyTip === candidate); if (match) setTab(match.id); else prefix = candidate;
  };
  const keyup = (event: KeyboardEvent): void => { if (event.key !== "Alt" || !altOnly || !inside(event)) return; altOnly = false; event.preventDefault(); if (tips || blocked()) { closeTips(); return; } tips = true; for (const spec of tabs.filter(allowed)) if (spec.keyTip) { const badge = document.createElement("span"); badge.className = "office-keytip"; badge.setAttribute("aria-hidden", "true"); badge.textContent = spec.keyTip; entries.get(spec.id)?.button.append(badge); } };
  const pointer = (): void => { altOnly = false; closeTips(); }, blur = (): void => { altOnly = false; closeTips(); };
  document.addEventListener("keydown", keydown); document.addEventListener("keyup", keyup); document.addEventListener("pointerdown", pointer, true); view.addEventListener("blur", blur);
  root.addEventListener("focusout", event => { const target = event.relatedTarget as Node | null; if (!target || !root.contains(target)) blur(); });
  setTabs(tabs); refresh();
  return { element: root, header, content, status, panel, get activeTab(): string { return active; }, setTab, setTabs, refresh, trackControls(element): void { tracked.add(element); applyCommands(config.target.commands()); },
    update(next: WorkbenchUpdate): void { config = { ...config, ...next }; if (next.className !== undefined) root.className = "doffi-wb-root" + (next.className ? " " + next.className : ""); if (next.activeTab) setTab(next.activeTab); refresh(); },
    dispose(): void { if (disposed) return; disposed = true; off(); closeTips(); document.removeEventListener("keydown", keydown); document.removeEventListener("keyup", keyup); document.removeEventListener("pointerdown", pointer, true); view.removeEventListener("blur", blur); wordInstances.get(document)?.delete(root); tracked.clear(); root.remove(); entries.clear(); },
  };
}
