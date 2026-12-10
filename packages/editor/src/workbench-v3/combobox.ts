import { loadWordWebFonts, resolveWordWebFontPreview } from "@doffi/render";
import type { WordWebFont } from "@doffi/render";
import { createWorkbenchId } from "./contracts.js";
import { CJK_FONTS } from "./font-presets.js";
import { ensureWorkbenchStyle } from "./style-inject.js";
import { workbenchChromeStyles } from "./styles.js";
import { captureWorkbenchScroll } from "./scroll-state.js";
export type WorkbenchValues<T> = readonly T[] | (() => readonly T[]);
export interface WorkbenchComboBoxOptions {
  readonly label: string;
  readonly value?: string;
  readonly options: WorkbenchValues<string>;
  readonly disabled?: boolean;
  readonly hint?: string;
  readonly className?: string;
  readonly commandId?: string;
  readonly commit: (value: string) => void | string | Promise<void | string>;
  readonly section?: (value: string) => string;
  readonly displayValue?: (value: string) => string;
  readonly previewFamily?: (value: string) => string;
  readonly fontPreview?: boolean;
  readonly fonts?: WorkbenchValues<WordWebFont>;
  readonly missingFonts?: WorkbenchValues<string>;
  readonly themeFonts?: WorkbenchValues<string>;
  readonly recentFonts?: WorkbenchValues<string>;
  readonly onHover?: (value: string | null) => void;
  readonly onError?: (error: unknown) => void;
  readonly more?: { readonly label: string; readonly run: () => void | Promise<unknown> };
  /** Local enumeration is exclusively a user-triggered optional action. */
  readonly queryLocalFonts?: boolean;
}
export interface WorkbenchComboBox {
  readonly element: HTMLDivElement; readonly input: HTMLInputElement;
  readonly toggle: HTMLButtonElement; readonly popup: HTMLDivElement;
  update(options: Partial<WorkbenchComboBoxOptions>): void;
  setValue(value: string): void; setOptions(options: WorkbenchValues<string>): void; setDisabled(disabled: boolean): void;
  open(): void; close(): void; dispose(): void;
}
function values<T>(source: WorkbenchValues<T> | undefined): readonly T[] { return typeof source === "function" ? source() : source ?? []; }
/** An editable field owns only menu state; the host retains document selection and source. */
export function createWorkbenchComboBox(parent: HTMLElement, options: WorkbenchComboBoxOptions): WorkbenchComboBox {
  const document = parent.ownerDocument, view = document.defaultView!, id = createWorkbenchId();
  const element = document.createElement("div"), input = document.createElement("input"), toggle = document.createElement("button"), popup = document.createElement("div"), alert = document.createElement("span");
  const controller = new view.AbortController(), signal = controller.signal;
  let config = options, current = options.value ?? "", dirty = false, active = -1, disposed = false, pending = false, epoch = 0, timer: number | undefined, choices: string[] = [], localFonts: string[] = [], recent: string[] = [];
  let hovered: string | null = null, initialized = false;
  let scrollChanged: ((event: Event) => boolean) | undefined;
  element.className = "wb-combobox " + (options.className ?? "");
  input.type = "text"; input.spellcheck = false; input.autocomplete = "off"; input.setAttribute("role", "combobox"); input.setAttribute("aria-autocomplete", "list"); input.setAttribute("aria-controls", id); input.setAttribute("aria-expanded", "false");
  toggle.type = "button"; toggle.textContent = "▾"; toggle.tabIndex = -1; toggle.setAttribute("aria-controls", id); toggle.setAttribute("aria-haspopup", "listbox");
  popup.className = "doffi-wb-menu wb-combobox-options"; popup.id = id; popup.hidden = true; popup.setAttribute("role", "listbox"); alert.className = "wb-combobox-error"; alert.setAttribute("role", "alert"); alert.hidden = true;
  element.append(input, toggle, popup, alert); parent.append(element); ensureWorkbenchStyle(element, "doffi-workbench-chrome", workbenchChromeStyles);
  const font = (): boolean => !!config.fontPreview || !!config.previewFamily;
  const hover = (value: string | null): void => {
    if (timer !== undefined) view.clearTimeout(timer); timer = undefined;
    if (hovered !== value) { hovered = value; config.onHover?.(value); }
    if (value !== null && font()) {
      const preview = resolveWordWebFontPreview(values(config.fonts), config.previewFamily?.(value) ?? value);
      timer = view.setTimeout(() => { timer = undefined; if (!disposed && !popup.hidden && hovered === value) void loadWordWebFonts(document, preview.faces).catch(config.onError ?? (() => {})); }, 60);
    }
  };
  const close = (): void => { epoch++; hover(null); popup.hidden = true; active = -1; input.setAttribute("aria-expanded", "false"); toggle.setAttribute("aria-expanded", "false"); input.removeAttribute("aria-activedescendant"); };
  const report = (error: unknown): void => { const message = error instanceof Error ? error.message : String(error); alert.textContent = message; alert.hidden = false; input.setAttribute("aria-invalid", "true"); input.title = message; };
  const clearError = (): void => { alert.hidden = true; input.setAttribute("aria-invalid", "false"); input.title = config.hint ?? config.label; };
  const apply = async (raw = input.value): Promise<boolean> => {
    if (pending || disposed || input.disabled) return false;
    const next = raw.trim(); hover(null); close();
    if (!dirty && next === current) return true;
    pending = true; syncDisabled();
    try {
      const error = await config.commit(next);
      if (disposed) return false;
      if (typeof error === "string") { dirty = true; report(error); return false; }
      current = next; config = { ...config, value: next }; dirty = false; input.value = config.displayValue?.(next) ?? next; clearError();
      if (font()) recent = [next, ...recent.filter(value => value !== next)].slice(0, 12);
      return true;
    } catch (error) { if (!disposed) { dirty = true; report(error); config.onError?.(error); } return false; }
    finally { pending = false; if (!disposed) syncDisabled(); }
  };
  const mark = (): void => {
    popup.querySelectorAll<HTMLElement>('[role="option"]').forEach((button, index) => button.setAttribute("aria-selected", String(index === active || active < 0 && choices[index] === current)));
    const button = popup.querySelectorAll<HTMLElement>('[role="option"]')[active];
    if (button) { input.setAttribute("aria-activedescendant", button.id); const top = button.offsetTop, bottom = top + button.offsetHeight; if (top < popup.scrollTop) popup.scrollTop = top; else if (bottom > popup.scrollTop + popup.clientHeight) popup.scrollTop = bottom - popup.clientHeight; hover(choices[active]!); }
    else input.removeAttribute("aria-activedescendant");
  };
  const render = (): void => {
    hover(null); popup.replaceChildren();
    const themeList = values(config.themeFonts), recentList = [...values(config.recentFonts), ...recent], themeSet = new Set(themeList.map(value => value.toLowerCase())), recentSet = new Set(recentList.map(value => value.toLowerCase())), cjkSet = new Set(CJK_FONTS.map(value => value.toLowerCase())), fontList = values(config.fonts), missingSet = new Set(values(config.missingFonts).map(value => value.toLowerCase()));
    const groupOf = (value: string): string => config.section?.(value) ?? (font() ? themeSet.has(value.toLowerCase()) ? "主题字体" : recentSet.has(value.toLowerCase()) ? "最近使用的字体" : cjkSet.has(value.toLowerCase()) ? "常用中文字体" : "西文与系统字体" : "");
    const all = Array.from(new Set([...(font() ? [...themeList, ...recentList, ...CJK_FONTS] : []), ...values(config.options), ...localFonts]));
    choices = all.filter(value => !dirty || value.toLocaleLowerCase().includes(input.value.toLocaleLowerCase()));
    let grouped: [string, string][] = choices.map(value => [groupOf(value), value]);
    if (font() || config.section) { const groups = new Map<string, [string, string][]>(); for (const item of grouped) { if (!groups.has(item[0])) groups.set(item[0], []); groups.get(item[0])!.push(item); } grouped = Array.from(groups.values()).flat(); choices = grouped.map(item => item[1]); }
    let prior: string | undefined;
    grouped.forEach(([group, value], index) => {
      if (group && group !== prior) { const heading = document.createElement("div"); heading.className = "wb-option-section"; heading.textContent = group; heading.setAttribute("role", "presentation"); popup.append(heading); } prior = group;
      const button = document.createElement("button"); button.type = "button"; button.tabIndex = -1; button.setAttribute("role", "option"); button.id = id + "-" + index; button.textContent = value;
      if (font()) { button.style.fontFamily = resolveWordWebFontPreview(fontList, config.previewFamily?.(value) ?? value).stack; if (missingSet.has(value.toLowerCase())) { const missing = document.createElement("span"); missing.className = "wb-font-missing"; missing.textContent = "缺失"; button.append(missing); button.title = "字体缺失：" + value + "；预览使用替代字体，源字体名保持不变"; button.setAttribute("aria-label", value + "（字体缺失）"); } }
      button.addEventListener("pointerenter", () => { active = index; mark(); });
      button.addEventListener("click", () => { dirty = true; void apply(value); }); popup.append(button);
    });
    if (!choices.length) { const empty = document.createElement("div"); empty.textContent = "按 Enter 应用输入的" + config.label; popup.append(empty); }
    if (config.more) { const more = document.createElement("button"); more.type = "button"; more.textContent = config.more.label; more.className = "wb-combobox-more"; more.addEventListener("click", () => { close(); void Promise.resolve().then(() => config.more?.run()).catch(config.onError ?? (() => {})); }); popup.append(more); }
    if (config.queryLocalFonts) {
      const more = document.createElement("button"); more.type = "button"; more.textContent = "更多系统字体…";
      more.addEventListener("click", () => {
        const generation = epoch;
        void (async () => {
          const browser = view as unknown as { queryLocalFonts?: () => Promise<readonly { family: string }[]> };
          if (!browser.queryLocalFonts) { report("当前浏览器不支持枚举本机字体"); return; }
          const permissions = view.navigator.permissions as unknown as { query(options: { name: string }): Promise<{ state: string }> } | undefined;
          if (permissions) { try { if ((await permissions.query({ name: "local-fonts" })).state === "denied") { report("本机字体访问权限已被拒绝"); return; } } catch { /* Older browsers may not implement this permission descriptor. */ } }
          const found = await browser.queryLocalFonts.call(view);
          if (disposed || generation !== epoch) return;
          localFonts = Array.from(new Set(found.map(face => face.family))); render(); position();
        })().catch(error => { if (!disposed && generation === epoch) { report(error); config.onError?.(error); } });
      }); popup.append(more);
    }
    mark();
  };
  const position = (): void => {
    const rect = element.getBoundingClientRect(), width = Math.min(view.innerWidth - 16, Math.max(rect.width, font() ? 280 : 110)), below = view.innerHeight - rect.bottom - 8, above = rect.top - 8, up = below < 160 && above > below, height = Math.max(40, Math.min(360, up ? above : below));
    popup.style.width = width + "px"; popup.style.maxHeight = height + "px"; popup.style.left = Math.max(8, Math.min(rect.left, view.innerWidth - width - 8)) + "px"; popup.style.top = Math.max(8, up ? rect.top - Math.min(popup.scrollHeight, height) : rect.bottom) + "px";
  };
  const open = (): void => { if (disposed || input.disabled) return; popup.hidden = false; input.setAttribute("aria-expanded", "true"); toggle.setAttribute("aria-expanded", "true"); render(); position(); scrollChanged = captureWorkbenchScroll(element); };
  const syncDisabled = (): void => { input.disabled = toggle.disabled = !!config.disabled || pending; element.setAttribute("aria-disabled", String(input.disabled)); if (input.disabled) close(); };
  const prevent = (event: Event): void => { if (!(event.target as Element).matches('input[type="color"],input[type="text"]')) event.preventDefault(); };
  popup.addEventListener("pointerdown", prevent, { signal }); popup.addEventListener("mousedown", prevent, { signal });
  toggle.addEventListener("pointerdown", event => event.preventDefault(), { signal }); toggle.addEventListener("mousedown", event => event.preventDefault(), { signal });
  toggle.addEventListener("click", () => { if (popup.hidden) { dirty = false; input.value = config.displayValue?.(current) ?? current; open(); input.focus({ preventScroll: true }); } else close(); }, { signal });
  popup.addEventListener("pointerleave", () => hover(null), { signal });
  input.addEventListener("input", () => { dirty = true; active = -1; clearError(); open(); }, { signal });
  input.addEventListener("keydown", event => {
    if (event.isComposing) return;
    if (event.key === "Escape") { event.preventDefault(); event.stopPropagation(); dirty = false; input.value = config.displayValue?.(current) ?? current; clearError(); close(); }
    else if (event.key === "Enter") { event.preventDefault(); event.stopPropagation(); void apply(!popup.hidden && active >= 0 ? choices[active]! : input.value); }
    else if (["ArrowDown", "ArrowUp", "Home", "End"].includes(event.key)) { if (popup.hidden && !event.key.startsWith("Arrow")) return; event.preventDefault(); if (popup.hidden) open(); active = event.key === "Home" ? 0 : event.key === "End" ? choices.length - 1 : Math.max(0, Math.min(choices.length - 1, active + (event.key === "ArrowDown" ? 1 : -1))); mark(); }
    else if (event.key === "Tab") { if (dirty) void apply(); close(); }
  }, { signal });
  input.addEventListener("blur", () => { hover(null); if (dirty && !disposed) void apply(); close(); }, { signal });
  document.addEventListener("pointerdown", event => { if (!event.composedPath().includes(element)) close(); }, { capture: true, signal });
  const outsideFocus = (event: Event): void => { if (!event.composedPath().includes(element)) close(); };
  document.addEventListener("focusin", outsideFocus, { capture: true, signal });
  const scroll = (event: Event): void => { if (!popup.hidden && event.target !== input && !event.composedPath().includes(popup) && scrollChanged?.(event)) close(); };
  document.addEventListener("scroll", scroll, { capture: true, signal }); const root = element.getRootNode(); if (root !== document) { root.addEventListener("scroll", scroll, { capture: true, signal }); root.addEventListener("focusin", outsideFocus, { capture: true, signal }); }
  view.addEventListener("blur", close, { signal }); view.addEventListener("resize", close, { signal });
  const update = (next: Partial<WorkbenchComboBoxOptions>): void => {
    if (disposed || initialized && Object.entries(next).every(([key, value]) => key === "value" ? current === value : key === "disabled" ? !!config.disabled === !!value : config[key as keyof WorkbenchComboBoxOptions] === value)) return;
    initialized = true;
    hover(null); config = { ...config, ...next }; input.setAttribute("aria-label", config.label); input.placeholder = config.label; toggle.setAttribute("aria-label", "展开" + config.label); popup.setAttribute("aria-label", config.label + "选项");
    if (next.value !== undefined && next.value !== current) { current = next.value; if (!dirty && input !== (element.getRootNode() as Document | ShadowRoot).activeElement) { dirty = false; input.value = config.displayValue?.(current) ?? current; clearError(); } }
    if (config.commandId) input.dataset.commandId = toggle.dataset.commandId = config.commandId; if (config.disabled) clearError(); syncDisabled(); if (!popup.hidden) { render(); position(); }
  };
  input.value = config.displayValue?.(current) ?? current;
  update(options);
  return { element, input, toggle, popup, update, setValue: value => update({ value }), setOptions: options => update({ options }), setDisabled: disabled => update({ disabled }), open, close,
    dispose(): void { if (disposed) return; disposed = true; close(); controller.abort(); element.remove(); } };
}
