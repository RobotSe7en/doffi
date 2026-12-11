import { wordColorLuminance } from "@doffi/core";
import { createWorkbenchMenu } from "./menu.js";
import { defaultThemeColors, standardColors, wordHighlightColors } from "./font-presets.js";
import type { WorkbenchValues } from "./combobox.js";
export interface WorkbenchColorMenuOptions {
  readonly label: string; readonly value?: string; readonly disabled?: boolean; readonly commandId?: string;
  readonly split?: boolean; readonly highlight?: boolean; readonly fill?: boolean;
  readonly themeColors?: WorkbenchValues<string>;
  readonly apply: (color: string) => void | Promise<unknown>;
  readonly onHover?: (color: string | null) => void;
  readonly onError?: (error: unknown) => void;
}
export interface WorkbenchColorMenu {
  readonly element: HTMLElement; readonly button: HTMLButtonElement; readonly toggle: HTMLButtonElement; readonly popup: HTMLElement;
  update(options: Partial<WorkbenchColorMenuOptions>): void; setValue(value: string): void; setDisabled(disabled: boolean): void;
  open(): void; close(): void; dispose(): void;
}
/** Word's HSL luminance algorithm, shared with imported native theme colors. */
export function themeVariation(color: string, row: number): string {
  const hex = color.replace(/^#/, ""); if (!/^[0-9a-f]{6}$/i.test(hex) || row < 0 || row > 4) return color;
  const channels = [0, 2, 4].map(at => parseInt(hex.slice(at, at + 2), 16)), lum = (Math.max(...channels) + Math.min(...channels)) / 510;
  const spec: readonly (readonly [number | undefined, number | undefined])[] = lum >= .99
    ? [[undefined, 0xf2], [undefined, 0xd9], [undefined, 0xbf], [undefined, 0xa6], [undefined, 0x80]]
    : lum <= .01 ? [[0x80, undefined], [0xa6, undefined], [0xbf, undefined], [0xd9, undefined], [0xf2, undefined]]
      : lum >= .8 ? [[undefined, 0xe6], [undefined, 0xbf], [undefined, 0x80], [undefined, 0x40], [undefined, 0x1a]]
        : [[0x33, undefined], [0x66, undefined], [0x99, undefined], [undefined, 0xbf], [undefined, 0x80]];
  const [tint, shade] = spec[row]!;
  return "#" + wordColorLuminance(hex, tint?.toString(16).padStart(2, "0"), shade?.toString(16).padStart(2, "0")).toLowerCase();
}
export function createWorkbenchColorMenu(parent: HTMLElement, options: WorkbenchColorMenuOptions): WorkbenchColorMenu {
  const document = parent.ownerDocument, view = document.defaultView!, element = document.createElement("span"), button = document.createElement("button"), toggle = document.createElement("button"), controller = new view.AbortController(), signal = controller.signal;
  let config = options, color = options.value ?? (options.highlight ? "#ffff00" : "#000000"), disposed = false, chosen = false, recent = color;
  element.className = "wb-color-picker wb-split-button"; button.type = toggle.type = "button"; toggle.textContent = "▾"; element.append(button, toggle); parent.append(element);
  const end = (): void => config.onHover?.(null);
  const apply = (value: string): void => { if (disposed || button.disabled) return; end(); menu.close(); color = recent = value; config = { ...config, value }; chosen = true; sync(); void Promise.resolve().then(() => config.apply(value)).catch(config.onError ?? (() => {})); };
  const menu = createWorkbenchMenu({ container: element, trigger: options.split === false ? button : toggle, label: options.label, items: () => [], onClose: end, ...(options.onError ? { onError: options.onError } : {}),
    beforeOpen(popup) {
      popup.classList.add("wb-color-menu");
      const heading = (text: string): void => { const node = document.createElement("div"); node.className = "wb-option-section"; node.textContent = text; popup.append(node); };
      const choice = (parent: HTMLElement, value: string, label: string, swatch = false): HTMLButtonElement => {
        const node = document.createElement("button"); node.type = "button"; node.setAttribute("role", "menuitem"); node.title = label; node.setAttribute("aria-label", label); node.dataset.color = value;
        if (swatch) { node.style.backgroundColor = value; node.className = "wb-color-swatch"; } else node.textContent = label;
        node.addEventListener("pointerenter", () => config.onHover?.(value)); node.addEventListener("focus", () => config.onHover?.(value)); node.addEventListener("click", () => apply(value)); parent.append(node); return node;
      };
      if (!config.highlight && !config.fill) choice(popup, "#000000", "自动");
      heading(config.highlight ? "突出显示颜色" : "主题颜色");
      const grid = document.createElement("div"); grid.className = config.highlight ? "wb-highlight-grid" : "wb-color-grid"; popup.append(grid);
      if (config.highlight) for (const [value, name] of wordHighlightColors) choice(grid, value, name + " (" + value + ")", true);
      else {
        const given = typeof config.themeColors === "function" ? config.themeColors() : config.themeColors;
        const palette = given?.length === 10 ? given : defaultThemeColors;
        for (const value of palette) choice(grid, value, value, true);
        for (let row = 0; row < 5; row++) for (const value of palette) { const next = themeVariation(value, row); choice(grid, next, next, true); }
        heading("标准色"); const standards = document.createElement("div"); standards.className = "wb-color-grid"; popup.append(standards); for (const value of standardColors) choice(standards, value, value, true);
      }
      if (config.highlight || config.fill) choice(popup, "transparent", config.fill ? "无填充" : "无颜色");
      if (!config.highlight) {
      heading("自定义颜色"); const custom = document.createElement("div"), picker = document.createElement("input"), hex = document.createElement("input"), accept = document.createElement("button"); custom.className = "wb-custom-color";
      picker.type = "color"; picker.setAttribute("aria-label", config.label + "自定义颜色"); picker.value = /^#[0-9a-f]{6}$/i.test(color) ? color : "#000000";
      hex.type = "text"; hex.setAttribute("aria-label", "十六进制颜色"); hex.pattern = "#[0-9a-fA-F]{6}"; hex.value = picker.value; hex.maxLength = 7; hex.required = true;
      accept.type = "button"; accept.textContent = "应用"; picker.addEventListener("input", () => { hex.value = picker.value; config.onHover?.(picker.value); }); picker.addEventListener("change", () => apply(picker.value));
      accept.addEventListener("click", () => { if (/^#[0-9a-f]{6}$/i.test(hex.value)) apply(hex.value.toLowerCase()); else hex.reportValidity(); });
      hex.addEventListener("input", () => { if (/^#[0-9a-f]{6}$/i.test(hex.value)) config.onHover?.(hex.value); });
      hex.addEventListener("keydown", event => { if (event.key === "Enter") { event.preventDefault(); event.stopPropagation(); accept.click(); } });
      custom.append(picker, hex, accept); popup.append(custom);
      }
    },
  });
  menu.element.addEventListener("pointerleave", end, { signal });
  menu.element.addEventListener("keydown", event => {
    if (!["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"].includes(event.key)) return;
    const active = (menu.element.getRootNode() as Document | ShadowRoot).activeElement as HTMLElement | null, grid = active?.parentElement;
    if (!grid?.matches(".wb-color-grid,.wb-highlight-grid")) return;
    const cells = Array.from(grid.querySelectorAll<HTMLButtonElement>("button")), at = cells.indexOf(active as HTMLButtonElement), columns = grid.matches(".wb-highlight-grid") ? 5 : 10;
    const delta = event.key === "ArrowLeft" ? -1 : event.key === "ArrowRight" ? 1 : event.key === "ArrowUp" ? -columns : columns;
    event.preventDefault(); event.stopImmediatePropagation(); const chosen = cells[Math.max(0, Math.min(cells.length - 1, at + delta))]; chosen?.focus({ preventScroll: true }); if (chosen) { const box = chosen.getBoundingClientRect(), viewport = menu.element.getBoundingClientRect(); if (box.top < viewport.top) menu.element.scrollTop -= viewport.top - box.top; else if (box.bottom > viewport.bottom) menu.element.scrollTop += box.bottom - viewport.bottom; }
  }, { capture: true, signal });
  const open = (): void => { if (!disposed && !button.disabled) menu.open(); };
  const sync = (): void => {
    button.textContent = config.label; const indicator = config.split === false ? color : recent; button.style.borderBottom = "3px solid " + (/^#[0-9a-f]{6}$/i.test(indicator) ? indicator : indicator === "transparent" ? "#d0d0d0" : "transparent"); button.disabled = toggle.disabled = !!config.disabled;
    button.setAttribute("aria-label", config.label); toggle.setAttribute("aria-label", "展开" + config.label); toggle.hidden = config.split === false;
    if (config.commandId) button.dataset.commandId = toggle.dataset.commandId = config.commandId;
    if (config.disabled) menu.close();
  };
  button.addEventListener("pointerdown", event => event.preventDefault(), { signal }); button.addEventListener("mousedown", event => event.preventDefault(), { signal });
  button.addEventListener("click", () => { if (config.split !== false) apply(recent); }, { signal });
  const update = (next: Partial<WorkbenchColorMenuOptions>): void => {
    if (disposed || Object.entries(next).every(([key, value]) => key === "value" ? color === value : key === "disabled" ? !!config.disabled === !!value : config[key as keyof WorkbenchColorMenuOptions] === value)) return;
    end(); config = { ...config, ...next }; if (next.value !== undefined) { color = next.value; if (!chosen) recent = color; } menu.close(); sync();
  };
  sync(); return { element, button, toggle, popup: menu.element, update, setValue: value => update({ value }), setDisabled: disabled => update({ disabled }), open, close: () => menu.close(), dispose(): void { if (disposed) return; disposed = true; menu.dispose(); controller.abort(); element.remove(); } };
}
