import { expect, it } from "vitest";
import { createWorkbenchCommandQueue, createWorkbenchCommandRegistry } from "../src/workbench-v3/command-registry.js";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";

it("gates commands, deduplicates state and rejects stale queued work", async () => {
  let mode: "readonly" | "edit" = "edit", composing = false, selection = true, count = 0;
  const registry = createWorkbenchCommandRegistry([{ id: "bold", label: "加粗", editing: true, selection: true, run: () => { count++; } }], () => ({ mode, composing, selection }));
  let broadcasts = 0; registry.subscribeCommands(() => { broadcasts++; registry.commands(); }); registry.refresh(); registry.refresh(); expect(broadcasts).toBe(1);
  composing = true; const prior = broadcasts; expect(registry.commands()[0]?.enabled).toBe(false); expect(broadcasts).toBe(prior); registry.refresh(); expect(broadcasts).toBe(prior + 1); composing = false;
  await registry.executeCommand("bold"); expect(count).toBe(1);
  for (const gate of [() => { mode = "readonly"; }, () => { mode = "edit"; composing = true; }, () => { composing = false; selection = false; }]) { gate(); expect(registry.commands()[0]?.enabled).toBe(false); await expect(registry.executeCommand("bold")).rejects.toMatchObject({ code: "InvalidOperation" }); }
  await expect(registry.executeCommand("missing")).rejects.toMatchObject({ code: "InvalidOperation" }); registry.dispose();
  expect(registry.commands()[0]?.enabled).toBe(false);
  const queue = createWorkbenchCommandQueue(); let release: (() => void) | undefined;
  const first = queue.run(async token => { await new Promise<void>(yes => { release = yes; }); token.assertCurrent(); });
  const second = queue.run(() => { count++; });
  await Promise.resolve(); queue.invalidate(); release?.();
  await expect(first).rejects.toMatchObject({ code: "InvalidOperation" }); await expect(second).rejects.toMatchObject({ code: "InvalidOperation" }); expect(count).toBe(1); await queue.settled(); queue.dispose();
});

it("shares scoped chrome in ShadowRoots and preserves native dialog/menu keyboard semantics over LAN HTTP", async () => {
  const h = await createWorkbenchV3Browser({ hostname: "doffi.lan", viewport: { width: 390, height: 844 }, entry: `
import { createWorkbenchDialog } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/dialog.ts")};
import { createWorkbenchMenu } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/menu.ts")};
import { ensureWorkbenchStyle } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/style-inject.ts")};
import { workbenchChromeStyles } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/styles.ts")};
import { createRibbonShell } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/ribbon-shell.ts")};
import { createWorkbenchCommandRegistry } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/command-registry.ts")};
window.foundation = { createWorkbenchDialog, createWorkbenchMenu, ensureWorkbenchStyle, workbenchChromeStyles, createRibbonShell, createWorkbenchCommandRegistry };` });
  try {
    const result = await h.page.evaluate(async () => {
      const api = (window as unknown as Record<string, any>).foundation, host = document.getElementById("host")!, shadow = host.attachShadow({ mode: "open" }), scope = document.createElement("div"); shadow.append(scope);
      api.ensureWorkbenchStyle(scope, "test", api.workbenchChromeStyles); api.ensureWorkbenchStyle(scope, "test", api.workbenchChromeStyles);
      const trigger = document.createElement("button"); trigger.textContent = "trigger"; scope.append(trigger); trigger.focus();
      let revision = 0, changed = false, restored: unknown;
      const dialog = api.createWorkbenchDialog(document, { title: "测试", container: scope, trigger, selectionKey: () => changed, restoreFocus: (submitted: boolean, userChanged: boolean) => { restored = { submitted, userChanged }; }, onSubmit: () => { if (!changed) throw new Error("validation"); revision++; } });
      const input = document.createElement("input"); input.setAttribute("aria-label", "值"); dialog.content.append(input); dialog.show();
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await new Promise(yes => setTimeout(yes, 0));
      const invalid = dialog.dialog.open && revision === 0 && dialog.dialog.querySelector('[role="alert"]').textContent === "validation";
      const menu = api.createWorkbenchMenu({ container: dialog.dialog, trigger: input, items: () => [{ separator: true }, { label: "禁用", enabled: false }, { separator: true }, { separator: true }, { label: "有效", run() {} }, { separator: true }] });
      menu.open(389, 843); const rect = menu.element.getBoundingClientRect(), separators = menu.element.querySelectorAll('[role="separator"]').length;
      menu.element.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })); const nestedEsc = dialog.dialog.open && menu.element.hidden; menu.open(); scope.dispatchEvent(new Event("scroll", { bubbles: false, composed: false })); const shadowScrollClosed = menu.element.hidden; menu.dispose();
      changed = true; input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await new Promise(yes => setTimeout(yes, 30));
      const hiddenDialog = api.createWorkbenchDialog(document, { title: "隐藏校验", container: scope, onSubmit() {} });
      hiddenDialog.tab("常规"); const hiddenPanel = hiddenDialog.tab("高级"), required = document.createElement("input"); required.required = true; hiddenPanel.append(required); hiddenDialog.setTabHidden("高级", true); hiddenDialog.setTabDisabled("高级", true); hiddenDialog.show(); hiddenDialog.footer.querySelector(".primary").click();
      const hiddenInvalidShown = !hiddenPanel.hidden && shadow.activeElement === required; hiddenDialog.dispose();
      const dynamic = api.createWorkbenchDialog(document, { title: "动态页签", container: scope });
      const panels = [dynamic.tab("一"), dynamic.tab("二"), dynamic.tab("三")]; dynamic.setTabDisabled(1, true); dynamic.show();
      const initialTab = dynamic.activeTab === 0 && !panels[0].hidden && panels[1].hidden && panels[2].hidden;
      const tabButtons = dynamic.dialog.querySelectorAll('[role="tab"]'); tabButtons[0].focus(); tabButtons[0].dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true }));
      const skipped = dynamic.activeTab === 2 && shadow.activeElement === tabButtons[2]; dynamic.setTabHidden(2, true); const fallback = dynamic.activeTab === 0 && panels[2].hidden;
      dynamic.setTabDisabled(0, true); const emptyTabs = dynamic.activeTab === -1 && panels.every((panel: HTMLElement) => panel.hidden);
      dynamic.setTabDisabled(1, false); const restoredTab = dynamic.activeTab === 1 && !panels[1].hidden && tabButtons[1].tabIndex === 0;
      dynamic.setTabHidden(2, false); tabButtons[1].dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true, cancelable: true })); const endTab = dynamic.activeTab === 2;
      const dynamicTabs = initialTab && skipped && fallback && emptyTabs && restoredTab && endTab; dynamic.dispose();
      let disposedRestore = 0; const doomed = api.createWorkbenchDialog(document, { title: "卸载", container: scope, restoreFocus() { disposedRestore++; } }); doomed.show(); doomed.dispose(); await new Promise(yes => setTimeout(yes, 30));
      trigger.focus(); const implicit = api.createWorkbenchDialog(document, { title: "影子焦点", container: scope }); implicit.show(); implicit.close(); await new Promise(yes => setTimeout(yes, 30)); const shadowTriggerRestored = shadow.activeElement === trigger;
      let contextual = false;
      const registry = api.createWorkbenchCommandRegistry([], () => ({ mode: "edit", composing: false, selection: true }));
      const shell = api.createRibbonShell(scope, { kind: "document", target: registry, mode: "edit", onModeChange() {}, tabs: [{ id: "home", label: "开始", render() {} }, { id: "custom", label: "扩展工具", contextual: true, isVisible: () => contextual, render(panel: HTMLElement) { panel.textContent = "Host extension"; } }] });
      const canvasControl = document.createElement("button"), menuControl = document.createElement("button"), unmanagedMenu = document.createElement("div"); canvasControl.dataset.commandId = menuControl.dataset.commandId = "native"; unmanagedMenu.className = "doffi-wb-menu"; unmanagedMenu.append(menuControl); shell.content.append(canvasControl); shell.element.append(unmanagedMenu); shell.refresh(); const unmanagedUnchanged = !canvasControl.disabled && !menuControl.disabled;
      const fileButton = shell.header.querySelector("button")!; shell.update({ busy: true }); const busyFileDisabled = fileButton.disabled; shell.update({ busy: false }); const idleFileEnabled = !fileButton.disabled;
      contextual = true; shell.refresh(); shell.setTab("custom"); const contextualShown = shell.activeTab === "custom"; contextual = false; shell.refresh(); const contextualFallback = shell.activeTab === "home"; shell.dispose(); registry.dispose();
      return { dynamicTabs, hiddenInvalidShown, disposedRestore, shadowTriggerRestored, unmanagedUnchanged, busyFileDisabled, idleFileEnabled, contextualShown, contextualFallback, secure: window.isSecureContext, styles: shadow.querySelectorAll('style[data-doffi-style="test"]').length, invalid, nestedEsc, shadowScrollClosed, fits: rect.left >= 8 && rect.right <= 382 && rect.top >= 8 && rect.bottom <= 836, separators, revision, restored, removed: !dialog.dialog.isConnected };
    });
    expect(result).toMatchObject({ dynamicTabs: true, hiddenInvalidShown: true, disposedRestore: 0, shadowTriggerRestored: true, unmanagedUnchanged: true, busyFileDisabled: true, idleFileEnabled: true, contextualShown: true, contextualFallback: true, secure: false, styles: 1, invalid: true, nestedEsc: true, shadowScrollClosed: true, fits: true, separators: 1, revision: 1, restored: { submitted: true, userChanged: true }, removed: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("serializes tasks enqueued synchronously by state observers and settles the entire chain", async () => {
  const order: string[] = []; let nested: Promise<void> | undefined, entered = false;
  const queue = createWorkbenchCommandQueue(() => { if (queue.pending && !entered) { entered = true; nested = queue.run(async () => { order.push("nested"); }); } });
  const first = queue.run(async () => { order.push("first-start"); await new Promise<void>(yes => setTimeout(yes, 0)); order.push("first-end"); });
  await queue.settled(); await first; await nested; expect(order).toEqual(["first-start", "first-end", "nested"]); expect(queue.pending).toBe(0); queue.dispose();
});

it("keeps native size ranges and primitive advanced marks backward compatible", async () => {
  const { wordSizeNames, parseOfficeFontSize } = await import("../src/workbench-v3/font-presets.js");
  expect(Object.keys(wordSizeNames)).toHaveLength(16); expect(parseOfficeFontSize("document", "小五")).toBe(9);
  for (const [kind, good, bad] of [["document", "1638", "1638.5"], ["workbook", "409", "409.5"], ["presentation", "3600", "3600.1"]] as const) { expect(parseOfficeFontSize(kind, good)).toBe(Number(good)); expect(parseOfficeFontSize(kind, bad)).toBeUndefined(); }
  expect(parseOfficeFontSize("presentation", "4000", "dialog")).toBe(4000); expect(parseOfficeFontSize("presentation", "4000.1", "dialog")).toBeUndefined(); expect(parseOfficeFontSize("workbook", "11.1")).toBeUndefined();
  expect(parseOfficeFontSize("document", "11.50000000001")).toBeUndefined(); expect(parseOfficeFontSize("workbook", "11.50000000001")).toBeUndefined(); expect(parseOfficeFontSize("presentation", "11.10000000001")).toBeUndefined();
  expect(parseOfficeFontSize("document", "11.5000")).toBe(11.5); expect(parseOfficeFontSize("presentation", "11.1000")).toBe(11.1);
  const { KernelOpPayloadSchema } = await import("../../core/src/chunk-package/schema.js");
  const { encodeChunkSnapshot, decodeChunkSnapshot } = await import("../../core/src/chunk-package/codec.js");
  const { encodeSyncFrame, decodeSyncFrame } = await import("../../core/src/chunk-package/sync-codec.js");
  const mark = { kind: "mark", start: { actor: "a", seq: 1 }, end: { actor: "a", seq: 2 }, expand: "none" } as const;
  for (const key of ["dstrike", "underlineStyle", "langBidi", "openTypeStylisticSet", "charPosition"]) {
    expect(KernelOpPayloadSchema.safeParse({ ...mark, key, value: 1 }).success).toBe(true);
    expect(KernelOpPayloadSchema.safeParse({ ...mark, key, value: {} }).success).toBe(false);
  }
  expect(KernelOpPayloadSchema.safeParse({ ...mark, key: "color", value: { wordReset: true } }).success).toBe(true);
  const operation = { opId: { actor: "a", seq: 3 }, clock: 1, chunkId: "c", branchId: "main", actorKind: "human", payload: { ...mark, key: "charPosition", value: -3170 } } as const;
  const snapshot = { formatVersion: 2, chunkId: "c", operations: [operation], versionVector: { a: 3 } } as const;
  expect(decodeChunkSnapshot(encodeChunkSnapshot(snapshot))).toEqual(snapshot);
  expect(decodeSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: [operation] }))).toEqual({ kind: "opBatch", operations: [operation] });
});

it("provides grouped reversible font menus, theme palettes and releasable panes in an insecure ShadowRoot", async () => {
  const h = await createWorkbenchV3Browser({ hostname: "doffi.lan", viewport: { width: 640, height: 760 }, entry: `
import * as combo from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/combobox.ts")};
import * as color from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/color-picker.ts")};
import * as pane from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/dock-pane.ts")};
import { createWorkbenchDialog } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/dialog.ts")};
import { attachWorkbenchFieldList } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/field-list.ts")};
import { createWorkbenchGroup, createRibbonShell } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/ribbon-shell.ts")};
import { createWorkbenchCommandRegistry } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/command-registry.ts")};
window.daily = { ...combo, ...color, ...pane, createWorkbenchDialog, attachWorkbenchFieldList, createWorkbenchGroup, createRibbonShell, createWorkbenchCommandRegistry };` });
  try {
    const result = await h.page.evaluate(async () => {
      const api = (window as unknown as Record<string, any>).daily, shadow = document.getElementById("host")!.attachShadow({ mode: "open" }), parent = document.createElement("div"); shadow.append(parent); parent.className = "doffi-wb-root";
      Object.defineProperty(crypto, "randomUUID", { configurable: true, value: undefined }); Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined });
      const ribbon = document.createElement("div"); ribbon.className = "wb-ribbon"; ribbon.style.cssText = "width:180px;height:65px;flex:none"; parent.append(ribbon);
      let loads = 0, source = 0; const hovered: (string | null)[] = [], commits: string[] = [];
      const combo = api.createWorkbenchComboBox(ribbon, { label: "字体", value: "宋体", options: ["Arial", "Missing Font"], themeFonts: ["主题字体一"], recentFonts: ["最近字体"], fontPreview: true, missingFonts: ["Missing Font"], fonts: [{ family: "Missing Font", aliases: [], load: async () => { loads++; return new ArrayBuffer(0); } }], commit(value: string) { commits.push(value); source++; }, onHover: (value: string | null) => hovered.push(value) });
      combo.open(); combo.input.dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true, cancelable: true }));
      const internalScroll = combo.popup.scrollTop > 0 && ribbon.scrollLeft === 0 && ribbon.scrollTop === 0;
      const groups = Array.from(combo.popup.querySelectorAll(".wb-option-section")).map((n: any) => n.textContent), missing = combo.popup.querySelector('[title^="字体缺失"]');
      missing.dispatchEvent(new PointerEvent("pointerenter"));
      const hoverCount = hovered.length; combo.setValue("宋体"); combo.setDisabled(false); combo.update({ value: "宋体", disabled: false });
      const stableUpdate = !combo.popup.hidden && combo.popup.querySelector('[title^="字体缺失"]') === missing && hovered.length === hoverCount;
      combo.close(); await new Promise(yes => setTimeout(yes, 90)); const cancelled = loads === 0 && hovered[hovered.length - 1] === null && source === 0;
      combo.open(); combo.popup.querySelector('[title^="字体缺失"]').dispatchEvent(new PointerEvent("pointerenter")); await new Promise(yes => setTimeout(yes, 90)); const debounced = loads === 1; combo.close();
      combo.input.value = "Arial"; combo.input.dispatchEvent(new Event("input", { bubbles: true })); const filtered = combo.popup.querySelectorAll('[role="option"]').length === 1;
      combo.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Home", bubbles: true, cancelable: true })); const active = combo.input.getAttribute("aria-activedescendant");
      combo.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); await new Promise(yes => setTimeout(yes, 0));
      const committed = commits[0] === "Arial" && hovered[hovered.length - 1] === null;
      combo.input.value = "Doffi Missing Daily Font ".repeat(12); combo.input.focus({ preventScroll: true }); combo.open(); combo.input.scrollLeft = 400;
      await new Promise(yes => setTimeout(yes, 40)); const inputScroll = combo.input.scrollLeft > 0 && !combo.popup.hidden;
      combo.close(); combo.input.value = "Arial";
      const oldHeight = document.body.style.minHeight; document.body.style.minHeight = "2000px";
      window.scrollTo(0, 20); combo.open(); await new Promise(yes => setTimeout(yes, 40));
      const queuedScroll = window.scrollY === 20 && !combo.popup.hidden;
      window.scrollTo(0, 40); await new Promise<void>(yes => requestAnimationFrame(() => requestAnimationFrame(() => yes())));
      const scrollDeadline = performance.now() + 300; while (!combo.popup.hidden && performance.now() < scrollDeadline) await new Promise(yes => setTimeout(yes, 10));
      const movedScroll = combo.popup.hidden && hovered[hovered.length - 1] === null;
      window.scrollTo(0, 0); document.body.style.minHeight = oldHeight; await new Promise(yes => setTimeout(yes, 40));
      const colors: string[] = [], previews: (string | null)[] = []; const color = api.createWorkbenchColorMenu(parent, { label: "字色", themeColors: () => Array(10).fill("#123456"), apply: (value: string) => colors.push(value), onHover: (value: string | null) => previews.push(value) });
      color.open(); const matrix = color.popup.querySelector(".wb-color-grid"), swatches = matrix.querySelectorAll("button"); const count = swatches.length, dynamic = swatches[0].dataset.color === "#123456"; swatches[1].focus(); swatches[1].dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true })); const gridKey = shadow.activeElement === swatches[11];
      const hex = color.popup.querySelector('input[type="text"]'); hex.value = "#aBcD12"; color.popup.querySelector(".wb-custom-color button").click(); await new Promise(yes => setTimeout(yes, 0)); const custom = colors[0] === "#abcd12" && previews[previews.length - 1] === null;
      color.setValue("#000000"); color.button.click(); await new Promise(yes => setTimeout(yes, 0)); const recentColor = colors[1] === "#abcd12";
      color.setValue("#000000"); color.open(); color.popup.querySelector(".wb-color-swatch").focus(); color.setDisabled(false); color.setValue("#000000"); const colorStable = !color.popup.hidden;
      combo.input.focus(); const colorBlur = color.popup.hidden && previews[previews.length - 1] === null;
      combo.toggle.click(); const comboFocus = shadow.activeElement === combo.input; triggerFocus();
      function triggerFocus(): void { const outside = document.createElement("button"); parent.append(outside); outside.focus(); outside.remove(); }
      const comboBlur = combo.popup.hidden && hovered[hovered.length - 1] === null;
      const highlight = api.createWorkbenchColorMenu(parent, { label: "突出显示", highlight: true, apply() {} }); highlight.open(); const highlights = highlight.popup.querySelectorAll(".wb-highlight-grid button").length; const noCustomHighlight = !highlight.popup.querySelector(".wb-custom-color") && !highlight.popup.textContent.includes("自定义颜色"); highlight.setValue("transparent"); const transparentBar = highlight.button.style.borderBottomColor === "rgb(208, 208, 208)"; highlight.dispose();
      let permission = "denied", localCalls = 0, releaseLocal: ((faces: { family: string }[]) => void) | undefined;
      Object.defineProperty(navigator, "permissions", { configurable: true, value: { query: async () => ({ state: permission }) } });
      Object.defineProperty(window, "queryLocalFonts", { configurable: true, value: () => { localCalls++; return localCalls === 1 ? Promise.resolve([{ family: "System Face" }]) : new Promise(yes => { releaseLocal = yes; }); } });
      const local = api.createWorkbenchComboBox(parent, { label: "系统字体", options: ["Arial"], queryLocalFonts: true, commit() {} }); local.open();
      const moreLocal = (): HTMLButtonElement => Array.from(local.popup.querySelectorAll("button")).find((button: any) => button.textContent === "更多系统字体…") as HTMLButtonElement;
      moreLocal().click(); await new Promise(yes => setTimeout(yes, 0)); const deniedFonts = localCalls === 0 && local.element.querySelector('[role="alert"]').textContent.includes("已被拒绝");
      permission = "granted"; moreLocal().click(); await new Promise(yes => setTimeout(yes, 0)); const systemFonts = localCalls === 1 && Array.from(local.popup.querySelectorAll('[role="option"]')).some((button: any) => button.textContent === "System Face");
      moreLocal().click(); await new Promise(yes => setTimeout(yes, 0)); local.dispose(); releaseLocal?.([{ family: "Late Face" }]); await new Promise(yes => setTimeout(yes, 0)); const lateLocalDisposed = !local.element.isConnected && !parent.textContent.includes("Late Face");
      const trigger = document.createElement("button"); parent.append(trigger); trigger.focus(); let closed = 0;
      const first = api.createWorkbenchDockedPane(document, { title: "样式", container: parent, trigger, onClose() { closed++; } }); const second = api.createWorkbenchDockedPane(document, { title: "列表", container: parent, trigger }); const exclusive = !first.panel.isConnected && second.panel.isConnected && closed === 1;
      second.panel.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })); const paneFocus = shadow.activeElement === trigger;
      const field = document.createElement("input"); parent.append(field); const list = api.attachWorkbenchFieldList(field, ["初号", "小五"]); const fieldId = field.getAttribute("aria-controls"); list.dispose(); const fieldDisposed = field.parentNode === parent && field.getAttribute("aria-controls") === null;
      let launched = 0; const registry = api.createWorkbenchCommandRegistry([{ id: "font-dialog", label: "字体", editing: true, run() { launched++; } }], () => ({ mode: "readonly", composing: false, selection: true }));
      const shell = api.createRibbonShell(parent, { kind: "document", target: registry, mode: "edit", onModeChange() {}, tabs: [{ id: "home", label: "开始", render(panel: HTMLElement) { api.createWorkbenchGroup(panel, "字体", { id: "font-dialog", target: registry }); } }] }); shell.refresh(); const gated = shell.panel.querySelector(".wb-group-launcher").disabled; shell.dispose(); registry.dispose();
      combo.open(); combo.dispose(); color.dispose(); first.dispose(); second.dispose();
      return { inputScroll, deniedFonts, systemFonts, lateLocalDisposed, queuedScroll, movedScroll, internalScroll, stableUpdate, recentColor, colorStable, colorBlur, comboFocus, comboBlur, groups, cancelled, debounced, filtered, active: !!active, committed, count, dynamic, gridKey, custom, highlights, noCustomHighlight, transparentBar, exclusive, paneFocus, fieldDisposed, fieldId: !!fieldId, gated, launched, disposed: !combo.element.isConnected && !color.element.isConnected, secure: window.isSecureContext };
    });
    expect(result).toMatchObject({ inputScroll: true, deniedFonts: true, systemFonts: true, lateLocalDisposed: true, queuedScroll: true, movedScroll: true, internalScroll: true, stableUpdate: true, recentColor: true, colorStable: true, colorBlur: true, comboFocus: true, comboBlur: true, groups: ["主题字体", "最近使用的字体", "常用中文字体", "西文与系统字体"], cancelled: true, debounced: true, filtered: true, active: true, committed: true, count: 60, dynamic: true, gridKey: true, custom: true, highlights: 15, noCustomHighlight: true, transparentBar: true, exclusive: true, paneFocus: true, fieldDisposed: true, fieldId: true, gated: true, launched: 0, disposed: true, secure: false }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});


it("restores committed control values and closes dialogs before later focus or selection changes", async () => {
  const h = await createWorkbenchV3Browser({ entry: `
import { createWorkbenchComboBox } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/combobox.ts")};
import { createWorkbenchColorMenu } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/color-picker.ts")};
import { createWorkbenchDialog } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/dialog.ts")};
import { loadWordWebFonts } from ${JSON.stringify(workbenchRepository + "/packages/render/src/fonts.ts")};
window.regressions = { createWorkbenchComboBox, createWorkbenchColorMenu, createWorkbenchDialog, loadWordWebFonts };` });
  try {
    const result = await h.page.evaluate(async () => {
      const api = (window as unknown as Record<string, any>).regressions, parent = document.getElementById("host")!;
      const tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30));
      const combo = api.createWorkbenchComboBox(parent, { label: "字体", value: "宋体", options: ["宋体", "Arial"], displayValue: (value: string) => "显示 " + value, commit: (value: string) => value === "bad" ? "invalid font" : undefined });
      combo.input.value = "Arial"; combo.input.dispatchEvent(new Event("input")); combo.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" })); await tick();
      combo.setValue("宋体"); const restored = combo.input.value === "显示 宋体";
      combo.input.focus(); combo.input.value = "Ar"; combo.input.dispatchEvent(new Event("input")); const option = combo.popup.querySelector('[role="option"]'); combo.setValue("宋体");
      const dirty = combo.input.value === "Ar" && !combo.popup.hidden && combo.popup.querySelector('[role="option"]') === option;
      combo.input.value = "bad"; combo.input.dispatchEvent(new Event("input")); combo.input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter" })); await tick(); combo.update({ value: "宋体", options: ["Arial", "宋体", "新字体"] });
      const invalid = combo.input.getAttribute("aria-invalid") === "true" && !combo.element.querySelector('[role="alert"]').hidden;
      combo.toggle.click(); const display = combo.input.value === "显示 宋体"; combo.close();
      const colorResults: boolean[] = [];
      for (const split of [false, true]) {
        const color = api.createWorkbenchColorMenu(parent, { label: "颜色", value: "#123456", split, apply() {} }); color.open(); color.popup.querySelector('[data-color="#ff0000"]').click(); await tick(); color.setValue("#123456"); color.open();
        colorResults.push(color.button.style.borderBottomColor === (split ? "rgb(255, 0, 0)" : "rgb(18, 52, 86)") && color.popup.querySelector('input[type="text"]').value === "#123456"); color.dispose();
      }
      const trigger = document.createElement("button"), next = document.createElement("button"); parent.append(trigger, next);
      const dialogResults: boolean[] = [];
      for (const submit of [false, true]) {
        let selection = 0, restores = 0;
        const ui = api.createWorkbenchDialog(document, { title: "焦点", trigger, selectionKey: () => selection, restoreFocus(_submitted: boolean, changed: boolean) { restores++; if (!changed) trigger.focus(); }, onSubmit() {} }); const closed = new Promise<void>(yes => ui.dialog.addEventListener("close", () => yes(), { once: true })); ui.show();
        if (submit) { ui.footer.querySelector(".primary").click(); await Promise.resolve(); await Promise.resolve(); await Promise.resolve(); }
        else ui.footer.querySelector("button").click();
        const synchronous = restores === 1 && document.activeElement === trigger;
        selection++; next.focus(); await closed; dialogResults.push(synchronous && restores === 1 && document.activeElement === next);
      }
      let direct = 0, fallback = 0;
      await api.loadWordWebFonts(document, [{ family: "MiXeD Hosted", aliases: ["MiXeD Alias"], load() { direct++; return new ArrayBuffer(0); } }, { family: "Doffi Sans SC", aliases: [], load() { fallback++; return new ArrayBuffer(0); } }], new Set(["MIXED ALIAS"]));
      const reads = { theme: 0, recent: 0, fonts: 0, missing: 0 }, grouped = api.createWorkbenchComboBox(parent, { label: "分组", fontPreview: true, options: ["theme", "recent", "Arial"], themeFonts: () => { reads.theme++; return ["THEME"]; }, recentFonts: () => { reads.recent++; return ["RECENT"]; }, fonts: () => { reads.fonts++; return []; }, missingFonts: () => { reads.missing++; return ["ARIAL"]; }, commit() {} });
      grouped.open(); const oncePerRender = Object.values(reads).every(value => value === 1) && grouped.popup.querySelector('[aria-label="Arial（字体缺失）"]') !== null; grouped.dispose();
      let groups = 0; const sections = api.createWorkbenchComboBox(parent, { label: "选项", options: ["one", "two"], section: () => { groups++; return "group"; }, commit() {} }); sections.open(); const groupedOnce = groups === 2; sections.dispose();
      let externalRestores = 0; const external = api.createWorkbenchDialog(document, { title: "外部关闭", restoreFocus() { externalRestores++; } }); const externalClosed = new Promise<void>(yes => external.dialog.addEventListener("close", () => yes(), { once: true })); external.show(); external.dialog.close(); await externalClosed; const externalClose = externalRestores === 1 && !external.dialog.isConnected;
      combo.dispose(); trigger.remove(); next.remove(); return { restored, dirty, invalid, display, colorResults, dialogResults, direct, fallback, oncePerRender, groupedOnce, externalClose };
    });
    expect(result).toEqual({ restored: true, dirty: true, invalid: true, display: true, colorResults: [true, true], dialogResults: [true, true], direct: 1, fallback: 0, oncePerRender: true, groupedOnce: true, externalClose: true });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});


it("removes dialogs before restoring focus while retaining queued native close events", async () => {
  const h = await createWorkbenchV3Browser({ entry: `
import { createWorkbenchDialog } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/dialog.ts")};
window.createDialog = createWorkbenchDialog;` });
  try {
    const result = await h.page.evaluate(async () => {
      const create = (window as unknown as Record<string, any>).createDialog, container = document.getElementById("host")!;
      const results: unknown[] = [];
      for (const submit of [false, true]) {
        let next: any, closed = 0, restored = 0, resolve!: () => void;
        const done = new Promise<void>(yes => { resolve = yes; });
        const first = create(document, { title: "旧窗口", container, ...(submit ? { onSubmit: async () => {} } : {}), restoreFocus: (submitted: boolean) => {
          restored++; const removed = !first.dialog.isConnected;
          next = create(document, { title: "新窗口", container }); next.show();
          results.push({ removed, current: container.querySelector("dialog") === next.dialog, submitted }); resolve();
        } });
        first.dialog.addEventListener("close", () => { closed++; }); first.show();
        if (submit) first.footer.querySelector(".primary").click(); else first.close();
        await done; await new Promise(yes => setTimeout(yes, 40));
        results.push({ closed, restored, nextOpen: next.dialog.open, current: container.querySelector("dialog") === next.dialog }); next.dispose();
      }
      return results;
    });
    expect(result).toEqual([
      { removed: true, current: true, submitted: false }, { closed: 1, restored: 1, nextOpen: true, current: true },
      { removed: true, current: true, submitted: true }, { closed: 1, restored: 1, nextOpen: true, current: true },
    ]); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
