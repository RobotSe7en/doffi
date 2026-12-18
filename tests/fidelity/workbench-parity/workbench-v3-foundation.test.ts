import { expect, it } from "vitest";
import { createWorkbenchCommandQueue, createWorkbenchCommandRegistry } from "../../../packages/editor/src/react-workbench/command-registry.js";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-v3-harness.js";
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

it("serializes tasks enqueued synchronously by state observers and settles the entire chain", async () => {
  const order: string[] = []; let nested: Promise<void> | undefined, entered = false;
  const queue = createWorkbenchCommandQueue(() => { if (queue.pending && !entered) { entered = true; nested = queue.run(async () => { order.push("nested"); }); } });
  const first = queue.run(async () => { order.push("first-start"); await new Promise<void>(yes => setTimeout(yes, 0)); order.push("first-end"); });
  await queue.settled(); await first; await nested; expect(order).toEqual(["first-start", "first-end", "nested"]); expect(queue.pending).toBe(0); queue.dispose();
});

it("keeps native size ranges and primitive advanced marks backward compatible", async () => {
  const { wordSizeNames, parseOfficeFontSize } = await import("../../../packages/editor/src/react-workbench/font-presets.js");
  expect(Object.keys(wordSizeNames)).toHaveLength(16); expect(parseOfficeFontSize("document", "小五")).toBe(9);
  for (const [kind, good, bad] of [["document", "1638", "1638.5"], ["workbook", "409", "409.5"], ["presentation", "3600", "3600.1"]] as const) { expect(parseOfficeFontSize(kind, good)).toBe(Number(good)); expect(parseOfficeFontSize(kind, bad)).toBeUndefined(); }
  expect(parseOfficeFontSize("presentation", "4000", "dialog")).toBe(4000); expect(parseOfficeFontSize("presentation", "4000.1", "dialog")).toBeUndefined(); expect(parseOfficeFontSize("workbook", "11.1")).toBeUndefined();
  expect(parseOfficeFontSize("document", "11.50000000001")).toBeUndefined(); expect(parseOfficeFontSize("workbook", "11.50000000001")).toBeUndefined(); expect(parseOfficeFontSize("presentation", "11.10000000001")).toBeUndefined();
  expect(parseOfficeFontSize("document", "11.5000")).toBe(11.5); expect(parseOfficeFontSize("presentation", "11.1000")).toBe(11.1);
  const { KernelOpPayloadSchema } = await import("../../../packages/core/src/chunk-package/schema.js");
  const { encodeChunkSnapshot, decodeChunkSnapshot } = await import("../../../packages/core/src/chunk-package/codec.js");
  const { encodeSyncFrame, decodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js");
  const mark = { kind: "mark", start: { actor: "a", seq: 1 }, end: { actor: "a", seq: 2 }, expand: "none" } as const;
  for (const key of ["dstrike", "underlineStyle", "langBidi", "openTypeStylisticSet", "charPosition"]) {
    expect(KernelOpPayloadSchema.safeParse({ ...mark, key, value: 1 }).success).toBe(true);
    expect(KernelOpPayloadSchema.safeParse({ ...mark, key, value: {} }).success).toBe(false);
  }
  expect(KernelOpPayloadSchema.safeParse({ ...mark, key: "color", value: { wordReset: true } }).success).toBe(true);
  const operation = { opId: { actor: "a", seq: 3 }, clock: 1, chunkId: "c", branchId: "main", actorKind: "human", payload: { ...mark, key: "charPosition", value: -3170 } } as const;
  const snapshot = { formatVersion: 3, chunkId: "c", operations: [operation], versionVector: { a: 3 } } as const;
  expect(decodeChunkSnapshot(encodeChunkSnapshot(snapshot))).toEqual(snapshot);
  expect(decodeSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: [operation] }))).toEqual({ kind: "opBatch", operations: [operation] });
});

const sharedEntry: string = reactWorkbenchTestHelpers + `
import {useState} from "react";
import {OfficeRibbonCatalog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeRibbonCatalog.tsx")};
import {ribbonCatalog} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/ribbon-catalog.ts")};
import { OfficeChrome } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeChrome.tsx")};
import { OfficeDialog } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeDialog.tsx")};
import { OfficeMenu } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeMenu.tsx")};
import { OfficeComboBox } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeComboBox.tsx")};
import { OfficeColorMenu } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeColorMenu.tsx")};
import { OfficeFieldList } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeFieldList.tsx")};
import { OfficeDockedPane } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/OfficeDockedPane.tsx")};
import { RibbonGroup } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/RibbonPrimitives.tsx")};
import { createWorkbenchCommandRegistry } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/command-registry.ts")};
import { ensureWorkbenchStyle } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/style-inject.ts")};
import { workbenchChromeStyles } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/styles.ts")};
import { loadWordWebFonts } from ${JSON.stringify(workbenchRepository + "/packages/render/src/fonts.ts")};
const shadow = document.getElementById("host").attachShadow({mode:"open"}), parent = document.createElement("div"); parent.className="doffi-wb-root"; shadow.append(parent);
function mount(Component, initial) { const host=document.createElement("div"); parent.append(host); const root=createRoot(host); let props=initial; const render=()=>flushSync(()=>root.render(createElement(Component,props))); render(); return {host, update(next){props={...props,...next};render()}, dispose(){flushSync(()=>root.unmount());host.remove()}}; }
window.shared = {OfficeRibbonCatalog,ribbonCatalog, useState, OfficeChrome,OfficeDialog,OfficeMenu,OfficeComboBox,OfficeColorMenu,OfficeFieldList,OfficeDockedPane,RibbonGroup,createWorkbenchCommandRegistry,ensureWorkbenchStyle,workbenchChromeStyles,loadWordWebFonts,createElement,flushSync,mount,shadow,parent,setReactControlValue };
`;

it("shares React chrome in ShadowRoots with native dialog/menu keyboard behavior over LAN HTTP", async () => {
  const h = await createWorkbenchV3Browser({ hostname: "doffi.lan", viewport: { width: 390, height: 844 }, entry: sharedEntry });
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as unknown as Record<string, any>).shared, tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30));
      a.ensureWorkbenchStyle(a.parent, "test", a.workbenchChromeStyles); a.ensureWorkbenchStyle(a.parent, "test", a.workbenchChromeStyles);
      const trigger = document.createElement("button"); a.parent.append(trigger); trigger.focus();
      let revision = 0, changed = false, restored: unknown, dialog: any;
      dialog = a.mount(a.OfficeDialog, { open: true, title: "测试", trigger, selectionKey: () => changed, restoreFocus: (submitted: boolean, userChanged: boolean) => { restored = { submitted, userChanged }; }, onClose: () => dialog.update({ open: false }), onSubmit: () => { if (!changed) throw new Error("validation"); revision++; }, children: a.createElement("input", { "aria-label": "值" }) });
      const input = dialog.host.querySelector("input"); input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await tick();
      const invalid = dialog.host.querySelector("dialog").open && revision === 0 && dialog.host.querySelector('[role="alert"]').textContent === "validation";
      let menu: any; menu = a.mount(a.OfficeMenu, { open: true, position: { x: 389, y: 843 }, onClose: () => menu.update({ open: false }), items: [{ separator: true }, { label: "禁用", enabled: false }, { separator: true }, { separator: true }, { label: "有效" }, { separator: true }] });
      // A nested native dialog owns its menu in the same ShadowRoot.
      dialog.host.querySelector("dialog").append(menu.host);
      const popup = menu.host.querySelector('[role="menu"]'), rect = popup.getBoundingClientRect(), separators = popup.querySelectorAll('[role="separator"]').length;
      popup.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })); const nestedEsc = dialog.host.querySelector("dialog").open && !menu.host.querySelector('[role="menu"]');
      menu.update({ open: true }); a.parent.dispatchEvent(new Event("scroll", { bubbles: false, composed: false })); await tick(); const shadowScrollClosed = !menu.host.querySelector('[role="menu"]'); menu.dispose();
      changed = true; input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await tick();
      const hidden = a.mount(a.OfficeDialog, { open: true, title: "隐藏校验", onClose() {}, onSubmit() {}, hiddenTabs: [1], disabledTabs: [1], tabs: [{ label: "常规", content: null }, { label: "高级", content: a.createElement("input", { required: true }) }] });
      a.flushSync(() => hidden.host.querySelector(".primary").click()); const required = hidden.host.querySelector("input"), hiddenInvalidShown = !required.closest('[role="tabpanel"]').hidden && a.shadow.activeElement === required; hidden.dispose();
      const dynamic = a.mount(a.OfficeDialog, { open: true, title: "动态页签", activeTab: 0, onClose() {}, disabledTabs: [1], tabs: ["一", "二", "三"].map(label => ({ label, content: label })) });
      const panels = [...dynamic.host.querySelectorAll('[role="tabpanel"]')], buttons = [...dynamic.host.querySelectorAll('[role="tab"]')];
      const initial = !panels[0].hidden && panels[1].hidden && panels[2].hidden; buttons[0].focus(); a.flushSync(() => buttons[0].dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true, cancelable: true })));
      const skipped = !panels[2].hidden && a.shadow.activeElement === buttons[2]; dynamic.update({ hiddenTabs: [2] }); const fallback = !panels[0].hidden && panels[2].hidden;
      dynamic.update({ disabledTabs: [0, 1] }); const empty = panels.every((panel: any) => panel.hidden); dynamic.update({ disabledTabs: [0] }); const resumed = !panels[1].hidden;
      dynamic.update({ hiddenTabs: [] }); a.flushSync(() => buttons[1].dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true, cancelable: true }))); const end = !panels[2].hidden; dynamic.dispose();
      let disposedRestore = 0; const doomed = a.mount(a.OfficeDialog, { open: true, title: "卸载", onClose() {}, restoreFocus() { disposedRestore++; } }); doomed.dispose(); await tick();
      trigger.focus(); let implicit: any; implicit = a.mount(a.OfficeDialog, { open: true, title: "影子焦点", onClose: () => implicit.update({ open: false }) }); a.flushSync(() => implicit.host.querySelector('button').click()); const shadowTriggerRestored = a.shadow.activeElement === trigger; implicit.dispose();
      let contextual = false; const registry = a.createWorkbenchCommandRegistry([], () => ({ mode: "edit", composing: false, selection: true }));
      const tabs = [{ id: "home", label: "开始", render: () => null }, { id: "custom", label: "扩展工具", contextual: true, isVisible: () => contextual, render: () => "Host extension" }];
      const shell = a.mount(a.OfficeChrome, { kind: "document", target: registry, mode: "edit", tabs, children: a.createElement("button", { "data-command-id": "native" }, "native") });
      const contextualNode = shell.host.querySelector('[id$="tab-custom"]'), initialHidden = contextualNode.hidden;
      contextual = true; shell.update({ activeTab: "custom" }); const contextualShown = contextualNode.getAttribute("aria-selected") === "true"; contextual = false; shell.update({ title: "Updated" }); const contextualFallback = shell.host.querySelector('[role="tab"][aria-selected="true"]').textContent === "开始" && contextualNode.hidden;
      shell.update({ busy: true }); const busyFileDisabled = shell.host.querySelector('header button[aria-label="文件菜单"]').disabled; shell.update({ busy: false }); const idleFileEnabled = !shell.host.querySelector('header button[aria-label="文件菜单"]').disabled;
      const compactQat = [...shell.host.querySelectorAll(".wb-qat .ribbon-tool > span:last-child")].every((element: any) => getComputedStyle(element).display === "none");
      const unmanagedUnchanged = !shell.host.querySelector('[data-command-id="native"]').disabled, fitsWidth = document.documentElement.scrollWidth <= 390;
      shell.dispose(); registry.dispose(); dialog.dispose();
      return { invalid, nestedEsc, shadowScrollClosed, fits: rect.left >= 8 && rect.right <= 382 && rect.top >= 8 && rect.bottom <= 836, separators, revision, restored, hiddenInvalidShown, dynamicTabs: initial && skipped && fallback && empty && resumed && end, disposedRestore, shadowTriggerRestored, contextualShown, contextualFallback, initialHidden, busyFileDisabled, idleFileEnabled, unmanagedUnchanged, fitsWidth, compactQat, secure: isSecureContext, styles: a.shadow.querySelectorAll('style[data-doffi-style="test"]').length };
    });
    expect(result).toMatchObject({ invalid: true, nestedEsc: true, shadowScrollClosed: true, fits: true, separators: 1, revision: 1, restored: { submitted: true, userChanged: true }, hiddenInvalidShown: true, dynamicTabs: true, disposedRestore: 0, shadowTriggerRestored: true, contextualShown: true, contextualFallback: true, initialHidden: true, busyFileDisabled: true, idleFileEnabled: true, unmanagedUnchanged: true, fitsWidth: true, compactQat: true, secure: false, styles: 1 }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("provides grouped reversible React font palettes, native field lists and releasable panes in insecure ShadowRoots", async () => {
  const h = await createWorkbenchV3Browser({ hostname: "doffi.lan", viewport: { width: 640, height: 760 }, entry: sharedEntry });
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as unknown as Record<string, any>).shared, tick = (ms = 30): Promise<void> => new Promise(yes => setTimeout(yes, ms));
      Object.defineProperty(crypto, "randomUUID", { configurable: true, value: undefined }); Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined });
      let loads = 0, source = 0; const hovered: (string | null)[] = [], commits: string[] = [];
      const combo = a.mount(a.OfficeComboBox, { label: "字体", value: "宋体", options: ["Arial", "Missing Font"], themeFonts: ["主题字体一"], recentFonts: ["最近字体"], fontPreview: true, missingFonts: ["Missing Font"], fonts: [{ family: "Missing Font", aliases: [], load: async () => { loads++; return new ArrayBuffer(0); } }], commit(value: string) { commits.push(value); source++; }, onHover: (value: string | null) => hovered.push(value) });
      const input = combo.host.querySelector("input"), toggle = combo.host.querySelector("button"); a.flushSync(() => toggle.click());
      const groups = [...combo.host.querySelectorAll(".wb-option-section")].map((element: any) => element.textContent), missing = combo.host.querySelector('[title^="字体缺失"]');
      missing.dispatchEvent(new PointerEvent("pointerover", { bubbles: true })); await tick(10); const hoverCount = hovered.length; combo.update({ value: "宋体", disabled: false });
      const stableUpdate = !!combo.host.querySelector(".wb-combobox-options") && combo.host.querySelector('[title^="字体缺失"]') === missing && hovered.length === hoverCount;
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })); await tick(90); const cancelled = loads === 0 && hovered[hovered.length - 1] === null && source === 0;
      a.flushSync(() => toggle.click()); combo.host.querySelector('[title^="字体缺失"]').dispatchEvent(new PointerEvent("pointerover", { bubbles: true })); await tick(90); const debounced = loads === 1;
      input.focus(); a.setReactControlValue(input, "Arial"); await tick(); const filtered = combo.host.querySelectorAll('[role="option"]').length === 1;
      a.flushSync(() => input.dispatchEvent(new KeyboardEvent("keydown", { key: "Home", bubbles: true, cancelable: true }))); const active = !!input.getAttribute("aria-activedescendant");
      input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); await tick(); const committed = commits[0] === "Arial" && hovered[hovered.length - 1] === null;
      a.flushSync(() => toggle.click()); input.value = "Doffi Missing Daily Font ".repeat(12); input.scrollLeft = 400; await tick(); const inputScroll = input.scrollLeft > 0 && !!combo.host.querySelector(".wb-combobox-options");
      a.flushSync(() => input.dispatchEvent(new KeyboardEvent("keydown", { key: "End", bubbles: true, cancelable: true }))); await tick(); const popup = combo.host.querySelector(".wb-combobox-options"), internalScroll = popup.scrollTop > 0 && a.parent.scrollLeft === 0;
      a.flushSync(() => input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })));
      const oldHeight = document.body.style.minHeight; document.body.style.minHeight = "2000px"; window.scrollTo(0, 20); a.flushSync(() => toggle.click()); await tick(40);
      const queuedScroll = window.scrollY === 20 && !!combo.host.querySelector(".wb-combobox-options"); window.scrollTo(0, 40); await new Promise<void>(yes => requestAnimationFrame(() => requestAnimationFrame(() => yes()))); await tick(40);
      const movedScroll = !combo.host.querySelector(".wb-combobox-options") && hovered[hovered.length - 1] === null; window.scrollTo(0, 0); document.body.style.minHeight = oldHeight; await tick(40);
      let permission = "denied", localCalls = 0, releaseLocal: ((faces: { family: string }[]) => void) | undefined;
      Object.defineProperty(navigator, "permissions", { configurable: true, value: { query: async () => ({ state: permission }) } });
      Object.defineProperty(window, "queryLocalFonts", { configurable: true, value: () => { localCalls++; return localCalls === 1 ? Promise.resolve([{ family: "System Face" }]) : new Promise(yes => { releaseLocal = yes; }); } });
      const local = a.mount(a.OfficeComboBox, { label: "系统字体", options: ["Arial"], queryLocalFonts: true, commit() {} }); a.flushSync(() => local.host.querySelector("button").click());
      local.host.querySelector(".wb-combobox-more").click(); await tick(); const deniedFonts = localCalls === 0 && local.host.querySelector('[role="alert"]').textContent.includes("已被拒绝");
      permission = "granted"; local.host.querySelector(".wb-combobox-more").click(); await tick(); const systemFonts = localCalls === 1 && [...local.host.querySelectorAll('[role="option"]')].some((element: any) => element.textContent === "System Face");
      local.host.querySelector(".wb-combobox-more").click(); await tick(); local.dispose(); releaseLocal?.([{ family: "Late Face" }]); await tick(); const lateLocalDisposed = !a.parent.textContent.includes("Late Face");
      const colors: string[] = [], previews: (string | null)[] = []; const color = a.mount(a.OfficeColorMenu, { label: "字色", themeColors: () => Array(10).fill("#123456"), apply: (value: string) => colors.push(value), onHover: (value: string | null) => previews.push(value) });
      a.flushSync(() => color.host.querySelector('[aria-label="展开字色"]').click()); const palette = color.host.querySelector(".wb-color-grid"), swatches = palette.querySelectorAll("button"), count = swatches.length, dynamic = swatches[0].dataset.color === "#123456";
      swatches[1].focus(); swatches[1].dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true })); const gridKey = a.shadow.activeElement === swatches[11];
      a.setReactControlValue(color.host.querySelector('input[type="text"]'), "#aBcD12"); await tick(); color.host.querySelector(".wb-custom-color button").click(); await tick(); const custom = colors[0] === "#abcd12" && previews[previews.length - 1] === null;
      color.update({ value: "#000000" }); color.host.querySelector("button").click(); await tick(); const recentColor = colors[1] === "#abcd12";
      a.flushSync(() => color.host.querySelector('[aria-label="展开字色"]').click()); color.update({ value: "#000000", disabled: false }); const colorStable = !!color.host.querySelector(".wb-color-menu"); input.focus(); await tick(); const colorBlur = !color.host.querySelector(".wb-color-menu") && previews[previews.length - 1] === null;
      const highlight = a.mount(a.OfficeColorMenu, { label: "突出显示", highlight: true, value: "transparent", apply() {} }); a.flushSync(() => highlight.host.querySelector('[aria-label="展开突出显示"]').click());
      const highlights = highlight.host.querySelectorAll(".wb-highlight-grid button").length, noCustomHighlight = !highlight.host.querySelector(".wb-custom-color"), transparentBar = highlight.host.querySelector(".wb-color-symbol").style.borderBottomColor === "rgb(208, 208, 208)"; highlight.dispose();
      let fieldDraft = "", writes = 0; const field = a.mount(a.OfficeFieldList, { label: "字号", values: ["初号", "小五"], value: "12", onChange(value: string) { fieldDraft = value; } });
      const fieldId = !!field.host.querySelector("input").getAttribute("aria-controls"); a.setReactControlValue(field.host.querySelector("input"), "14.5"); await tick(); const immediate = fieldDraft === "14.5"; field.dispose(); const fieldDisposed = !field.host.isConnected && writes === 0;
      const trigger = document.createElement("button"); a.parent.append(trigger); trigger.focus(); let paneClosed = 0, pane: any;
      pane = a.mount(a.OfficeDockedPane, { open: true, title: "样式", trigger, onClose() { paneClosed++; pane.update({ open: false }); } }); pane.host.querySelector("section").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true })); const paneFocus = a.shadow.activeElement === trigger; pane.dispose();
      let showSecond = (): void => {}, pairClosed = 0;
      function PanePair(): unknown { const [first, setFirst] = a.useState(true), [second, setSecond] = a.useState(false); showSecond = () => setSecond(true); return a.createElement("div", null, a.createElement(a.OfficeDockedPane, { open: first, title: "第一个窗格", trigger, onClose() { pairClosed++; setFirst(false); } }), a.createElement(a.OfficeDockedPane, { open: second, title: "第二个窗格", trigger, onClose() { setSecond(false); } })); }
      const pair = a.mount(PanePair, {}); a.flushSync(() => showSecond()); await tick(); const exclusive = pairClosed === 1 && !pair.host.querySelector('[aria-label="第一个窗格"]') && !!pair.host.querySelector('[aria-label="第二个窗格"]'); pair.dispose();
      const registry = a.createWorkbenchCommandRegistry([{ id: "font-dialog", label: "字体", editing: true, run() { writes++; } }], () => ({ mode: "readonly", composing: false, selection: true }));
      const group = a.mount(a.OfficeChrome, { kind: "document", target: registry, mode: "edit", tabs: [{ id: "home", label: "开始", render: () => a.createElement(a.RibbonGroup, { title: "字体", launcher: { id: "font-dialog", label: "字体选项", target: registry } }) }] });
      const gated = group.host.querySelector(".wb-group-launcher").disabled; group.dispose(); registry.dispose(); combo.dispose(); color.dispose();
      return { groups, stableUpdate, cancelled, debounced, filtered, active, committed, inputScroll, internalScroll, queuedScroll, movedScroll, exclusive, deniedFonts, systemFonts, lateLocalDisposed, count, dynamic, gridKey, custom, recentColor, colorStable, colorBlur, highlights, noCustomHighlight, transparentBar, fieldId, immediate, fieldDisposed, paneClosed, paneFocus, gated, writes, secure: isSecureContext };
    });
    expect(result).toMatchObject({ groups: ["主题字体", "最近使用的字体", "常用中文字体", "西文与系统字体"], stableUpdate: true, cancelled: true, debounced: true, filtered: true, active: true, committed: true, inputScroll: true, internalScroll: true, queuedScroll: true, movedScroll: true, exclusive: true, deniedFonts: true, systemFonts: true, lateLocalDisposed: true, count: 60, dynamic: true, gridKey: true, custom: true, recentColor: true, colorStable: true, colorBlur: true, highlights: 15, noCustomHighlight: true, transparentBar: true, fieldId: true, immediate: true, fieldDisposed: true, paneClosed: 1, paneFocus: true, gated: true, writes: 0, secure: false }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("retains dirty/invalid React controls, source font aliases, and committed recent colors", async () => {
  const h = await createWorkbenchV3Browser({ entry: sharedEntry });
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as unknown as Record<string, any>).shared, tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30));
      const combo = a.mount(a.OfficeComboBox, { label: "字体", value: "宋体", options: ["宋体", "Arial"], displayValue: (value: string) => "显示 " + value, commit: (value: string) => value === "bad" ? "invalid font" : undefined });
      const input = combo.host.querySelector("input"); a.setReactControlValue(input, "Arial"); input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await tick(); combo.update({ value: "Arial" }); combo.update({ value: "宋体" }); const restored = input.value === "显示 宋体";
      input.focus(); a.setReactControlValue(input, "Ar"); await tick(); const option = combo.host.querySelector('[role="option"]'); combo.update({ value: "宋体" }); const dirty = input.value === "Ar" && combo.host.querySelector('[role="option"]') === option;
      a.setReactControlValue(input, "bad"); input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true })); await tick(); combo.update({ value: "宋体", options: ["Arial", "宋体", "新字体"] }); const invalid = input.getAttribute("aria-invalid") === "true" && !!combo.host.querySelector('[role="alert"]');
      a.flushSync(() => combo.host.querySelector("button").click()); const display = input.value === "显示 宋体";
      const colorResults: boolean[] = []; for (const split of [false, true]) { const color = a.mount(a.OfficeColorMenu, { label: "颜色", value: "#123456", split, apply() {} }); a.flushSync(() => color.host.querySelector(split ? '[aria-label="展开颜色"]' : "button").click()); color.host.querySelector('[data-color="#ff0000"]').click(); await tick(); color.update({ value: "#123456" }); a.flushSync(() => color.host.querySelector(split ? '[aria-label="展开颜色"]' : "button").click()); colorResults.push(color.host.querySelector(".wb-color-symbol").style.borderBottomColor === (split ? "rgb(255, 0, 0)" : "rgb(18, 52, 86)") && color.host.querySelector('input[type="text"]').value === "#123456"); color.dispose(); }
      let direct = 0, fallback = 0; await a.loadWordWebFonts(document, [{ family: "MiXeD Hosted", aliases: ["MiXeD Alias"], load() { direct++; return new ArrayBuffer(0); } }, { family: "Doffi Sans SC", aliases: [], load() { fallback++; return new ArrayBuffer(0); } }], new Set(["MIXED ALIAS"]));
      const reads = { theme: 0, recent: 0, fonts: 0, missing: 0 }, grouped = a.mount(a.OfficeComboBox, { label: "分组", fontPreview: true, options: ["theme", "recent", "Arial"], themeFonts: () => { reads.theme++; return ["THEME"]; }, recentFonts: () => { reads.recent++; return ["RECENT"]; }, fonts: () => { reads.fonts++; return []; }, missingFonts: () => { reads.missing++; return ["ARIAL"]; }, commit() {} }); a.flushSync(() => grouped.host.querySelector("button").click()); const oncePerRender = Object.values(reads).every(value => value === 2) && !!grouped.host.querySelector('[aria-label="Arial（字体缺失）"]'); grouped.dispose();
      let groups = 0; const sections = a.mount(a.OfficeComboBox, { label: "选项", options: ["one", "two"], section: () => { groups++; return "group"; }, commit() {} }); a.flushSync(() => sections.host.querySelector("button").click()); const groupedOnce = groups === 2; sections.dispose(); combo.dispose();
      return { restored, dirty, invalid, display, colorResults, direct, fallback, oncePerRender, groupedOnce };
    });
    expect(result).toEqual({ restored: true, dirty: true, invalid: true, display: true, colorResults: [true, true], direct: 1, fallback: 0, oncePerRender: true, groupedOnce: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("unmounts closed React dialogs before focus restoration and isolates queued native close events", async () => {
  const h = await createWorkbenchV3Browser({ entry: sharedEntry });
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as unknown as Record<string, any>).shared, results: unknown[] = [], tick = (): Promise<void> => new Promise(yes => setTimeout(yes, 30));
      const trigger = document.createElement("button"), next = document.createElement("button"); a.parent.append(trigger, next);
      for (const submit of [false, true]) {
        let dialog: any, following: any, closed = 0, restores = 0, selection = 0;
        dialog = a.mount(a.OfficeDialog, { open: true, title: "旧窗口", trigger, selectionKey: () => selection, onClose: () => dialog.update({ open: false }), ...(submit ? { onSubmit: async () => {} } : {}), restoreFocus: (submitted: boolean, changed: boolean) => { restores++; const removed = !dialog.host.querySelector("dialog"); if (!changed) trigger.focus(); following = a.mount(a.OfficeDialog, { open: true, title: "新窗口", onClose() {}, children: a.createElement("button", { "data-next-focus": "" }, "next focus") }); results.push({ removed, submitted, changed }); } });
        const element = dialog.host.querySelector("dialog"); element.addEventListener("close", () => { closed++; }); dialog.host.querySelector(submit ? ".primary" : "button").click(); if (submit) { await Promise.resolve(); await Promise.resolve(); await Promise.resolve(); } await tick();
        selection++; const nextControl = following.host.querySelector("[data-next-focus]"); nextControl.focus(); await tick(); results.push({ closed, restores, nextOpen: !!following.host.querySelector("dialog[open]"), focusStable: a.shadow.activeElement === nextControl }); following.dispose(); dialog.dispose();
      }
      let externalRestores = 0, external: any; external = a.mount(a.OfficeDialog, { open: true, title: "外部关闭", onClose: () => external.update({ open: false }), restoreFocus() { externalRestores++; } }); external.host.querySelector("dialog").close(); await tick(); const externalClose = externalRestores === 1 && !external.host.querySelector("dialog"); external.dispose(); return { results, externalClose };
    });
    expect(result).toEqual({ results: [{ removed: true, submitted: false, changed: false }, { closed: 1, restores: 1, nextOpen: true, focusStable: true }, { removed: true, submitted: true, changed: false }, { closed: 1, restores: 1, nextOpen: true, focusStable: true }], externalClose: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("keeps menu, nested combo options and secondary dialog styles inside the React chrome", async () => {
  const h = await createWorkbenchV3Browser({ entry: sharedEntry });
  try {
    const result = await h.page.evaluate(() => {
      const a = (window as any).shared;
      a.ensureWorkbenchStyle(
        a.parent,
        "doffi-workbench-chrome",
        a.workbenchChromeStyles,
      );
      const menu = a.mount(
        () =>
          a.createElement(
            "div",
            { className: "wb-titlebar" },
            a.createElement(
              "div",
              { className: "wb-qat" },
              a.createElement(a.OfficeMenu, {
                open: true,
                label: "文件",
                items: [{ label: "打开" }],
                onClose() {},
              }),
            ),
          ),
        {},
      );
      const cs = getComputedStyle(
        menu.host.querySelector('[role="menu"] button'),
      );
      const menuStyle = {
        display: cs.display,
        align: cs.justifyContent,
        padding: cs.padding,
        background: cs.backgroundColor,
      };
      menu.dispose();
      const combo = a.mount(a.OfficeComboBox, {
        label: "字体",
        options: ["Arial"],
        commit() {},
      });
      a.flushSync(() => combo.host.querySelector("button").click());
      const option = combo.host.querySelector('[role="option"]'),
        os = getComputedStyle(option),
        optionStyle = { padding: os.padding, minHeight: os.minHeight };
      combo.dispose();
      const dialog = a.mount(a.OfficeDialog, {
        open: true,
        title: "格式",
        onClose() {},
        onSubmit() {},
        extraFooterButtons: [{ label: "格式…", run() {} }],
      });
      const secondary = [
        ...dialog.host.querySelectorAll("button:not(.primary)"),
      ].map((b: any) => {
        const s = getComputedStyle(b);
        return {
          border: s.borderTopWidth,
          color: s.borderTopColor,
          background: s.backgroundColor,
        };
      });
      dialog.dispose();
      const icons = ["document", "workbook", "presentation"].map((kind) => {
        const shell = a.mount(a.OfficeChrome, {
          kind,
          title: "Title",
          tabs: [{ id: "home", label: "开始", render: () => null }],
          hostActions: { onBack() {} },
        });
        const heading = shell.host.querySelector(".wb-title-heading"),
          path = heading.querySelector("svg").getAttribute("data-office-icon"),
          home = !!shell.host.querySelector(
            'button[aria-label="返回首页"] svg',
          );
        shell.dispose();
        return { path, home };
      });
      return { menuStyle, optionStyle, secondary, icons };
    });
    expect(result.menuStyle).toMatchObject({
      display: "flex",
      padding: "5px 14px",
      background: "rgb(255, 255, 255)",
    });
    expect(["flex-start", "flow-start"]).toContain(result.menuStyle.align);
    expect(result.optionStyle).toEqual({
      padding: "3px 12px",
      minHeight: "27px",
    });
    expect(result.secondary).toHaveLength(2);
    expect(
      result.secondary.every(
        (item) =>
          item.border === "1px" &&
          item.background === "rgb(239, 239, 239)",
      ),
    ).toBe(true);
    expect(new Set(result.icons.map((item) => item.path)).size).toBe(3);
    expect(result.icons.every((item) => item.home)).toBe(true);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
});

it("reuses grouped combo catalogs when parent value arrays are recreated", async () => {
  const h = await createWorkbenchV3Browser({ entry: sharedEntry });
  try {
    const result = await h.page.evaluate(() => {
      const a = (window as any).shared;
      let sections = 0;
      const section = () => {
        sections++;
        return "group";
      };
      const combo = a.mount(a.OfficeComboBox, {
        label: "选项",
        options: ["one", "two"],
        themeFonts: [],
        recentFonts: [],
        fonts: [],
        missingFonts: [],
        section,
        commit() {},
      });
      const initial = sections;
      combo.update({
        options: ["one", "two"],
        themeFonts: [],
        recentFonts: [],
        fonts: [],
        missingFonts: [],
      });
      const same = sections;
      combo.update({ options: ["one", "two", "three"] });
      const changed = sections;
      combo.dispose();
      return { initial, same, changed };
    });
    expect(result).toEqual({ initial: 2, same: 2, changed: 5 });
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
});


it("keeps every staged V1 control inert unless its current command is explicitly supported",async()=>{
 const h=await createWorkbenchV3Browser({entry:sharedEntry});
 try{
 const result=await h.page.evaluate(()=>{
 const a=(window as any).shared,called:string[]=[],target={commands:()=>[{id:"sheet-manager",label:"工作表管理",enabled:true}],executeCommand:(id:string)=>{called.push(id);return Promise.resolve();},subscribeCommands:()=>()=>{}};
 let controls=0,groups=0;const missing:string[]=[];
 for(const [kind,tabs]of Object.entries(a.ribbonCatalog))for(const tab of Object.keys(tabs as object)){
 const mounted=a.mount(a.OfficeRibbonCatalog,{kind,tab,target});
 for(const button of mounted.host.querySelectorAll("button")){controls++;if(button.dataset.commandId?.startsWith("deferred:")&&!button.disabled)missing.push(button.ariaLabel);if(button.disabled)button.click();}
 groups+=mounted.host.querySelectorAll(".ribbon-group").length;
 if(kind==="workbook"&&tab==="数据")for(const label of["组合","取消组合"]){const button=mounted.host.querySelector('[aria-label="'+label+'"]');if(!button.disabled)missing.push(label);}
 mounted.dispose();}
 return {controls,groups,missing,called};});
 expect(result.controls).toBeGreaterThan(400);expect(result.groups).toBeGreaterThan(100);expect(result.missing).toEqual([]);expect(result.called).toEqual([]);expect(h.errors).toEqual([]);
 }finally{await h.close();}
});


it("keeps host file-menu controls visible on 390px screens",async()=>{
 const h=await createWorkbenchV3Browser({entry:sharedEntry,viewport:{width:390,height:844}});
 try{const result=await h.page.evaluate(()=>{const a=(window as any).shared,m=a.mount(a.OfficeChrome,{kind:"document",tabs:[],hostActions:{headerExtras:a.createElement("select",{"aria-label":"宿主示例"},a.createElement("option",{value:"one"},"示例一"))}});a.flushSync(()=>m.host.querySelector('[aria-label="文件菜单"]').click());const input=m.host.querySelector('[aria-label="宿主示例"]'),box=input.getBoundingClientRect();const value={width:box.width,height:box.height};m.dispose();return value;});expect(result.width).toBeGreaterThan(0);expect(result.height).toBeGreaterThan(0);expect(h.errors).toEqual([]);}finally{await h.close();}
});

it("Wave 0 routes only selected permitted changes, protects composition and dispatches a single run reversion", async () => {
  const h = await createWorkbenchV3Browser({ entry: sharedEntry });
  try {
    const result = await h.page.evaluate(async () => {
      const a = (window as any).shared, calls: unknown[] = [];
      const collaboration = {
        branches: [{ branchId: "sug:branch", label: "校订", scope: "第 2 节", affectedPages: [7, 8], canReview: true,
          hunks: [{ hunkId: "one", label: "校正数字" }, { hunkId: "two", label: "修改标题", disabledReason: "没有权限" }] }],
        runs: [{ agentRunId: "r", label: "校订", canRevert: true }],
        onReview: async (...args: unknown[]) => { calls.push(args); }, onRevertAgentRun: async (id: string) => { calls.push(id); },
      };
      const m = a.mount(a.OfficeChrome, { kind: "document", tabs: [], hostActions: { collaboration } });
      const click = (node: HTMLButtonElement) => a.flushSync(() => node.click());
      click(m.host.querySelector('[aria-label="协作审阅"]'));
      const pane = m.host.querySelector(".wb-collaboration"), checks = pane.querySelectorAll("input");
      click(checks[0]); const selected = [...checks].map(c => c.checked);
      m.update({ composing: true });
      click(pane.querySelector("button"));
      const blocked = calls.length === 0;
      m.update({ composing: false });
      click(pane.querySelector("button"));
      await new Promise(resolve => setTimeout(resolve, 30));
      click(pane.querySelector("button:last-child:not(fieldset button)"));
      const pages = pane.textContent.includes("影响页 7、8");
      m.dispose();
      return { selected, calls, blocked, pages };
    });
    expect(result).toEqual({ selected: [true, true, false], calls: [["sug:branch", true, ["one"]], "r"], blocked: true, pages: true });
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
