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
      hiddenDialog.tab("常规"); const hiddenPanel = hiddenDialog.tab("高级"), required = document.createElement("input"); required.required = true; hiddenPanel.append(required); hiddenDialog.show(); hiddenDialog.footer.querySelector(".primary").click();
      const hiddenInvalidShown = !hiddenPanel.hidden && shadow.activeElement === required; hiddenDialog.dispose();
      let disposedRestore = 0; const doomed = api.createWorkbenchDialog(document, { title: "卸载", container: scope, restoreFocus() { disposedRestore++; } }); doomed.show(); doomed.dispose(); await new Promise(yes => setTimeout(yes, 30));
      trigger.focus(); const implicit = api.createWorkbenchDialog(document, { title: "影子焦点", container: scope }); implicit.show(); implicit.close(); await new Promise(yes => setTimeout(yes, 30)); const shadowTriggerRestored = shadow.activeElement === trigger;
      let contextual = false;
      const registry = api.createWorkbenchCommandRegistry([], () => ({ mode: "edit", composing: false, selection: true }));
      const shell = api.createRibbonShell(scope, { kind: "document", target: registry, mode: "edit", onModeChange() {}, tabs: [{ id: "home", label: "开始", render() {} }, { id: "custom", label: "扩展工具", contextual: true, isVisible: () => contextual, render(panel: HTMLElement) { panel.textContent = "Host extension"; } }] });
      const canvasControl = document.createElement("button"), menuControl = document.createElement("button"), unmanagedMenu = document.createElement("div"); canvasControl.dataset.commandId = menuControl.dataset.commandId = "native"; unmanagedMenu.className = "doffi-wb-menu"; unmanagedMenu.append(menuControl); shell.content.append(canvasControl); shell.element.append(unmanagedMenu); shell.refresh(); const unmanagedUnchanged = !canvasControl.disabled && !menuControl.disabled;
      const fileButton = shell.header.querySelector("button")!; shell.update({ busy: true }); const busyFileDisabled = fileButton.disabled; shell.update({ busy: false }); const idleFileEnabled = !fileButton.disabled;
      contextual = true; shell.refresh(); shell.setTab("custom"); const contextualShown = shell.activeTab === "custom"; contextual = false; shell.refresh(); const contextualFallback = shell.activeTab === "home"; shell.dispose(); registry.dispose();
      return { hiddenInvalidShown, disposedRestore, shadowTriggerRestored, unmanagedUnchanged, busyFileDisabled, idleFileEnabled, contextualShown, contextualFallback, secure: window.isSecureContext, styles: shadow.querySelectorAll('style[data-doffi-style="test"]').length, invalid, nestedEsc, shadowScrollClosed, fits: rect.left >= 8 && rect.right <= 382 && rect.top >= 8 && rect.bottom <= 836, separators, revision, restored, removed: !dialog.dialog.isConnected };
    });
    expect(result).toMatchObject({ hiddenInvalidShown: true, disposedRestore: 0, shadowTriggerRestored: true, unmanagedUnchanged: true, busyFileDisabled: true, idleFileEnabled: true, contextualShown: true, contextualFallback: true, secure: false, styles: 1, invalid: true, nestedEsc: true, shadowScrollClosed: true, fits: true, separators: 1, revision: 1, restored: { submitted: true, userChanged: true }, removed: true }); expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("serializes tasks enqueued synchronously by state observers and settles the entire chain", async () => {
  const order: string[] = []; let nested: Promise<void> | undefined, entered = false;
  const queue = createWorkbenchCommandQueue(() => { if (queue.pending && !entered) { entered = true; nested = queue.run(async () => { order.push("nested"); }); } });
  const first = queue.run(async () => { order.push("first-start"); await new Promise<void>(yes => setTimeout(yes, 0)); order.push("first-end"); });
  await queue.settled(); await first; await nested; expect(order).toEqual(["first-start", "first-end", "nested"]); expect(queue.pending).toBe(0); queue.dispose();
});
