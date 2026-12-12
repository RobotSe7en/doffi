import { DocumentError } from "@doffi/core";
import type { WordKernelSession } from "@doffi/core";
import { renderLimits, renderWordV3Print } from "@doffi/render";
import type { WordV3PrintDocument, WordV3PrintOptions } from "@doffi/render";
export interface WordV3SessionPrintOptions extends Omit<
  WordV3PrintOptions,
  "container"
> {
  readonly mode?: "system" | "preview";
  readonly title?: string;
  readonly prepare?: () => Promise<void>;
}
/** Print into the destination document so its live shadow trees reach print. */
export async function printWordV3Session(
  session: WordKernelSession,
  options: WordV3SessionPrintOptions = {},
): Promise<void> {
  const explicitBudgets: {
    maxPages?: number;
    maxPrintNodes?: number;
    maxNodes?: number;
    maxLayoutPasses?: number;
  } = {};
  for (const key of [
    "maxPages",
    "maxPrintNodes",
    "maxNodes",
    "maxLayoutPasses",
  ] as const)
    if (options[key] !== undefined) explicitBudgets[key] = options[key];
  renderLimits(explicitBudgets);
  const document = options.document ?? globalThis.document,
    view = document?.defaultView;
  if (!view)
    throw new DocumentError("InvalidOperation", "Word 打印需要浏览器文档。");
  let iframe: HTMLIFrameElement | undefined,
    popup: Window | null = null,
    printed: WordV3PrintDocument | undefined,
    timer: number | undefined,
    destination: Document,
    target: Window,
    cleaned = false;
  const cleanup = (): void => {
    if (cleaned) return;
    cleaned = true;
    if (timer !== undefined) view.clearTimeout(timer);
    printed?.dispose();
    iframe?.remove();
    target?.removeEventListener("afterprint", cleanup);
    target?.removeEventListener("beforeunload", cleanup);
  };
  const preview = options.mode === "preview";
  if (preview) {
    popup = view.open("", "_blank");
    if (!popup)
      throw new DocumentError(
        "InvalidOperation",
        "浏览器阻止了打印预览弹窗，请允许弹窗后重试。",
      );
    target = popup;
    destination = popup.document;
  } else {
    iframe = document.createElement("iframe");
    iframe.setAttribute("aria-hidden", "true");
    iframe.dataset.doffiPrintFrame = "";
    iframe.style.cssText =
      "position:fixed;left:-100000px;top:0;width:1000px;height:800px;border:0";
    document.body.append(iframe);
    target = iframe.contentWindow!;
    destination = iframe.contentDocument!;
  }
  try {
    destination.title = options.title ?? "打印预览";
    destination.body.style.margin = "0";
    target.addEventListener(preview ? "beforeunload" : "afterprint", cleanup);
    if (!preview) timer = view.setTimeout(cleanup, 60000);
    const { mode: _mode, title: _title, prepare, ...budgets } = options;
    await (prepare ? prepare() : session.idle());
    if (cleaned || popup?.closed) {
      cleanup();
      return;
    }
    printed = await renderWordV3Print(session, {
      ...budgets,
      document: destination,
      container: destination.body,
    });
    if (cleaned || popup?.closed) {
      printed.dispose();
      cleanup();
      return;
    }
    const pageStyle = destination.createElement("style"),
      rules: string[] = [];
    printed.pages.forEach((page, index) => {
      const name = "doffi_print_" + index,
        { width, height } = printed!.layout.page(index).setup;
      page.style.page = name;
      rules.push(`@page ${name}{size:${width}pt ${height}pt;margin:0}`);
    });
    pageStyle.textContent =
      rules.join("\n") +
      "@media print{[data-print-controls]{display:none!important}body{margin:0}}";
    destination.head.append(pageStyle);
    if (preview) {
      const marker = destination.createElement("div");
      marker.dataset.printPages = String(printed.pages.length);
      marker.dataset.printControls = "";
      const button = destination.createElement("button");
      button.type = "button";
      button.textContent = "打印";
      button.addEventListener("click", () => target.print());
      marker.append(
        button,
        destination.createTextNode(` 共 ${printed.pages.length} 页`),
      );
      destination.body.prepend(marker);
    } else {
      target.focus();
      target.print();
    }
  } catch (error) {
    cleanup();
    if (preview) popup?.close();
    throw error;
  }
}
