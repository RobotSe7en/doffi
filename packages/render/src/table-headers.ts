import { wordTableRepeatHeader } from "./word-table-layout.js";
import { continuationHeader } from "./repeated-header.js";
import { cloneViewTree } from "./view-clone.js";
import { DocumentError } from "@doffi/core";
import type { RenderedPage, RenderLimits } from "./contracts.js";
import { markViewNode, ownedViewStyle, viewNodeRole } from "./view-nodes.js";
import type { PreviewSource } from "./source-index.js";

export interface RepeatedHeaders {
  clear(): void;
  project(pages: readonly RenderedPage[]): void;
  dispose(): void;
}
/** Source headers remain editable once; owned copies occupy the space reserved
 * by the measured table flow on subsequent pages. */
export function repeatTableHeaders(
  document: Document,
  root: HTMLElement,
  source: PreviewSource,
  limits: Readonly<RenderLimits>,
): RepeatedHeaders {
  const tables = [...root.querySelectorAll<HTMLTableElement>("table")],
    clones: HTMLElement[] = [];
  const clear = (): void => {
    for (const clone of clones.splice(0)) clone.remove();
  };
  return {
    clear,
    project(pages) {
      clear();
      let nodes = root.querySelectorAll("*").length;
      const surface = root.getBoundingClientRect(),
        px = (value: number): number => (value * 96) / 72;
      // Phase 1: read table bounds and header cell widths before appending any header clones.
      const plans: {
        readonly table: HTMLTableElement;
        readonly rows: readonly HTMLTableRowElement[];
        readonly cellWidths: readonly (readonly string[])[];
        readonly bounds: DOMRect;
        readonly containing: readonly RenderedPage[];
      }[] = [];
      for (const table of tables) {
        if (table.closest<HTMLElement>(".sdk-page-flow")?.hasAttribute("data-sdk-column-count"))
          continue;
        const rows: HTMLTableRowElement[] = [];
        for (const row of table.rows) {
          if (viewNodeRole(row) === "remove") continue;
          if (!wordTableRepeatHeader(row)) break;
          rows.push(row);
        }
        if (!rows.length) continue;
        const bounds = table.getBoundingClientRect();
        const containing = pages.filter(
          (page) =>
            bounds.bottom > surface.top + px(page.rect.y + page.setup.margins.top) + 0.5 &&
            bounds.top <
              surface.top + px(page.rect.y + page.rect.height - page.setup.margins.bottom) - 0.5,
        );
        if (containing.length <= 1) continue;
        const cellWidths = rows.map((row) =>
          [...row.cells].map((cell) => cell.getBoundingClientRect().width + "px"),
        );
        plans.push({ table, rows, cellWidths, bounds, containing });
      }
      // Phase 2: clone and append repeated headers with zero interleaved reflows.
      for (const { table, rows, cellWidths, bounds, containing } of plans) {
        const columns = table.querySelector(":scope > colgroup");
        const removeClipPath = ownedViewStyle(table, "clip-path");
        for (const page of containing.slice(1)) {
          const header = markViewNode(table.cloneNode(false) as HTMLTableElement);
          if (removeClipPath) header.style.removeProperty("clip-path");
          header.classList.add("sdk-repeat-header");
          header.contentEditable = "false";
          header.setAttribute("aria-hidden", "true");
          header.dataset.sdkRepeatPageId = page.pageId;
          header.style.cssText += `;position:absolute;left:${bounds.left - surface.left}px;top:${px(page.rect.y + page.setup.margins.top)}px;width:${bounds.width}px;margin:0;pointer-events:none;user-select:none;z-index:2`;
          if (columns) header.append(columns.cloneNode(true));
          const body = document.createElement("tbody");
          for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
            const row = rows[rowIndex]!,
              widths = cellWidths[rowIndex]!;
            const clone = cloneViewTree(continuationHeader(row), limits.maxNodes);
            for (const [index, cell] of [...clone.cells].entries())
              cell.style.width = widths[index]!;
            body.append(clone);
          }
          header.append(body);
          nodes += header.querySelectorAll("*").length + 1;
          if (nodes > limits.maxNodes)
            throw new DocumentError(
              "ResourceLimitExceeded",
              "Repeated table headers exceed the render node budget.",
            );
          root.append(header);
          clones.push(header);
          source.registerInstances(header);
        }
      }
    },
    dispose: clear,
  };
}
