import { wordRowVisibleRect, wordTableRepeatHeader } from "./word-table-layout.js";
import { continuationHeader } from "./repeated-header.js";
import { DocumentError } from "@doffi/core";
import type { RenderLimits } from "./contracts.js";
import {
  isMeasuredViewContent,
  hiddenFromViewSelection,
  markViewNode,
  ownViewAttribute,
  ownViewStyle,
  viewNodeRole,
} from "./view-nodes.js";

export interface PageFlow {
  reset(): void;
  layout(element: HTMLElement, forcePage?: boolean, parity?: number): void;
  readonly count: number;
  readonly blanks: ReadonlySet<number>;
  pageAt(element: HTMLElement): number;
  headerHeight(table: HTMLTableElement): number;
  bottom(index: number): number;
  readonly endColumn?: number;
  project?(): void;
}
export interface PageFlowConstraints {
  firstPageInset?: number;
  minimumStart?: number;
  reserved(index: number): number;
  minimumPage(node: Node): number | undefined;
}
/** Portable single-DOM fragmentation. Empty, owned spacers carry page margins;
 * source paragraphs and cells keep their identity even when a text node splits. */
export function pageFlow(
  document: Document,
  flow: HTMLElement,
  area: number,
  pitch: number,
  limits: Readonly<RenderLimits>,
  pageStride = 1,
  constraints?: PageFlowConstraints,
): PageFlow {
  const view = document.defaultView!,
    range = document.createRange(),
    gaps: HTMLElement[] = [],
    tableEdges: HTMLElement[] = [],
    tableGaps = new Map<HTMLTableElement, { row: HTMLTableRowElement; spanning: boolean }[]>(),
    tableFragmentBreaks = new Map<HTMLTableElement, Set<number>>(),
    alignedCells = new Map<
      HTMLTableCellElement,
      { content: HTMLElement; value: string; priority: string }
    >(),
    blanks = new Set<number>();
  const excluded = (node: Node): boolean => {
    for (let item: Node | null = node; item && item !== flow; item = item.parentNode)
      if (viewNodeRole(item) === "remove" && !isMeasuredViewContent(item)) return true;
    return false;
  };
  const canonicalSpans = new Map<HTMLTableCellElement, number>();
  let last = 0,
    operations = 0,
    trackedNodes: number | undefined,
    cachedFlowTop: number | undefined,
    blocksWithBreaks: WeakSet<Element> | undefined;
  const breakSelector =
    "br[data-word-break=page],br[data-word-break=column],[data-word-drawing],[data-word-note-reference]";
  function hasBreaks(element: Element): boolean {
    if (!blocksWithBreaks) {
      blocksWithBreaks = new WeakSet();
      for (const node of flow.querySelectorAll(breakSelector))
        for (let parent = node.parentElement; parent && parent !== flow; parent = parent.parentElement) {
          if (blocksWithBreaks.has(parent)) break;
          blocksWithBreaks.add(parent);
        }
    }
    return blocksWithBreaks.has(element);
  }
  const bottoms = new Map<number, number>();
  const origin = (): number => cachedFlowTop ??= flow.getBoundingClientRect().top;
  const page = (y: number, top = origin()): number => Math.max(0, Math.floor((y - top + 0.25) / pitch));
  const start = (index: number, top = origin()): number => top + index * pitch;
  const available = (index: number): number =>
    Math.max(Math.min(24, area), area - (constraints?.reserved(index) ?? 0));
  const ensure = (index: number, bottom?: number, top?: number): void => {
    if (bottom !== undefined)
      bottoms.set(index, Math.max(bottoms.get(index) ?? 0, bottom - start(index, top)));
    if (index >= limits.maxPages)
      throw new DocumentError("ResourceLimitExceeded", "Document exceeds the render page budget.");
    last = Math.max(last, index);
    if (++operations > limits.maxNodes + limits.maxPages * 32)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Pagination exceeds the measurement budget.",
      );
  };
  const topPage = (element: HTMLElement): number =>
    page(element === flow ? origin() : element.getBoundingClientRect().top);
  const nextPhysical = (index: number): number => (Math.floor(index / pageStride) + 1) * pageStride;
  function spacer(parent: Node, before: Node | null, target: number, knownTop?: number): HTMLElement {
    const gap = markViewNode(document.createElement("span"));
    gap.className = "sdk-page-gap";
    gap.contentEditable = "false";
    gap.setAttribute("aria-hidden", "true");
    gap.style.cssText =
      "display:block;height:0;margin:0;padding:0;border:0;line-height:0;pointer-events:none;user-select:none";
    if (knownTop !== undefined) gap.style.height = Math.max(0, target - knownTop) + "px";
    parent.insertBefore(gap, before);
    cachedFlowTop = undefined;
    gaps.push(gap);
    if (knownTop === undefined) {
      gap.style.height = Math.max(0, target - gap.getBoundingClientRect().top) + "px";
      cachedFlowTop = undefined;
    }
    return gap;
  }
  function before(element: HTMLElement, targetPage: number, inset = 0, knownTop?: number): void {
    ensure(targetPage);
    // Word suppresses paragraph space-before at a natural page break.
    // Explicit breaks retain it. A zero-margin caller supplies knownTop.
    let suppress = 0;
    if (knownTop === undefined && !inset && element.parentNode === flow &&
        element.matches("p,h1,h2,h3,h4,h5,h6")) {
      const style = view.getComputedStyle(element);
      if (style.breakBefore === "auto") suppress = Math.max(0, parseFloat(style.marginTop) || 0);
    }
    spacer(element.parentNode!, element, start(targetPage) + inset - suppress, knownTop);
  }
  function headerRows(table: HTMLTableElement): HTMLTableRowElement[] {
    const rows = [...table.rows].filter((row) => {
        if (viewNodeRole(row) === "remove") return false;
        const rowStyle = view.getComputedStyle(row);
        return rowStyle.display !== "none" && rowStyle.visibility !== "collapse";
      }),
      result: HTMLTableRowElement[] = [];
    for (const row of rows) {
      if (!wordTableRepeatHeader(row)) break;
      result.push(row);
    }
    return result;
  }
  const measureHeader = (rows: readonly HTMLTableRowElement[]): number =>
    rows.reduce(
      (sum, row) => sum + continuationHeader(row).getBoundingClientRect().height,
      0,
    );
  const headerHeight = (table: HTMLTableElement): number => measureHeader(headerRows(table));
  function rowGap(
    table: HTMLTableElement,
    row: HTMLTableRowElement,
    spanningCells: HTMLTableCellElement[],
    colSpan: number,
    targetPage: number,
    inset: number,
  ): void {
    ensure(targetPage);
    const firstFragmentEnd = row.getBoundingClientRect().top;
    fixCellAlignment(spanningCells, firstFragmentEnd);
    for (const cell of spanningCells)
      if (cell.rowSpan) {
        if (!canonicalSpans.has(cell)) canonicalSpans.set(cell, cell.rowSpan);
        ownViewAttribute(cell, "rowspan");
        cell.rowSpan++;
      }
    const gap = markViewNode(document.createElement("tr"));
    gap.className = "sdk-page-gap";
    gap.setAttribute("aria-hidden", "true");
    gap.contentEditable = "false";
    const cell = document.createElement("td");
    cell.colSpan = colSpan;
    cell.style.cssText = "padding:0;border:0;line-height:0;font-size:0";
    gap.append(cell);
    row.before(gap);
    cachedFlowTop = undefined;
    gaps.push(gap);
    const spanning = spanningCells.length > 0;
    if (!spanning && view.getComputedStyle(table).borderCollapse === "collapse")
      cell.style.borderTop = view.getComputedStyle(table).borderBottom;
    if (!spanning || spanningCells.every((cell) =>
      visualLines(cell).every(({ rect }) => rect.bottom <= firstFragmentEnd + 0.5),
    )) {
      const tableRows = tableGaps.get(table) ?? [];
      tableRows.push({ row: gap, spanning });
      tableGaps.set(table, tableRows);
    }
    const height = Math.max(0, start(targetPage) + inset - gap.getBoundingClientRect().top);
    gap.style.height = height + "px";
    cell.style.height = height + "px";
    cachedFlowTop = undefined;
  }
  function clipTableGaps(): void {
    for (const [table, rows] of tableGaps) {
      const box = table.getBoundingClientRect(),
        parts: string[] = [];
      // Legacy row alignment can paint outside the containing table's grid.
      // Clip only the vertical page gaps, retaining those physical row boxes.
      let left = -1, right = box.width + 1;
      for (const content of table.querySelectorAll<HTMLElement>(".sdk-word-row-exception-content,.sdk-word-continuation-segment")) {
        if (content.closest("table") !== table) continue;
        const rect = content.getBoundingClientRect();
        left = Math.min(left, rect.left - box.left - 1);
        right = Math.max(right, rect.right - box.left + 1);
      }
      // A single table stays in flow. Its spacer rows occupy space but should
      // never extend the table's perimeter or background into that space.
      let top = -1;
      const append = (bottom: number): void => {
        if (bottom > top)
          parts.push(`M ${left} ${top} h ${right - left} v ${bottom - top} h ${left - right} Z`);
      };
      const border = view.getComputedStyle(table).borderBottom;
      for (const { row, spanning } of rows) {
        const gap = row.getBoundingClientRect(),
          closingBorder = (parseFloat(row.cells[0]!.style.borderTopWidth) || 0) / 2;
        append(gap.top - box.top + closingBorder);
        top = gap.bottom - box.top - 0.5;
        if (spanning && parseFloat(border) > 0)
          paintTableEdge("bottom", box, gap.top - parseFloat(border), border);
      }
      append(box.height + 1);
      ownViewStyle(table, "clip-path");
      table.style.clipPath = `path("${parts.join(" ")}")`;
    }
  }
  function markTableBreak(table: HTMLTableElement, next: number): void {
    const breaks = tableFragmentBreaks.get(table) ?? new Set<number>();
    breaks.add(next);
    tableFragmentBreaks.set(table, breaks);
  }
  function finishRow(table: HTMLTableElement, top: number, bottom: number): void {
    const end = page(Math.max(top, bottom - 0.5));
    ensure(end, bottom);
    const first = page(top);
    if (first === end || pitch <= area || table.closest(".sdk-word-floating-table")) return;
    for (let next = first + 1; next <= end; next++) markTableBreak(table, next);
  }
  function paintTableEdge(
    side: "top" | "bottom", rect: DOMRect, y: number, border: string,
  ): void {
    trackedNodes ??= document.getElementsByTagName("*").length;
    if (trackedNodes >= limits.maxNodes)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Table fragment borders exceed the rendering node budget.",
      );
    const bounds = flow.getBoundingClientRect(),
      edge = markViewNode(document.createElement("div"));
    edge.className = "sdk-table-fragment-edge";
    edge.dataset.sdkTableEdge = side;
    edge.setAttribute("aria-hidden", "true");
    edge.contentEditable = "false";
    edge.style.cssText =
      `position:absolute;pointer-events:none;left:${rect.left - bounds.left}px;top:${y - bounds.top}px;width:${rect.width}px;height:0;border-top:${border}`;
    flow.append(edge);
    trackedNodes++;
    tableEdges.push(edge);
  }
  function paintSplitTableEdges(): void {
    for (const [table, breaks] of tableFragmentBreaks) {
      const rect = table.getBoundingClientRect(),
        style = view.getComputedStyle(table),
        topWidth = parseFloat(style.borderTopWidth) || 0,
        bottomWidth = parseFloat(style.borderBottomWidth) || 0,
        repeatedHeader = headerRows(table).length > 0;
      for (const next of breaks) {
        const previous = next - 1;
        // The shared page clip ends at the printable bottom. Draw the stroke
        // inward so its full width survives the clip and print projection.
        if (bottomWidth > 0 && !blanks.has(previous))
          paintTableEdge("bottom", rect, start(previous) + available(previous) - bottomWidth, style.borderBottom);
        if (topWidth > 0 && !repeatedHeader && !blanks.has(next) && rect.bottom > start(next))
          paintTableEdge("top", rect, start(next), style.borderTop);
      }
    }
  }
  interface Line {
    readonly node: Text | HTMLElement;
    readonly rect: DOMRect;
    readonly offset?: number;
    readonly targetPage?: number;
  }
  const scaledPiece = (owner: HTMLElement): HTMLElement | null => {
    const piece = owner.closest<HTMLElement>(".sdk-word-run-width");
    return piece && viewNodeRole(piece) === "unwrap" ? piece : null;
  };
  function resolveLineOffset(node: Text, rectTop: number): number {
    let lo = 0,
      hi = node.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      range.setStart(node, mid);
      range.setEnd(node, Math.min(node.length, mid + 1));
      if (range.getBoundingClientRect().top < rectTop - 0.5) lo = mid + 1;
      else hi = mid;
    }
    if (lo && /[\udc00-\udfff]/.test(node.data[lo] ?? "")) lo--;
    return lo;
  }
  function sameVisualLine(a: DOMRect, b: DOMRect): boolean {
    return Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > Math.min(a.height, b.height) / 2;
  }
  function visualLines(element: HTMLElement, resolveOffsets = false): Line[] {
    const result: Line[] = [],
      walker = document.createTreeWalker(element, 5);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const owner = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement!;
      const scaled = scaledPiece(owner);
      if (scaled && scaled !== node) continue;
      if (
        owner.closest("[data-word-drawing]") &&
        (!owner.hasAttribute("data-word-drawing") || node.nodeType === 3)
      )
        continue;
      if (
        owner.hasAttribute("data-word-drawing") &&
        (() => {
          const css = view.getComputedStyle(
            owner.closest<HTMLElement>("[data-sdk-word-object]") ?? owner,
          );
          return css.position === "absolute" || css.cssFloat !== "none";
        })()
      )
        continue;
      if (excluded(owner) || view.getComputedStyle(owner).visibility === "hidden") continue;
      if (
        node.nodeType !== 3 && !scaled &&
        !owner.matches(
          "img,[data-word-tab],[data-word-drawing],[data-word-note-reference],[data-word-equation]",
        )
      )
        continue;
      range.selectNodeContents(scaled?.firstChild?.firstChild ?? node);
      for (const rect of node.nodeType === 3 || scaled ? range.getClientRects() : owner.getClientRects()) {
        if (!wordRowVisibleRect(owner, rect)) continue;
        if (rect.width < 0.01 || rect.height < 0.1) continue;
        const previous = result.at(-1);
        if (previous && sameVisualLine(previous.rect, rect)) continue;
        result.push({
          node: node as Text | HTMLElement,
          rect,
          ...(resolveOffsets && node.nodeType === 3
            ? { offset: resolveLineOffset(node as Text, rect.top) }
            : {}),
        });
      }
    }
    return result;
  }
  function overflow(
    element: HTMLElement,
    inset: number,
    exactHeight: number,
    fragmentGaps: readonly HTMLElement[],
  ): Line | undefined {
    const fragmentStarts: number[] = [];
    // Word adds multiple spacing *between* lines. The extra leading
    // following the last line of a page need not fit in the body area.
    const multiple = !exactHeight && !element.closest("td,th") &&
      !element.querySelector("img,[data-word-drawing],[data-word-native-object],[data-word-equation]")
        ? Number(element.dataset.sdkWordAutoLineMultiple) : 1;
    // This scan only reads geometry. Page-relative bounds stay fixed until
    // the caller inserts the next fragment spacer.
    let flowTop: number | undefined;
    const blockTop = element.getBoundingClientRect().top;
    if (exactHeight) {
      const css = view.getComputedStyle(element);
      fragmentStarts.push(
        blockTop + parseFloat(css.paddingTop) + parseFloat(css.borderTopWidth),
        ...fragmentGaps.map((gap) => gap.getBoundingClientRect().bottom),
      );
      fragmentStarts.reverse();
    }
    const walker = document.createTreeWalker(element, 5 /* ELEMENT | TEXT */);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const owner = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement!;
      const scaled = scaledPiece(owner);
      if (scaled && scaled !== node) continue;
      if (
        owner.closest("[data-word-drawing]") &&
        (!owner.hasAttribute("data-word-drawing") || node.nodeType === 3)
      )
        continue;
      if (
        owner.hasAttribute("data-word-drawing") &&
        view.getComputedStyle(owner.closest<HTMLElement>("[data-sdk-word-object]") ?? owner)
          .position === "absolute"
      )
        continue;
      if (excluded(owner) || view.getComputedStyle(owner).visibility === "hidden") continue;
      if (node.nodeType === 1) {
        if (owner.matches("br[data-word-break=page],br[data-word-break=column]")) {
          if (owner.style.display === "none") continue;
          return { node: owner, rect: owner.getBoundingClientRect() };
        }
        if (!scaled &&
          !owner.matches(
            "img,[data-word-tab],[data-word-drawing],[data-word-note-reference],[data-word-equation]",
          )
        )
          continue;
      }
      range.selectNodeContents(scaled?.firstChild?.firstChild ?? node);
      const rectangles =
        node.nodeType === 3 || scaled
          ? [...range.getClientRects()]
          : [...(node as Element).getClientRects()].map((rect) => {
              // A floating frame rotates around its centre. Its paint bounds are
              // not a text line above the paragraph: paginate its layout box.
              if (
                !owner.hasAttribute("data-word-drawing") ||
                view.getComputedStyle(owner).cssFloat === "none"
              )
                return rect;
              const width = owner.offsetWidth,
                height = owner.offsetHeight;
              return new DOMRect(
                rect.left + (rect.width - width) / 2,
                rect.top + (rect.height - height) / 2,
                width,
                height,
              );
            });
      for (const rect of rectangles) {
        if (!wordRowVisibleRect(owner, rect)) continue;
        if (rect.height < 0.1 || rect.width < 0.01) continue;
        flowTop ??= origin();
        const middle = rect.top + rect.height / 2,
          fragmentTop = fragmentStarts.find((top) => top <= middle) ?? fragmentStarts.at(-1),
          // For exact spacing, the page needs room for the entire line box.
          // Glyph ink can finish before the bottom of the paragraph strut.
          lineTop = fragmentTop === undefined
            ? rect.top
            : fragmentTop + Math.max(0, Math.floor((middle - fragmentTop) / exactHeight)) * exactHeight,
          current = page(fragmentTop === undefined ? middle : lineTop + exactHeight / 2, flowTop),
          pageStart = start(current, flowTop),
          end = pageStart + available(current),
          minimum = constraints?.minimumPage(node);
        if (minimum !== undefined && current < minimum)
          return { node: node as HTMLElement, rect, targetPage: minimum };
        // Glyph rectangles can extend beyond a line box by sub-pixel rounding.
        const height = exactHeight || Math.max(
          rect.height,
          parseFloat(view.getComputedStyle(owner).lineHeight) || rect.height,
        ),
          lineBottom = fragmentTop === undefined
            ? rect.bottom + Math.max(0, height - rect.height) / 2
            : lineTop + exactHeight;
        const topFits =
          lineTop >= pageStart + inset - 5 ||
          (blockTop >= pageStart + inset - 5 && current === page(blockTop, flowTop));
        if (
          topFits &&
          lineBottom - (multiple > 1 ? height * (1 - 1 / multiple) : 0) <= end + 0.5
        ) {
          ensure(current, lineBottom, flowTop);
          continue;
        }
        if (height > area - inset + 0.5)
          throw new DocumentError(
            "UnsupportedFeature",
            "A line or inline object exceeds the printable page height.",
          );
        if (node.nodeType !== 3) return { node: node as HTMLElement, rect };
        const text = node as Text;
        let lo = 0,
          hi = text.length;
        // Locate the first character on this visual line without measuring every character.
        while (lo < hi) {
          const mid = Math.floor((lo + hi) / 2);
          range.setStart(text, mid);
          range.setEnd(text, Math.min(text.length, mid + 1));
          const box = range.getBoundingClientRect();
          if (box.top < rect.top - 0.5) lo = mid + 1;
          else hi = mid;
        }
        if (lo && /[\udc00-\udfff]/.test(text.data[lo] ?? "")) lo--;
        return { node: text, rect, offset: lo };
      }
    }
    return;
  }
  /** Derived directory rows are already indivisible block boxes. Read all boxes
   * before writing gaps, then advance a page cursor without rescanning text. */
  function directoryLines(element: HTMLElement, inset: number, marginBottom: number): boolean {
    if (element.closest("td,th") || hasBreaks(element)) return false;
    const displays = element.querySelectorAll<HTMLElement>(".sdk-field-display");
    const display = displays.length === 1 ? displays[0] : undefined;
    if (!display?.classList.contains("sdk-field-lines")) return false;
    for (let parent: HTMLElement | null = display; parent; parent = parent.parentElement) {
      const css = view.getComputedStyle(parent);
      if (Number(css.columnCount) > 1 || css.writingMode !== "horizontal-tb") return false;
      if (parent === flow) break;
    }
    const onlyDirectory = (node: Node): boolean => {
      if (node === display || hiddenFromViewSelection(node) || excluded(node)) return true;
      if (node.nodeType === 3) return !node.nodeValue?.trim();
      if (node.nodeType !== 1) return true;
      if ((node as Element).matches("img,br,[data-word-drawing],[data-word-equation]")) return false;
      return [...node.childNodes].every(onlyDirectory);
    };
    if (!onlyDirectory(element)) return false;
    const rows = [...display.children] as HTMLElement[];
    // In the narrow flow each logical page is a column. Even a single
    // trailing TOC row must move as a box before its children are projected.
    if (pageStride === 1 ? rows.length < 4 : !rows[0]?.hasAttribute("data-word-toc-target")) return false;
    if (rows.some(row => !row.classList.contains("sdk-field-line"))) return false;
    const boxes = rows.map(row => row.getBoundingClientRect()), flowTop = origin();
    // Oversize rows and explicit widow/orphan groups use ordinary fragmentation.
    const css = view.getComputedStyle(element);
    if (Number(css.widows) > 2 || Number(css.orphans) > 2 ||
      boxes.some(box => box.height > area - inset || box.height <= 0)) return false;
    let offset = 0, cursor = page(boxes[0]!.top, flowTop);
    for (const [index, row] of rows.entries()) {
      const box = boxes[index]!, top = box.top + offset, bottom = box.bottom + offset;
      if (bottom > start(cursor, flowTop) + available(cursor) + 0.5 ||
        top < start(cursor, flowTop) + inset - 0.5) {
        if (top >= start(cursor, flowTop) + inset - 0.5) cursor++;
        while (box.height > available(cursor) - inset && cursor < limits.maxPages) cursor++;
        ensure(cursor);
        const target = start(cursor, flowTop) + inset;
        spacer(display, row, target, top);
        offset += Math.max(0, target - top);
      }
      ensure(cursor, box.bottom + offset + (index === rows.length - 1 ? marginBottom : 0), flowTop);
    }
    return true;
  }
  function paragraph(
    element: HTMLElement,
    inset: number,
    splitRow = false,
    style = view.getComputedStyle(element),
  ): void {
    const box = element.getBoundingClientRect(),
      current = page(box.top),
      exactHeight =
        style.writingMode === "horizontal-tb" && !element.closest("td,th") &&
        (element.dataset.wordLineRule ?? style.getPropertyValue("--word-line-rule").trim()) === "exact" &&
        !element.querySelector("img,[data-word-drawing],[data-word-native-object],[data-word-equation]")
          ? parseFloat(style.lineHeight) || 0
          : 0,
      marginBottom = Math.max(0, parseFloat(style.marginBottom) || 0);
    if (!splitRow && !exactHeight && directoryLines(element, inset, marginBottom)) return;
    if (
      !splitRow &&
      box.height <= area - inset &&
      box.bottom > start(current) + available(current) + 0.5 &&
      (style.breakInside.startsWith("avoid") || style.pageBreakInside === "avoid" ||
        // A column has no inter-page gap. Mixed-script runs on one line can
        // straddle the boundary with different ink tops. Move the line as a
        // unit before overflow() can insert a gap between its runs.
        (pageStride > 1 && !hasBreaks(element) && visualLines(element).length === 1))
    ) {
      let target = current + 1;
      while (target < limits.maxPages && box.height > available(target) - inset) target++;
      before(element, target, inset, parseFloat(style.marginTop) === 0 ? box.top : undefined);
    }
    const flowTop = origin(),
      pageStart = start(current, flowTop),
      pageEnd = pageStart + available(current),
      approxLineHeight = parseFloat(style.lineHeight) || parseFloat(style.fontSize) * 1.4 || 20,
      fitsSinglePage =
        !exactHeight &&
        box.top >= pageStart + inset - 0.5 &&
        box.bottom + Math.max(4, approxLineHeight * 0.5) <= pageEnd &&
        !hasBreaks(element);
    if (fitsSinglePage) {
      ensure(current, box.bottom + marginBottom, flowTop);
      return;
    }
    const fragmentGaps: HTMLElement[] = [];
    {
      const firstClientRect = (targetNode: Node): DOMRect | undefined => {
        if (targetNode.nodeType === 3) {
          range.selectNodeContents(targetNode);
          return range.getClientRects()[0];
        }
        return (
          (targetNode as HTMLElement).getClientRects()[0] ??
          (targetNode as HTMLElement).getBoundingClientRect()
        );
      };
      const atomicInlineAncestor = (targetNode: Node): HTMLElement | undefined => {
        let outermost: HTMLElement | undefined;
        for (
          let parent = targetNode.parentElement;
          parent && parent !== element;
          parent = parent.parentElement
        ) {
          const parentCss = view.getComputedStyle(parent),
            parentDisplay = parentCss.display;
          if (
            (parentDisplay !== "inline" && parentDisplay !== "contents" &&
              !(parent.classList.contains("sdk-field-display") &&
                parentDisplay === "block" && parentCss.columnCount === "auto")) ||
            parent.matches(
              "[data-word-tab],[data-word-drawing],[data-word-note-reference],[data-word-equation],math,svg,ruby",
            )
          )
            outermost = parent;
        }
        return outermost;
      };
      let prevNode: Node | undefined;
      let prevOffset: number | undefined;
      let prevTop = Number.NaN;
      for (
        let line = overflow(element, inset, exactHeight, fragmentGaps);
        line;
        line = overflow(element, inset, exactHeight, fragmentGaps)
      ) {
      let effectiveTop = line.rect.top;
      if (
        !splitRow &&
        line.targetPage === undefined &&
        !(line.node.nodeType === 1 && (line.node as Element).matches("br[data-word-break]"))
      ) {
        const lines = visualLines(element),
          ordinal = lines.findIndex((item) => sameVisualLine(item.rect, line!.rect));
        if (ordinal >= 0) {
          // Runs on one line can have their midpoints on opposite sides of a
          // column boundary. Use the same representative for both lookups.
          const representative = lines[ordinal]!.rect,
            fragmentPage = page(representative.top + representative.height / 2),
            fragmentStart = lines.findIndex(
              (item) => page(item.rect.top + item.rect.height / 2) === fragmentPage,
            );
          const orphans = Math.max(1, Number(style.orphans) || 2),
            widows = Math.max(1, Number(style.widows) || 2);
          let cut = ordinal;
          if (lines.length - cut < widows) cut = Math.max(fragmentStart, lines.length - widows);
          if (
            cut - fragmentStart < orphans &&
            fragmentStart === 0 &&
            element.getBoundingClientRect().top > start(fragmentPage) + inset + 0.5
          ) {
            before(element, fragmentPage + 1, inset,
              parseFloat(style.marginTop) === 0 ? element.getBoundingClientRect().top : undefined);
            continue;
          }
          if (cut >= fragmentStart && (cut > fragmentStart || lines[cut]!.node !== line.node || (line.offset ?? 0) > 0)) {
            const chosen = lines[cut]!;
            // Preserve the overflowing glyph's ink top at a repeated header.
            effectiveTop = cut === ordinal ? Math.min(line.rect.top, chosen.rect.top) : chosen.rect.top;
            line =
              chosen.node.nodeType === 3 && chosen.offset === undefined
                ? { ...chosen, offset: resolveLineOffset(chosen.node as Text, chosen.rect.top) }
                : chosen;
          }
        }
      }
      if (
        line.node === prevNode &&
        line.offset === prevOffset &&
        Math.abs(line.rect.top - prevTop) < 0.5
      )
        break;
      prevNode = line.node;
      prevOffset = line.offset;
      prevTop = line.rect.top;
      const currentPage = page(line.rect.top + line.rect.height / 2);
      const hard =
        line.node.nodeType === 1 && (line.node as Element).matches("br[data-word-break]");
      const next =
        line.targetPage ??
        (hard && (line.node as HTMLElement).dataset.wordBreak === "page"
          ? nextPhysical(currentPage)
          : effectiveTop < start(currentPage) + inset - 5
            ? currentPage
            : currentPage + 1);
      ensure(next);
      if (hard) {
        const breaker = line.node as HTMLElement;
        // The empty block itself ends the preceding line. The authored br remains
        // in the source index and is restored by SourceProjection on every save.
        ownViewStyle(breaker, "display");
        breaker.style.display = "none";
        cachedFlowTop = undefined;
        fragmentGaps.push(spacer(breaker.parentNode!, breaker, start(next) + inset));
      } else {
        const node = line.node;
        const atomic = atomicInlineAncestor(node);
        const tail =
          !atomic && node.nodeType === 3 && line.offset
            ? (node as Text).splitText(line.offset)
            : (atomic ?? node);
        const target = start(next) + inset,
          gap = spacer(tail.parentNode!, tail, target);
        let gapHeight = parseFloat(gap.style.height);
        const first = firstClientRect(tail);
        if (first && first.top < target - 0.25 && gap.getBoundingClientRect().top >= target - 0.5) {
          gapHeight += target - first.top;
          gap.style.height = gapHeight + "px";
          cachedFlowTop = undefined;
        } else if (inset && first && first.top < target - 0.25) {
          // Negative font leading can lift the first glyph above the block
          // spacer and into the repeated header. Reserve the measured overhang.
          gapHeight += target - first.top;
          gap.style.height = gapHeight + "px";
          cachedFlowTop = undefined;
        }
        const moved = firstClientRect(tail);
        const progressed =
          gapHeight >= 0.1 ||
          (moved !== undefined && moved.top >= target - 0.5 && moved.top > line.rect.top + 0.5);
        if (progressed) {
          fragmentGaps.push(gap);
        } else {
          gap.remove();
          cachedFlowTop = undefined;
          const idx = gaps.lastIndexOf(gap);
          if (idx >= 0) gaps.splice(idx, 1);
          const beforeTop = element.getBoundingClientRect().top;
          if (!splitRow && beforeTop < target - 0.5) {
            before(element, next, inset, parseFloat(style.marginTop) === 0 ? beforeTop : undefined);
            if (element.getBoundingClientRect().top > beforeTop + 0.5) continue;
          }
          break;
        }
      }
      }
    }
    const after = element.getBoundingClientRect();
    ensure(
      page(Math.max(after.top, after.bottom - 0.5)),
      after.bottom + marginBottom,
      flowTop,
    );
  }
  function cellBlocks(cell: HTMLTableCellElement): HTMLElement[] {
    // A floating textbox is a separate story. Its nested paragraphs must
    // neither suppress pagination of the anchor paragraph nor be split as
    // ordinary cell text. Lists still resolve to their innermost blocks.
    const selector = "p,h1,h2,h3,h4,h5,h6,li";
    const inStory = (node: Element): boolean => !!node.closest("[data-word-drawing],.sdk-word-drawing-text");
    const blocks = [...cell.querySelectorAll<HTMLElement>(selector)].filter(node =>
      !inStory(node) && ![...node.querySelectorAll(selector)].some(child => !inStory(child)));

    return blocks.length ? blocks : [cell];
  }
  function canStartRow(blocks: readonly HTMLElement[][], end: number): boolean {
    return blocks.some(([block]) => {
      if (!block) return false;
      const style = view.getComputedStyle(block),
        box = block.getBoundingClientRect();
      if (box.height <= 0.1 || box.top >= end - 0.5) return false;
      if (box.bottom <= end + 0.5) return true;
      const line = visualLines(block)[0];
      if (!line) return false;
      const descent = Math.max(0, (parseFloat(style.lineHeight) || 0) - line.rect.height) / 2;
      return line.rect.bottom + descent <= end + 0.5;
    });
  }
  function fixCellAlignment(cells: HTMLTableCellElement[], fragmentEnd?: number) {
    const aligned = cells
      .filter((cell) => !alignedCells.has(cell))
      .map((cell) => {
        const alignment = view.getComputedStyle(cell).verticalAlign,
          inset = fragmentEnd === undefined || alignment === "top"
            ? 0
            : Math.max(0, cell.getBoundingClientRect().bottom - fragmentEnd) *
              (alignment === "middle" ? 0.5 : 1);
        return { cell, alignment, inset };
      })
      .filter(({ alignment }) => alignment === "middle" || alignment === "bottom")
      .map(({ cell, inset, alignment }) => {
        const content = markViewNode(document.createElement("div"), "unwrap");
        content.style.display = "flow-root";
        content.append(...cell.childNodes);
        cell.append(content);
        alignedCells.set(cell, {
          content,
          value: cell.style.getPropertyValue("vertical-align"),
          priority: cell.style.getPropertyPriority("vertical-align"),
        });
        return { cell, content, inset, alignment };
      });
    // Freeze the alignment on the first fragment before page spacers enlarge the
    // row. Otherwise browsers recenter short cells into the page gutter.
    const tops = aligned.map(({ content }) => content.getBoundingClientRect().top);
    for (const { cell } of aligned) {
      ownViewStyle(cell, "vertical-align");
      cell.style.setProperty("vertical-align", "top", "important");
    }
    const offsets = aligned.map(
      ({ content, inset }, index) => tops[index]! - content.getBoundingClientRect().top - inset,
    );
    aligned.forEach(({ content }, index) => {
      if (offsets[index]! > 0.1) content.style.paddingTop = offsets[index]! + "px";
    });
    if (aligned.length) cachedFlowTop = undefined;
    return aligned;
  }
  function table(element: HTMLTableElement): void {
    const headers = headerRows(element),
      header = new Set(headers),
      height = measureHeader(headers),
      tableStyle = view.getComputedStyle(element),
      collapsedStroke = tableStyle.borderCollapse === "collapse" &&
        (parseFloat(tableStyle.borderBottomWidth) > 0 ||
          parseFloat(tableStyle.getPropertyValue("--word-border-inside-h")) > 0);
    if (height >= area)
      throw new DocumentError(
        "UnsupportedFeature",
        "A repeating table header exceeds the printable page height.",
      );
    const rows = [...element.rows].filter((row) => {
      if (viewNodeRole(row) === "remove") return false;
      const rowStyle = view.getComputedStyle(row);
      return rowStyle.display !== "none" && rowStyle.visibility !== "collapse";
    });
    const colSpan = rows.reduce((maximum, row) =>
      Math.max(maximum, [...row.cells].reduce((sum, cell) => sum + cell.colSpan, 0)), 1);
    const activeSpans = new Set<HTMLTableCellElement>();
    const endingAt = new Map<number, HTMLTableCellElement[]>();
    const flowTop = origin();
    let tableTopPage = page(element.getBoundingClientRect().top, flowTop);
    for (const [ordinal, row] of rows.entries()) {
      for (const cell of endingAt.get(ordinal) ?? []) activeSpans.delete(cell);
      endingAt.delete(ordinal);
      const previous = rows[ordinal - 1];
      for (const cell of previous?.cells ?? []) {
        const span = canonicalSpans.get(cell) ?? cell.rowSpan;
        if (span === 1) continue;
        activeSpans.add(cell);
        if (span) {
          const end = ordinal - 1 + span;
          const queue = endingAt.get(end) ?? [];
          queue.push(cell);
          endingAt.set(end, queue);
        }
      }
      const continuesMerge = activeSpans.size > 0;
      let box = row.getBoundingClientRect(),
        current = page(box.top, flowTop);
      const cells = [...row.cells],
        rowSpan = cells.reduce(
          (span, cell) => Math.max(span, cell.rowSpan || rows.length - ordinal),
          1,
        );
      const repeated = header.has(row),
        inset = current > tableTopPage ? height : 0,
        end = start(current, flowTop) + available(current),
        style = view.getComputedStyle(row),
        canSplit = !repeated && rowSpan === 1 &&
          !style.breakInside.startsWith("avoid") &&
          style.pageBreakInside !== "avoid" &&
          style.getPropertyValue("--word-row-height-rule").trim() !== "exact" &&
          !row.querySelector("table") &&
          !element.closest(".sdk-word-floating-table"),
        pastEdge = box.bottom > end + 0.5,
        // A browser can round a collapsed border outward by up to one CSS
        // pixel. Keep the row only if its contents are inside the page.
        strokeClipped = collapsedStroke && pastEdge && box.bottom <= end + 1.5 &&
            [...row.cells].every((cell) =>
              visualLines(cell).every(({ rect }) => rect.bottom <= end + 0.5),
          ),
        overflows = pastEdge && !strokeClipped;
      const blocks = box.top >= start(current, flowTop) + inset - 0.5 && overflows && canSplit
        ? cells.map(cellBlocks)
        : undefined;
      if (blocks && canStartRow(blocks, end)) {
        const continuing = [...activeSpans];
        // A continuing merge can stay on the preceding fragment while the
        // cells owned by this row split at the available line.
        if (
          continuing.every((cell) =>
            visualLines(cell).every(({ rect }) => rect.bottom <= end + 0.5),
          )
        ) {
          fixCellAlignment(continuing, end);
          const positioned = fixCellAlignment(cells, end), gapStart = gaps.length;
          // The row break rule takes precedence over paragraph keep-lines.
          for (const cell of blocks)
            for (const block of cell) paragraph(block, height, true);
          // A whole line may move to the next page. Center or bottom-align
          // short cells against the last actual split on this fragment.
          if (positioned.length && gaps.length > gapStart) {
            let edge = box.top;
            for (let i = gapStart; i < gaps.length; i++) {
              const y = gaps[i]!.getBoundingClientRect().top;
              if (y <= end + 0.5) edge = Math.max(edge, y);
            }
            if (edge > box.top && edge < end) {
              for (const { content, alignment } of positioned) {
                const offset = parseFloat(content.style.paddingTop);
                if (!offset || content.querySelector(".sdk-page-gap")) continue;
                const shift = (end - edge) * (alignment === "middle" ? 0.5 : 1);
                content.style.paddingTop = Math.max(0, offset - shift) + "px";
              }
            }
          }
          finishRow(element, box.top, row.getBoundingClientRect().bottom);
          continue;
        }
      }
      let rowMutated = false;
      if (
        !repeated &&
        box.height <= available(current) - height &&
        (overflows || box.top < start(current, flowTop) + inset - 0.5)
      ) {
        const next = box.top < start(current, flowTop) + height - 0.5 ? current : current + 1;
        if (ordinal === 0) {
          before(element, next);
          tableTopPage = page(element.getBoundingClientRect().top, flowTop);
        } else rowGap(element, row, [...activeSpans], colSpan, next, height);
        box = row.getBoundingClientRect();
        current = page(box.top, flowTop);
      }
      if (box.height <= area - height && box.height > available(current) - height) {
        let target = current + 1;
        while (target < limits.maxPages && box.height > available(target) - height) target++;
        if (ordinal === 0) {
          before(element, target);
          tableTopPage = page(element.getBoundingClientRect().top, flowTop);
        } else rowGap(element, row, [...activeSpans], colSpan, target, height);
        box = row.getBoundingClientRect();
        current = page(box.top, flowTop);
      }
      if (box.height > available(current) - height) {
        for (const cell of row.cells) {
          if (view.getComputedStyle(cell).verticalAlign !== "top")
            throw new DocumentError(
              "UnsupportedFeature",
              "Splitting a non-top-aligned table cell across pages is not supported.",
            );
          for (const block of cellBlocks(cell))
            paragraph(block, height, canSplit && !continuesMerge);
        }
        rowMutated = true;
      }
      const bottom = rowMutated ? row.getBoundingClientRect().bottom : box.bottom;
      if (strokeClipped && bottom > end + 0.5 && bottom <= end + 1.5)
        markTableBreak(element, current + 1);
      finishRow(element, box.top, bottom);
    }
  }
  function walk(element: HTMLElement, measuredStyle?: CSSStyleDeclaration): void {
    if (viewNodeRole(element) === "remove" && !isMeasuredViewContent(element)) return;
    if (
      element.classList.contains("sdk-word-floating-table") &&
      element.style.position === "absolute"
    )
      return;
    const style = measuredStyle ?? view.getComputedStyle(element),
      rect = element.getBoundingClientRect();
    if (style.display === "none" || style.visibility === "collapse") return;
    const flowTop = origin();
    const force =
      ["page", "always", "left", "right"].includes(style.breakBefore) ||
      style.pageBreakBefore === "always";
    if (force) {
      const rectPage = page(rect.top, flowTop);
      if (
        rect.top > start(rectPage, flowTop) + 0.5 ||
        rectPage % pageStride ||
        (rectPage < pageStride && (constraints?.firstPageInset ?? 0) > 0)
      )
        before(element, nextPhysical(rectPage), 0, parseFloat(style.marginTop) === 0 ? rect.top : undefined);
    }
    if (style.breakAfter.startsWith("avoid") || style.pageBreakAfter === "avoid") {
      const anchor = element.getBoundingClientRect();
      let height = anchor.height,
        next = element.nextElementSibling as HTMLElement | null;
      while (next && viewNodeRole(next) === "remove")
        next = next.nextElementSibling as HTMLElement | null;
      for (let count = 0; next && count < limits.maxNodes; count++) {
        const nextStyle = view.getComputedStyle(next),
          box = next.getBoundingClientRect();
        if (["page", "always"].includes(nextStyle.breakBefore)) break;
        const parsedLineHeight = parseFloat(nextStyle.lineHeight),
          lineHeight = parsedLineHeight || visualLines(next)[0]?.rect.height || box.height;
        const keep =
          nextStyle.breakAfter.startsWith("avoid") || nextStyle.pageBreakAfter === "avoid";
        // Include actual margins and the effective run line box. The
        // inherited paragraph strut can be smaller than a CJK text run.
        const orphanCount = Math.max(1, Number(nextStyle.orphans) || 2);
        const leading = Math.max(0, box.top - anchor.top);
        let minimum = Math.min(box.height, lineHeight * orphanCount);
        if (next.localName === "table") {
          minimum = (next as HTMLTableElement).rows[0]?.getBoundingClientRect().height ?? minimum;
        } else if (!keep && next.dataset.wordLineRule === "auto" &&
                   box.top + box.height > start(page(anchor.top, flowTop), flowTop) + available(page(anchor.top, flowTop))) {
          const lines = visualLines(next);
          if (lines.length) {
            const multiple = Number(next.dataset.sdkWordAutoLineMultiple) || 1;
            const line = box.height / lines.length;
            const required = lines.length < orphanCount + (Number(nextStyle.widows) || 2) ? lines.length : orphanCount;
            minimum = line * required - (multiple > 1 ? line * (1 - 1 / multiple) : 0);
          }
        }
        height = leading + (keep ? box.height : minimum);
        if (!keep) break;
        next = next.nextElementSibling as HTMLElement | null;
        while (next && viewNodeRole(next) === "remove")
          next = next.nextElementSibling as HTMLElement | null;
      }
      const box = element.getBoundingClientRect(),
        current = page(box.top, flowTop);
      if (
        height <= available(current) &&
        box.top > start(current, flowTop) + 0.5 &&
        box.top + height > start(current, flowTop) + available(current) + 0.5
      )
        before(element, current + 1, 0, parseFloat(style.marginTop) === 0 ? box.top : undefined);
    }
    if (element.localName === "table") table(element as HTMLTableElement);
    else if (element.matches("p,h1,h2,h3,h4,h5,h6,li") &&
      element.querySelector(".sdk-field-display.sdk-field-lines"))
      paragraph(element, 0, false, style);
    else if (
      !element.querySelector("p,h1,h2,h3,h4,h5,h6,li,table,div,section") &&
      (element.matches("p,h1,h2,h3,h4,h5,h6,li") ||
        element.textContent?.trim() ||
        element.querySelector("br,img"))
    )
      paragraph(element, 0, false, style);
    else if (element.localName === "img") {
      const box = element.getBoundingClientRect();
      if (box.height > area)
        throw new DocumentError(
          "UnsupportedFeature",
          "An object exceeds the printable page height.",
        );
      if (box.bottom > start(page(box.top)) + area) before(element, page(box.top) + 1);
      const after = element.getBoundingClientRect();
      ensure(page(Math.max(after.top, after.bottom - 0.5)), after.bottom);
    } else {
      let inline: Node[] = [];
      const flush = (): void => {
        if (!inline.length) return;
        if (inline.some((node) => node.nodeType === 1 || node.textContent?.trim())) {
          const wrapper = markViewNode(document.createElement("span"), "unwrap");
          wrapper.className = "sdk-inline-flow";
          wrapper.style.display = "block";
          element.insertBefore(wrapper, inline[0]!);
          wrapper.append(...inline);
          cachedFlowTop = undefined;
          if (hasBreaks(wrapper) || inline.some(node => node.nodeType === 1 &&
            ((node as Element).matches(breakSelector) || hasBreaks(node as Element))))
            blocksWithBreaks!.add(wrapper);
          paragraph(wrapper, 0);
        }
        inline = [];
      };
      for (const child of [...element.childNodes]) {
        if (viewNodeRole(child) === "remove" && !isMeasuredViewContent(child)) continue;
        const node = child.nodeType === 1 ? (child as HTMLElement) : undefined;
        const childStyle = node ? view.getComputedStyle(node) : undefined;
        const display = childStyle?.display ?? "inline";
        if (!node || display === "inline" || display === "inline-block") inline.push(child);
        else {
          flush();
          walk(node, childStyle!);
        }
      }
      flush();
    }
    if (["page", "always"].includes(style.breakAfter) || style.pageBreakAfter === "always") {
      const box = element.getBoundingClientRect(),
        next = nextPhysical(page(box.bottom - 0.5));
      ensure(next);
      spacer(element.parentNode!, element.nextSibling, start(next));
    }
  }
  return {
    reset() {
      for (const gap of gaps.splice(0)) gap.remove();
      for (const edge of tableEdges.splice(0)) edge.remove();
      tableFragmentBreaks.clear();
      for (const [cell, span] of canonicalSpans) cell.rowSpan = span;
      canonicalSpans.clear();
      for (const [cell, { content, value, priority }] of alignedCells) {
        content.replaceWith(...content.childNodes);
        cell.style.setProperty("vertical-align", value, priority);
      }
      alignedCells.clear();
      for (const table of tableGaps.keys()) table.style.removeProperty("clip-path");
      tableGaps.clear();
      for (const breaker of flow.querySelectorAll<HTMLElement>("br[data-word-break]"))
        breaker.style.removeProperty("display");
      flow.style.minHeight = "0";
      last = 0;
      operations = 0;
      trackedNodes = undefined;
      cachedFlowTop = undefined;
      blocksWithBreaks = undefined;
      blanks.clear();
      bottoms.clear();
    },
    layout(element, forcePage = false, parity) {
      cachedFlowTop = undefined;
      blocksWithBreaks = undefined;
      let index = topPage(element);
      if (index < (constraints?.minimumStart ?? 0)) {
        index = constraints!.minimumStart!;
        before(element, index);
      }
      if (
        forcePage &&
        (element.getBoundingClientRect().top > start(index) + 0.5 || index % pageStride)
      ) {
        index = nextPhysical(index);
        before(element, index);
      }
      if (parity !== undefined && Math.floor(index / pageStride) % 2 !== parity) {
        for (let n = Math.floor(index / pageStride) * pageStride; n < nextPhysical(index); n++)
          blanks.add(n);
        index = nextPhysical(index);
        before(element, index);
      }
      if (element === flow) for (const child of [...flow.children]) walk(child as HTMLElement);
      else walk(element);
      flow.style.minHeight = last * pitch + area + "px";
      cachedFlowTop = undefined;
    },
    get count() {
      return last + 1;
    },
    get blanks() {
      return blanks;
    },
    pageAt: topPage,
    headerHeight,
    bottom: (index) => bottoms.get(index) ?? 0,
    project() {
      if (pitch > area) {
        trackedNodes = undefined;
        clipTableGaps();
        paintSplitTableEdges();
      }
    },
  };
}
