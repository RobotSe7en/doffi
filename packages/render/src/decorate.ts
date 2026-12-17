import type { DeepReadonly, WordMetadata } from "@doffi/core";
import { composeWordAutoLineSpacing } from "./word-line-spacing.js";
import { markViewNode, ownViewStyle } from "./view-nodes.js";

export function decorate(
  document: Document,
  word: DeepReadonly<WordMetadata> | undefined,
  scope: ParentNode = document,
): void {
  if (!word) return;
  for (const object of scope.querySelectorAll<HTMLElement>("[data-word-native-object]")) {
    object.contentEditable = "false";
    object.setAttribute("aria-label", object.title || "保留的原生内容");
  }
  const byId = new Map(
    [...scope.querySelectorAll<HTMLElement>("[data-node-id]")].map((node) => [
      node.dataset.nodeId!,
      node,
    ]),
  );
  if ((scope as Node).nodeType === 1) {
    const root = scope as HTMLElement;
    if (root.dataset.nodeId) byId.set(root.dataset.nodeId, root);
  }
  const view = document.defaultView!;
  // Phase 1: read computed styles across cells, runs, and paragraphs before writing styles.
  const cellDirections: { cell: HTMLElement; direction: string }[] = [];
  for (const cell of scope.querySelectorAll<HTMLElement>("td,th")) {
    const direction =
      cell.dataset.wordTextDirection ||
      view.getComputedStyle(cell).getPropertyValue("--word-cell-text-direction").trim();
    if (direction && direction !== "lrTb") cellDirections.push({ cell, direction });
  }
  const kerningWrites: { run: HTMLElement; kerning: "normal" | "none" }[] = [];
  const emboldened: { node: HTMLElement; spacing?: string }[] = [];
  for (const run of scope.querySelectorAll<HTMLElement>("[data-word-run]")) {
    const computed = view.getComputedStyle(run);
    if (Number(computed.fontWeight) >= 600) {
      // Word outlines SimSun's single regular face when bold is requested.
      // Resolve each script separately so a Latin face with its own bold
      // glyphs in the same source run keeps its authored appearance.
      const spans = run.querySelectorAll<HTMLElement>("[data-sdk-word-script-view]");
      for (const node of spans.length ? spans : [run]) {
        const css = node === run ? computed : view.getComputedStyle(node);
        if (!/^"?(?:SimSun|宋体)"?(?:,|$)/i.test(css.fontFamily) ||
            Number(css.fontWeight) < 600 || parseFloat(css.webkitTextStrokeWidth) > 0) continue;
        const tracked = node.closest('[data-sdk-word-exact-line],[data-office-story="textBox"]');
        if (!tracked) {
          emboldened.push({ node });
          continue;
        }
        // Mac Word measures bold Song at 261/256 em. Width is truncated
        // to 1/128 before rounding the advance to a design unit. Tracking
        // stays in points, outside the width transform applied by the view.
        const width = Number(css.getPropertyValue("--word-run-native-w")) / 100;
        const scale = width >= 0.01 && width <= 6 ? width : 1;
        const advance = Math.round(Math.floor(scale * 128) * 261 / 128) / 256;
        const tracking = (parseFloat(css.letterSpacing) || 0) * 2 / scale;
        emboldened.push({ node, spacing: `calc(${advance / scale - 1}em + ${tracking}px)` });
      }
    }
    const threshold = parseFloat(computed.getPropertyValue("--word-kerning-threshold"));
    if (Number.isFinite(threshold))
      kerningWrites.push({
        run,
        kerning: (parseFloat(computed.fontSize) * 72) / 96 >= threshold ? "normal" : "none",
      });
  }
  const lineHeightWrites: { node: HTMLElement; lineHeight: string }[] = [];
  const paragraphWrites: {
    paragraph: HTMLElement;
    distributed: boolean;
    hyphens: "auto" | "manual";
  }[] = [];
  for (const paragraph of scope.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")) {
    const computed = view.getComputedStyle(paragraph);
    if (computed.getPropertyValue("--word-line-rule").trim() === "atLeast") {
      const minimum = parseFloat(computed.lineHeight) || 0;
      const paraSize = parseFloat(computed.fontSize) * 1.2;
      if (paraSize > minimum) lineHeightWrites.push({ node: paragraph, lineHeight: paraSize + "px" });
      for (const run of paragraph.querySelectorAll<HTMLElement>("span,strong,em")) {
        const size = parseFloat(view.getComputedStyle(run).fontSize) * 1.2;
        if (size > minimum) lineHeightWrites.push({ node: run, lineHeight: size + "px" });
      }
    }
    paragraphWrites.push({
      paragraph,
      distributed: computed.getPropertyValue("--word-distributed").trim() === "1",
      hyphens:
        computed.getPropertyValue("--word-suppress-auto-hyphens").trim() === "1"
          ? "manual"
          : word.automaticHyphenation
            ? "auto"
            : "manual",
    });
  }
  // Phase 2: apply batched style mutations.
  for (const { cell, direction } of cellDirections) {
    cell.style.writingMode = "vertical-rl";
    if (direction === "btLr") cell.style.transform = "rotate(180deg)";
  }
  for (const { run, kerning } of kerningWrites) run.style.fontKerning = kerning;
  for (const { node, spacing } of emboldened) {
    // Use currentColor for fill and stroke. A fractional device-independent
    // correction keeps small text legible without doubling large strokes.
    ownViewStyle(node, "font-synthesis-weight", "-webkit-text-stroke-width");
    node.style.setProperty("font-synthesis-weight", "none");
    node.style.webkitTextStrokeWidth = "max(0.0234em, calc(0.017em + 0.32px))";
    if (spacing !== undefined) {
      ownViewStyle(node, "letter-spacing");
      node.style.letterSpacing = spacing;
    }
  }
  for (const { node, lineHeight } of lineHeightWrites) node.style.lineHeight = lineHeight;
  for (const { paragraph, distributed, hyphens } of paragraphWrites) {
    if (distributed) {
      paragraph.style.textAlignLast = "justify";
      paragraph.style.textJustify = "inter-character";
    }
    paragraph.style.hyphens = hyphens;
  }
  composeWordAutoLineSpacing(document, scope);
  for (const table of word.tables) {
    const element = byId.get(table.nodeId);
    if (!element) continue;
    const columns = markViewNode(document.createElement("colgroup"));
    for (const width of table.grid) {
      const column = document.createElement("col");
      column.style.width = width + "pt";
      columns.append(column);
    }
    element.prepend(columns);
  }
  for (const section of scope.querySelectorAll<HTMLElement>('[data-office-story="main"] > section'))
    section.classList.add("sdk-section");
  for (const story of word.stories) {
    const root = byId.get(story.rootNodeId);
    if (!root) continue;
    if (story.kind !== "main") {
      const heading = markViewNode(document.createElement("h2"));
      heading.className = "sdk-story-label";
      heading.textContent =
        story.kind === "header"
          ? "页眉"
          : story.kind === "footer"
            ? "页脚"
            : story.kind === "footnote"
              ? "脚注"
              : story.kind === "endnote"
                ? "尾注"
                : story.kind === "textBox"
                  ? "对象文字"
                  : "批注";
      root.before(heading);
      root.classList.add("sdk-auxiliary");
    }
  }
  const fieldsByNodeId = new Map(word.fields.map((item) => [item.nodeId, item]));
  for (const field of word.fields) {
    for (const nested of field.instructionFields ?? []) {
      const definition = fieldsByNodeId.get(nested.fieldNodeId);
      for (const id of definition?.resultNodeIds ?? []) {
        const node = byId.get(id);
        if (node) {
          node.hidden = true;
          node.style.display = "none";
        }
      }
    }
  }
}
