import { floatingStory } from "./word-floating-placement.js";
import type { WordFloatingPlacement } from "./word-floating-placement.js";
import { wordDrawingCollisionBounds } from "./word-wrap-geometry.js";
import { wordFloatingLayer } from "./word-floating-layer.js";
import { wordDrawingPosition, wordDrawingLayoutInCell } from "./word-drawing-position.js";
import { wordDrawingDimensions as wordDrawingSize } from "@doffi/core";
import { createWordDrawingResize } from "./word-drawing-resize.js";
import type { PreviewSource } from "./source-index.js";
import { renderWordChart } from "./word-chart.js";
import { DocumentError, evaluatePresentationPreset } from "@doffi/core";
import type { DeepReadonly, WordDrawing } from "@doffi/core";
import type { LayoutSource } from "./layout-source.js";
import type { RenderLimits, RenderedPage, LayoutDiagnostic } from "./contracts.js";
import { createDrawingGeometryView } from "./drawing-geometry.js";
import { cloneViewTree } from "./view-clone.js";
import { markViewNode, ownViewAttribute, ownViewStyle } from "./view-nodes.js";
import { numeric, property, resolvedColor } from "./drawing/appearance.js";

const style = (node: HTMLElement, values: Readonly<Record<string, string>>): void => {
  ownViewStyle(node, ...Object.keys(values));
  for (const [key, value] of Object.entries(values)) node.style.setProperty(key, value);
};
/** Shared Word composition for preview and managed PDF/PNG. Source object
 * characters and text stories stay intact; paint and instances are derived. */
export function composeWordDrawings(
  document: Document,
  model: LayoutSource,
  limits: Readonly<RenderLimits>,
  source: PreviewSource,
): {
  readonly diagnostics: readonly LayoutDiagnostic[];
  readonly active: boolean;
  readonly changed: boolean;
  reset(): void;
  measure(
    pages: readonly RenderedPage[],
    root: HTMLElement,
    placement: WordFloatingPlacement,
    storiesOnly?: boolean,
  ): (() => void) | undefined;
} {
  const metadata = model.snapshot().metadata,
    word = metadata.word;
  if (!word?.drawings?.length) {
    return {
      diagnostics: Object.freeze([]),
      active: false,
      changed: false,
      reset() {},
      measure() {
        return undefined;
      },
    };
  }
  const sections = new Map(metadata.sections?.map((section) => [section.sectionId, section])),
    view = document.defaultView!,
    definitions = new Map(word.drawings.map((item) => [item.nodeId, item])),
    storyById = new Map(word.stories.map((story) => [story.storyId, story])),
    storyByRootId = new Map(word.stories.map((story) => [story.rootNodeId, story])),
    byId = new Map(
      [...document.querySelectorAll<HTMLElement>("[data-node-id]")].map((node) => [
        node.dataset.nodeId!,
        node,
      ]),
    ),
    floating: {
      definition: DeepReadonly<WordDrawing>;
      frame: HTMLElement;
      paragraph: HTMLElement;
      anchor: HTMLElement;
    }[] = [],
    auxiliaryFloats: { definition: DeepReadonly<WordDrawing>; frame: HTMLElement }[] = [],
    resize = createWordDrawingResize(document, limits, metadata.locale),
    layer = wordFloatingLayer(document, model, source, limits, resize);
  let serial = 0,
    count = document.querySelectorAll("*").length;
  let auxiliaryChanged = false,
    storyDiagnostics: LayoutDiagnostic[] = [];
  const composed = new Set<string>();
  const account = (node: Element): void => {
    count += 1 + node.querySelectorAll("*").length;
    if (count > limits.maxNodes)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Word drawings exceed the render node budget.",
      );
  };
  const compose = (item: DeepReadonly<WordDrawing>, group = false): void => {
    const node = byId.get(item.nodeId)!;
    if (!node) return;
    const g = item.geometry,
      computed = view.getComputedStyle(node),
      originalColor = computed.color,
      originalFont = computed.fontSize;
    if (composed.has(item.nodeId)) return;
    composed.add(item.nodeId);
    if ("textStoryId" in item && item.textStoryId) {
      const story = storyById.get(item.textStoryId)!,
        root = byId.get(story.rootNodeId)!;
      for (const child of definitions.values())
        if (root.contains(byId.get(child.nodeId) ?? null)) compose(child);
    }
    let frame = node;
    if (item.kind === "image") {
      frame = markViewNode(document.createElement("span"), "unwrap");
      node.before(frame);
      frame.append(node);
    }
    ownViewAttribute(node, "contenteditable");
    node.contentEditable = "false";
    ownViewAttribute(frame, "data-sdk-word-object");
    frame.dataset.sdkWordObject = item.nodeId;
    style(frame, {
      display: "inline-block",
      position: group ? "absolute" : "relative",
      width: g.width + "pt",
      height: g.height + "pt",
      "box-sizing": "border-box",
      padding: "0",
      border: "0",
      margin: "0",
      "vertical-align": "middle",
      "text-indent": "0",
      "transform-origin": "50% 50%",
      transform: `rotate(${g.rotation}deg) scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1})`,
      "font-size": "0",
      "line-height": "0",
      color: "transparent",
      "background-color": "transparent",
      ...(group ? { left: g.x + "pt", top: g.y + "pt" } : {}),
    });
    if (item.layout.hidden) {
      style(frame, { display: "none" });
      return;
    }
    if (item.layout.mode === "inline" && item.layout.effectExtent)
      for (const side of ["left", "right", "top", "bottom"] as const)
        style(frame, { ["margin-" + side]: item.layout.effectExtent[side] + "pt" });
    if (property(computed, "--office-shadow-kind") === "outer") {
      const angle = (numeric(computed, "--office-shadow-direction", 0) * Math.PI) / 180,
        distance = numeric(computed, "--office-shadow-distance", 0);
      style(frame, {
        filter: `drop-shadow(${distance * Math.cos(angle)}pt ${distance * Math.sin(angle)}pt ${numeric(computed, "--office-shadow-blur", 0) / 2}pt ${resolvedColor(document, computed, "--office-shadow")})`,
      });
    }
    if (item.kind === "group") {
      const wrapper = markViewNode(document.createElement("span"), "unwrap"),
        c = item.coordinateSpace;
      wrapper.style.cssText = `position:absolute;left:0;top:0;width:${c.width}pt;height:${c.height}pt;transform-origin:0 0;transform:scale(${g.width / c.width},${g.height / c.height}) translate(${-c.x}pt,${-c.y}pt)`;
      wrapper.append(...node.childNodes);
      node.append(wrapper);
      for (const child of [...wrapper.children] as HTMLElement[]) {
        const definition = definitions.get(child.dataset.nodeId!);
        if (definition) compose(definition, true);
      }
    } else if (item.kind === "chart") {
      const background = createDrawingGeometryView(document, computed, {
        preset: "rect",
        geometry: evaluatePresentationPreset("rect", g.width, g.height),
        widthPt: g.width,
        heightPt: g.height,
        id: "word-chart-frame-" + ++serial,
        fillFallback: "#ffffff",
        strokeFallback: "none",
        maxNodes: limits.maxNodes - count,
      });
      node.append(background);
      account(background);
      const svg = renderWordChart(
        node,
        item.chart,
        g.width,
        g.height,
        "word-chart-" + ++serial,
        (amount) => {
          count += amount;
          if (count > limits.maxNodes)
            throw new DocumentError(
              "ResourceLimitExceeded",
              "Word charts exceed the render node budget.",
            );
        },
        model.snapshot().metadata.locale,
      );
      node.append(svg);
    } else if (item.kind === "image") {
      const c = item.crop ?? { top: 0, right: 0, bottom: 0, left: 0 };
      frame.style.overflow = "hidden";
      style(node, {
        display: "block",
        position: "absolute",
        left: (-c.left / (1 - c.left - c.right)) * 100 + "%",
        top: (-c.top / (1 - c.top - c.bottom)) * 100 + "%",
        width: 100 / (1 - c.left - c.right) + "%",
        height: 100 / (1 - c.top - c.bottom) + "%",
        "max-width": "none",
        margin: "0",
        padding: "0",
        border: "0",
        transform: "none",
      });
      const border = createDrawingGeometryView(document, computed, {
        preset: "rect",
        geometry: evaluatePresentationPreset("rect", g.width, g.height),
        widthPt: g.width,
        heightPt: g.height,
        id: "word-drawing-" + ++serial,
        paint: "stroke",
        maxNodes: limits.maxNodes - count,
      });
      frame.append(border);
      account(border);
    } else {
      const preset =
          item.kind === "connector"
            ? item.connector.routing === "elbow"
              ? "bentConnector3"
              : "straightConnector1"
            : item.kind === "shape"
              ? item.preset
              : "rect",
        geometry = evaluatePresentationPreset(
          preset,
          g.width,
          g.height,
          item.kind === "shape" ? item.adjustments : {},
        );
      const svg = createDrawingGeometryView(document, computed, {
        preset,
        geometry,
        widthPt: g.width,
        heightPt: g.height,
        id: "word-drawing-" + ++serial,
        fillFallback: item.kind === "shape" && preset !== "line" ? "#4472c4" : "none",
        strokeFallback: item.kind === "connector" || preset === "line" ? "#224466" : "none",
        orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV },
        maxNodes: limits.maxNodes - count,
      });
      node.append(svg);
      account(svg);
      if ("textStoryId" in item && item.textStoryId) {
        const story = storyById.get(item.textStoryId)!,
          original = byId.get(story.rootNodeId)!;
        const text = markViewNode(document.createElement("span")),
          body = item.text ?? {},
          insets = body.insets ?? { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 },
          rect = geometry.textRect ?? { x: 0, y: 0, width: g.width, height: g.height };
        text.className = "sdk-word-drawing-text";
        text.style.cssText = `position:absolute;box-sizing:border-box;display:flex;flex-direction:column;left:${rect.x}pt;top:${rect.y}pt;width:${rect.width}pt;height:${rect.height}pt;padding:${insets.top}pt ${insets.right}pt ${insets.bottom}pt ${insets.left}pt;overflow:hidden;white-space:${body.wrap === false ? "pre" : "pre-wrap"};overflow-wrap:anywhere;color:${originalColor};font-size:${originalFont};line-height:normal;justify-content:${body.vertical === "middle" ? "center" : body.vertical === "bottom" ? "flex-end" : "flex-start"};writing-mode:${body.direction && body.direction !== "horizontal" ? "vertical-rl" : "horizontal-tb"};transform:rotate(${(body.rotation ?? 0) + (body.direction === "vertical270" ? 180 : 0)}deg)`;
        if (body.upright) text.style.transform = `scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1}) rotate(${-g.rotation}deg) ${text.style.transform}`;
        const sourceStyle = view.getComputedStyle(original);
        text.style.fontSize = sourceStyle.fontSize;
        text.dataset.sdkWordBaseFont = originalFont;
        text.style.color = sourceStyle.color;
        const clone = cloneViewTree(original, limits.maxNodes);
        clone.dataset.sdkWordTextStory = item.textStoryId;
        clone.classList.remove("sdk-auxiliary");
        clone.style.cssText += ";display:block;border:0;padding:0;margin:0";
        for (const child of [clone, ...clone.querySelectorAll<HTMLElement>("*")]) {
          const id = child.getAttribute("data-node-id");
          if (id) child.setAttribute("data-sdk-word-text-node", id);
          child.removeAttribute("data-node-id");
          child.removeAttribute("data-sdk-word-object");
          child.removeAttribute("data-sdk-word-selected");
          if (child.classList.contains("sdk-story-label")) child.remove();
        }
        text.append(clone);
        node.append(text);
        account(text);
        if (body.autoFit === "normal") {
          const scale =
            body.fontScale ??
            Math.min(
              1,
              Math.max(
                0.01,
                ((rect.height - insets.top - insets.bottom) * 4) /
                  3 /
                  Math.max(1, clone.scrollHeight),
              ),
            );
          text.style.fontSize = parseFloat(originalFont) * scale + "px";
        }
      }
    }
    if (!group && item.layout.mode === "floating") {
      const paragraph = node.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
      if (paragraph) {
        const layout = item.layout,
          wrap = layout.wrap ?? "square",
          d = layout.distances ?? { left: 0, right: 0, top: 0, bottom: 0 },
          story = paragraph.closest("[data-office-story]")?.getAttribute("data-office-story"),
          relative =
            wrap !== "none" &&
            !layout.behindText &&
            story !== "main" &&
            story !== "header" &&
            story !== "footer";
        if (relative) {
          if (layout.relativeWidth || layout.relativeHeight)
            auxiliaryFloats.push({ definition: item, frame });
          const side = layout.wrapSide === "left" || layout.alignH === "right" ? "right" : "left";
          style(frame, {
            float: side,
            "margin-left": d.left + (side === "left" ? Math.max(0, g.x) : 0) + "pt",
            "margin-right": d.right + "pt",
            "margin-top": d.top + Math.max(0, g.y) + "pt",
            "margin-bottom": d.bottom + "pt",
            ...(wrap === "topAndBottom"
              ? { clear: "both", "shape-outside": "inset(0 -20000pt 0 -20000pt)" }
              : {
                  "shape-outside":
                    (wrap === "tight" || wrap === "through") && layout.wrapPolygon
                      ? "polygon(" +
                        layout.wrapPolygon.map((p) => `${p.x / 216}% ${p.y / 216}%`).join(",") +
                        ")"
                      : "margin-box",
                }),
          });
        } else {
          const anchor = markViewNode(document.createElement("span"));
          anchor.dataset.sdkWordAnchor = item.nodeId;
          anchor.contentEditable = "false";
          anchor.style.cssText =
            "display:inline-block;width:0;height:1em;vertical-align:text-top;pointer-events:none;user-select:none";
          frame.before(anchor);
          account(anchor);
          style(paragraph, { position: "relative", isolation: "isolate" });
          // An empty anchor still has a paragraph mark. For a horizontal
          // separator Word places that line below the stroke. Glyph-based
          // wrapping alone sees no text on this line.
          if (wrap === "topAndBottom" && !layout.behindText && !g.height &&
              !g.rotation && (layout.vertical ?? "paragraph") === "paragraph" &&
              !layout.alignV && !paragraph.textContent?.replace(/[\s\uFFFC]/g, "")) {
            const clearance = g.y + (layout.effectExtent?.bottom ?? 0) + d.bottom;
            if (clearance > 0)
              style(paragraph, { "padding-top": Math.max(clearance, parseFloat(paragraph.style.paddingTop) || 0) + "pt" });
          }
          style(frame, {
            position: "absolute",
            left: g.x + "pt",
            top: g.y + "pt",
            "z-index": String(Math.min(2147483647, layout.zOrder ?? 1)),
          });
          if (
            paragraph.closest("[data-office-story]")?.getAttribute("data-office-story") === "main"
          )
            layer.add(item, frame);
          else floating.push({ definition: item, frame, paragraph, anchor });
        }
      }
    }
  };
  for (const item of definitions.values()) {
    let parent = byId.get(item.nodeId)?.parentElement,
      child = false;
    while (parent) {
      if (definitions.has(parent.dataset.nodeId ?? "")) {
        child = true;
        break;
      }
      parent = parent.parentElement;
    }
    if (!child) compose(item);
  }
  return {
    get active(): boolean {
      return layer.active || floating.length > 0 || auxiliaryFloats.length > 0;
    },
    get changed(): boolean {
      return layer.changed || auxiliaryChanged;
    },
    reset(): void {
      layer.reset();
    },
    get diagnostics(): readonly LayoutDiagnostic[] {
      return Object.freeze([
        ...layer.diagnostics,
        ...storyDiagnostics,
        ...[...definitions.values()].flatMap((item) =>
          item.kind === "chart"
            ? (item.chart.native?.previewWarnings ?? []).map((message) =>
                Object.freeze({ code: "NativeFormatting" as const, nodeId: item.nodeId, message }),
              )
            : [],
        ),
      ]);
    },
    measure(pages, root, placement, storiesOnly = false) {
      if (!storiesOnly) auxiliaryChanged = false;
      storyDiagnostics = [];
      const origin = root.getBoundingClientRect(),
        pageById = new Map(pages.map((page) => [page.pageId, page])),
        headerInstances = new Map<string, HTMLElement[]>();
      for (const instance of document.querySelectorAll<HTMLElement>(
        ".sdk-paper [data-sdk-word-object]",
      )) {
        const id = instance.dataset.sdkWordObject!,
          instances = headerInstances.get(id) ?? [];
        instances.push(instance);
        headerInstances.set(id, instances);
      }
      for (const { definition: item, frame } of storiesOnly ? [] : auxiliaryFloats) {
        const storyRoot = frame.closest<HTMLElement>("[data-office-story]"),
          storyId = storyRoot?.dataset.nodeId ? storyByRootId.get(storyRoot.dataset.nodeId)?.storyId : undefined,
          owner = metadata.sections?.find(
            (section) =>
              storyId &&
              [
                ...Object.values(section.headers ?? {}),
                ...Object.values(section.footers ?? {}),
              ].includes(storyId),
          ),
          page =
            pages.find((page) => !page.blank && (!owner || page.sectionId === owner.sectionId)) ??
            pages[0];
        if (!page) continue;
        const geometry = wordDrawingSize(item, page, sections.get(page.sectionId)),
          previousWidth = parseFloat(frame.style.width),
          previousHeight = parseFloat(frame.style.height);
        resize(frame, item, geometry);
        if (
          Math.abs(previousWidth - geometry.width) > 0.0001 ||
          Math.abs(previousHeight - geometry.height) > 0.0001
        )
          auxiliaryChanged = true;
        for (const instance of headerInstances.get(item.nodeId) ?? []) {
          const paperId = instance.closest<HTMLElement>(".sdk-paper")?.dataset.pageId,
            page = paperId ? pageById.get(paperId) : undefined;
          if (page)
            resize(instance, item, wordDrawingSize(item, page, sections.get(page.sectionId)));
        }
      }
      for (const entry of floating) {
        const item = entry.definition,
          instances = [
            ...(storiesOnly
              ? []
              : [
                  {
                    frame: entry.frame,
                    paragraph: entry.paragraph,
                    anchor: entry.anchor,
                    paper: undefined as HTMLElement | undefined,
                  },
                ]),
            ...(headerInstances.get(item.nodeId) ?? []).flatMap((frame) => {
              const paper = frame.closest<HTMLElement>(".sdk-paper")!,
                paragraph = frame.dataset.sdkWordStoryAnchor
                  ? paper.querySelector<HTMLElement>(
                      '[data-node-id="' + CSS.escape(frame.dataset.sdkWordStoryAnchor!) + '"]',
                    )
                  : frame.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6"),
                anchor = paragraph?.querySelector<HTMLElement>(
                  '[data-sdk-word-anchor="' + CSS.escape(item.nodeId) + '"]',
                );
              return paragraph && anchor ? [{ frame, paragraph, anchor, paper }] : [];
            }),
          ];
        for (const { frame, paragraph, anchor, paper } of instances) {
          const a = anchor.getBoundingClientRect(),
            page = paper
              ? (paper.dataset.pageId ? pageById.get(paper.dataset.pageId) : undefined)
              : pages.find(
                  (page) =>
                    (a.top - origin.top) * 0.75 >= page.rect.y &&
                    (a.top - origin.top) * 0.75 < page.rect.y + page.rect.height,
                );
          if (!page) {
            if (pages[0])
              resize(
                frame,
                item,
                wordDrawingSize(item, pages[0], sections.get(pages[0].sectionId)),
              );
            continue;
          }
          const geometry = wordDrawingSize(item, page, sections.get(page.sectionId)),
            sizeToText = paper && item.kind === "textBox" && item.text?.autoFit === "shape" &&
              item.text.wrap === false && !item.layout.relativeWidth,
            text = sizeToText
              ? frame.querySelector<HTMLElement>(":scope > .sdk-word-drawing-text > div")
              : null;
          if (text) {
            const original = text.style.width;
            text.style.width = "max-content";
            const width = parseFloat(view.getComputedStyle(text).width);
            text.style.width = original;
            if (width > 0) {
              const insets = view.getComputedStyle(text.parentElement!);
              geometry.width =
                (width + parseFloat(insets.paddingLeft) + parseFloat(insets.paddingRight)) * 0.75;
            }
          }
          const position = wordDrawingPosition(
              { ...item, geometry },
              page,
              origin,
              paragraph,
              anchor,
              sections.get(page.sectionId),
              undefined,
              word?.compatibilityMode,
            ),
            containing = paper?.getBoundingClientRect() ?? paragraph.getBoundingClientRect();
          const apply = (delta: number): void => {
            resize(frame, item, geometry);
            frame.style.left = position.left - containing.left + "px";
            frame.style.top = position.top - containing.top + delta + "px";
            frame.dataset.sdkWordLayoutLeft = String(position.left - origin.left);
            frame.dataset.sdkWordLayoutTop = String(position.top + delta - origin.top);
          };
          const story = floatingStory(anchor);
          if (paper && story) {
            const bounds = wordDrawingCollisionBounds(position, geometry, item.layout.effectExtent);
            const cell =
              wordDrawingLayoutInCell(item.layout, word?.compatibilityMode) ? anchor.closest<HTMLElement>("td,th") : null;
            placement.add({
              anchor,
              page,
              scope: cell ?? story,
              bounds,
              allowOverlap: item.layout.allowOverlap !== false,
              apply(delta) {
                if (delta > 0.1 && bounds.bottom + delta > containing.bottom + 0.1)
                  storyDiagnostics.push({
                    code: "ContentOverflow",
                    nodeId: item.nodeId,
                    message: "Collision avoidance moves this drawing beyond its anchor page.",
                  });
                apply(delta);
              },
            });
          } else apply(0);
        }
      }
      return storiesOnly ? undefined : layer.measure(pages, root, placement);
    },
  };
}
