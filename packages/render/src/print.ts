import { DocumentError } from "@doffi/core";
import type { RenderedPage, RenderLimits } from "./contracts.js";
import { safeStyleText } from "./preview-package.js";

function copyHead(document: Document, output: Document): string {
  output.head.replaceWith(output.importNode(document.head, true));
  const source = [...document.head.querySelectorAll("style")],
    target = [...output.head.querySelectorAll("style")];
  const cssParts: string[] = [];
  // CSSOM insertion does not update style.textContent. Materialize derived
  // inheritance rules when moving a view into the isolated print document.
  for (const [index, style] of source.entries()) {
    const hasCssom = Boolean(style.sheet && style.sheet.cssRules.length > 0);
    const rawText = hasCssom
      ? safeStyleText([...style.sheet!.cssRules].map((rule) => rule.cssText).join("\n"))
      : (style.textContent ?? "");
    if (hasCssom) target[index]!.textContent = rawText;
    // Skip SDK pagination chrome when scanning user CSS for structural/counter selectors.
    if (rawText && !rawText.includes(".sdk-page-group{")) cssParts.push(rawText);
  }
  return cssParts.join("\n");
}

interface PrintBlockChild {
  readonly element: HTMLElement;
  readonly rect: DOMRect;
  readonly marginTop: number;
  readonly pinned: boolean;
  readonly nested: PrintBlockContainer | null;
}

interface PrintBlockContainer {
  readonly element: HTMLElement;
  readonly contentTop: number;
  readonly contentHeight: number;
  readonly prunable: boolean;
  readonly children: readonly PrintBlockChild[];
}

interface PrintPageGroup {
  readonly element: HTMLElement;
  readonly rect: DOMRect;
  readonly width: string;
  readonly marginCss: string;
  readonly marginBottom: string;
  readonly flow: PrintBlockContainer | null;
}

const STRUCTURAL_CSS =
  /:(?:first|last|only|nth)-(?:child|of-type|last-child|last-of-type)|counter-(?:reset|increment|set)|counters?\(|(?:\s|\))[+~](?!=)/i;

function measureBlockContainer(
  container: HTMLElement,
  view: Window,
  allowPruning: boolean,
): PrintBlockContainer {
  const containerRect = container.getBoundingClientRect();
  const containerStyle = view.getComputedStyle(container);
  const borderTop = parseFloat(containerStyle.borderTopWidth) || 0;
  const paddingTop = parseFloat(containerStyle.paddingTop) || 0;
  const borderBottom = parseFloat(containerStyle.borderBottomWidth) || 0;
  const paddingBottom = parseFloat(containerStyle.paddingBottom) || 0;
  const contentTop = containerRect.top + borderTop + paddingTop;
  const contentHeight = Math.max(
    0,
    containerRect.height - borderTop - paddingTop - borderBottom - paddingBottom,
  );
  if (
    !allowPruning ||
    containerRect.height <= 0 ||
    containerStyle.display !== "flow-root" ||
    container.querySelector(".sdk-column-exclusion,.sdk-column-separator,[data-sdk-column]")
  ) {
    return { element: container, contentTop, contentHeight, prunable: false, children: [] };
  }
  for (const node of container.childNodes) {
    if (node.nodeType === 3 && node.textContent && node.textContent.trim().length > 0) {
      return { element: container, contentTop, contentHeight, prunable: false, children: [] };
    }
  }
  const children: PrintBlockChild[] = [];
  let hasLaidOutChild = false;
  for (const raw of container.children) {
    const element = raw as HTMLElement;
    const rect = element.getBoundingClientRect();
    if (rect.height > 0) hasLaidOutChild = true;
    const cs = view.getComputedStyle(element);
    const marginTop = parseFloat(cs.marginTop) || 0;
    const marginBottom = parseFloat(cs.marginBottom) || 0;
    const pinned =
      cs.position !== "static" ||
      cs.float !== "none" ||
      cs.transform !== "none" ||
      marginTop < 0 ||
      marginBottom < 0 ||
      element.tagName === "OL" ||
      element.tagName === "UL" ||
      (cs.counterReset !== "" && cs.counterReset !== "none") ||
      (cs.counterIncrement !== "" && cs.counterIncrement !== "none") ||
      Boolean(
        element.querySelector("[data-sdk-word-object],[data-sdk-word-anchor],.sdk-word-floating-table"),
      );
    const isNestedSection =
      !pinned &&
      cs.display === "flow-root" &&
      (element.classList.contains("sdk-section") || element.dataset.sdkViewNode === "unwrap");
    const nested = isNestedSection ? measureBlockContainer(element, view, allowPruning) : null;
    children.push({
      element,
      rect,
      marginTop,
      pinned,
      nested: nested?.prunable ? nested : null,
    });
  }
  return {
    element: container,
    contentTop,
    contentHeight,
    prunable: hasLaidOutChild && children.length > 0,
    children,
  };
}

function makePrintSpacer(output: Document, heightPx: number): HTMLElement {
  const spacer = output.createElement("div");
  spacer.style.cssText = `display:flow-root;height:${heightPx}px;margin:0;padding:0;border:0;box-sizing:border-box`;
  return spacer;
}

function clonePrunedContainer(
  output: Document,
  info: PrintBlockContainer,
  minY: number,
  maxY: number,
  account: (count: number) => void,
): HTMLElement {
  if (!info.prunable) {
    const full = output.importNode(info.element, true);
    account(full.querySelectorAll("*").length + 1);
    return full;
  }
  const clone = output.importNode(info.element, false);
  account(1);
  const children = info.children;
  let firstKeep = 0;
  while (firstKeep < children.length) {
    const child = children[firstKeep]!;
    if (child.pinned || child.rect.bottom >= minY) break;
    firstKeep++;
  }
  if (firstKeep >= children.length) {
    if (info.contentHeight > 0) {
      clone.append(makePrintSpacer(output, info.contentHeight));
      account(1);
    }
    return clone;
  }
  let lastKeep = children.length - 1;
  while (lastKeep > firstKeep) {
    const child = children[lastKeep]!;
    if (child.pinned || child.rect.top <= maxY) break;
    lastKeep--;
  }
  if (firstKeep > 0) {
    const kept = children[firstKeep]!;
    const spacerHeight = kept.rect.top - kept.marginTop - info.contentTop;
    if (spacerHeight >= -0.25) {
      if (spacerHeight > 0) {
        clone.append(makePrintSpacer(output, spacerHeight));
        account(1);
      }
    } else {
      firstKeep = 0;
    }
  }
  for (let index = firstKeep; index <= lastKeep; index++) {
    const child = children[index]!;
    if (child.nested && (child.rect.top < minY || child.rect.bottom > maxY)) {
      clone.append(clonePrunedContainer(output, child.nested, minY, maxY, account));
    } else {
      const imported = output.importNode(child.element, true);
      account(imported.querySelectorAll("*").length + 1);
      clone.append(imported);
    }
  }
  return clone;
}

/** A thumbnail uses one composed slide and the shared style context. */
export function presentationThumbnailSource(document: Document): (slide: HTMLElement) => string {
  const output = document.implementation.createHTMLDocument("");
  copyHead(document, output);
  output.head.querySelector("[data-sdk-slide-visibility]")?.remove();
  const style = output.createElement("style");
  style.textContent = "html,body{width:100%;height:100%;overflow:hidden;margin:0!important;padding:0!important}article,article>[data-office-kind=slide]{margin:0!important}.sdk-ppt-hidden-label{display:none!important}";
  output.head.append(style);
  const head = output.head.outerHTML;
  return slide => "<!doctype html><html>" + head + '<body><article data-office-kind="presentation">' + slide.outerHTML + "</article></body></html>";
}

/** Clip the measured canvas per page. Chromium retains searchable text and culls
 * content outside each page; the editable source and its flow remain unchanged. */
export function createPrintDocument(
  document: Document,
  root: HTMLElement,
  pages: readonly RenderedPage[],
  limits: Readonly<RenderLimits>,
): Document {
  if (root.dataset.officeKind === "presentation")
    return printPresentation(document, root, pages, limits);
  const article = root.closest<HTMLElement>('[data-office-kind="document"]')!;
  const view = document.defaultView!;
  const surface = root.getBoundingClientRect(),
    origin = article.getBoundingClientRect();
  const canPruneLayout = pages.length > 1 && surface.height > 0 && (root === article || root.parentElement === article);
  if (!canPruneLayout) {
    const nodes =
      article.querySelectorAll("*").length +
      1 +
      document.querySelectorAll(".sdk-paper *,.sdk-page-border-layer *").length;
    if (pages.length * nodes > limits.maxPrintNodes)
      throw new DocumentError("ResourceLimitExceeded", "Print projection exceeds its node budget.");
  }
  const output = document.implementation.createHTMLDocument("");
  const headCss = copyHead(document, output);
  output.body.replaceChildren();
  const papersById = new Map<string, HTMLElement>();
  for (const paper of document.querySelectorAll<HTMLElement>(".sdk-paper[data-page-id]")) {
    const id = paper.dataset.pageId;
    if (id && !papersById.has(id)) papersById.set(id, paper);
  }
  const bordersByPageId = new Map<string, HTMLElement[]>();
  for (const border of document.querySelectorAll<HTMLElement>(".sdk-page-border-layer [data-page-id]")) {
    const id = border.dataset.pageId;
    if (!id) continue;
    let list = bordersByPageId.get(id);
    if (!list) {
      list = [];
      bordersByPageId.set(id, list);
    }
    list.push(border);
  }
  const allowBlockPruning = canPruneLayout && !STRUCTURAL_CSS.test(headCss);
  const groupInfoByElement = new Map<HTMLElement, PrintPageGroup>();
  const hiddenChildren = new Set<HTMLElement>();
  const isHiddenAuxiliary = (element: HTMLElement): boolean => {
    if (
      (element.classList.contains("sdk-auxiliary") || element.classList.contains("sdk-story-label")) &&
      view.getComputedStyle(element).display === "none"
    )
      return true;
    if (element === root || !element.children.length) return false;
    for (const node of element.childNodes) {
      if (node.nodeType === 3 && node.textContent && node.textContent.trim().length > 0)
        return false;
    }
    return [...element.children].every((child) => {
      const el = child as HTMLElement;
      return (
        (el.classList.contains("sdk-auxiliary") || el.classList.contains("sdk-story-label")) &&
        view.getComputedStyle(el).display === "none"
      );
    });
  };
  if (canPruneLayout) {
    for (const raw of article.children) {
      const child = raw as HTMLElement;
      if (child !== root && isHiddenAuxiliary(child)) hiddenChildren.add(child);
    }
    for (const raw of root.children) {
      const child = raw as HTMLElement;
      if (child.classList.contains("sdk-page-group")) {
        const rect = child.getBoundingClientRect();
        const cs = view.getComputedStyle(child);
        const flowElement = [...child.children].find((node): node is HTMLElement =>
          node.classList.contains("sdk-page-flow"),
        );
        groupInfoByElement.set(child, {
          element: child,
          rect,
          width: child.style.width || cs.width,
          marginCss: `${cs.marginTop} ${cs.marginRight} ${cs.marginBottom} ${cs.marginLeft}`,
          marginBottom: cs.marginBottom,
          flow: flowElement ? measureBlockContainer(flowElement, view, allowBlockPruning) : null,
        });
      } else if (isHiddenAuxiliary(child)) {
        hiddenChildren.add(child);
      }
    }
  }
  let emittedNodes = 0;
  const account = (count: number): void => {
    emittedNodes += count;
    if (emittedNodes > limits.maxPrintNodes)
      throw new DocumentError("ResourceLimitExceeded", "Print projection exceeds its node budget.");
  };
  const cloneStoryRoot = (page: RenderedPage, minY: number, maxY: number): HTMLElement => {
    const clonedRoot = output.importNode(root, false);
    account(1);
    const rootChildren = [...root.children] as HTMLElement[];
    let lastGroupIndex = -1;
    for (let i = rootChildren.length - 1; i >= 0; i--) {
      const group = groupInfoByElement.get(rootChildren[i]!);
      if (group && group.rect.top <= maxY) {
        lastGroupIndex = i;
        break;
      }
    }
    for (let i = 0; i < rootChildren.length; i++) {
      const child = rootChildren[i]!;
      if (hiddenChildren.has(child)) continue;
      const repeatPageId = child.dataset.sdkRepeatPageId;
      if (repeatPageId && repeatPageId !== page.pageId) continue;
      const group = groupInfoByElement.get(child);
      if (group) {
        if (group.rect.height > 0 && group.rect.bottom < minY) {
          const spacer = output.createElement("div");
          spacer.className = "sdk-page-group";
          spacer.style.cssText = `width:${group.width};height:${group.rect.height}px;margin:${group.marginCss};box-sizing:border-box`;
          clonedRoot.append(spacer);
          account(1);
          continue;
        }
        if (group.rect.height > 0 && group.rect.top > maxY && i > lastGroupIndex) continue;
        const clonedGroup = output.importNode(group.element, false);
        clonedGroup.style.marginBottom = group.marginBottom;
        account(1);
        for (const groupChild of group.element.children) {
          if (group.flow && groupChild === group.flow.element) {
            clonedGroup.append(clonePrunedContainer(output, group.flow, minY, maxY, account));
          } else {
            const imported = output.importNode(groupChild, true);
            account(imported.querySelectorAll("*").length + 1);
            clonedGroup.append(imported);
          }
        }
        clonedRoot.append(clonedGroup);
        continue;
      }
      if (child.classList.contains("sdk-word-floating-layer")) {
        const layerClone = output.importNode(child, false);
        account(1);
        for (const item of child.children) {
          const id = (item as HTMLElement).dataset.pageId;
          if (id && id !== page.pageId) continue;
          const imported = output.importNode(item, true);
          account(imported.querySelectorAll("*").length + 1);
          layerClone.append(imported);
        }
        clonedRoot.append(layerClone);
        continue;
      }
      const imported = output.importNode(child, true);
      account(imported.querySelectorAll("*").length + 1);
      clonedRoot.append(imported);
    }
    return clonedRoot;
  };
  const cloneArticleForPage = (page: RenderedPage): HTMLElement => {
    if (!canPruneLayout) {
      const full = output.importNode(article, true);
      account(full.querySelectorAll("*").length + 1);
      return full;
    }
    const minY = surface.top + (page.rect.y * 96) / 72 - 16;
    const maxY = surface.top + ((page.rect.y + page.rect.height) * 96) / 72 + 16;
    if (root === article) return cloneStoryRoot(page, minY, maxY);
    const clonedArticle = output.importNode(article, false);
    account(1);
    for (const raw of article.children) {
      const child = raw as HTMLElement;
      if (hiddenChildren.has(child)) continue;
      if (child === root) {
        clonedArticle.append(cloneStoryRoot(page, minY, maxY));
        continue;
      }
      if (child.classList.contains("sdk-word-notes")) {
        const notesClone = output.importNode(child, false);
        account(1);
        for (const item of child.children) {
          const id = (item as HTMLElement).dataset.pageId;
          if (id && id !== page.pageId) continue;
          const imported = output.importNode(item, true);
          account(imported.querySelectorAll("*").length + 1);
          notesClone.append(imported);
        }
        clonedArticle.append(notesClone);
        continue;
      }
      const repeatPageId = child.dataset.sdkRepeatPageId;
      if (repeatPageId && repeatPageId !== page.pageId) continue;
      const imported = output.importNode(child, true);
      account(imported.querySelectorAll("*").length + 1);
      clonedArticle.append(imported);
    }
    return clonedArticle;
  };
  const pageRules: string[] = [
    'html,body{margin:0!important;padding:0!important;background:white!important}.sdk-print-page{position:relative;overflow:hidden;break-after:page;box-sizing:border-box}.sdk-print-page:last-child{break-after:auto}.sdk-page-number{display:none!important}[data-sdk-word-hidden="true"]{display:none!important}',
  ];
  const offsetX = ((surface.left - origin.left) * 72) / 96;
  const offsetY = ((surface.top - origin.top) * 72) / 96;
  for (const page of pages) {
    pageRules.push(`@page sdk-page-${page.index}{size:${page.setup.width}pt ${page.setup.height}pt;margin:0}`);
    const paper = output.createElement("div");
    paper.className = "sdk-print-page";
    paper.style.cssText = `width:${page.setup.width}pt;height:${page.setup.height}pt;page:sdk-page-${page.index}`;
    account(1);
    const background = papersById.get(page.pageId);
    if (background) {
      const clone = output.importNode(background, true);
      clone.removeAttribute("aria-hidden");
      const bg = background.style.background || "white";
      clone.style.cssText = `position:absolute;left:0;top:0;width:${page.setup.width}pt;height:${page.setup.height}pt;box-shadow:none;background:${bg}`;
      clone.removeAttribute("data-sdk-gridlines");
      account(clone.querySelectorAll("*").length + 1);
      paper.append(clone);
    }
    const content = cloneArticleForPage(page);
    content.style.cssText += `;position:absolute;left:${-(page.rect.x + offsetX)}pt;top:${-(page.rect.y + offsetY)}pt;margin:0;`;
    paper.append(content);
    for (const border of bordersByPageId.get(page.pageId) ?? []) {
      const clone = output.importNode(border, true);
      clone.style.left = parseFloat(border.style.left) - page.rect.x + "pt";
      clone.style.top = parseFloat(border.style.top) - page.rect.y + "pt";
      clone.style.zIndex = "3";
      account(clone.querySelectorAll("*").length + 1);
      paper.append(clone);
    }
    output.body.append(paper);
  }
  const style = output.createElement("style");
  style.textContent = pageRules.join("");
  output.head.append(style);
  return output;
}

function printPresentation(
  document: Document,
  root: HTMLElement,
  pages: readonly RenderedPage[],
  limits: Readonly<RenderLimits>,
): Document {
  const slides = [...root.children].filter(
    (node): node is HTMLElement => node.getAttribute("data-office-kind") === "slide",
  );
  if (slides.length !== pages.length)
    throw new DocumentError("InvalidOperation", "The print projection has stale slide geometry.");
  const count = slides.reduce((sum, node) => sum + node.querySelectorAll("*").length + 2, 0);
  if (count > limits.maxPrintNodes)
    throw new DocumentError("ResourceLimitExceeded", "Print projection exceeds its node budget.");
  const output = document.implementation.createHTMLDocument("");
  copyHead(document, output);
  output.head.querySelector("[data-sdk-slide-visibility]")?.remove();
  const article = output.importNode(root, false);
  article.style.cssText = "margin:0;padding:0;width:auto";
  output.body.replaceChildren(article);
  const style = output.createElement("style");
  const pageRules: string[] = [
    "html,body{margin:0!important;padding:0!important;background:white!important}[data-office-kind=slide]{margin:0!important;break-after:page}[data-office-kind=slide]:last-child{break-after:auto}.sdk-ppt-hidden-label{display:none!important}",
  ];
  for (const [index, slide] of slides.entries()) {
    const page = pages[index]!,
      clone = output.importNode(slide, true);
    clone.style.page = "sdk-ppt-" + index;
    pageRules.push(`@page sdk-ppt-${index}{size:${page.setup.width}pt ${page.setup.height}pt;margin:0}`);
    article.append(clone);
  }
  style.textContent = pageRules.join("");
  output.head.append(style);
  return output;
}
