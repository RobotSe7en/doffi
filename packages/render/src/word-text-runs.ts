import { DocumentError } from "@doffi/core";
import type { SourceStyleNode } from "@doffi/core";
import type { LayoutSource } from "./layout-source.js";
import type { RenderLimits } from "./contracts.js";
import { createSourceStyleResolver } from "./source-style-probe.js";
import { markViewNode, ownViewAttribute, ownViewStyle, viewStyleSource } from "./view-nodes.js";

/** Native runs have one font box. HTML ancestors would otherwise retain their
 * old large strut, highlight, decoration or superscript after an inner edit.
 * Project only affected paragraphs; source wrappers and identities stay put. */
export function composeWordTextRuns(
  document: Document,
  model: LayoutSource,
  limits: Readonly<RenderLimits>,
  scope?: HTMLElement,
): void {
  if (!model.snapshot().metadata.word) return;
  const revisions = new Map(
    model
      .snapshot()
      .metadata.word!.revisions.filter((revision) =>
        ["insert", "delete", "moveFrom", "moveTo"].includes(revision.kind),
      )
      .map((revision) => [
        revision.nodeId,
        ["insert", "moveTo"].includes(revision.kind) ? "insert" : "delete",
      ]),
  );
  const snapshot = model.snapshot();
  const hasWordsUnderline =
    snapshot.html.includes("--word-underline-style") ||
    snapshot.styles.some((style) => style.css.includes("--word-underline-style"));
  const resetSelector =
    '[data-word-reset-text="true"],[data-word-current-format="true"],[data-word-run-overlay="true"],[data-word-source-node][style],ins,del';
  const matchesReset = (node: HTMLElement): boolean =>
    node.hasAttribute("data-word-reset-text") ||
    node.hasAttribute("data-word-current-format") ||
    node.hasAttribute("data-word-run-overlay") ||
    node.hasAttribute("data-word-source-node") && node.hasAttribute("style") ||
    node.localName === "ins" ||
    node.localName === "del";
  // Owned view attributes never become persisted source; scoped recomposition clears stale state.
  if (scope) {
    scope.removeAttribute("data-sdk-word-review-block");
    for (const block of scope.querySelectorAll("[data-sdk-word-review-block]")) block.removeAttribute("data-sdk-word-review-block");
  }
  const paragraphs = new Set(
    [
      ...(scope && matchesReset(scope) ? [scope] : []),
      ...(scope ?? document).querySelectorAll<HTMLElement>(resetSelector),
    ].flatMap((node) => {
      const paragraph = node.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
      if (paragraph && ["ins", "del"].includes(node.localName)) {
        ownViewAttribute(paragraph, "data-sdk-word-review-block");
        paragraph.setAttribute("data-sdk-word-review-block", "true");
      }
      if (["ins", "del"].includes(node.localName) && !revisions.has(node.dataset.nodeId ?? "")) return [];
      return paragraph ? [paragraph] : [];
    }),
  );
  if (hasWordsUnderline) {
    const view = document.defaultView!;
    const candidates: HTMLElement[] = scope
      ? [...(scope.matches("p,h1,h2,h3,h4,h5,h6") ? [scope] : []), ...scope.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")]
      : [...document.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")];
    for (const candidate of candidates) {
      if (paragraphs.has(candidate)) continue;
      if (
        view.getComputedStyle(candidate).getPropertyValue("--word-underline-style").trim() ===
          "words" ||
        [...candidate.querySelectorAll<HTMLElement>("*")].some(
          (child) =>
            view.getComputedStyle(child).getPropertyValue("--word-underline-style").trim() ===
            "words",
        )
      )
        paragraphs.add(candidate);
    }
  }
  if (!paragraphs.size) return;
  const resolver = createSourceStyleResolver(document, new Set(revisions.keys())),
    projections = new WeakMap<HTMLElement, SourceStyleNode>();
  const project = (node: HTMLElement): SourceStyleNode => {
    let value = projections.get(node);
    if (!value) {
      // V3 mark spans are authored projections without source node IDs. Read
      // their admitted inline marks before flattening ancestor font boxes;
      // model-only lookup would discard the actual current font and effects.
      const authored = viewStyleSource(node) ?? node;
      value = {
        tag: node.localName,
        attrs: node.hasAttribute("data-word-source-node")
          ? Object.fromEntries([...authored.attributes].map(attribute => [attribute.name, attribute.value]))
          : node.dataset.nodeId ? (model.getNode(node.dataset.nodeId)?.attributes ?? {}) : {},
        parent: node.parentElement ? project(node.parentElement) : undefined,
      };
      projections.set(node, value);
    }
    return value;
  };
  const properties = [
    "font-family",
    "font-size",
    "font-weight",
    "font-style",
    "font-variant",
    "text-transform",
    "color",
    "background-color",
    "vertical-align",
    "letter-spacing",
    "line-height",
    "white-space",
    "text-decoration-line",
    "text-decoration-style",
    "text-decoration-color",
  ];
  const paint: { text: Text; values: Record<string, string>; review?: string | undefined }[] = [],
    containers = new Set<HTMLElement>();
  let count = scope ? 0 : document.querySelectorAll("*").length;
  for (const paragraph of paragraphs) {
    const walker = document.createTreeWalker(paragraph, 4);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const parent = node.parentElement!;
      if (
        !node.textContent ||
        parent.closest(
          "math,[data-word-drawing],[data-word-native-object]:not([data-word-native-boundary]),[data-word-note-reference],[data-word-note-number],[data-word-note-separator],[data-word-equation]",
        )
      )
        continue;
      const css = resolver.get(project(parent)),
        values = Object.fromEntries(
          [...properties, ...Object.keys(css).filter((key) => key.startsWith("--word-"))].flatMap(
            (key) => (css[key] === undefined ? [] : [[key, css[key]!]]),
          ),
        );
      const owner = parent.closest<HTMLElement>("ins,del"),
        review = owner ? revisions.get(owner.dataset.nodeId ?? "") : undefined;
      paint.push({ text: node as Text, values, review });
      for (
        let ancestor: HTMLElement | null = parent;
        ancestor && ancestor !== paragraph;
        ancestor = ancestor.parentElement
      )
        containers.add(ancestor);
    }
  }
  // Resolve every source style before adding any view styles or wrappers.
  for (const paragraph of paragraphs) {
    ownViewStyle(paragraph, "text-decoration-line");
    paragraph.style.textDecorationLine = "none";
  }
  for (const container of containers) {
    ownViewStyle(
      container,
      "display",
      "background-color",
      "text-decoration-line",
      "vertical-align",
    );
    container.style.display = "contents";
    container.style.backgroundColor = "transparent";
    container.style.textDecorationLine = "none";
    container.style.verticalAlign = "baseline";
  }
  for (const { text, values, review } of paint) {
    if (++count > limits.maxNodes)
      throw new DocumentError(
        "ResourceLimitExceeded",
        "Word text run projection exceeds the render node budget.",
      );
    const wrapper = markViewNode(document.createElement("span"), "unwrap");
    wrapper.className = "sdk-word-text-run";
    for (const [name, value] of Object.entries(values)) wrapper.style.setProperty(name, value);
    const shading = values["--word-run-shading"];
    if (shading && shading !== "transparent" && (!values["background-color"] || ["transparent", "rgba(0, 0, 0, 0)"].includes(values["background-color"]!))) {
      values["background-color"] = shading; wrapper.style.setProperty("background-color", shading); wrapper.style.setProperty("--sdk-word-authored-background", shading);
    }
    if (review) {
      wrapper.dataset.sdkWordTextReview = review;
      const lines = (values["text-decoration-line"] ?? "none")
        .split(/\s+/)
        .filter((line) => line !== "none");
      for (const [key, value] of Object.entries({
        "color": values.color ?? "#000000",
        "background": values["background-color"] ?? "transparent",
        "decoration": lines.join(" ") || "none",
        "insert-decoration": [...new Set([...lines, "underline"])].join(" "),
        "delete-decoration": [...new Set([...lines, "line-through"])].join(" "),
      }))
        wrapper.style.setProperty("--sdk-word-authored-" + key, value);
    }
    text.before(wrapper);
    wrapper.append(text);
  }
}
