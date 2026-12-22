import { DocumentError, wordScriptRole } from "@doffi/core";
import type { WordScriptRole } from "@doffi/core";
import type { LayoutSource } from "./layout-source.js";
import type { RenderLimits } from "./contracts.js";
import { ownViewAttribute, markViewNode, viewNodeRole } from "./view-nodes.js";
// General punctuation, symbols and ambiguous alphabetic blocks selected by
// the East Asian hint in the Word run-font table (MS-OI29500 §2.1.88).
const eastAsianHint =
  /[\u00a1\u00a4\u00a7-\u00a8\u00aa\u00ad\u00af-\u00b4\u00b6-\u00ba\u00bc-\u00bf\u00d7\u00f7\u02b0-\u04ff\u2000-\u27bf\ue000-\uf8ff\ufb00-\ufb1c]/u;
const chineseHint =
  /[\u00e0-\u00e1\u00e8-\u00ea\u00ec-\u00ed\u00f2-\u00f3\u00f9-\u00fa\u00fc\u0100-\u02af\u1e00-\u1eff]/u;
/** Font/language role wrappers belong to the view and retain exact source text. */
export function composeWordLanguages(
  document: Document,
  model: LayoutSource,
  limits: Readonly<RenderLimits>,
  scope?: HTMLElement,
): void {
  if (!model.snapshot().metadata.word) return;
  const root: ParentNode = scope ?? document;
  for (const node of root.querySelectorAll<HTMLElement>("[data-sdk-word-script-view]"))
    if (viewNodeRole(node) === "unwrap") node.replaceWith(...node.childNodes);
  const walker = document.createTreeWalker(scope ?? document.body, 4),
    texts: Text[] = [];
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const parent = node.parentElement;
    if (
      parent?.closest('[data-office-kind="document"]') &&
      !parent.closest(
        '[data-word-drawing],[data-word-native-object],[data-word-equation],[data-word-note-reference],[data-word-content-control="checkBox"]',
      )
    )
      texts.push(node as Text);
  }
  let count = scope ? 0 : document.querySelectorAll("*").length;
  const view = document.defaultView!;
  // Phase 1 (READ ONLY): Read computed script/language properties before any DOM replacement
  // so large documents incur a single style calculation instead of N forced recalcs.
  const parentProps = new Map<
    HTMLElement,
    {
      preserveWords: boolean;
      hinted: boolean;
      chinese: boolean;
      sameChineseFamily: boolean;
      csSize: string;
      csBold: string;
      csItalic: string;
      active: boolean;
    }
  >();
  const replacements: [Text, DocumentFragment][] = [];
  for (const text of texts) {
    const parent = text.parentElement!;
    let info = parentProps.get(parent);
    if (!info) {
      const css = view.getComputedStyle(parent);
      const preserveWords =
        css.getPropertyValue("--word-kinsoku").trim() === "0" &&
        css.getPropertyValue("--word-word-wrap").trim() !== "0";
      const hinted = css.getPropertyValue("--word-font-hint").trim() === "eastAsia",
        eastAsianLanguage = css.getPropertyValue("--word-language-eastAsia").trim(),
        chinese = /^["']?zh(?:[-"']|$)/i.test(eastAsianLanguage),
        eastAsianFamily = css.getPropertyValue("--word-font-eastAsia").trim(),
        sameChineseFamily =
          chinese && eastAsianFamily !== "" &&
          eastAsianFamily === css.getPropertyValue("--word-font-hAnsi").trim();
      const active =
        preserveWords ||
        ["ascii", "hAnsi", "eastAsia", "cs"].some((role) =>
          css.getPropertyValue("--word-font-" + role).trim(),
        ) ||
        ["val", "eastAsia", "bidi"].some((role) =>
          css.getPropertyValue("--word-language-" + role).trim(),
        );
      info = {
        preserveWords,
        hinted,
        chinese,
        sameChineseFamily,
        csSize: css.getPropertyValue("--word-font-size-cs").trim(),
        csBold: css.getPropertyValue("--word-bold-cs").trim(),
        csItalic: css.getPropertyValue("--word-italic-cs").trim(),
        active,
      };
      parentProps.set(parent, info);
    }
    if (!info.active) continue;
    let role: WordScriptRole | undefined,
      fullWidth = false,
      part = "";
    const fragment = document.createDocumentFragment();
    const append = (): void => {
      if (!part || !role) return;
      if (++count > limits.maxNodes)
        throw new DocumentError(
          "ResourceLimitExceeded",
          "Script roles exceed the render node budget.",
        );
      const span = markViewNode(document.createElement("span"), "unwrap");
      span.dataset.sdkWordScriptView = "";
      span.dataset.wordScript = role;
      span.style.fontFamily = "var(--word-font-" + role + ",var(--word-font-ascii,inherit))";
      if (fullWidth) span.style.fontVariantEastAsian = "full-width";
      if (role === "cs") {
        if (info!.csSize) span.style.fontSize = info!.csSize;
        if (info!.csBold) span.style.fontWeight = info!.csBold === "1" ? "700" : "400";
        if (info!.csItalic) span.style.fontStyle = info!.csItalic === "1" ? "italic" : "normal";
      }
      if (info!.preserveWords && role !== "eastAsia") span.style.lineBreak = "auto";
      span.textContent = part;
      fragment.append(span);
      part = "";
    };
    for (const character of text.data) {
      const base = wordScriptRole(character, role),
        useHint =
          info.hinted && base === "hAnsi" &&
          (eastAsianHint.test(character) || (info.chinese && chineseHint.test(character))),
        next = useHint ? "eastAsia" : base,
        width =
          (useHint || (info.sameChineseFamily && base === "hAnsi")) &&
          /[\u2000-\u206f]/u.test(character) && /\p{P}/u.test(character);
      if (next !== role || width !== fullWidth) {
        append();
        role = next;
        fullWidth = width;
      }
      part += character;
    }
    append();
    replacements.push([text, fragment]);
  }
  // Phase 2 (WRITE ONLY): Commit all script spans in one pass.
  for (const [text, fragment] of replacements) text.replaceWith(fragment);
  // Batch read -> write for lang attributes as well.
  const langWrites: [HTMLElement, string][] = [];
  const langSelector = "[data-node-id],[data-sdk-word-script-view]";
  const langTargets: HTMLElement[] = scope
    ? [...(scope.matches(langSelector) ? [scope] : []), ...scope.querySelectorAll<HTMLElement>(langSelector)]
    : [...document.querySelectorAll<HTMLElement>(langSelector)];
  for (const node of langTargets) {
    const css = view.getComputedStyle(node),
      role =
        node.dataset.wordScript === "eastAsia"
          ? "eastAsia"
          : node.dataset.wordScript === "cs"
            ? "bidi"
            : "val",
      raw =
        css.getPropertyValue("--word-language-" + role).trim() ||
        css.getPropertyValue("--word-language-val").trim();
    if (!raw) continue;
    let language = raw;
    if (/^"/.test(raw))
      try {
        language = JSON.parse(raw) as string;
      } catch {
        continue;
      }
    else if (/^'[^']*'$/.test(raw)) language = raw.slice(1, -1);
    if (!language || /[\u0000-\u0020\u007f]/.test(language)) continue;
    langWrites.push([node, language]);
  }
  for (const [node, language] of langWrites) {
    ownViewAttribute(node, "lang");
    node.lang = language;
  }
}
