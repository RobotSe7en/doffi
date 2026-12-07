export interface WordEditorState {
  readonly formatPainter?: "off" | "once" | "sticky";
  readonly trackChanges?: boolean;
  readonly reviewDisplay?: "all" | "simple" | "final" | "original";
  readonly protectionEdit?: "none" | "readOnly" | "comments" | "trackedChanges" | "forms";
  readonly protectionEnforced?: boolean;
  readonly automaticHyphenation?: boolean;
  readonly lineNumbersRestart?: "newPage" | "newSection" | "continuous";
  readonly pageBackgroundColor?: string;
  readonly themeName?: string;
  readonly differentFirstPage?: boolean;
  readonly evenAndOddHeaders?: boolean;
  readonly dropCap?: "drop" | "margin";
  readonly rubyActive?: boolean;
  readonly outlineLevel?: number | null;
  readonly bibliographyStyle?: "APA" | "MLA" | "GB7714" | "Chicago" | "IEEE";
  readonly tableToolMode?: "off" | "draw" | "erase";
  readonly multiRangeCount?: number;
  readonly themeMajorLatin?: string;
  readonly themeMinorLatin?: string;
  readonly themeMajorEastAsia?: string;
  readonly themeMinorEastAsia?: string;
  readonly templateName?: string;
  readonly pageOrientation?: "portrait" | "landscape";
  readonly columnCount?: number;
  readonly tableFirstRow?: boolean;
  readonly tableLastRow?: boolean;
  readonly tableFirstCol?: boolean;
  readonly tableLastCol?: boolean;
  readonly tableBandedRows?: boolean;
  readonly tableBandedCols?: boolean;
}
export interface TextFormatState {
  readonly enabled: boolean;
  readonly hasSelection?: boolean;
  readonly editingText?: boolean;
  readonly editingInPlace?: boolean;
  readonly drawingKind?: string;
  readonly drawingCount?: number;
  readonly storyKind?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
  readonly doubleStrikethrough?: boolean;
  readonly characterBorder?: boolean;
  readonly inTable?: boolean;
  readonly themeColors?: readonly string[];
  readonly verticalAlign?: string;
  readonly backgroundColor?: string;
  readonly fontSize?: number;
  readonly fontFamily?: string;
  readonly color?: string;
  readonly alignment?: string;
  readonly paragraphStyleId?: string;
  readonly characterProperties?: Readonly<Record<string, string>>;
  readonly paragraphProperties?: Readonly<Record<string, string>>;
  readonly wordState?: WordEditorState;
  readonly numberPreview?: string;
  readonly numberFormatCode?: string;
  readonly numberFormatBuiltinId?: number;
}

const CHARACTER_PROPERTY_KEYS = [
  "letter-spacing",
  "text-decoration-style",
  "text-decoration-color",
  "font-variant",
  "text-transform",
  "--word-run-native-w",
  "--word-dstrike",
  "--word-underline-style",
  "--word-run-native-vanish",
  "--word-run-native-position",
  "--word-run-native-em",
  "--word-run-native-outline",
  "--word-run-native-shadow",
  "--word-run-native-emboss",
  "--word-run-native-imprint",
  "--word-text-glow",
  "--word-text-outline",
  "--word-text-shadow",
  "--word-text-reflection",
  "--word-text-fill-gradient",
  "--word-text-bevel",
  "--word-text-3d",
  "--word-ea-combine",
  "--word-ea-vert",
  "--word-fit-text",
  "--word-run-border",
  "--word-opentype-ligatures",
  "--word-opentype-num-spacing",
  "--word-opentype-num-form",
  "--word-opentype-stylistic-set",
  "--word-opentype-contextual-alternates",
  "--word-font-ascii",
  "--word-font-hAnsi",
  "--word-font-eastAsia",
  "--word-font-cs",
  "--word-font-size-cs",
  "--word-bold-cs",
  "--word-italic-cs",
  "--word-kerning-threshold",
  "--word-run-snap-to-grid",
  "--word-language-val",
  "--word-language-eastAsia",
  "--word-language-bidi",
] as const;

const PARAGRAPH_PROPERTY_KEYS = [
  "margin-left",
  "margin-right",
  "text-indent",
  "margin-top",
  "margin-bottom",
  "line-height",
  "font-size",
  "text-align",
  "background-color",
  "border-top",
  "border-right",
  "border-bottom",
  "border-left",
  "widows",
  "break-after",
  "break-inside",
  "break-before",
  "--word-line-rule",
  "--word-contextual-spacing",
  "--word-paragraph-snap-to-grid",
  "--word-kinsoku",
  "--word-word-wrap",
  "--word-overflow-punctuation",
  "--word-top-line-punctuation",
  "--word-auto-space-de",
  "--word-auto-space-dn",
  "--word-drop-cap",
  "--word-drop-cap-lines",
  "--word-drop-cap-space",
  "--word-distributed",
] as const;

const THEME_SLOTS = [
  "--office-theme-lt1",
  "--office-theme-dk1",
  "--office-theme-lt2",
  "--office-theme-dk2",
  "--office-theme-accent1",
  "--office-theme-accent2",
  "--office-theme-accent3",
  "--office-theme-accent4",
  "--office-theme-accent5",
  "--office-theme-accent6",
] as const;

const HEX_COLOR_RE = /^#[0-9a-f]{6}$/i;
const FONT_SIZE_RE = /^(\d+(?:\.\d+)?)(pt|px)$/;
const HEADING_TAG_RE = /^h([1-6])$/i;
const PARAGRAPH_SELECTOR = "p,h1,h2,h3,h4,h5,h6,li";

function pointSize(element: Element, style: CSSStyleDeclaration, root: HTMLElement): number {
  const measured = parseFloat(style.fontSize) * 0.75;
  // Firefox quantizes CSS pixels: 15.5pt can compute as 20.65px. Preserve an
  // explicit authored value when it agrees within one layout subpixel.
  for (let node: Element | null = element; node && root.contains(node); node = node.parentElement) {
    const value = (node as HTMLElement).style.fontSize;
    if (!value) continue;
    const match = FONT_SIZE_RE.exec(value);
    if (match) {
      const exact = Number(match[1]) * (match[2] === "px" ? 0.75 : 1);
      if (Math.abs(measured - exact) < 0.02) return exact;
    }
    break;
  }
  return Math.round(measured * 100) / 100;
}

function resolveFontFamilyForElement(element: Element, style: CSSStyleDeclaration): string {
  const scope = element.closest<HTMLElement>("[data-word-script],[data-office-script]");
  const role = scope?.dataset.wordScript ?? scope?.dataset.officeScript;
  const wordRole =
    role === "eastAsia" || role === "east-asia"
      ? "eastAsia"
      : role === "cs" || role === "complex-script"
        ? "cs"
        : role === "h-ansi" || role === "hAnsi"
          ? "hAnsi"
          : "ascii";
  const officeRole =
    wordRole === "eastAsia"
      ? "east-asia"
      : wordRole === "cs"
        ? "complex-script"
        : wordRole === "hAnsi"
          ? "h-ansi"
          : "ascii";
  return (
    style.getPropertyValue("--word-font-" + wordRole).trim() ||
    style.getPropertyValue("--office-font-" + officeRole).trim() ||
    style.fontFamily
  );
}

function readUniformByIndex<Value>(count: number, read: (index: number) => Value): Value | undefined {
  if (count === 0) return undefined;
  const first = read(0);
  for (let i = 1; i < count; i++) {
    if (read(i) !== first) return undefined;
  }
  return first;
}

/** Read the current source projection; mixed selections have no single value. */
export function readTextFormat(
  root: HTMLElement,
  range: Range | undefined,
  typing: ReadonlyMap<string, string> = new Map(),
  ignored: (node: Node) => boolean = () => false,
): TextFormatState {
  const document = root.ownerDocument,
    view = document.defaultView!;
  if (!range) return { enabled: true };
  const elements: Element[] = [];
  if (range.collapsed) {
    let node: Node = range.startContainer;
    if (node.nodeType === 1) {
      node =
        node.childNodes[range.startOffset] ??
        node.childNodes[Math.max(0, range.startOffset - 1)] ??
        node;
      while (node.nodeType === 1 && node.firstChild) node = node.firstChild;
    }
    const element = node.nodeType === 1 ? (node as Element) : node.parentElement;
    if (element) elements.push(element);
  } else {
    const seen = new Set<Element>();
    const ancestor = range.commonAncestorContainer;
    const boundary = document.createRange();
    const include = (node: Node) => {
      const parent = node.parentElement;
      if (!parent || seen.has(parent) || !node.textContent || ignored(node) || !range.intersectsNode(node))
        return;
      boundary.selectNodeContents(node);
      if (
        range.compareBoundaryPoints(3, boundary) >= 0 ||
        range.compareBoundaryPoints(1, boundary) <= 0
      )
        return;
      seen.add(parent);
      elements.push(parent);
    };
    if (ancestor.nodeType === 3) {
      include(ancestor);
    } else {
      const walker = document.createTreeWalker(ancestor, 4);
      let node: Node | null;
      while ((node = walker.nextNode())) include(node);
    }
  }
  const elementCount = elements.length;
  if (!elementCount) return { enabled: true };

  // Memoize getComputedStyle per element across element & ancestor decoration lookups.
  const styleCache = new Map<Element, CSSStyleDeclaration>();
  const styleOf = (el: Element): CSSStyleDeclaration => {
    let cached = styleCache.get(el);
    if (!cached) {
      cached = view.getComputedStyle(el);
      styleCache.set(el, cached);
    }
    return cached;
  };

  const uniformStyle = <Value>(read: (style: CSSStyleDeclaration) => Value): Value | undefined => {
    const first = read(styleOf(elements[0]!));
    for (let i = 1; i < elementCount; i++) {
      if (read(styleOf(elements[i]!)) !== first) return undefined;
    }
    return first;
  };

  const weight =
    range.collapsed && typing.has("font-weight")
      ? typing.get("font-weight")
      : uniformStyle((style) =>
          Number(style.fontWeight) >= 600 || style.fontWeight === "bold" ? "bold" : "normal",
        );
  const italic =
    range.collapsed && typing.has("font-style")
      ? typing.get("font-style")
      : uniformStyle((style) => style.fontStyle);

  // Single ancestor walk per element for both underline & line-through, with early exit once both are mixed.
  const typingDecoration = range.collapsed && (typing.has("text-decoration") || typing.has("text-decoration-line"));
  const tokens = typingDecoration
    ? (typing.get("text-decoration-line") ?? typing.get("text-decoration") ?? "").split(/\s+/)
    : [];
  let decoration: string | undefined = typingDecoration ? (tokens.includes("underline") ? "underline" : "none") : undefined;
  let strike: boolean | undefined = typingDecoration ? tokens.includes("line-through") : undefined;
  let underlineMixed = typingDecoration;
  let strikeMixed = typingDecoration;
  for (let i = 0; i < elementCount && !(underlineMixed && strikeMixed); i++) {
    let hasUnderline = false;
    let hasStrike = false;
    for (
      let node: Element | null = elements[i]!;
      node && root.contains(node);
      node = node.parentElement
    ) {
      const line = styleOf(node).textDecorationLine;
      if (!hasUnderline && line.includes("underline")) hasUnderline = true;
      if (!hasStrike && line.includes("line-through")) hasStrike = true;
      if ((hasUnderline || underlineMixed) && (hasStrike || strikeMixed)) break;
    }
    if (!underlineMixed) {
      const nextDec = hasUnderline ? "underline" : "none";
      if (i === 0) decoration = nextDec;
      else if (decoration !== nextDec) {
        decoration = undefined;
        underlineMixed = true;
      }
    }
    if (!strikeMixed) {
      if (i === 0) strike = hasStrike;
      else if (strike !== hasStrike) {
        strike = undefined;
        strikeMixed = true;
      }
    }
  }

  const verticalAlign =
    range.collapsed && typing.has("vertical-align")
      ? typing.get("vertical-align")
      : uniformStyle((style) => style.verticalAlign);
  const backgroundColor =
    range.collapsed && typing.has("background-color")
      ? typing.get("background-color")
      : uniformStyle((style) => style.backgroundColor);
  const size =
    range.collapsed && typing.has("font-size")
      ? parseFloat(typing.get("font-size")!)
      : readUniformByIndex(elementCount, (i) => pointSize(elements[i]!, styleOf(elements[i]!), root));
  const fontFamily =
    range.collapsed && typing.has("font-family")
      ? typing.get("font-family")
      : readUniformByIndex(elementCount, (i) =>
          resolveFontFamilyForElement(elements[i]!, styleOf(elements[i]!)),
        );

  const characterProperties: Record<string, string> = {};
  for (const key of CHARACTER_PROPERTY_KEYS) {
    let value: string | undefined;
    if (range.collapsed && typing.has(key)) {
      value = typing.get(key);
    } else if (key === "--word-run-native-w") {
      value = uniformStyle((style) => style.getPropertyValue(key).trim() || "100");
    } else {
      value = uniformStyle((style) => style.getPropertyValue(key).trim());
    }
    if (value) characterProperties[key] = value;
  }

  const doubleStrikethrough =
    range.collapsed && typing.has("--word-dstrike")
      ? typing.get("--word-dstrike") === "1"
      : uniformStyle((style) => style.getPropertyValue("--word-dstrike").trim() === "1");
  const characterBorder =
    range.collapsed && typing.has("--word-run-border")
      ? Boolean(typing.get("--word-run-border") && typing.get("--word-run-border") !== "none")
      : uniformStyle((style) => {
          const border = style.getPropertyValue("--word-run-border").trim();
          return Boolean(border && border !== "none");
        });

  let inTable = true;
  for (let i = 0; i < elementCount; i++) {
    if (!elements[i]!.closest("td,th")) {
      inTable = false;
      break;
    }
  }

  const themeOwner = root.closest<HTMLElement>('[data-office-kind="document"]') ?? root;
  const rootStyle = styleOf(themeOwner);
  const themeSlots: string[] = new Array(THEME_SLOTS.length);
  let validTheme = true;
  for (let i = 0; i < THEME_SLOTS.length; i++) {
    const color = rootStyle.getPropertyValue(THEME_SLOTS[i]!).trim().toLowerCase();
    if (!HEX_COLOR_RE.test(color)) {
      validTheme = false;
      break;
    }
    themeSlots[i] = color;
  }
  const themeColors = validTheme ? themeSlots : undefined;

  // Deduplicate paragraphs in one pass and compute paragraphStyleId & getComputedStyle once per paragraph.
  const paragraphSet = new Set<HTMLElement>();
  const paragraphs: HTMLElement[] = [];
  let paragraphStyleId: string | undefined;
  let paragraphStyleMixed = false;
  for (let i = 0; i < elementCount; i++) {
    const para = elements[i]!.closest<HTMLElement>(PARAGRAPH_SELECTOR);
    const id = para?.dataset.wordStyle;
    if (i === 0) paragraphStyleId = id;
    else if (!paragraphStyleMixed && paragraphStyleId !== id) {
      paragraphStyleId = undefined;
      paragraphStyleMixed = true;
    }
    if (para && !paragraphSet.has(para)) {
      paragraphSet.add(para);
      paragraphs.push(para);
    }
  }

  const paragraphCount = paragraphs.length;
  const paragraphStyles: CSSStyleDeclaration[] = new Array(paragraphCount);
  for (let i = 0; i < paragraphCount; i++) paragraphStyles[i] = styleOf(paragraphs[i]!);

  const paragraphProperties: Record<string, string> = {};
  if (paragraphCount > 0) {
    for (const key of PARAGRAPH_PROPERTY_KEYS) {
      const value = readUniformByIndex(paragraphCount, (i) =>
        paragraphStyles[i]!.getPropertyValue(key).trim(),
      );
      if (value) paragraphProperties[key] = value;
    }
    const outlineLevelAttr = readUniformByIndex(paragraphCount, (i) => {
      const paragraph = paragraphs[i]!;
      const explicit = paragraph.getAttribute("data-word-outline-level");
      if (explicit !== null) return explicit;
      const h = HEADING_TAG_RE.exec(paragraph.tagName);
      return h ? String(Number(h[1]) - 1) : "";
    });
    if (outlineLevelAttr) paragraphProperties["--doffi-outline-level"] = outlineLevelAttr;
  }

  const color =
    range.collapsed && typing.has("color")
      ? typing.get("color")
      : uniformStyle((style) => style.color);
  const alignment = uniformStyle((style) => style.textAlign);

  return {
    enabled: true,
    hasSelection: !range.collapsed,
    characterProperties,
    ...(paragraphCount ? { paragraphProperties } : {}),
    ...(paragraphStyleId === undefined ? {} : { paragraphStyleId }),
    ...(strike === undefined ? {} : { strikethrough: strike }),
    ...(doubleStrikethrough === undefined ? {} : { doubleStrikethrough }),
    ...(characterBorder === undefined ? {} : { characterBorder }),
    ...(inTable ? { inTable: true } : {}),
    ...(themeColors ? { themeColors } : {}),
    ...(verticalAlign === undefined ? {} : { verticalAlign }),
    ...(backgroundColor === undefined ? {} : { backgroundColor }),
    ...(weight === undefined ? {} : { bold: weight === "bold" || Number(weight) >= 600 }),
    ...(italic === undefined ? {} : { italic: italic !== "normal" }),
    ...(decoration === undefined ? {} : { underline: decoration.includes("underline") }),
    ...(size === undefined ? {} : { fontSize: size }),
    ...(fontFamily === undefined ? {} : { fontFamily }),
    ...(color === undefined ? {} : { color }),
    ...(alignment === undefined ? {} : { alignment }),
  };
}
